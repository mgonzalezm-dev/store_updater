#!/usr/bin/env python3
from __future__ import annotations
import argparse, re, sys
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET
import pandas as pd, requests
from openpyxl import load_workbook
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

UA='Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124 Safari/537.36'
SITEMAP='https://store.sony.cl/sitemap.xml'
MONEY_COLS={'precio_lista','precio_oferta'}
PCT_COLS={'pct_quiebre_stock','pct_skus_rango_1_a_9'}

@dataclass
class ItemRef:
    product_id:str; sku:str; item_id:str; seller_id:str

def log(m:str)->None: print(f"[{datetime.now().strftime('%H:%M:%S')}] {m}",flush=True)
def to_int(v:Any,d:int=0)->int:
    try:return int(float(str(v).strip()))
    except Exception:return d
def normalize_url(u:str)->str:return (u or '').split('#')[0].split('?')[0].strip()

def make_session()->requests.Session:
    s=requests.Session(); s.headers.update({'user-agent':UA,'accept':'application/json, text/plain, */*'})
    ad=requests.adapters.HTTPAdapter(pool_connections=64,pool_maxsize=64,max_retries=2); s.mount('https://',ad); return s

def xml_locs(text:str)->list[str]:
    root=ET.fromstring(text); out=[]
    for n in root.iter():
        if n.tag.endswith('loc') and n.text: out.append(n.text.strip())
    return out

def fetch_product_urls(s:requests.Session)->list[str]:
    idx=s.get(SITEMAP,timeout=40); idx.raise_for_status(); locs=xml_locs(idx.text)
    sms=[u for u in locs if '/sitemap/product-' in u]; urls=[]
    for sm in sms:
        r=s.get(sm,timeout=80); r.raise_for_status()
        urls.extend([normalize_url(u) for u in xml_locs(r.text) if u.startswith('https://store.sony.cl/') and u.endswith('/p')])
    return sorted(set(urls))

def slug_from_url(url:str)->str:
    m=re.search(r'https://store\.sony\.cl/(.+)/p$',normalize_url(url)); return m.group(1).strip() if m else ''

def parse_category(obj:dict)->tuple[str,str,str]:
    cats=obj.get('categories') or []
    if not isinstance(cats,list): cats=[]
    clean=[str(x).strip(' /') for x in cats if str(x).strip(' /')]
    ruta=' | '.join(clean); pr=''
    if clean:
        p=[x for x in clean[0].split('/') if x]; pr=p[-1] if p else clean[0]
    return pr,ruta,' | '.join(clean)

def fetch_product_payload(s:requests.Session,url:str)->dict|None:
    slug=slug_from_url(url)
    if not slug:return None
    r=s.get(f'https://store.sony.cl/api/catalog_system/pub/products/search/{slug}/p',timeout=45)
    if r.status_code>=400:return None
    data=r.json()
    if not isinstance(data,list) or not data:return None
    return data[0] if isinstance(data[0],dict) else None

def build_catalog(s:requests.Session,urls:list[str],workers:int)->tuple[pd.DataFrame,pd.DataFrame,list[ItemRef]]:
    prows=[]; irows=[]
    with ThreadPoolExecutor(max_workers=max(4,workers)) as ex:
        fmap={ex.submit(fetch_product_payload,s,u):u for u in urls}
        done=0
        for fut in as_completed(fmap):
            done+=1; url=fmap[fut]; obj=fut.result()
            if obj is None: continue
            pid=str(obj.get('productId') or '')
            sku=str(obj.get('productReference') or obj.get('productReferenceCode') or pid)
            name=str(obj.get('productName') or '').strip(); desc=str(obj.get('description') or '').strip(); brand=str(obj.get('brand') or '').strip()
            catp,catr,catt=parse_category(obj)
            tstock=0; pmin=None; pmax=None; vars=0
            for it in (obj.get('items') or []):
                if not isinstance(it,dict): continue
                iid=str(it.get('itemId') or ''); iname=str(it.get('name') or name); ean=str(it.get('ean') or '').strip(); rid=str(it.get('referenceId') or '')
                sellers=it.get('sellers') or []
                if not isinstance(sellers,list) or not sellers: continue
                vars+=1
                for sel in sellers:
                    if not isinstance(sel,dict): continue
                    sid=str(sel.get('sellerId') or '1'); sname=str(sel.get('sellerName') or '')
                    offer=sel.get('commertialOffer') or {}
                    po=to_int(offer.get('Price'),0); pl=to_int(offer.get('ListPrice'),po); aq=to_int(offer.get('AvailableQuantity'),0); av=bool(offer.get('IsAvailable',False))
                    tstock+=max(0,aq); pmin=po if pmin is None else min(pmin,po); pmax=pl if pmax is None else max(pmax,pl)
                    irows.append({'url':url,'product_id':pid,'sku':sku,'item_id':iid,'item_nombre':iname,'codigo_barra':ean or rid,'marca':brand,'categoria_principal':catp,'categoria_ruta':catr,'categorias_todas':catt,'seller_id':sid,'seller_name':sname,'precio_lista':pl,'precio_oferta':po,'moneda':'CLP','available_quantity':aq,'is_available':av})
            prows.append({'url':url,'product_id':pid,'sku':sku,'codigo_barra':'','nombre_producto':name,'marca':brand,'categoria_principal':catp,'categoria_ruta':catr,'categorias_todas':catt,'precio_lista':pmax or 0,'precio_oferta':pmin or 0,'moneda':'CLP','descripcion':desc,'stock_total':tstock,'variantes':vars})
            if done%100==0 or done==len(fmap): log(f'Catalogo: {done}/{len(fmap)}')
    p=pd.DataFrame(prows); i=pd.DataFrame(irows)
    if (not p.empty) and (not i.empty):
        e=i[i['codigo_barra'].astype(str).str.strip()!=''].sort_values('codigo_barra').drop_duplicates('sku',keep='first')[['sku','codigo_barra']]
        p=p.drop(columns=['codigo_barra']).merge(e,on='sku',how='left'); p['codigo_barra']=p['codigo_barra'].fillna('')
    refs=[]
    if not i.empty:
        for _,r in i.drop_duplicates(['product_id','sku','item_id','seller_id'],keep='first').iterrows():
            refs.append(ItemRef(str(r['product_id']),str(r['sku']),str(r['item_id']),str(r['seller_id'])))
    return p,i,refs

def simulate_one(s:requests.Session,item_id:str,seller_id:str,postal:str,qty:int)->dict:
    payload={'items':[{'id':item_id,'quantity':qty,'seller':seller_id or '1'}],'postalCode':postal,'country':'CHL'}
    r=s.post('https://store.sony.cl/api/checkout/pub/orderForms/simulation',json=payload,timeout=45)
    if r.status_code>=400:return {'pickup_points':[],'slas':[]}
    d=r.json() if r.text else {}
    pps=d.get('pickupPoints') if isinstance(d,dict) else []
    li=(d.get('logisticsInfo') or [{}])[0] if isinstance(d,dict) else {}
    slas=li.get('slas') if isinstance(li,dict) else []
    return {'pickup_points':pps if isinstance(pps,list) else [],'slas':slas if isinstance(slas,list) else []}

def meta_from_pickup(raw:dict)->dict:
    a=raw.get('address') if isinstance(raw.get('address'),dict) else {}
    return {'pickup_point_id':str(raw.get('id') or ''),'store':str(raw.get('friendlyName') or '').strip(),'city':str(a.get('city') or '').strip(),'region_name':str(a.get('state') or '').strip(),'postal_code':str(a.get('postalCode') or '').strip(),'street':str(a.get('street') or '').strip(),'number':str(a.get('number') or '').strip(),'is_active':bool(raw.get('isActive',True))}

def meta_from_sla(sla:dict)->dict:
    psi=sla.get('pickupStoreInfo') if isinstance(sla.get('pickupStoreInfo'),dict) else {}
    a=psi.get('address') if isinstance(psi.get('address'),dict) else {}
    return {'pickup_point_id':str(sla.get('pickupPointId') or ''),'store':str(psi.get('friendlyName') or '').strip(),'city':str(a.get('city') or '').strip(),'region_name':str(a.get('state') or '').strip(),'postal_code':str(a.get('postalCode') or '').strip(),'street':str(a.get('street') or '').strip(),'number':str(a.get('number') or '').strip(),'is_active':True}

def infer_bucket(q1:bool,q5:bool,q10:bool)->tuple[int,str]:
    if not q1:return 0,'0'
    if q10:return 10,'>=10'
    if q5:return 5,'5-9'
    return 1,'1-4'

def build_store_stock(s:requests.Session,refs:list[ItemRef],items:pd.DataFrame,postal_codes:list[str],workers:int)->tuple[pd.DataFrame,pd.DataFrame]:
    probes=[1,5,10]; point_catalog={}; avail=[]
    def proc(ref:ItemRef)->tuple[list[dict],dict[str,dict]]:
        status={}; points={}
        for postal in postal_codes:
            for q in probes:
                sim=simulate_one(s,ref.item_id,ref.seller_id,postal,q)
                for pp in sim['pickup_points']:
                    if isinstance(pp,dict):
                        m=meta_from_pickup(pp); pid=m['pickup_point_id']
                        if pid: points[pid]=m
                for sla in sim['slas']:
                    if not isinstance(sla,dict): continue
                    if str(sla.get('deliveryChannel') or '')!='pickup-in-point': continue
                    pid=str(sla.get('pickupPointId') or '').strip()
                    if not pid: continue
                    if pid not in points: points[pid]=meta_from_sla(sla)
                    if pid not in status: status[pid]={'q1':False,'q5':False,'q10':False}
                    status[pid][f'q{q}']=True
        rows=[]
        for pid,st in status.items():
            units,buck=infer_bucket(st['q1'],st['q5'],st['q10'])
            if units<=0: continue
            rows.append({'product_id':ref.product_id,'sku':ref.sku,'item_id':ref.item_id,'seller_id':ref.seller_id,'pickup_point_id':pid,'units':units,'bucket':buck,'has_q1':st['q1'],'has_q5':st['q5'],'has_q10':st['q10']})
        return rows,points
    with ThreadPoolExecutor(max_workers=max(4,workers)) as ex:
        fmap={ex.submit(proc,r):r for r in refs}; done=0
        for fut in as_completed(fmap):
            done+=1; rows,pts=fut.result(); avail.extend(rows)
            for pid,m in pts.items():
                if pid and pid not in point_catalog: point_catalog[pid]=m
            if done%100==0 or done==len(fmap): log(f'Simulacion stock tienda: {done}/{len(fmap)}')
    points=pd.DataFrame(list(point_catalog.values()))
    if points.empty: points=pd.DataFrame(columns=['pickup_point_id','store','city','region_name','postal_code','street','number','is_active'])
    av=pd.DataFrame(avail)
    if av.empty: av=pd.DataFrame(columns=['product_id','sku','item_id','seller_id','pickup_point_id','units','bucket','has_q1','has_q5','has_q10'])
    if not points.empty:
        points['pickup_point_id']=points['pickup_point_id'].astype(str); points=points.drop_duplicates('pickup_point_id',keep='first')
    base=items.drop_duplicates(['product_id','sku','item_id','seller_id'],keep='first').copy(); base['item_id']=base['item_id'].astype(str); base['seller_id']=base['seller_id'].astype(str)
    if points.empty:
        cols=['product_id','sku','item_id','seller_id','pickup_point_id','store','city','region_name','postal_code','units','bucket','nombre_producto','categoria_principal','categoria_ruta','precio_lista','precio_oferta','moneda','codigo_barra','url']
        return pd.DataFrame(columns=cols),points
    base['_k']=1; pc=points[['pickup_point_id','store','city','region_name','postal_code']].copy(); pc['_k']=1
    mx=base.merge(pc,on='_k',how='inner').drop(columns=['_k'])
    if not av.empty:
        av=av.copy(); av['item_id']=av['item_id'].astype(str); av['seller_id']=av['seller_id'].astype(str); av['pickup_point_id']=av['pickup_point_id'].astype(str)
    st=mx.merge(av[['item_id','seller_id','pickup_point_id','units','bucket']],on=['item_id','seller_id','pickup_point_id'],how='left')
    st['units']=pd.to_numeric(st['units'],errors='coerce').fillna(0).astype(int); st['bucket']=st['bucket'].fillna('0'); st=st.rename(columns={'item_nombre':'nombre_producto'})
    cols=['product_id','sku','item_id','seller_id','pickup_point_id','store','city','region_name','postal_code','units','bucket','nombre_producto','categoria_principal','categoria_ruta','precio_lista','precio_oferta','moneda','codigo_barra','url']
    for c in cols:
        if c not in st.columns: st[c]=''
    return st[cols].copy(),points

def build_views(products_df:pd.DataFrame,items_df:pd.DataFrame,stock_tienda:pd.DataFrame)->dict[str,pd.DataFrame]:
    products=products_df.copy(); items=items_df.copy(); tienda=stock_tienda.copy()
    products['stock_total']=pd.to_numeric(products['stock_total'],errors='coerce').fillna(0).astype(int)
    tienda['units']=pd.to_numeric(tienda['units'],errors='coerce').fillna(0).astype(int)

    stock_region=tienda.groupby(['sku','region_name'],as_index=False).agg(units_total=('units','sum'),stores_with_stock=('units',lambda s:int((s>0).sum())),stores_total=('pickup_point_id','nunique'))
    prod_min=products[['sku','nombre_producto','categoria_principal','categoria_ruta','precio_lista','precio_oferta','moneda','codigo_barra','url','stock_total']].drop_duplicates('sku',keep='first')
    stock_region=stock_region.merge(prod_min,on='sku',how='left')
    stock_tienda_view=tienda.merge(prod_min[['sku','stock_total']],on='sku',how='left',suffixes=('','_prod'))

    sin_stock_total=prod_min[prod_min['stock_total']==0].copy()
    stock_1_4=prod_min[prod_min['stock_total'].between(1,4)].copy(); stock_5_9=prod_min[prod_min['stock_total'].between(5,9)].copy()
    sinstock_tienda_region=stock_tienda_view[stock_tienda_view['units']==0].copy()
    stock_tienda_1_4=stock_tienda_view[stock_tienda_view['units'].between(1,4)].copy(); stock_tienda_5_9=stock_tienda_view[stock_tienda_view['units'].between(5,9)].copy()

    rows=[]
    for _,r in sin_stock_total.iterrows():
        rows.append({'tipo_registro':'PRODUCTO_SIN_STOCK_TOTAL','sku':r['sku'],'codigo_barra':r['codigo_barra'],'nombre_producto':r['nombre_producto'],'categoria_principal':r['categoria_principal'],'precio_lista':r['precio_lista'],'precio_oferta':r['precio_oferta'],'moneda':r['moneda'],'region_name':'','store':'','units':0,'url':r['url']})
    for _,r in sinstock_tienda_region.iterrows():
        rows.append({'tipo_registro':'TIENDA_SIN_STOCK','sku':r['sku'],'codigo_barra':r['codigo_barra'],'nombre_producto':r['nombre_producto'],'categoria_principal':r['categoria_principal'],'precio_lista':r['precio_lista'],'precio_oferta':r['precio_oferta'],'moneda':r['moneda'],'region_name':r['region_name'],'store':r['store'],'units':0,'url':r['url']})
    sin_stock=pd.DataFrame(rows)
    if sin_stock.empty: sin_stock=pd.DataFrame(columns=['tipo_registro','sku','codigo_barra','nombre_producto','categoria_principal','precio_lista','precio_oferta','moneda','region_name','store','units','url'])

    sin_stock_resumen=pd.DataFrame([{'metrica':'productos_sin_stock_total','valor':int(len(sin_stock_total))},{'metrica':'filas_sin_stock_tienda_region','valor':int(len(sinstock_tienda_region))},{'metrica':'filas_hoja_sin_stock','valor':int(len(sin_stock))}])

    tiendas=stock_tienda_view.groupby(['pickup_point_id','store','region_name'],as_index=False).agg(stock_total_unidades=('units','sum'),skus_unicos=('sku','nunique'),skus_con_stock=('sku',lambda s:int(s[stock_tienda_view.loc[s.index,'units']>0].nunique())),skus_quiebre_stock=('sku',lambda s:int(s[stock_tienda_view.loc[s.index,'units']==0].nunique())),skus_rango_1_a_9=('sku',lambda s:int(s[stock_tienda_view.loc[s.index,'units'].between(1,9)].nunique())))
    tiendas['pct_quiebre_stock']=(tiendas['skus_quiebre_stock']/tiendas['skus_unicos'].replace(0,pd.NA)).fillna(0.0)
    tiendas['pct_skus_rango_1_a_9']=(tiendas['skus_rango_1_a_9']/tiendas['skus_unicos'].replace(0,pd.NA)).fillna(0.0)
    total_tiendas=int(tiendas['pickup_point_id'].nunique()) if not tiendas.empty else 0; tiendas.insert(0,'total_tiendas_sistema',total_tiendas)

    regiones=stock_tienda_view.groupby(['region_name'],as_index=False).agg(stock_total_unidades=('units','sum'),skus_unicos=('sku','nunique'),skus_con_stock=('sku',lambda s:int(s[stock_tienda_view.loc[s.index,'units']>0].nunique())),skus_quiebre_stock=('sku',lambda s:int(s[stock_tienda_view.loc[s.index,'units']==0].nunique())),skus_rango_1_a_9=('sku',lambda s:int(s[stock_tienda_view.loc[s.index,'units'].between(1,9)].nunique())))
    regiones['pct_quiebre_stock']=(regiones['skus_quiebre_stock']/regiones['skus_unicos'].replace(0,pd.NA)).fillna(0.0)
    regiones['pct_skus_rango_1_a_9']=(regiones['skus_rango_1_a_9']/regiones['skus_unicos'].replace(0,pd.NA)).fillna(0.0)
    total_regiones=int(regiones['region_name'].nunique()) if not regiones.empty else 0; regiones.insert(0,'total_regiones_sistema',total_regiones)

    top_mejores=tiendas.sort_values(['stock_total_unidades','skus_quiebre_stock','skus_rango_1_a_9'],ascending=[False,True,True]).head(25)
    top_peores=tiendas.sort_values(['stock_total_unidades','skus_quiebre_stock','skus_rango_1_a_9'],ascending=[True,False,False]).head(25)
    resumen_logica=pd.DataFrame([
        {'metrica':'productos_sin_stock_en_todas_tiendas_y_regiones','valor':int(len(sin_stock_total))},
        {'metrica':'filas_detalle_producto_sin_stock_por_tienda_region','valor':int(len(sinstock_tienda_region))},
        {'metrica':'filas_tienda_region_stock_1_a_4','valor':int(len(stock_tienda_1_4))},
        {'metrica':'filas_tienda_region_stock_5_a_9','valor':int(len(stock_tienda_5_9))},
        {'metrica':'total_tiendas_sistema','valor':total_tiendas},
        {'metrica':'total_regiones_sistema','valor':total_regiones},
        {'metrica':'nota_metodologia_tienda','valor':'Estimado por umbral de simulacion: q1/q5/q10 (no stock exacto por tienda en API publica)'}])

    return {'Productos':products.sort_values(['sku']).reset_index(drop=True),'ItemsStock':items.sort_values(['sku','item_id']).reset_index(drop=True),'StockPorRegion':stock_region.sort_values(['sku','region_name']).reset_index(drop=True),'StockPorTienda':stock_tienda_view.sort_values(['sku','region_name','store']).reset_index(drop=True),'Sin Stock':sin_stock,'Sin Stock Resumen':sin_stock_resumen,'Stock 1 a 4':stock_1_4.sort_values(['stock_total','sku']).reset_index(drop=True),'Stock 5 a 9':stock_5_9.sort_values(['stock_total','sku']).reset_index(drop=True),'SinStock Total Producto':sin_stock_total.sort_values(['sku']).reset_index(drop=True),'SinStock Tienda Region':sinstock_tienda_region.sort_values(['sku','region_name','store']).reset_index(drop=True),'Stock Tienda 1 a 4':stock_tienda_1_4.sort_values(['sku','region_name','store']).reset_index(drop=True),'Stock Tienda 5 a 9':stock_tienda_5_9.sort_values(['sku','region_name','store']).reset_index(drop=True),'Resumen Logica Stock':resumen_logica,'Resumen Tiendas Stock':tiendas.sort_values(['stock_total_unidades'],ascending=False).reset_index(drop=True),'Resumen Regiones Stock':regiones.sort_values(['stock_total_unidades'],ascending=False).reset_index(drop=True),'Top 25 Mejores Tiendas':top_mejores.reset_index(drop=True),'Top 25 Peores Tiendas':top_peores.reset_index(drop=True)}

def format_workbook(path:Path)->None:
    wb=load_workbook(path); thin=Side(border_style='thin',color='D9D9D9'); border=Border(left=thin,right=thin,top=thin,bottom=thin); fill=PatternFill(start_color='E2F0D9',end_color='E2F0D9',fill_type='solid')
    for ws in wb.worksheets:
        ws.freeze_panes='A2'
        if ws.max_row>=1:
            for c in range(1,ws.max_column+1):
                cell=ws.cell(1,c); cell.font=Font(bold=True); cell.fill=fill
        for row in ws.iter_rows(min_row=1,max_row=ws.max_row,min_col=1,max_col=ws.max_column):
            for cell in row: cell.border=border
        headers={str(ws.cell(1,c).value or '').strip():c for c in range(1,ws.max_column+1)}
        for h,col in headers.items():
            if h in MONEY_COLS:
                for r in range(2,ws.max_row+1): ws.cell(r,col).number_format='"$"#,##0'
            if h in PCT_COLS:
                for r in range(2,ws.max_row+1): ws.cell(r,col).number_format='0.00%'
        widths={}
        for ci in range(1,ws.max_column+1): widths[ci]=max(10,min(60,len(str(ws.cell(1,ci).value or '').strip())+2))
        for row in ws.iter_rows(min_row=2,max_row=ws.max_row,min_col=1,max_col=ws.max_column):
            for cell in row: widths[cell.column]=min(65,max(widths[cell.column],len('' if cell.value is None else str(cell.value))+2))
        for ci,w in widths.items(): ws.column_dimensions[get_column_letter(ci)].width=w
    wb.save(path)

def main()->None:
    ap=argparse.ArgumentParser(description='Actualizador Sony (catalogo + stock + excel)')
    ap.add_argument('--base-dir',default='.')
    ap.add_argument('--workers',type=int,default=20)
    ap.add_argument('--postal-codes',default='8320000,2520000',help='Codigos postales separados por coma para simulacion de retiro')
    ap.add_argument('--limit-products',type=int,default=None)
    ap.add_argument('--output-xlsx',default='Sony Completo.xlsx')
    ap.add_argument('--output-products-csv',default='sony_productos_latest.csv')
    ap.add_argument('--output-items-csv',default='sony_items_stock_latest.csv')
    ap.add_argument('--output-store-csv',default='sony_stock_tienda_latest.csv')
    ap.add_argument('--output-points-csv',default='sony_tiendas_catalogo_latest.csv')
    args=ap.parse_args()

    base=Path(args.base_dir).resolve(); base.mkdir(parents=True,exist_ok=True)
    postals=[x.strip() for x in args.postal_codes.split(',') if x.strip()] or ['8320000']
    s=make_session()
    log('Leyendo sitemap de productos Sony...')
    urls=fetch_product_urls(s)
    if args.limit_products: urls=urls[:max(1,args.limit_products)]
    log(f'Productos detectados: {len(urls)}')
    log('Descargando catalogo de productos...')
    products,items,refs=build_catalog(s,urls,workers=args.workers)
    log(f'Filas productos: {len(products)}'); log(f'Filas items: {len(items)}')
    log('Consultando disponibilidad por tienda/región...')
    stock_tienda,points=build_store_stock(s,refs,items,postal_codes=postals,workers=max(4,args.workers))
    log(f'Filas stock tienda: {len(stock_tienda)}'); log(f'Tiendas detectadas: {len(points)}')

    views=build_views(products,items,stock_tienda)
    resumen=pd.DataFrame([
        {'metrica':'fecha_ejecucion','valor':datetime.now().isoformat(timespec='seconds')},
        {'metrica':'productos','valor':int(len(products))},
        {'metrica':'items','valor':int(len(items))},
        {'metrica':'filas_stock_tienda','valor':int(len(stock_tienda))},
        {'metrica':'tiendas_catalogo','valor':int(len(points))},
        {'metrica':'postal_codes_usados','valor':','.join(postals)},
        {'metrica':'nota_metodologia','valor':'Stock por tienda inferido por umbrales de simulacion q1/q5/q10; API publica no expone cantidad exacta por tienda'}])

    out=base/args.output_xlsx
    with pd.ExcelWriter(out,engine='openpyxl') as w:
        views['Productos'].to_excel(w,index=False,sheet_name='Productos')
        views['ItemsStock'].to_excel(w,index=False,sheet_name='ItemsStock')
        views['StockPorRegion'].to_excel(w,index=False,sheet_name='StockPorRegion')
        views['StockPorTienda'].to_excel(w,index=False,sheet_name='StockPorTienda')
        resumen.to_excel(w,index=False,sheet_name='Resumen')
        views['Sin Stock'].to_excel(w,index=False,sheet_name='Sin Stock')
        views['Sin Stock Resumen'].to_excel(w,index=False,sheet_name='Sin Stock Resumen')
        views['Stock 1 a 4'].to_excel(w,index=False,sheet_name='Stock 1 a 4')
        views['Stock 5 a 9'].to_excel(w,index=False,sheet_name='Stock 5 a 9')
        views['SinStock Total Producto'].to_excel(w,index=False,sheet_name='SinStock Total Producto')
        views['SinStock Tienda Region'].to_excel(w,index=False,sheet_name='SinStock Tienda Region')
        views['Stock Tienda 1 a 4'].to_excel(w,index=False,sheet_name='Stock Tienda 1 a 4')
        views['Stock Tienda 5 a 9'].to_excel(w,index=False,sheet_name='Stock Tienda 5 a 9')
        views['Resumen Logica Stock'].to_excel(w,index=False,sheet_name='Resumen Logica Stock')
        views['Resumen Tiendas Stock'].to_excel(w,index=False,sheet_name='Resumen Tiendas Stock')
        views['Resumen Regiones Stock'].to_excel(w,index=False,sheet_name='Resumen Regiones Stock')
        views['Top 25 Mejores Tiendas'].to_excel(w,index=False,sheet_name='Top 25 Mejores Tiendas')
        views['Top 25 Peores Tiendas'].to_excel(w,index=False,sheet_name='Top 25 Peores Tiendas')

    products.to_csv(base/args.output_products_csv,index=False,encoding='utf-8-sig')
    items.to_csv(base/args.output_items_csv,index=False,encoding='utf-8-sig')
    stock_tienda.to_csv(base/args.output_store_csv,index=False,encoding='utf-8-sig')
    points.to_csv(base/args.output_points_csv,index=False,encoding='utf-8-sig')
    format_workbook(out)
    log(f'Archivo generado: {out}')

if __name__=='__main__':
    try: main()
    except KeyboardInterrupt: sys.exit(130)
