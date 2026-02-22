#!/usr/bin/env python3
from __future__ import annotations

import argparse
import re
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
import requests
from openpyxl import load_workbook
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124 Safari/537.36"
SITEMAP_URL = "https://media.specialized.com/sitemaps/CL-Product-es-CLP.xml"
GRAPHQL_URL = "https://www.specialized.com/api/graphql"
BASE_SITE_ID = "SBCChile"

MONEY_COLS = {"precio_lista", "precio_oferta"}
PCT_COLS = {"pct_quiebre_stock", "pct_skus_rango_1_a_9"}

Q_PDP = """
query getPDP($productCode:String!,$baseSiteId:String!){
  getProductPageData(productCode:$productCode,baseSiteId:$baseSiteId){
    code
    name
    description
    modelYear
    archived
    categoryFacets { name code count }
    colors {
      code
      colorName
      displayName
      isInStock
      prices { special { raw } regular { raw } }
      sizes {
        name
        skus {
          name
          values {
            inventoryId
            skuCode
            sku
            upc
            availability
            prices { special { raw } regular { raw } }
          }
        }
      }
    }
  }
}
"""

Q_FIND_NEARBY = """
query FIND_NEARBY($baseSiteId:String!,$fields:String,$inventoryItemId:String,$latitude:Float!,$longitude:Float!,$productCode:String!,$showInStockOnly:Boolean,$sku:String){
  findNearbyRetailers(
    baseSiteId:$baseSiteId,
    fields:$fields,
    inventoryItemId:$inventoryItemId,
    latitude:$latitude,
    longitude:$longitude,
    productCode:$productCode,
    showInStockOnly:$showInStockOnly,
    sku:$sku
  ) {
    retailerRows {
      stores {
        name
        displayName
        locatorId
        siteUseId
        formattedDistance
        stock
        address {
          line1
          town
          postalCode
          region { isocodeShort }
        }
      }
    }
  }
}
"""


@dataclass
class VariantRef:
    product_code: str
    sku: str
    inventory_id: str


def log(msg: str) -> None:
    print(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}", flush=True)


def make_session() -> requests.Session:
    s = requests.Session()
    s.headers.update({"user-agent": UA, "accept": "application/json, text/plain, */*"})
    adapter = requests.adapters.HTTPAdapter(pool_connections=64, pool_maxsize=64, max_retries=2)
    s.mount("https://", adapter)
    return s


def normalize_url(url: str) -> str:
    return (url or "").split("#")[0].split("?")[0].strip()


def to_int(v: Any, default: int = 0) -> int:
    try:
        return int(float(str(v).strip()))
    except Exception:
        return default


def stock_status_to_units(status: str) -> int:
    s = (status or "").strip().upper()
    if s in {"OUTOFSTOCK", "NO_STOCK", "UNAVAILABLE", ""}:
        return 0
    if s in {"LOWSTOCK", "LOW_STOCK", "LIMITED", "LIMITEDSTOCK"}:
        return 3
    if s in {"INSTOCK", "IN_STOCK", "AVAILABLE"}:
        return 10
    return 0


def parse_product_codes_from_sitemap(session: requests.Session) -> list[tuple[str, str]]:
    r = session.get(SITEMAP_URL, timeout=90)
    r.raise_for_status()
    urls = re.findall(r"<loc>(.*?)</loc>", r.text)
    out: list[tuple[str, str]] = []
    seen = set()
    for u in urls:
        u2 = normalize_url(u)
        m = re.search(r"/p/([^/]+)$", u2)
        if not m:
            continue
        code = m.group(1).strip()
        if not code or code in seen:
            continue
        seen.add(code)
        out.append((code, u2))
    return out


def gql(session: requests.Session, operation: str, query: str, variables: dict) -> dict:
    r = session.post(
        GRAPHQL_URL,
        json={"operationName": operation, "query": query, "variables": variables},
        timeout=70,
    )
    if r.status_code >= 400:
        return {"errors": [{"message": f"http_{r.status_code}"}]}
    try:
        return r.json()
    except Exception:
        return {"errors": [{"message": "invalid_json"}]}


def fetch_one_product(session: requests.Session, product_code: str, source_url: str) -> tuple[dict | None, list[dict], list[VariantRef]]:
    js = gql(session, "getPDP", Q_PDP, {"productCode": product_code, "baseSiteId": BASE_SITE_ID})
    data = ((js.get("data") or {}).get("getProductPageData") or None)
    if not isinstance(data, dict):
        return None, [], []

    colors = data.get("colors") or []
    if not isinstance(colors, list):
        colors = []

    cat_facets = data.get("categoryFacets") or []
    cat_names = [str(x.get("name") or "").strip() for x in cat_facets if isinstance(x, dict) and str(x.get("name") or "").strip()]
    categoria_principal = cat_names[0] if cat_names else ""
    categoria_ruta = " | ".join(cat_names)

    variants: list[dict] = []
    refs: list[VariantRef] = []
    min_offer = None
    max_list = None

    for color in colors:
        if not isinstance(color, dict):
            continue
        color_code = str(color.get("code") or "")
        color_name = str(color.get("colorName") or color.get("displayName") or "")
        sizes = color.get("sizes") or []
        if not isinstance(sizes, list):
            sizes = []
        for size in sizes:
            if not isinstance(size, dict):
                continue
            size_name = str(size.get("name") or "")
            sk = size.get("skus") or {}
            values = sk.get("values") if isinstance(sk, dict) else []
            if not isinstance(values, list):
                values = []
            for v in values:
                if not isinstance(v, dict):
                    continue
                inv = str(v.get("inventoryId") or "")
                sku = str(v.get("sku") or "")
                sku_code = str(v.get("skuCode") or "")
                upc = str(v.get("upc") or "")
                availability = str(v.get("availability") or "").strip().upper()
                prices = v.get("prices") or {}
                sp = to_int(((prices.get("special") or {}).get("raw")), 0)
                rg = to_int(((prices.get("regular") or {}).get("raw")), sp)
                if sp > 0:
                    min_offer = sp if min_offer is None else min(min_offer, sp)
                if rg > 0:
                    max_list = rg if max_list is None else max(max_list, rg)

                variants.append(
                    {
                        "product_code": product_code,
                        "sku": sku,
                        "sku_code": sku_code,
                        "inventory_id": inv,
                        "codigo_barra": upc,
                        "color_code": color_code,
                        "color": color_name,
                        "size": size_name,
                        "availability": availability,
                        "precio_oferta": sp,
                        "precio_lista": rg,
                    }
                )
                refs.append(VariantRef(product_code=product_code, sku=sku, inventory_id=inv))

    p_row = {
        "url": source_url,
        "product_code": product_code,
        "sku": product_code,
        "codigo_barra": "",
        "nombre_producto": str(data.get("name") or "").strip(),
        "marca": "Specialized",
        "categoria_principal": categoria_principal,
        "categoria_ruta": categoria_ruta,
        "categorias_todas": categoria_ruta,
        "precio_lista": max_list or 0,
        "precio_oferta": min_offer or 0,
        "moneda": "CLP",
        "descripcion": str(data.get("description") or "").strip(),
        "model_year": str(data.get("modelYear") or ""),
        "stock_total": int(sum(1 for x in variants if str(x.get("availability") or "") in {"INSTOCK", "LOWSTOCK", "AVAILABLE"})),
        "variantes": int(len(variants)),
    }
    return p_row, variants, refs

def fetch_store_stock_one(session: requests.Session, ref: VariantRef, lat: float, lon: float) -> list[dict]:
    vars = {
        "baseSiteId": BASE_SITE_ID,
        "fields": "FULL",
        "inventoryItemId": ref.inventory_id,
        "latitude": lat,
        "longitude": lon,
        "productCode": ref.product_code,
        "showInStockOnly": False,
        "sku": ref.sku,
    }
    js = gql(session, "FIND_NEARBY", Q_FIND_NEARBY, vars)
    rr = (((js.get("data") or {}).get("findNearbyRetailers") or {}).get("retailerRows") or {})
    stores = rr.get("stores") if isinstance(rr, dict) else []
    if not isinstance(stores, list):
        stores = []

    out: list[dict] = []
    for st in stores:
        if not isinstance(st, dict):
            continue
        addr = st.get("address") if isinstance(st.get("address"), dict) else {}
        region = (addr.get("region") if isinstance(addr.get("region"), dict) else {}).get("isocodeShort")
        stock_status = str(st.get("stock") or "").strip().upper()
        out.append(
            {
                "product_code": ref.product_code,
                "sku": ref.sku,
                "inventory_id": ref.inventory_id,
                "store_id": str(st.get("locatorId") or st.get("siteUseId") or ""),
                "store": str(st.get("displayName") or st.get("name") or "").strip(),
                "distance": str(st.get("formattedDistance") or "").strip(),
                "city": str(addr.get("town") or "").strip(),
                "region_name": str(region or "").strip(),
                "postal_code": str(addr.get("postalCode") or "").strip(),
                "street": str(addr.get("line1") or "").strip(),
                "stock_status": stock_status,
                "units": stock_status_to_units(stock_status),
            }
        )
    return out


def build_views(products_df: pd.DataFrame, variants_df: pd.DataFrame, store_df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    products = products_df.copy()
    variants = variants_df.copy()
    stores = store_df.copy()

    products["stock_total"] = pd.to_numeric(products["stock_total"], errors="coerce").fillna(0).astype(int)
    stores["units"] = pd.to_numeric(stores["units"], errors="coerce").fillna(0).astype(int)

    pmin = products[["sku", "nombre_producto", "categoria_principal", "categoria_ruta", "precio_lista", "precio_oferta", "moneda", "codigo_barra", "url", "stock_total"]].drop_duplicates("sku", keep="first")

    stock_region = (
        stores.groupby(["sku", "region_name"], as_index=False)
        .agg(
            units_total=("units", "sum"),
            stores_with_stock=("units", lambda s: int((s > 0).sum())),
            stores_total=("store_id", "nunique"),
        )
        .merge(pmin, on="sku", how="left")
    )

    stock_tienda = stores.merge(pmin[["sku", "stock_total"]], on="sku", how="left", suffixes=("", "_prod"))

    sin_stock_total = pmin[pmin["stock_total"] == 0].copy()
    stock_1_4 = pmin[pmin["stock_total"].between(1, 4)].copy()
    stock_5_9 = pmin[pmin["stock_total"].between(5, 9)].copy()

    sinstock_tienda_region = stock_tienda[stock_tienda["units"] == 0].copy()
    stock_tienda_1_4 = stock_tienda[stock_tienda["units"].between(1, 4)].copy()
    stock_tienda_5_9 = stock_tienda[stock_tienda["units"].between(5, 9)].copy()

    sin_stock = pd.concat(
        [
            sin_stock_total.assign(tipo_registro="PRODUCTO_SIN_STOCK_TOTAL", region_name="", store="", units=0),
            sinstock_tienda_region.assign(tipo_registro="TIENDA_SIN_STOCK"),
        ],
        ignore_index=True,
        sort=False,
    )

    sin_stock_resumen = pd.DataFrame(
        [
            {"metrica": "productos_sin_stock_total", "valor": int(len(sin_stock_total))},
            {"metrica": "filas_sin_stock_tienda_region", "valor": int(len(sinstock_tienda_region))},
            {"metrica": "filas_hoja_sin_stock", "valor": int(len(sin_stock))},
        ]
    )

    tiendas_summary = (
        stock_tienda.groupby(["store_id", "store", "region_name"], as_index=False)
        .agg(
            stock_total_unidades=("units", "sum"),
            skus_unicos=("sku", "nunique"),
            skus_con_stock=("sku", lambda s: int(s[stock_tienda.loc[s.index, "units"] > 0].nunique())),
            skus_quiebre_stock=("sku", lambda s: int(s[stock_tienda.loc[s.index, "units"] == 0].nunique())),
            skus_rango_1_a_9=("sku", lambda s: int(s[stock_tienda.loc[s.index, "units"].between(1, 9)].nunique())),
        )
    )
    tiendas_summary["pct_quiebre_stock"] = (tiendas_summary["skus_quiebre_stock"] / tiendas_summary["skus_unicos"].replace(0, pd.NA)).fillna(0.0)
    tiendas_summary["pct_skus_rango_1_a_9"] = (tiendas_summary["skus_rango_1_a_9"] / tiendas_summary["skus_unicos"].replace(0, pd.NA)).fillna(0.0)
    tiendas_summary.insert(0, "total_tiendas_sistema", int(tiendas_summary["store_id"].nunique()) if not tiendas_summary.empty else 0)

    regiones_summary = (
        stock_tienda.groupby(["region_name"], as_index=False)
        .agg(
            stock_total_unidades=("units", "sum"),
            skus_unicos=("sku", "nunique"),
            skus_con_stock=("sku", lambda s: int(s[stock_tienda.loc[s.index, "units"] > 0].nunique())),
            skus_quiebre_stock=("sku", lambda s: int(s[stock_tienda.loc[s.index, "units"] == 0].nunique())),
            skus_rango_1_a_9=("sku", lambda s: int(s[stock_tienda.loc[s.index, "units"].between(1, 9)].nunique())),
        )
    )
    regiones_summary["pct_quiebre_stock"] = (regiones_summary["skus_quiebre_stock"] / regiones_summary["skus_unicos"].replace(0, pd.NA)).fillna(0.0)
    regiones_summary["pct_skus_rango_1_a_9"] = (regiones_summary["skus_rango_1_a_9"] / regiones_summary["skus_unicos"].replace(0, pd.NA)).fillna(0.0)
    regiones_summary.insert(0, "total_regiones_sistema", int(regiones_summary["region_name"].nunique()) if not regiones_summary.empty else 0)

    top_mejores = tiendas_summary.sort_values(["stock_total_unidades", "skus_quiebre_stock", "skus_rango_1_a_9"], ascending=[False, True, True]).head(25)
    top_peores = tiendas_summary.sort_values(["stock_total_unidades", "skus_quiebre_stock", "skus_rango_1_a_9"], ascending=[True, False, False]).head(25)

    resumen_logica = pd.DataFrame(
        [
            {"metrica": "productos_sin_stock_en_todas_tiendas_y_regiones", "valor": int(len(sin_stock_total))},
            {"metrica": "filas_detalle_producto_sin_stock_por_tienda_region", "valor": int(len(sinstock_tienda_region))},
            {"metrica": "filas_tienda_region_stock_1_a_4", "valor": int(len(stock_tienda_1_4))},
            {"metrica": "filas_tienda_region_stock_5_a_9", "valor": int(len(stock_tienda_5_9))},
            {"metrica": "nota_metodologia_tienda", "valor": "Specialized expone estado de stock por tienda (IN/LOW/OUT), no unidades exactas"},
        ]
    )

    return {
        "Productos": products.sort_values(["sku"]).reset_index(drop=True),
        "Variantes": variants.sort_values(["product_code", "sku"]).reset_index(drop=True),
        "StockPorRegion": stock_region.sort_values(["sku", "region_name"]).reset_index(drop=True),
        "StockPorTienda": stock_tienda.sort_values(["sku", "region_name", "store"]).reset_index(drop=True),
        "Sin Stock": sin_stock.reset_index(drop=True),
        "Sin Stock Resumen": sin_stock_resumen,
        "Stock 1 a 4": stock_1_4.sort_values(["stock_total", "sku"]).reset_index(drop=True),
        "Stock 5 a 9": stock_5_9.sort_values(["stock_total", "sku"]).reset_index(drop=True),
        "SinStock Total Producto": sin_stock_total.sort_values(["sku"]).reset_index(drop=True),
        "SinStock Tienda Region": sinstock_tienda_region.sort_values(["sku", "region_name", "store"]).reset_index(drop=True),
        "Stock Tienda 1 a 4": stock_tienda_1_4.sort_values(["sku", "region_name", "store"]).reset_index(drop=True),
        "Stock Tienda 5 a 9": stock_tienda_5_9.sort_values(["sku", "region_name", "store"]).reset_index(drop=True),
        "Resumen Logica Stock": resumen_logica,
        "Resumen Tiendas Stock": tiendas_summary.sort_values(["stock_total_unidades"], ascending=False).reset_index(drop=True),
        "Resumen Regiones Stock": regiones_summary.sort_values(["stock_total_unidades"], ascending=False).reset_index(drop=True),
        "Top 25 Mejores Tiendas": top_mejores.reset_index(drop=True),
        "Top 25 Peores Tiendas": top_peores.reset_index(drop=True),
    }


def format_workbook(path: Path) -> None:
    wb = load_workbook(path)
    thin = Side(border_style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    fill = PatternFill(start_color="E2F0D9", end_color="E2F0D9", fill_type="solid")
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        if ws.max_row >= 1:
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(1, c)
                cell.font = Font(bold=True)
                cell.fill = fill
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                cell.border = border
        headers = {str(ws.cell(1, c).value or "").strip(): c for c in range(1, ws.max_column + 1)}
        for h, col in headers.items():
            if h in MONEY_COLS:
                for r in range(2, ws.max_row + 1):
                    ws.cell(r, col).number_format = '"$"#,##0'
            if h in PCT_COLS:
                for r in range(2, ws.max_row + 1):
                    ws.cell(r, col).number_format = "0.00%"
        widths = {}
        for ci in range(1, ws.max_column + 1):
            widths[ci] = max(10, min(60, len(str(ws.cell(1, ci).value or "")) + 2))
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                widths[cell.column] = min(65, max(widths[cell.column], len("" if cell.value is None else str(cell.value)) + 2))
        for ci, w in widths.items():
            ws.column_dimensions[get_column_letter(ci)].width = w
    wb.save(path)

def main() -> None:
    ap = argparse.ArgumentParser(description='Actualizador Specialized CL')
    ap.add_argument('--base-dir', default='.')
    ap.add_argument('--workers', type=int, default=18)
    ap.add_argument('--limit-products', type=int, default=None)
    ap.add_argument('--lat', type=float, default=-33.45)
    ap.add_argument('--lon', type=float, default=-70.66)
    ap.add_argument('--output-xlsx', default='Specialized Completo.xlsx')
    ap.add_argument('--output-products-csv', default='specialized_productos_latest.csv')
    ap.add_argument('--output-variants-csv', default='specialized_variantes_latest.csv')
    ap.add_argument('--output-store-csv', default='specialized_stock_tienda_latest.csv')
    args = ap.parse_args()

    base = Path(args.base_dir).resolve(); base.mkdir(parents=True, exist_ok=True)
    s = make_session()

    log('Leyendo sitemap Specialized CL...')
    code_urls = parse_product_codes_from_sitemap(s)
    if args.limit_products:
        code_urls = code_urls[:max(1, args.limit_products)]
    log(f'Codigos sitemap: {len(code_urls)}')

    products_rows = []
    variant_rows = []
    refs: list[VariantRef] = []

    log('Consultando catalogo por GraphQL getPDP...')
    with ThreadPoolExecutor(max_workers=max(4, args.workers)) as ex:
        fmap = {ex.submit(fetch_one_product, s, code, url): (code, url) for code, url in code_urls}
        done = 0
        for fut in as_completed(fmap):
            done += 1
            p, vv, rr = fut.result()
            if p is not None:
                products_rows.append(p)
                variant_rows.extend(vv)
                refs.extend(rr)
            if done % 200 == 0 or done == len(fmap):
                log(f'getPDP: {done}/{len(fmap)}')

    products_df = pd.DataFrame(products_rows)
    variants_df = pd.DataFrame(variant_rows)
    if products_df.empty:
        raise RuntimeError('No se pudo construir catalogo Specialized.')

    refs = list({(r.product_code, r.sku, r.inventory_id): r for r in refs}.values())
    log(f'Productos validos: {len(products_df)}')
    log(f'Variantes: {len(variants_df)}')
    log(f'Variantes para stock tienda: {len(refs)}')

    log('Consultando stock por tienda (FIND_NEARBY)...')
    store_rows = []
    with ThreadPoolExecutor(max_workers=max(4, args.workers)) as ex:
        fmap = {ex.submit(fetch_store_stock_one, s, ref, args.lat, args.lon): ref for ref in refs}
        done = 0
        for fut in as_completed(fmap):
            done += 1
            try:
                store_rows.extend(fut.result())
            except Exception:
                pass
            if done % 300 == 0 or done == len(fmap):
                log(f'FIND_NEARBY: {done}/{len(fmap)}')

    store_df = pd.DataFrame(store_rows)
    if store_df.empty:
        store_df = pd.DataFrame(columns=['product_code','sku','inventory_id','store_id','store','distance','city','region_name','postal_code','street','stock_status','units'])

    if not variants_df.empty:
        vmin = variants_df[['product_code','sku','codigo_barra','color','size','availability','precio_lista','precio_oferta']].drop_duplicates(['product_code','sku'], keep='first')
        store_df = store_df.merge(vmin, on=['product_code','sku'], how='left')
        pmin = products_df[['product_code','nombre_producto','categoria_principal','categoria_ruta','moneda','url']].drop_duplicates('product_code', keep='first')
        store_df = store_df.merge(pmin, on='product_code', how='left')

    views = build_views(products_df, variants_df, store_df)

    resumen = pd.DataFrame([
        {'metrica':'fecha_ejecucion','valor':datetime.now().isoformat(timespec='seconds')},
        {'metrica':'productos_sitemap','valor':int(len(code_urls))},
        {'metrica':'productos_validos','valor':int(len(products_df))},
        {'metrica':'variantes','valor':int(len(variants_df))},
        {'metrica':'filas_stock_tienda','valor':int(len(store_df))},
        {'metrica':'metodologia','valor':'Stock tienda por estado (IN/LOW/OUT); Specialized no expone unidades exactas en este endpoint'}
    ])

    out_xlsx = base / args.output_xlsx
    with pd.ExcelWriter(out_xlsx, engine='openpyxl') as writer:
        views['Productos'].to_excel(writer, index=False, sheet_name='Productos')
        views['Variantes'].to_excel(writer, index=False, sheet_name='Variantes')
        views['StockPorRegion'].to_excel(writer, index=False, sheet_name='StockPorRegion')
        views['StockPorTienda'].to_excel(writer, index=False, sheet_name='StockPorTienda')
        resumen.to_excel(writer, index=False, sheet_name='Resumen')
        views['Sin Stock'].to_excel(writer, index=False, sheet_name='Sin Stock')
        views['Sin Stock Resumen'].to_excel(writer, index=False, sheet_name='Sin Stock Resumen')
        views['Stock 1 a 4'].to_excel(writer, index=False, sheet_name='Stock 1 a 4')
        views['Stock 5 a 9'].to_excel(writer, index=False, sheet_name='Stock 5 a 9')
        views['SinStock Total Producto'].to_excel(writer, index=False, sheet_name='SinStock Total Producto')
        views['SinStock Tienda Region'].to_excel(writer, index=False, sheet_name='SinStock Tienda Region')
        views['Stock Tienda 1 a 4'].to_excel(writer, index=False, sheet_name='Stock Tienda 1 a 4')
        views['Stock Tienda 5 a 9'].to_excel(writer, index=False, sheet_name='Stock Tienda 5 a 9')
        views['Resumen Logica Stock'].to_excel(writer, index=False, sheet_name='Resumen Logica Stock')
        views['Resumen Tiendas Stock'].to_excel(writer, index=False, sheet_name='Resumen Tiendas Stock')
        views['Resumen Regiones Stock'].to_excel(writer, index=False, sheet_name='Resumen Regiones Stock')
        views['Top 25 Mejores Tiendas'].to_excel(writer, index=False, sheet_name='Top 25 Mejores Tiendas')
        views['Top 25 Peores Tiendas'].to_excel(writer, index=False, sheet_name='Top 25 Peores Tiendas')

    products_df.to_csv(base / args.output_products_csv, index=False, encoding='utf-8-sig')
    variants_df.to_csv(base / args.output_variants_csv, index=False, encoding='utf-8-sig')
    store_df.to_csv(base / args.output_store_csv, index=False, encoding='utf-8-sig')
    format_workbook(out_xlsx)
    log(f'Archivo generado: {out_xlsx}')


if __name__ == '__main__':
    try:
        main()
    except KeyboardInterrupt:
        sys.exit(130)
