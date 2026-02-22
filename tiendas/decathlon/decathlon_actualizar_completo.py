#!/usr/bin/env python3
from __future__ import annotations

import argparse
import json
import re
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


SEARCH_URL = "https://www.decathlon.cl/search/"
SITEMAP_INDEX = "https://www.decathlon.cl/sitemap-cl-index.xml"
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124 Safari/537.36"


@dataclass
class ProductRef:
    url: str
    super_model_id: str
    id_product_attribute: str


def log(msg: str) -> None:
    print(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}", flush=True)


def make_session() -> requests.Session:
    s = requests.Session()
    s.headers.update({"user-agent": UA})
    adapter = requests.adapters.HTTPAdapter(pool_connections=64, pool_maxsize=64, max_retries=2)
    s.mount("https://", adapter)
    return s


def to_int(v: Any, default: int = 0) -> int:
    try:
        return int(float(str(v).strip()))
    except Exception:
        return default


def parse_money_clp(text: Any) -> int | None:
    if text is None:
        return None
    s = str(text).strip()
    if not s:
        return None
    s = re.sub(r"[^\d]", "", s)
    if not s:
        return None
    return to_int(s, default=0)


def normalize_url(url: str) -> str:
    u = (url or "").strip()
    if not u:
        return ""
    return u.split("#")[0].split("?")[0]


def parse_product_ids_from_url(url: str) -> tuple[str, str]:
    path = urlparse(url).path
    m = re.search(r"/p/(\d+)-(\d+)-", path)
    if not m:
        return "", ""
    return m.group(1), m.group(2)


def fetch_sitemap_product_urls(session: requests.Session) -> list[str]:
    idx = session.get(SITEMAP_INDEX, timeout=50)
    idx.raise_for_status()
    soup = BeautifulSoup(idx.text, "xml")
    sitemap_urls = [x.get_text(strip=True) for x in soup.find_all("loc")]
    out: list[str] = []
    for sm in sitemap_urls:
        r = session.get(sm, timeout=120)
        r.raise_for_status()
        s = BeautifulSoup(r.text, "xml")
        out.extend([normalize_url(x.get_text(strip=True)) for x in s.find_all("loc") if "/p/" in x.get_text(strip=True)])
    dedup = sorted(set([u for u in out if u.startswith("https://www.decathlon.cl/p/")]))
    return dedup


def extract_products_from_rendered_products(html: str) -> list[dict]:
    soup = BeautifulSoup(html, "html.parser")
    rows: list[dict] = []
    for sc in soup.select('script[type="application/json"][data-src]'):
        txt = sc.get_text(strip=True)
        if not txt:
            continue
        try:
            obj = json.loads(txt)
        except Exception:
            continue
        if not isinstance(obj, dict):
            continue
        groups = obj.get("products")
        if not isinstance(groups, list):
            continue
        for g in groups:
            if not isinstance(g, list):
                continue
            for p in g:
                if not isinstance(p, dict):
                    continue
                meta = p.get("metaData") or {}
                price = p.get("price") or {}
                url = normalize_url(str(p.get("cardLinkUrl") or ""))
                if not url:
                    continue
                super_model_id, id_product_attribute = parse_product_ids_from_url(url)
                rows.append(
                    {
                        "url": url,
                        "sku_uuid": str(meta.get("sku") or ""),
                        "codigo_articulo": str(meta.get("idCodeArticle") or ""),
                        "super_model_id": str(meta.get("idProduct") or super_model_id),
                        "id_product_attribute": str(meta.get("idProductAttribute") or id_product_attribute),
                        "model_id": str(meta.get("codeModel") or ""),
                        "nombre_producto": str(p.get("title") or "").strip(),
                        "marca": str(p.get("brand") or "").strip(),
                        "categoria_principal": str(meta.get("nature") or "").strip(),
                        "seller_name": str(meta.get("sellerName") or "").strip(),
                        "precio_oferta": parse_money_clp(price.get("amount")),
                        "precio_lista": parse_money_clp(price.get("barredAmount") or price.get("amount")),
                        "moneda": "CLP",
                    }
                )
    return rows


def crawl_search_catalog(session: requests.Session, query: str, max_pages: int | None = None) -> list[dict]:
    headers = {"x-requested-with": "XMLHttpRequest", "accept": "application/json"}
    rows: list[dict] = []

    page = 1
    total_pages = 1
    while page <= total_pages:
        params = {"query": query, "page": page}
        r = session.get(SEARCH_URL, params=params, headers=headers, timeout=80)
        r.raise_for_status()
        data = r.json()
        rows.extend(extract_products_from_rendered_products(data.get("rendered_products", "")))
        total_pages = to_int(((data.get("pagination") or {}).get("pages") or {}).get("total"), 1)
        if max_pages is not None:
            total_pages = min(total_pages, max_pages)
        if page % 20 == 0 or page == total_pages:
            log(f"Busqueda '{query}': pagina {page}/{total_pages}")
        page += 1

    return rows


def fetch_sizeselector_one(
    session: requests.Session,
    super_model_id: str,
    id_product_attribute: str,
    model_id: str,
) -> list[dict]:
    if not super_model_id or not id_product_attribute or not model_id:
        return []
    params = {
        "superModelId": super_model_id,
        "idAttribute": id_product_attribute,
        "modelId": model_id,
        "lat": "",
        "lng": "",
        "postalCode": "",
        "usage": "PRODUCT_ACTION",
    }
    r = session.get(
        "https://www.decathlon.cl/module/oneshop_oneff/sizeselector",
        params=params,
        headers={"x-requested-with": "XMLHttpRequest", "accept": "application/json"},
        timeout=60,
    )
    if r.status_code >= 400:
        return []
    try:
        data = r.json()
    except Exception:
        return []
    if not isinstance(data, list):
        return []
    return [x for x in data if isinstance(x, dict)]


def fetch_storestock_one(session: requests.Session, combination_id: str) -> dict:
    if not combination_id:
        return {"stores": [], "activeStores": []}
    r = session.post(
        "https://www.decathlon.cl/module/oneshop_oneff/getstorestock",
        params={"combination_id": combination_id, "rand": str(int(datetime.now().timestamp() * 1000))},
        headers={"accept": "application/json", "content-type": "application/json", "cache-control": "no-cache"},
        timeout=60,
    )
    if r.status_code >= 400:
        return {"stores": [], "activeStores": []}
    try:
        data = r.json()
    except Exception:
        return {"stores": [], "activeStores": []}
    result = data.get("result") if isinstance(data, dict) else {}
    if not isinstance(result, dict):
        return {"stores": [], "activeStores": []}
    stores = result.get("stores") if isinstance(result.get("stores"), list) else []
    active = result.get("activeStores") if isinstance(result.get("activeStores"), list) else []
    return {"stores": stores, "activeStores": active}


def build_workbook(
    products_df: pd.DataFrame,
    variants_df: pd.DataFrame,
    store_df: pd.DataFrame,
    output_xlsx: Path,
) -> None:
    variants_df["available_quantity"] = pd.to_numeric(variants_df["available_quantity"], errors="coerce").fillna(0).astype(int)
    store_df["quantity"] = pd.to_numeric(store_df["quantity"], errors="coerce").fillna(0).astype(int)

    prod_total = variants_df.groupby("super_model_id", as_index=False)["available_quantity"].sum().rename(columns={"available_quantity": "stock_total"})
    prod_base = (
        variants_df.sort_values(["super_model_id", "id_product_attribute"])
        .drop_duplicates("super_model_id", keep="first")
        .merge(prod_total, on="super_model_id", how="left")
    )

    sin_stock_total = prod_base[prod_base["stock_total"] == 0].copy()
    stock_1_4 = prod_base[prod_base["stock_total"].between(1, 4)].copy()
    stock_5_9 = prod_base[prod_base["stock_total"].between(5, 9)].copy()

    sinstock_tienda = store_df[store_df["quantity"] == 0].copy()
    stock_tienda_1_4 = store_df[store_df["quantity"].between(1, 4)].copy()
    stock_tienda_5_9 = store_df[store_df["quantity"].between(5, 9)].copy()

    store_summary = (
        store_df.groupby(["store_id", "name"], as_index=False)
        .agg(
            stock_total_unidades=("quantity", "sum"),
            skus_unicos=("sku_variant", "nunique"),
            skus_quiebre_stock=("sku_variant", lambda s: int(s[store_df.loc[s.index, "quantity"] == 0].nunique())),
            skus_rango_1_a_9=("sku_variant", lambda s: int(s[store_df.loc[s.index, "quantity"].between(1, 9)].nunique())),
        )
        .rename(columns={"name": "store"})
    )
    store_summary["pct_quiebre_stock"] = (store_summary["skus_quiebre_stock"] / store_summary["skus_unicos"].replace(0, pd.NA)).fillna(0.0)
    store_summary["pct_skus_rango_1_a_9"] = (store_summary["skus_rango_1_a_9"] / store_summary["skus_unicos"].replace(0, pd.NA)).fillna(0.0)
    total_tiendas = int(store_summary["store_id"].nunique()) if not store_summary.empty else 0
    store_summary.insert(0, "total_tiendas_sistema", total_tiendas)

    top_mejores = store_summary.sort_values(["stock_total_unidades", "skus_quiebre_stock", "skus_rango_1_a_9"], ascending=[False, True, True]).head(25)
    top_peores = store_summary.sort_values(["stock_total_unidades", "skus_quiebre_stock", "skus_rango_1_a_9"], ascending=[True, False, False]).head(25)

    resumen = pd.DataFrame(
        [
            {"metrica": "fecha_ejecucion", "valor": datetime.now().isoformat(timespec="seconds")},
            {"metrica": "productos", "valor": int(products_df["url"].nunique())},
            {"metrica": "variantes", "valor": int(len(variants_df))},
            {"metrica": "filas_stock_tienda", "valor": int(len(store_df))},
            {"metrica": "productos_sin_stock_total", "valor": int(len(sin_stock_total))},
            {"metrica": "tiendas_distintas", "valor": int(total_tiendas)},
        ]
    )

    with pd.ExcelWriter(output_xlsx, engine="openpyxl") as writer:
        products_df.to_excel(writer, index=False, sheet_name="Productos")
        variants_df.to_excel(writer, index=False, sheet_name="VariantesStock")
        store_df.to_excel(writer, index=False, sheet_name="StockPorTienda")
        resumen.to_excel(writer, index=False, sheet_name="Resumen")
        sin_stock_total.to_excel(writer, index=False, sheet_name="SinStock Total Producto")
        sinstock_tienda.to_excel(writer, index=False, sheet_name="SinStock Tienda")
        stock_1_4.to_excel(writer, index=False, sheet_name="Stock 1 a 4")
        stock_5_9.to_excel(writer, index=False, sheet_name="Stock 5 a 9")
        stock_tienda_1_4.to_excel(writer, index=False, sheet_name="Stock Tienda 1 a 4")
        stock_tienda_5_9.to_excel(writer, index=False, sheet_name="Stock Tienda 5 a 9")
        store_summary.to_excel(writer, index=False, sheet_name="Resumen Tiendas Stock")
        top_mejores.to_excel(writer, index=False, sheet_name="Top 25 Mejores Tiendas")
        top_peores.to_excel(writer, index=False, sheet_name="Top 25 Peores Tiendas")

    format_workbook(output_xlsx)


def format_workbook(path: Path) -> None:
    wb = load_workbook(path)
    thin = Side(border_style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill(start_color="E2F0D9", end_color="E2F0D9", fill_type="solid")

    money_cols = {"precio_lista", "precio_oferta", "current_price", "original_price"}
    pct_cols = {"pct_quiebre_stock", "pct_skus_rango_1_a_9"}

    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        if ws.max_row >= 1:
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(1, c)
                cell.font = Font(bold=True)
                cell.fill = header_fill

        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                cell.border = border

        headers = {str(ws.cell(1, c).value or "").strip(): c for c in range(1, ws.max_column + 1)}
        for h, col in headers.items():
            if h in money_cols:
                for r in range(2, ws.max_row + 1):
                    ws.cell(r, col).number_format = '"$"#,##0'
            if h in pct_cols:
                for r in range(2, ws.max_row + 1):
                    ws.cell(r, col).number_format = "0.00%"

        widths: dict[int, int] = {}
        for col_idx in range(1, ws.max_column + 1):
            header = str(ws.cell(1, col_idx).value or "")
            widths[col_idx] = max(10, min(60, len(header) + 2))
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for c in row:
                txt = "" if c.value is None else str(c.value)
                widths[c.column] = min(65, max(widths[c.column], len(txt) + 2))
        for col_idx, width in widths.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = width

    wb.save(path)


def main() -> None:
    ap = argparse.ArgumentParser(description="Actualizador Decathlon (catalogo + stock + excel).")
    ap.add_argument("--base-dir", default=".")
    ap.add_argument("--queries", default="a,de", help="Consultas para barrido de catalogo (separadas por coma)")
    ap.add_argument("--workers", type=int, default=24)
    ap.add_argument("--max-pages-per-query", type=int, default=None)
    ap.add_argument("--limit-products", type=int, default=None, help="Limita productos sitemap para pruebas")
    ap.add_argument("--skip-store-stock", action="store_true", help="No consultar getstorestock")
    ap.add_argument("--output-xlsx", default="decathlon_catalogo_completo_latest.xlsx")
    ap.add_argument("--output-products-csv", default="decathlon_productos_latest.csv")
    ap.add_argument("--output-variants-csv", default="decathlon_variantes_stock_latest.csv")
    ap.add_argument("--output-stores-csv", default="decathlon_stock_tienda_latest.csv")
    args = ap.parse_args()

    base = Path(args.base_dir).resolve()
    base.mkdir(parents=True, exist_ok=True)
    log("Leyendo sitemap de productos...")
    sitemap_session = make_session()
    sitemap_urls = fetch_sitemap_product_urls(sitemap_session)
    if args.limit_products:
        sitemap_urls = sitemap_urls[: max(1, args.limit_products)]
    log(f"URLs producto sitemap: {len(sitemap_urls)}")

    # Importante: separar sesiones evita bloqueo de Cloudflare al mezclar sitemap/search.
    session = make_session()

    queries = [q.strip() for q in args.queries.split(",") if q.strip()]
    search_rows: list[dict] = []
    for q in queries:
        log(f"Barrido de catalogo query='{q}'")
        search_rows.extend(crawl_search_catalog(session, q, max_pages=args.max_pages_per_query))
    search_df = pd.DataFrame(search_rows).drop_duplicates(subset=["url", "id_product_attribute"], keep="first")

    refs = []
    for u in sitemap_urls:
        sid, aid = parse_product_ids_from_url(u)
        refs.append({"url": u, "super_model_id": sid, "id_product_attribute": aid})
    refs_df = pd.DataFrame(refs).drop_duplicates("url")

    products_df = refs_df.merge(
        search_df.sort_values("url").drop_duplicates("url", keep="first"),
        on=["url", "super_model_id", "id_product_attribute"],
        how="left",
        suffixes=("", "_search"),
    )

    if "model_id" not in products_df.columns:
        products_df["model_id"] = ""
    products_df["moneda"] = products_df.get("moneda", "CLP").fillna("CLP")
    products_df["nombre_producto"] = products_df.get("nombre_producto", "").fillna("")
    products_df["marca"] = products_df.get("marca", "").fillna("")
    products_df["categoria_principal"] = products_df.get("categoria_principal", "").fillna("")
    products_df["seller_name"] = products_df.get("seller_name", "").fillna("")
    products_df["codigo_articulo"] = products_df.get("codigo_articulo", "").fillna("")
    products_df["sku_uuid"] = products_df.get("sku_uuid", "").fillna("")

    products_df = products_df[
        [
            "url",
            "super_model_id",
            "id_product_attribute",
            "model_id",
            "codigo_articulo",
            "sku_uuid",
            "nombre_producto",
            "marca",
            "categoria_principal",
            "seller_name",
            "precio_lista",
            "precio_oferta",
            "moneda",
        ]
    ].copy()

    log("Consultando stock por variante (sizeselector)...")
    refs_for_variant = (
        products_df[["url", "super_model_id", "id_product_attribute", "model_id", "nombre_producto", "marca", "categoria_principal", "seller_name", "precio_lista", "precio_oferta", "moneda", "codigo_articulo", "sku_uuid"]]
        .drop_duplicates(["super_model_id", "id_product_attribute", "model_id"], keep="first")
        .to_dict("records")
    )

    variant_rows: list[dict] = []
    with ThreadPoolExecutor(max_workers=max(4, args.workers)) as ex:
        fut_map = {}
        for r in refs_for_variant:
            fut = ex.submit(fetch_sizeselector_one, session, str(r["super_model_id"]), str(r["id_product_attribute"]), str(r["model_id"]))
            fut_map[fut] = r
        done = 0
        for fut in as_completed(fut_map):
            done += 1
            base_row = fut_map[fut]
            variants = fut.result()
            for v in variants:
                aa = v.get("additional_attributes") or {}
                variant_rows.append(
                    {
                        "url": normalize_url(str(aa.get("product_page_url") or base_row["url"])),
                        "super_model_id": str(aa.get("super_model_id") or base_row["super_model_id"]),
                        "model_id": str(aa.get("model_id") or base_row["model_id"]),
                        "id_product_attribute": str(aa.get("attribute_id") or base_row["id_product_attribute"]),
                        "sku_variant": str(v.get("sku") or ""),
                        "codigo_articulo": str(aa.get("code_article_id") or base_row["codigo_articulo"] or ""),
                        "nombre_producto": str(v.get("name") or base_row["nombre_producto"] or ""),
                        "marca": str(aa.get("brand_name") or base_row["marca"] or ""),
                        "categoria_principal": str(base_row["categoria_principal"] or ""),
                        "seller_name": str(aa.get("seller_name") or base_row["seller_name"] or ""),
                        "size": str(v.get("size") or aa.get("size") or ""),
                        "color": str(aa.get("color") or ""),
                        "available_quantity": to_int(aa.get("available_quantity"), default=0),
                        "available": bool(v.get("available", False)),
                        "fulfillment_types": "|".join([str(x) for x in (aa.get("fulfillment_types") or [])]),
                        "zone_ids": "|".join([str(x) for x in (aa.get("zone_ids") or [])]),
                        "current_price": to_int(aa.get("current_price"), default=0),
                        "original_price": to_int(aa.get("original_price"), default=0),
                        "precio_lista": base_row["precio_lista"],
                        "precio_oferta": base_row["precio_oferta"],
                        "moneda": base_row["moneda"],
                    }
                )
            if done % 250 == 0 or done == len(fut_map):
                log(f"Sizeselector: {done}/{len(fut_map)}")

    variants_df = pd.DataFrame(variant_rows)
    if variants_df.empty:
        log("No se obtuvieron variantes. Se guardara solo catalogo.")
        variants_df = pd.DataFrame(
            columns=[
                "url",
                "super_model_id",
                "model_id",
                "id_product_attribute",
                "sku_variant",
                "codigo_articulo",
                "nombre_producto",
                "marca",
                "categoria_principal",
                "seller_name",
                "size",
                "color",
                "available_quantity",
                "available",
                "fulfillment_types",
                "zone_ids",
                "current_price",
                "original_price",
                "precio_lista",
                "precio_oferta",
                "moneda",
            ]
        )

    store_rows: list[dict] = []
    if not args.skip_store_stock:
        log("Consultando stock por tienda (getstorestock)...")
        combo_ids = sorted(set([str(x) for x in variants_df["id_product_attribute"].dropna().astype(str).tolist() if x.strip()]))
        combo_meta = variants_df.drop_duplicates("id_product_attribute", keep="first").set_index("id_product_attribute").to_dict("index")

        with ThreadPoolExecutor(max_workers=max(4, args.workers)) as ex:
            fut_map = {ex.submit(fetch_storestock_one, session, cid): cid for cid in combo_ids}
            done = 0
            for fut in as_completed(fut_map):
                done += 1
                cid = fut_map[fut]
                payload = fut.result()
                stores = payload.get("stores") or []
                active_stores = set([int(x) for x in payload.get("activeStores") or [] if str(x).isdigit()])
                m = combo_meta.get(cid, {})
                for st in stores:
                    tiers = to_int(st.get("tiersMag"), default=0)
                    store_rows.append(
                        {
                            "id_product_attribute": cid,
                            "sku_variant": m.get("sku_variant", ""),
                            "super_model_id": m.get("super_model_id", ""),
                            "model_id": m.get("model_id", ""),
                            "codigo_articulo": m.get("codigo_articulo", ""),
                            "nombre_producto": m.get("nombre_producto", ""),
                            "size": m.get("size", ""),
                            "color": m.get("color", ""),
                            "store_id": tiers,
                            "name": str(st.get("name") or ""),
                            "quantity": to_int(st.get("quantity"), default=0),
                            "info_stock": str(st.get("infoStock") or ""),
                            "distance": to_int(st.get("distance"), default=0),
                            "latitude": st.get("latitude"),
                            "longitude": st.get("longitude"),
                            "active_in_result": tiers in active_stores,
                        }
                    )
                if done % 300 == 0 or done == len(fut_map):
                    log(f"GetStoreStock: {done}/{len(fut_map)}")

    store_df = pd.DataFrame(store_rows)
    if store_df.empty:
        store_df = pd.DataFrame(
            columns=[
                "id_product_attribute",
                "sku_variant",
                "super_model_id",
                "model_id",
                "codigo_articulo",
                "nombre_producto",
                "size",
                "color",
                "store_id",
                "name",
                "quantity",
                "info_stock",
                "distance",
                "latitude",
                "longitude",
                "active_in_result",
            ]
        )

    products_csv = base / args.output_products_csv
    variants_csv = base / args.output_variants_csv
    stores_csv = base / args.output_stores_csv
    output_xlsx = base / args.output_xlsx

    products_df.sort_values(["super_model_id", "id_product_attribute"]).to_csv(products_csv, index=False, encoding="utf-8-sig")
    variants_df.sort_values(["super_model_id", "id_product_attribute"]).to_csv(variants_csv, index=False, encoding="utf-8-sig")
    store_df.sort_values(["id_product_attribute", "store_id"]).to_csv(stores_csv, index=False, encoding="utf-8-sig")
    build_workbook(products_df, variants_df, store_df, output_xlsx)

    log(f"Archivo generado: {output_xlsx}")
    log(f"CSV productos: {products_csv}")
    log(f"CSV variantes: {variants_csv}")
    log(f"CSV stock tienda: {stores_csv}")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        sys.exit(130)
