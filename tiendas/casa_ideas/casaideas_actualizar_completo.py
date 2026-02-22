#!/usr/bin/env python3
from __future__ import annotations

import argparse
import json
import re
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path
from typing import Callable

import pandas as pd
import requests
from openpyxl import load_workbook
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


REQUIRED_META_COLS = [
    "url",
    "sku",
    "codigo_barra",
    "nombre_producto",
    "categoria_principal",
    "categoria_ruta",
    "categorias_todas",
    "precio_lista",
    "precio_oferta",
    "moneda",
    "descripcion",
    "estado_stock_web",
    "ok",
    "error",
]

META_MERGE_COLS = [
    "sku",
    "url",
    "codigo_barra",
    "nombre_producto",
    "categoria_principal",
    "categoria_ruta",
    "categorias_todas",
    "precio_lista",
    "precio_oferta",
    "moneda",
    "descripcion",
    "estado_stock_web",
]

MONEY_COLS = {"precio_lista", "precio_oferta"}
PCT_COLS = {"pct_quiebre_stock", "pct_skus_rango_1_a_9"}


def log(msg: str, sink: Callable[[str], None] | None = None) -> None:
    text = f"[{datetime.now().strftime('%H:%M:%S')}] {msg}"
    print(text, flush=True)
    if sink:
        sink(text)


def run_cmd(cmd: list[str], cwd: Path, sink: Callable[[str], None] | None = None) -> None:
    log(f"Ejecutando: {' '.join(cmd)}", sink)
    p = subprocess.Popen(
        cmd,
        cwd=str(cwd),
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    assert p.stdout is not None
    for line in p.stdout:
        line = line.rstrip()
        if line:
            log(line, sink)
    rc = p.wait()
    if rc != 0:
        raise RuntimeError(f"Comando falló ({rc}): {' '.join(cmd)}")


def normalize_url(url: str) -> str:
    return (url or "").split("#")[0].split("?")[0].strip()


def sku_from_url(url: str) -> str:
    m = re.search(r"/producto/([^/?#]+)\.html", normalize_url(url), flags=re.I)
    if not m:
        return ""
    return m.group(1).split("-", 1)[0].strip()


def slug_name_from_url(url: str) -> str:
    m = re.search(r"/producto/([^/?#]+)\.html", normalize_url(url), flags=re.I)
    if not m:
        return ""
    token = m.group(1)
    parts = token.split("-", 1)
    if len(parts) == 2:
        return parts[1].replace("-", " ").strip()
    return token


def safe_float(v) -> float | None:
    try:
        return float(v)
    except Exception:
        return None


def parse_json_ld(html: str) -> list[dict]:
    blocks = re.findall(
        r'<script[^>]+type=["\']application/ld\+json["\'][^>]*>(.*?)</script>',
        html,
        flags=re.I | re.S,
    )
    out: list[dict] = []
    for b in blocks:
        raw = b.strip()
        if not raw:
            continue
        try:
            obj = json.loads(raw)
            if isinstance(obj, list):
                out.extend([x for x in obj if isinstance(x, dict)])
            elif isinstance(obj, dict):
                out.append(obj)
        except Exception:
            continue
    return out


def fetch_product_snapshot(url: str, timeout_s: int = 25) -> dict:
    base = {
        "url": normalize_url(url),
        "sku": sku_from_url(url),
        "codigo_barra": "",
        "nombre_producto": slug_name_from_url(url),
        "categoria_principal": "",
        "categoria_ruta": "",
        "categorias_todas": "",
        "precio_lista": None,
        "precio_oferta": None,
        "moneda": "CLP",
        "descripcion": "",
        "estado_stock_web": "",
        "ok": False,
        "error": "",
    }
    try:
        r = requests.get(url, timeout=timeout_s, headers={"user-agent": "Mozilla/5.0"})
        r.raise_for_status()
        html = r.text

        og = re.search(r'<meta[^>]+property=["\']og:title["\'][^>]+content=["\']([^"\']+)', html, flags=re.I)
        if og:
            base["nombre_producto"] = og.group(1).strip()

        jsonlds = parse_json_ld(html)
        product = None
        breadcrumb = None
        for obj in jsonlds:
            t = obj.get("@type")
            if (t == "Product" or (isinstance(t, list) and "Product" in t)) and product is None:
                product = obj
            if t == "BreadcrumbList" and breadcrumb is None:
                breadcrumb = obj

        if product:
            base["nombre_producto"] = str(product.get("name") or base["nombre_producto"]).strip()
            base["codigo_barra"] = str(product.get("gtin13") or product.get("gtin") or product.get("sku") or "").strip()
            base["descripcion"] = str(product.get("description") or "").strip()
            offers = product.get("offers")
            if isinstance(offers, dict):
                offers = [offers]
            if isinstance(offers, list) and offers:
                prices = []
                currency = None
                availability = None
                for o in offers:
                    if not isinstance(o, dict):
                        continue
                    p = safe_float(o.get("price"))
                    if p is not None:
                        prices.append(p)
                    if currency is None and o.get("priceCurrency"):
                        currency = str(o.get("priceCurrency"))
                    if availability is None and o.get("availability"):
                        availability = str(o.get("availability"))
                if prices:
                    base["precio_oferta"] = min(prices)
                    base["precio_lista"] = max(prices)
                if currency:
                    base["moneda"] = currency
                if availability:
                    base["estado_stock_web"] = "IN_STOCK" if "instock" in availability.lower() else availability

        if breadcrumb:
            names: list[str] = []
            items = breadcrumb.get("itemListElement")
            if isinstance(items, list):
                for it in items:
                    if not isinstance(it, dict):
                        continue
                    item = it.get("item")
                    if isinstance(item, dict):
                        name = item.get("name")
                    else:
                        name = it.get("name")
                    if name:
                        names.append(str(name).strip())
            names = [x for x in names if x]
            if names:
                if len(names) > 1:
                    base["categoria_principal"] = names[-2]
                else:
                    base["categoria_principal"] = names[0]
                base["categoria_ruta"] = " > ".join(names)
                base["categorias_todas"] = " | ".join(names)

        if not base["codigo_barra"]:
            base["codigo_barra"] = base["sku"]
        base["ok"] = True
        return base
    except Exception as exc:  # noqa: BLE001
        base["error"] = exc.__class__.__name__
        if not base["codigo_barra"]:
            base["codigo_barra"] = base["sku"]
        return base


def ensure_metadata(
    links_csv: Path,
    metadata_csv: Path,
    refresh_all: bool,
    workers: int,
    sink: Callable[[str], None] | None = None,
) -> pd.DataFrame:
    links_df = pd.read_csv(links_csv)
    links_df["url"] = links_df["url"].astype(str).map(normalize_url)
    links_df = links_df[links_df["url"].str.startswith("http", na=False)].drop_duplicates("url")
    if metadata_csv.exists():
        meta = pd.read_csv(metadata_csv)
    else:
        meta = pd.DataFrame(columns=REQUIRED_META_COLS)
    for c in REQUIRED_META_COLS:
        if c not in meta.columns:
            meta[c] = None
    meta["url"] = meta["url"].astype(str).map(normalize_url)
    meta["sku"] = meta["sku"].fillna("").astype(str).str.strip()

    links = links_df["url"].tolist()
    known = set(meta["url"].dropna().tolist())
    to_fetch = links if refresh_all else [u for u in links if u not in known]

    if to_fetch:
        log(f"Actualizando metadata productos: {len(to_fetch)} URL(s)", sink)
        rows: list[dict] = []
        with ThreadPoolExecutor(max_workers=max(1, workers)) as ex:
            futs = {ex.submit(fetch_product_snapshot, url): url for url in to_fetch}
            done = 0
            for fut in as_completed(futs):
                done += 1
                rows.append(fut.result())
                if done % 100 == 0 or done == len(futs):
                    log(f"Metadata: {done}/{len(futs)}", sink)
        upd = pd.DataFrame(rows)
        if refresh_all:
            meta = upd
        else:
            meta = pd.concat([meta, upd], ignore_index=True)

    meta["sku"] = meta["sku"].replace("", pd.NA)
    missing_sku = meta["sku"].isna()
    meta.loc[missing_sku, "sku"] = meta.loc[missing_sku, "url"].map(sku_from_url)
    meta["sku"] = meta["sku"].fillna("").astype(str)

    meta = meta.drop_duplicates(subset=["sku", "url"], keep="last")
    keep = set(links)
    meta = meta[meta["url"].isin(keep)].copy()
    meta = meta[REQUIRED_META_COLS].copy()
    meta.to_csv(metadata_csv, index=False, encoding="utf-8-sig")
    return meta


def build_products(products_current: pd.DataFrame, meta: pd.DataFrame) -> pd.DataFrame:
    products_current = products_current.copy()
    products_current["sku"] = products_current["sku"].astype(str).str.strip()
    products_current["url"] = products_current["url"].astype(str).map(normalize_url)
    meta = meta.copy()
    meta["sku"] = meta["sku"].astype(str).str.strip()
    meta["url"] = meta["url"].astype(str).map(normalize_url)

    msku = meta.sort_values("url").drop_duplicates("sku", keep="first")
    merged = products_current.merge(
        msku[META_MERGE_COLS],
        on="sku",
        how="left",
        suffixes=("", "_meta"),
    )
    no_meta = merged["url_meta"].isna()
    if no_meta.any():
        by_url = meta.drop_duplicates("url", keep="first")[["url"] + [c for c in META_MERGE_COLS if c not in {"url", "sku"}]]
        fill = merged.loc[no_meta, ["url"]].merge(by_url, on="url", how="left")
        for col in [c for c in META_MERGE_COLS if c not in {"url", "sku"}]:
            merged.loc[no_meta, col] = fill[col].values

    merged["url_final"] = merged["url_meta"].fillna(merged["url"])
    merged["nombre_producto"] = merged["nombre_producto"].fillna(merged["title_guess"].astype(str))
    merged["codigo_barra"] = merged["codigo_barra"].fillna(merged["sku"])
    merged["precio_lista"] = pd.to_numeric(merged["precio_lista"], errors="coerce")
    merged["precio_oferta"] = pd.to_numeric(merged["precio_oferta"], errors="coerce")
    merged["moneda"] = merged["moneda"].fillna("CLP")
    merged["ok"] = True
    merged["error"] = None

    cols = [
        "url_final",
        "sku",
        "codigo_barra",
        "nombre_producto",
        "categoria_principal",
        "categoria_ruta",
        "categorias_todas",
        "precio_lista",
        "precio_oferta",
        "moneda",
        "descripcion",
        "estado_stock_web",
        "ok",
        "error",
    ]
    out = merged[cols].rename(columns={"url_final": "url"}).copy()
    return out.sort_values(["sku", "url"]).drop_duplicates(["sku", "url"], keep="first").reset_index(drop=True)


def build_stock_views(
    products: pd.DataFrame,
    stock_region: pd.DataFrame,
    stock_store: pd.DataFrame,
) -> dict[str, pd.DataFrame]:
    meta_cols = ["sku", "nombre_producto", "categoria_principal", "categoria_ruta", "precio_lista", "precio_oferta", "moneda", "codigo_barra", "url"]
    pmin = products[meta_cols].drop_duplicates("sku", keep="first")

    sr = stock_region.copy()
    ss = stock_store.copy()
    sr["sku"] = sr["sku"].astype(str).str.strip()
    ss["sku"] = ss["sku"].astype(str).str.strip()
    sr["units_total"] = pd.to_numeric(sr["units_total"], errors="coerce").fillna(0).astype(int)
    ss["units"] = pd.to_numeric(ss["units"], errors="coerce").fillna(0).astype(int)

    stock_por_region = sr.merge(
        pmin[["sku", "nombre_producto", "categoria_principal", "categoria_ruta", "precio_lista", "precio_oferta", "moneda", "codigo_barra"]],
        on="sku",
        how="left",
    )
    stock_por_tienda = ss.merge(
        pmin[["sku", "nombre_producto", "categoria_principal", "categoria_ruta", "precio_lista", "precio_oferta", "moneda", "codigo_barra"]],
        on="sku",
        how="left",
    )

    stock_total = ss.groupby("sku", as_index=False)["units"].sum().rename(columns={"units": "stock_total"})
    regiones = sr.groupby("sku", as_index=False).agg(
        regiones_con_stock=("units_total", lambda s: int((s > 0).sum())),
        regiones_total=("region_id", "nunique"),
    )
    by_prod = pmin.merge(stock_total, on="sku", how="left").merge(regiones, on="sku", how="left")
    by_prod["stock_total"] = by_prod["stock_total"].fillna(0).astype(int)
    by_prod["regiones_con_stock"] = by_prod["regiones_con_stock"].fillna(0).astype(int)
    by_prod["regiones_total"] = by_prod["regiones_total"].fillna(0).astype(int)

    sin_stock_total = by_prod[by_prod["stock_total"] == 0][
        ["sku", "codigo_barra", "nombre_producto", "categoria_principal", "categoria_ruta", "precio_lista", "precio_oferta", "moneda", "stock_total", "url"]
    ].copy()

    stock_1_4 = by_prod[(by_prod["stock_total"] >= 1) & (by_prod["stock_total"] <= 4)][
        ["sku", "codigo_barra", "nombre_producto", "categoria_principal", "categoria_ruta", "precio_lista", "precio_oferta", "moneda", "stock_total", "regiones_con_stock", "regiones_total", "url"]
    ].copy()
    stock_5_9 = by_prod[(by_prod["stock_total"] >= 5) & (by_prod["stock_total"] <= 9)][
        ["sku", "codigo_barra", "nombre_producto", "categoria_principal", "categoria_ruta", "precio_lista", "precio_oferta", "moneda", "stock_total", "regiones_con_stock", "regiones_total", "url"]
    ].copy()

    sinstock_tienda_region = stock_por_tienda[stock_por_tienda["units"] == 0][
        ["sku", "codigo_barra", "nombre_producto", "categoria_principal", "precio_lista", "precio_oferta", "moneda", "region_id", "region_name_api", "store_id", "store", "city", "comuna", "units", "url"]
    ].copy()
    sinstock_tienda_region = sinstock_tienda_region.rename(columns={"region_name_api": "region_name"})

    stock_tienda_1_4 = stock_por_tienda[(stock_por_tienda["units"] >= 1) & (stock_por_tienda["units"] <= 4)][
        ["sku", "codigo_barra", "nombre_producto", "categoria_principal", "precio_lista", "precio_oferta", "moneda", "region_id", "region_name_api", "store_id", "store", "city", "comuna", "units", "url"]
    ].copy()
    stock_tienda_1_4 = stock_tienda_1_4.rename(columns={"region_name_api": "region_name"})
    stock_tienda_5_9 = stock_por_tienda[(stock_por_tienda["units"] >= 5) & (stock_por_tienda["units"] <= 9)][
        ["sku", "codigo_barra", "nombre_producto", "categoria_principal", "precio_lista", "precio_oferta", "moneda", "region_id", "region_name_api", "store_id", "store", "city", "comuna", "units", "url"]
    ].copy()
    stock_tienda_5_9 = stock_tienda_5_9.rename(columns={"region_name_api": "region_name"})

    sin_stock_regiones = stock_por_region[stock_por_region["units_total"] == 0][
        ["sku", "codigo_barra", "nombre_producto", "categoria_principal", "precio_lista", "precio_oferta", "moneda", "region_id", "region_name", "units_total", "stores_with_stock", "url"]
    ].copy()

    ss_join = sinstock_tienda_region.copy()
    ss_join["tipo_registro"] = "TIENDA_SIN_STOCK"
    ss_join["units_total"] = None
    ss_join["stores_with_stock"] = None
    ss_join = ss_join[
        ["tipo_registro", "sku", "codigo_barra", "nombre_producto", "categoria_principal", "precio_lista", "precio_oferta", "moneda", "region_id", "region_name", "store_id", "store", "city", "comuna", "units", "units_total", "stores_with_stock", "url"]
    ]

    sr_join = sin_stock_regiones.copy()
    sr_join["tipo_registro"] = "REGION_SIN_STOCK"
    sr_join["store_id"] = None
    sr_join["store"] = None
    sr_join["city"] = None
    sr_join["comuna"] = None
    sr_join["units"] = None
    sr_join = sr_join[
        ["tipo_registro", "sku", "codigo_barra", "nombre_producto", "categoria_principal", "precio_lista", "precio_oferta", "moneda", "region_id", "region_name", "store_id", "store", "city", "comuna", "units", "units_total", "stores_with_stock", "url"]
    ]

    sp_join = sin_stock_total.copy()
    sp_join["tipo_registro"] = "PRODUCTO_SIN_STOCK_TOTAL"
    sp_join["region_id"] = None
    sp_join["region_name"] = None
    sp_join["store_id"] = None
    sp_join["store"] = None
    sp_join["city"] = None
    sp_join["comuna"] = None
    sp_join["units"] = None
    sp_join["units_total"] = 0
    sp_join["stores_with_stock"] = 0
    sp_join = sp_join[
        ["tipo_registro", "sku", "codigo_barra", "nombre_producto", "categoria_principal", "precio_lista", "precio_oferta", "moneda", "region_id", "region_name", "store_id", "store", "city", "comuna", "units", "units_total", "stores_with_stock", "url"]
    ]

    sin_stock = pd.concat([sp_join, sr_join, ss_join], ignore_index=True)

    tiendas = stock_por_tienda.copy()
    tiendas["store_id"] = tiendas["store_id"].astype(str)
    tiendas_summary = tiendas.groupby(["store_id", "store"], as_index=False).agg(
        regiones=("region_id", "nunique"),
        ciudades=("city", lambda s: " | ".join(sorted({str(x).strip() for x in s if str(x).strip()}))),
        stock_total_unidades=("units", "sum"),
        skus_unicos=("sku", "nunique"),
        skus_con_stock=("sku", lambda s: int(s[tiendas.loc[s.index, "units"] > 0].nunique())),
        skus_quiebre_stock=("sku", lambda s: int(s[tiendas.loc[s.index, "units"] == 0].nunique())),
        skus_rango_1_a_9=("sku", lambda s: int(s[tiendas.loc[s.index, "units"].between(1, 9)].nunique())),
    )
    tiendas_summary["pct_quiebre_stock"] = (tiendas_summary["skus_quiebre_stock"] / tiendas_summary["skus_unicos"].replace(0, pd.NA)).fillna(0.0)
    tiendas_summary["pct_skus_rango_1_a_9"] = (tiendas_summary["skus_rango_1_a_9"] / tiendas_summary["skus_unicos"].replace(0, pd.NA)).fillna(0.0)
    total_tiendas = int(tiendas_summary["store_id"].nunique())
    tiendas_summary.insert(0, "total_tiendas_sistema", total_tiendas)

    regiones_summary = stock_por_tienda.groupby(["region_id", "region_name_api"], as_index=False).agg(
        stock_total_unidades=("units", "sum"),
        skus_unicos=("sku", "nunique"),
        skus_con_stock=("sku", lambda s: int(s[stock_por_tienda.loc[s.index, "units"] > 0].nunique())),
        skus_quiebre_stock=("sku", lambda s: int(s[stock_por_tienda.loc[s.index, "units"] == 0].nunique())),
        skus_rango_1_a_9=("sku", lambda s: int(s[stock_por_tienda.loc[s.index, "units"].between(1, 9)].nunique())),
    )
    regiones_summary = regiones_summary.rename(columns={"region_name_api": "region_name"})
    regiones_summary["pct_quiebre_stock"] = (regiones_summary["skus_quiebre_stock"] / regiones_summary["skus_unicos"].replace(0, pd.NA)).fillna(0.0)
    regiones_summary["pct_skus_rango_1_a_9"] = (regiones_summary["skus_rango_1_a_9"] / regiones_summary["skus_unicos"].replace(0, pd.NA)).fillna(0.0)
    total_regiones = int(regiones_summary["region_id"].nunique())
    regiones_summary.insert(0, "total_regiones_sistema", total_regiones)

    top_mejores = tiendas_summary.sort_values(
        ["stock_total_unidades", "skus_quiebre_stock", "skus_rango_1_a_9"],
        ascending=[False, True, True],
    ).head(25).reset_index(drop=True)
    top_peores = tiendas_summary.sort_values(
        ["stock_total_unidades", "skus_quiebre_stock", "skus_rango_1_a_9"],
        ascending=[True, False, False],
    ).head(25).reset_index(drop=True)

    resumen_logica = pd.DataFrame(
        [
            {"metrica": "productos_sin_stock_en_todas_tiendas_y_regiones", "valor": int(len(sin_stock_total))},
            {"metrica": "filas_detalle_producto_sin_stock_por_tienda_region", "valor": int(len(sinstock_tienda_region))},
            {"metrica": "filas_tienda_region_stock_1_a_4", "valor": int(len(stock_tienda_1_4))},
            {"metrica": "filas_tienda_region_stock_5_a_9", "valor": int(len(stock_tienda_5_9))},
            {"metrica": "skus_unicos_con_stock_1_a_4", "valor": int(stock_tienda_1_4["sku"].nunique())},
            {"metrica": "skus_unicos_con_stock_5_a_9", "valor": int(stock_tienda_5_9["sku"].nunique())},
            {"metrica": "tiendas_unicas_sin_stock", "valor": int(sinstock_tienda_region["store"].nunique())},
            {"metrica": "regiones_unicas_sin_stock", "valor": int(sinstock_tienda_region["region_name"].nunique())},
            {"metrica": "total_tiendas_sistema", "valor": total_tiendas},
            {"metrica": "total_regiones_sistema", "valor": total_regiones},
            {"metrica": "top_mejor_1_tienda", "valor": str(top_mejores.iloc[0]["store"]) if not top_mejores.empty else ""},
            {"metrica": "top_peor_1_tienda", "valor": str(top_peores.iloc[0]["store"]) if not top_peores.empty else ""},
            {"metrica": "top25_mejores_tiendas_registros", "valor": int(len(top_mejores))},
            {"metrica": "top25_peores_tiendas_registros", "valor": int(len(top_peores))},
        ]
    )

    sin_stock_resumen = pd.DataFrame(
        [
            {"metrica": "productos_sin_stock_total", "valor": int(len(sin_stock_total))},
            {"metrica": "regiones_sin_stock", "valor": int((stock_por_region["units_total"] == 0).sum())},
            {"metrica": "tiendas_sin_stock", "valor": int((stock_por_tienda["units"] == 0).sum())},
            {"metrica": "filas_hoja_sin_stock", "valor": int(len(sin_stock))},
        ]
    )

    return {
        "StockPorRegion": stock_por_region.sort_values(["sku", "region_id"]).reset_index(drop=True),
        "StockPorTienda": stock_por_tienda.sort_values(["sku", "region_id", "store"]).reset_index(drop=True),
        "Sin Stock": sin_stock.reset_index(drop=True),
        "Sin Stock Resumen": sin_stock_resumen,
        "Stock 1 a 4": stock_1_4.sort_values(["stock_total", "sku"]).reset_index(drop=True),
        "Stock 5 a 9": stock_5_9.sort_values(["stock_total", "sku"]).reset_index(drop=True),
        "SinStock Total Producto": sin_stock_total.sort_values(["sku"]).reset_index(drop=True),
        "SinStock Tienda Region": sinstock_tienda_region.sort_values(["sku", "region_id", "store"]).reset_index(drop=True),
        "Stock Tienda 1 a 4": stock_tienda_1_4.sort_values(["sku", "region_id", "store"]).reset_index(drop=True),
        "Stock Tienda 5 a 9": stock_tienda_5_9.sort_values(["sku", "region_id", "store"]).reset_index(drop=True),
        "Resumen Logica Stock": resumen_logica,
        "Resumen Tiendas Stock": tiendas_summary.sort_values(["stock_total_unidades"], ascending=False).reset_index(drop=True),
        "Resumen Regiones Stock": regiones_summary.sort_values(["stock_total_unidades"], ascending=False).reset_index(drop=True),
        "Top 25 Mejores Tiendas": top_mejores,
        "Top 25 Peores Tiendas": top_peores,
    }


def format_workbook(path: Path) -> None:
    wb = load_workbook(path)
    thin = Side(border_style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill(start_color="E2F0D9", end_color="E2F0D9", fill_type="solid")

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

        widths: dict[int, int] = {}
        for col_idx in range(1, ws.max_column + 1):
            head = str(ws.cell(1, col_idx).value or "").strip()
            widths[col_idx] = max(10, min(60, len(head) + 2))

        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                val = "" if cell.value is None else str(cell.value)
                widths[cell.column] = min(60, max(widths[cell.column], len(val) + 2))

        headers = {str(ws.cell(1, c).value or "").strip(): c for c in range(1, ws.max_column + 1)}
        for h, col in headers.items():
            if h in MONEY_COLS:
                for r in range(2, ws.max_row + 1):
                    ws.cell(r, col).number_format = '"$"#,##0'
            if h in PCT_COLS:
                for r in range(2, ws.max_row + 1):
                    ws.cell(r, col).number_format = "0.00%"

        for col_idx, width in widths.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = width

    wb.save(path)


def find_latest_links_csv(base: Path) -> Path:
    candidates = sorted(base.glob("casaideas_live_links_*/product_links_api.csv"))
    if not candidates:
        raise FileNotFoundError("No existe product_links_api.csv en carpetas casaideas_live_links_*")
    return candidates[-1]


def find_latest_stock_dir(base: Path) -> Path:
    candidates = sorted([p for p in base.glob("stock_api_*") if p.is_dir() and (p / "products_current.csv").exists()])
    if not candidates:
        raise FileNotFoundError("No existe carpeta stock_api_* con products_current.csv")
    return candidates[-1]


def main() -> None:
    ap = argparse.ArgumentParser(description="Actualiza Casa Ideas y genera Excel completo.")
    ap.add_argument("--base-dir", default=".", help="Carpeta Casa ideas")
    ap.add_argument("--metadata-csv", default="casaideas_productos_detalle_latest.csv")
    ap.add_argument("--output-xlsx", default="casaideas_catalogo_completo_latest.xlsx")
    ap.add_argument("--workers", type=int, default=24)
    ap.add_argument("--refresh-all-meta", action="store_true", help="Reconsulta metadata de todos los productos")
    ap.add_argument("--skip-links", action="store_true", help="No refrescar links (usa el ultimo product_links_api.csv)")
    ap.add_argument("--skip-stock", action="store_true", help="No refrescar stock (usa ultimo stock_api_*)")
    args = ap.parse_args()

    base = Path(args.base_dir).resolve()
    ts = datetime.now().strftime("%Y_%m_%d_%H%M%S")

    if not args.skip_links:
        links_out = base / f"casaideas_live_links_{ts}"
        run_cmd(
            [
                sys.executable,
                "casaideas_api_scraper.py",
                "--out",
                str(links_out),
                "--headless",
                "--links-only",
                "--max-pages",
                "800",
            ],
            cwd=base,
        )
        links_csv = links_out / "product_links_api.csv"
    else:
        links_csv = find_latest_links_csv(base)
    log(f"Links: {links_csv}")

    metadata_csv = (base / args.metadata_csv).resolve()
    meta = ensure_metadata(
        links_csv=links_csv,
        metadata_csv=metadata_csv,
        refresh_all=args.refresh_all_meta,
        workers=max(4, min(32, args.workers)),
    )
    log(f"Metadata lista: {len(meta)} productos")

    if not args.skip_stock:
        stock_out = base / f"stock_api_{ts}"
        run_cmd(
            [
                sys.executable,
                "casaideas_stock_api_scraper.py",
                "--in-csv",
                str(links_csv),
                "--out-dir",
                str(stock_out),
                "--workers",
                str(args.workers),
            ],
            cwd=base,
        )
        stock_dir = stock_out
    else:
        stock_dir = find_latest_stock_dir(base)
    log(f"Stock: {stock_dir}")

    products_current = pd.read_csv(stock_dir / "products_current.csv")
    stock_region = pd.read_csv(stock_dir / "stock_by_product_region.csv")
    stock_store = pd.read_csv(stock_dir / "stock_by_store.csv")

    products = build_products(products_current, meta)
    views = build_stock_views(products, stock_region, stock_store)

    resumen = pd.DataFrame(
        [
            {"metrica": "fecha_ejecucion", "valor": datetime.now().isoformat(timespec="seconds")},
            {"metrica": "productos_urls_input", "valor": int(len(products_current))},
            {"metrica": "productos_parseados_ok", "valor": int(products["ok"].fillna(False).sum())},
            {"metrica": "productos_con_error", "valor": int((~products["ok"].fillna(False)).sum())},
            {"metrica": "stock_rows_region", "valor": int(len(stock_region))},
            {"metrica": "stock_rows_store", "valor": int(len(stock_store))},
            {"metrica": "archivo_fuente_stock", "valor": str(stock_dir)},
        ]
    )

    output_xlsx = (base / args.output_xlsx).resolve()
    with pd.ExcelWriter(output_xlsx, engine="openpyxl") as writer:
        products.to_excel(writer, index=False, sheet_name="Productos")
        views["StockPorRegion"].to_excel(writer, index=False, sheet_name="StockPorRegion")
        views["StockPorTienda"].to_excel(writer, index=False, sheet_name="StockPorTienda")
        resumen.to_excel(writer, index=False, sheet_name="Resumen")
        views["Sin Stock"].to_excel(writer, index=False, sheet_name="Sin Stock")
        views["Sin Stock Resumen"].to_excel(writer, index=False, sheet_name="Sin Stock Resumen")
        views["Stock 1 a 4"].to_excel(writer, index=False, sheet_name="Stock 1 a 4")
        views["Stock 5 a 9"].to_excel(writer, index=False, sheet_name="Stock 5 a 9")
        views["SinStock Total Producto"].to_excel(writer, index=False, sheet_name="SinStock Total Producto")
        views["SinStock Tienda Region"].to_excel(writer, index=False, sheet_name="SinStock Tienda Region")
        views["Stock Tienda 1 a 4"].to_excel(writer, index=False, sheet_name="Stock Tienda 1 a 4")
        views["Stock Tienda 5 a 9"].to_excel(writer, index=False, sheet_name="Stock Tienda 5 a 9")
        views["Resumen Logica Stock"].to_excel(writer, index=False, sheet_name="Resumen Logica Stock")
        views["Resumen Tiendas Stock"].to_excel(writer, index=False, sheet_name="Resumen Tiendas Stock")
        views["Resumen Regiones Stock"].to_excel(writer, index=False, sheet_name="Resumen Regiones Stock")
        views["Top 25 Mejores Tiendas"].to_excel(writer, index=False, sheet_name="Top 25 Mejores Tiendas")
        views["Top 25 Peores Tiendas"].to_excel(writer, index=False, sheet_name="Top 25 Peores Tiendas")

    format_workbook(output_xlsx)
    log(f"Archivo generado: {output_xlsx}")


if __name__ == "__main__":
    main()
