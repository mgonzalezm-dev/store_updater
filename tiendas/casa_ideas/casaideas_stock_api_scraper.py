#!/usr/bin/env python3
"""
Casaideas stock scraper via GraphQL storeStock endpoint.

Usage:
  python casaideas_stock_api_scraper.py --in-csv ./casaideas_live_links_2026_02_15/product_links_api.csv --out-dir ./stock_api_2026_02_15 --workers 24
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path
from typing import Iterable

import pandas as pd
import requests


API_URL = "https://ecom-be.casaideas.cl/graphql"
STORE_STOCK_QUERY = (
    "query storeStock($input:StoreStockInput!){"
    "storeStock(input:$input){"
    "localId nombreLocal region ciudad comuna codBodega nombreBodega sku stock"
    "}}"
)

# Region IDs read from the product stock selector on 2026-02-15.
REGIONS: list[tuple[str, str]] = [
    ("11", "AYSEN DEL GENERAL CARLOS IBANEZ DEL CAMPO"),
    ("2", "ANTOFAGASTA"),
    ("15", "ARICA Y PARINACOTA"),
    ("3", "ATACAMA"),
    ("8", "BIOBIO"),
    ("4", "COQUIMBO"),
    ("9", "LA ARAUCANIA"),
    ("6", "LIBERTADOR GENERAL BERNARDO O'HIGGINS"),
    ("10", "LOS LAGOS"),
    ("14", "LOS RIOS"),
    ("12", "MAGALLANES Y DE LA ANTARTICA CHILENA"),
    ("7", "MAULE"),
    ("13", "METROPOLITANA DE SANTIAGO"),
    ("16", "NUBLE"),
    ("1", "TARAPACA"),
    ("5", "VALPARAISO"),
]

HEADERS = {
    "referer": "https://www.casaideas.cl/",
    "store": "default",
    "x-pylot-backend": "casaideas",
    "x-pylot-query": "config",
    "user-agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/122.0.0.0 Safari/537.36"
    ),
}

URL_RE = re.compile(r"^https?://", re.I)
SKU_RE = re.compile(r"/producto/([^/?#]+)\.html", re.I)
_TLS = threading.local()


def get_session() -> requests.Session:
    sess = getattr(_TLS, "session", None)
    if sess is None:
        sess = requests.Session()
        adapter = requests.adapters.HTTPAdapter(pool_connections=100, pool_maxsize=100, max_retries=0)
        sess.mount("https://", adapter)
        _TLS.session = sess
    return sess


def normalize_url(u: str) -> str:
    u = (u or "").strip()
    if not u:
        return ""
    return u.split("#")[0].split("?")[0]


def extract_sku(url: str) -> str | None:
    m = SKU_RE.search(url)
    if not m:
        return None
    slug = m.group(1)
    token = slug.split("-", 1)[0].strip()
    if not token:
        return None
    return token


def title_guess(url: str) -> str:
    m = SKU_RE.search(url)
    if not m:
        return ""
    slug = m.group(1)
    parts = slug.split("-", 1)
    if len(parts) == 1:
        return parts[0]
    return parts[1].replace("-", " ").strip()


def read_urls(path: Path, colname: str | None) -> list[str]:
    if path.suffix.lower() in {".xlsx", ".xls"}:
        df = pd.read_excel(path)
        if colname and colname in df.columns:
            series = df[colname]
        else:
            best_col = None
            best_hits = -1
            for c in df.columns:
                s = df[c].astype(str).fillna("")
                hits = int(s.str.contains(URL_RE).sum())
                if hits > best_hits:
                    best_hits = hits
                    best_col = c
            series = df[best_col] if best_col is not None else pd.Series([], dtype=str)
        raw = [str(x) for x in series.tolist()]
    else:
        # CSV fallback
        with path.open("r", encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            fieldnames = reader.fieldnames or []
            col = colname if (colname and colname in fieldnames) else (fieldnames[0] if fieldnames else None)
            if col is None:
                return []
            raw = [str(row.get(col, "")) for row in reader]

    out: list[str] = []
    seen: set[str] = set()
    for u in raw:
        nu = normalize_url(u)
        if not URL_RE.match(nu):
            continue
        if nu not in seen:
            seen.add(nu)
            out.append(nu)
    return out


def fetch_store_stock(sku: str, region_id: str, retries: int = 3, timeout_s: int = 20) -> tuple[list[dict], str | None]:
    rid = str(region_id).zfill(2)
    variables = {"input": {"regionId": rid, "sku": sku}}
    params = {
        "query": STORE_STOCK_QUERY,
        "operationName": "storeStock",
        "variables": json.dumps(variables, separators=(",", ":"), ensure_ascii=False),
    }

    last_err: str | None = None
    for attempt in range(1, retries + 1):
        try:
            sess = get_session()
            resp = sess.get(API_URL, params=params, headers=HEADERS, timeout=timeout_s)
            if resp.status_code != 200:
                last_err = f"http_{resp.status_code}"
            else:
                data = resp.json()
                rows = data.get("data", {}).get("storeStock", [])
                if not isinstance(rows, list):
                    rows = []
                return rows, None
        except Exception as exc:  # noqa: BLE001
            last_err = exc.__class__.__name__

        if attempt < retries:
            time.sleep(0.3 * attempt)

    return [], last_err


def safe_int(v) -> int:
    try:
        return int(v)
    except Exception:  # noqa: BLE001
        return 0


def run_tasks(products: list[dict], workers: int) -> tuple[list[dict], list[dict]]:
    tasks: list[tuple[str, str, str, str, str]] = []
    for p in products:
        for rid, rname in REGIONS:
            tasks.append((p["url"], p["sku"], p.get("title_guess", ""), rid, rname))

    detail_rows: list[dict] = []
    summary_rows: list[dict] = []

    def worker(task: tuple[str, str, str, str, str]) -> tuple[list[dict], dict]:
        url, sku, title, rid, rname = task
        rows, err = fetch_store_stock(sku, rid)
        detail: list[dict] = []
        total_units = 0
        for r in rows:
            units = safe_int(r.get("stock"))
            total_units += units
            detail.append(
                {
                    "url": url,
                    "sku": sku,
                    "product_title": title,
                    "region_id": rid,
                    "region_name_option": rname,
                    "region_name_api": str(r.get("region") or "").upper(),
                    "store_id": r.get("localId"),
                    "store": r.get("nombreLocal"),
                    "city": r.get("ciudad"),
                    "comuna": r.get("comuna"),
                    "warehouse_code": r.get("codBodega"),
                    "warehouse_name": r.get("nombreBodega"),
                    "units": units,
                }
            )

        summary = {
            "url": url,
            "sku": sku,
            "product_title": title,
            "region_id": rid,
            "region_name": rname,
            "stores_with_stock": len(rows),
            "units_total": total_units,
            "request_error": err,
        }
        return detail, summary

    total = len(tasks)
    done = 0
    with ThreadPoolExecutor(max_workers=max(1, workers)) as ex:
        future_map = {ex.submit(worker, t): t for t in tasks}
        for fut in as_completed(future_map):
            done += 1
            drows, srow = fut.result()
            if drows:
                detail_rows.extend(drows)
            summary_rows.append(srow)
            if done % 500 == 0 or done == total:
                print(f"[{done}/{total}] processed")

    return detail_rows, summary_rows


def parse_args():
    ap = argparse.ArgumentParser()
    ap.add_argument("--in-csv", dest="in_path", required=True, help="Input CSV/XLSX with product URLs")
    ap.add_argument("--col", dest="colname", default="url", help="URL column name")
    ap.add_argument("--out-dir", default="./stock_api_2026_02_15", help="Output directory")
    ap.add_argument("--workers", type=int, default=24, help="Concurrent workers")
    return ap.parse_args()


def main():
    args = parse_args()
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    in_path = Path(args.in_path)
    urls = read_urls(in_path, args.colname)
    products = []
    for u in urls:
        sku = extract_sku(u)
        if not sku:
            continue
        products.append({"url": u, "sku": sku, "title_guess": title_guess(u)})

    # URL de-dup by key
    dedup = {}
    for p in products:
        dedup[p["url"]] = p
    products = list(dedup.values())

    started = datetime.utcnow().isoformat()
    print(f"products={len(products)} workers={args.workers}")
    detail_rows, summary_rows = run_tasks(products, args.workers)
    finished = datetime.utcnow().isoformat()

    products_df = pd.DataFrame(products)
    summary_df = pd.DataFrame(summary_rows)
    detail_df = pd.DataFrame(detail_rows)

    # Keep predictable order
    products_df = products_df.sort_values(["sku", "url"]).reset_index(drop=True)
    summary_df = summary_df.sort_values(["sku", "region_id"]).reset_index(drop=True)
    if not detail_df.empty:
        detail_df = detail_df.sort_values(["sku", "region_id", "store"]).reset_index(drop=True)

    products_csv = out_dir / "products_current.csv"
    summary_csv = out_dir / "stock_by_product_region.csv"
    detail_csv = out_dir / "stock_by_store.csv"
    excel_path = out_dir / "casaideas_stock_api.xlsx"
    meta_path = out_dir / "run_meta.json"

    products_df.to_csv(products_csv, index=False, encoding="utf-8-sig")
    summary_df.to_csv(summary_csv, index=False, encoding="utf-8-sig")
    detail_df.to_csv(detail_csv, index=False, encoding="utf-8-sig")

    with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
        products_df.to_excel(writer, index=False, sheet_name="Products")
        summary_df.to_excel(writer, index=False, sheet_name="StockByRegion")
        detail_df.to_excel(writer, index=False, sheet_name="StockByStore")

    meta = {
        "started_utc": started,
        "finished_utc": finished,
        "input_path": str(in_path.resolve()),
        "products": int(len(products_df)),
        "regions": int(len(REGIONS)),
        "product_region_rows": int(len(summary_df)),
        "store_rows": int(len(detail_df)),
        "workers": int(args.workers),
    }
    meta_path.write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")

    print(str(excel_path.resolve()))


if __name__ == "__main__":
    main()
