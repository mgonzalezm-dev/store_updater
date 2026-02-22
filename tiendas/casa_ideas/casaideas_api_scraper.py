#!/usr/bin/env python3
"""
Casaideas Product Scraper — API-first + Fallback (versión corregida)

Qué hace:
1) Abre la categoría y captura respuestas XHR/JSON.
2) Detecta la API de catálogo (ignorando analytics/trackers) y pagina (page o offset/limit).
3) Si la API no sirve o trae muy poco, cae a scroll robusto para extraer TODOS los links.
4) Visita cada producto en paralelo y guarda el HTML renderizado.
5) Reanuda progreso con visited_urls.txt y fusiona Excel sin duplicados.
6) Bloquea recursos pesados (imágenes, fonts, estilos, trackers) para acelerar.

Uso:
  pip install -U playwright pandas openpyxl
  python -m playwright install
  python casaideas_api_scraper.py --out ./casaideas_api --headless --resume --concurrency 8 --delay 200

Parámetros útiles:
  --limit N       Procesa solo N productos (pruebas)
  --show          Abre el navegador (en lugar de headless)
  --max-pages N   Límite de páginas cuando se pagina la API
"""

import asyncio
import os
import re
import json
import argparse
from datetime import datetime
from urllib.parse import urljoin, urlparse, parse_qsl, urlencode, urlunparse
import pandas as pd
from playwright.async_api import async_playwright, TimeoutError as PlaywrightTimeoutError

CATEGORY_URL = "https://www.casaideas.cl/categoria/productos"
PRODUCT_HREF_PATTERN = re.compile(r"/producto/")

# Bloqueo de recursos pesados para acelerar
BLOCK_RESOURCE_TYPES = {"image", "media", "font", "stylesheet"}
BLOCK_URL_PATTERNS = (
    "doubleclick.net", "googletagmanager.com", "google-analytics.com",
    "facebook.net", "optimizely.com", "hotjar", "newrelic", "segment.io",
)

# Hosts que NO son catálogo (analytics/trackers) -> ignorar como candidatos de API
BAD_HOSTS = (
    "analytics", "googletag", "google-analytics", "facebook.net",
    "optimizely", "hotjar", "newrelic", "segment.io"
)

# Aceptar solo URLs reales de producto del dominio correcto
PRODUCT_URL_RE = re.compile(
    r"^https?://(?:www\.)?casaideas\.cl/producto/[a-z0-9\-]+",
    re.I
)

def slugify(text: str) -> str:
    text = re.sub(r"[^\w\s-]", "", text, flags=re.UNICODE)
    text = re.sub(r"\s+", "-", text.strip(), flags=re.UNICODE)
    return text.lower()[:120] or "producto"

def load_visited(path: str) -> set[str]:
    s = set()
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as f:
            for line in f:
                u = line.strip()
                if u:
                    s.add(u)
    return s

def append_visited(path: str, url: str):
    with open(path, "a", encoding="utf-8") as f:
        f.write(url + "\n")

def _normalize_product_url(u: str) -> str:
    u = (u or "").strip()
    if not u:
        return u
    u = u.split("?")[0]
    if u.startswith("//"):
        u = "https:" + u
    if u.startswith("/"):
        u = "https://www.casaideas.cl" + u
    return u

async def extract_title(page) -> str:
    for sel in ("h1", "meta[property='og:title']", "title"):
        try:
            if sel.startswith("meta"):
                el = page.locator(sel)
                if await el.count():
                    content = await el.first.get_attribute("content")
                    if content:
                        return content.strip()
            else:
                el = page.locator(sel)
                if await el.count():
                    txt = (await el.first.inner_text()).strip()
                    if txt:
                        return txt
        except Exception:
            pass
    try:
        return await page.title()
    except Exception:
        return ""

async def visit_and_save(context, url: str, out_dir: str, delay_ms: int, visited_path: str, resume: bool) -> dict:
    meta = {"url": url, "title": "", "saved_html": "", "timestamp": datetime.utcnow().isoformat()}
    if resume and url in load_visited(visited_path):
        meta["skipped"] = "already_visited"
        return meta

    page = await context.new_page()
    try:
        await page.goto(url, timeout=45_000)
        try:
            await page.wait_for_selector("h1, [class*='price'], [data-testid*='price']", timeout=8000)
        except PlaywrightTimeoutError:
            pass
        await page.wait_for_timeout(delay_ms)

        meta["title"] = await extract_title(page)
        html = await page.content()

        slug = slugify(meta["title"] or "producto")
        short = str(abs(hash(url)))[:10]
        html_path = os.path.join(out_dir, "html", f"{slug}-{short}.html")
        os.makedirs(os.path.dirname(html_path), exist_ok=True)
        with open(html_path, "w", encoding="utf-8") as f:
            f.write(html)
        meta["saved_html"] = html_path
        append_visited(visited_path, url)
    except PlaywrightTimeoutError:
        meta["error"] = "Timeout"
    except Exception as e:
        meta["error"] = f"Error: {e}"
    finally:
        await page.close()
    return meta

# ---------- Fallback scroll robusto (v2) ----------

async def try_click_load_more(page):
    try:
        btns = page.locator("button, a", has_text=re.compile(r"(ver\s*m[aá]s|cargar)", re.I))
        if await btns.count() > 0:
            try:
                await btns.first.click(timeout=1500)
                await page.wait_for_timeout(400)
                return True
            except Exception:
                return False
    except Exception:
        return False
    return False

async def count_product_cards(page) -> int:
    return await page.locator('a[href*="/producto/"]').count()

async def parse_total_products(page) -> int | None:
    try:
        html = await page.content()
        m = re.search(r"(\d{2,6})\s+productos", html, flags=re.I)
        if m:
            return int(m.group(1))
    except Exception:
        pass
    return None

async def scroll_until_no_growth(page, pause_ms=350, max_rounds=1200, stable_needed=10, total_target=None):
    prev = -1
    stable = 0
    rounds = 0
    while rounds < max_rounds:
        rounds += 1
        await page.evaluate("""
            () => {
              const grid = document.querySelector('[class*="grid"], [class*="product"], main');
              if (grid && grid.scrollBy) grid.scrollBy(0, grid.scrollHeight);
              window.scrollBy(0, document.body.scrollHeight);
            }
        """)
        if rounds % 5 == 0:
            await try_click_load_more(page)

        await page.wait_for_timeout(pause_ms)
        count = await count_product_cards(page)

        if total_target and count >= total_target:
            break

        if count == prev:
            stable += 1
            if stable >= stable_needed:
                break
        else:
            stable = 0
            prev = count

async def collect_product_links_from_dom(page) -> list[str]:
    anchors = await page.locator("a").element_handles()
    urls = set()
    for a in anchors:
        href = await a.get_attribute("href")
        if href and PRODUCT_HREF_PATTERN.search(href):
            abs_url = urljoin(page.url, href).split("?")[0]
            urls.add(abs_url)
    return sorted(urls)

# ---------- Detección + paginación API ----------

def _extract_product_urls_from_json(obj) -> list[str]:
    """Extrae SOLO URLs reales de producto a partir de cualquier JSON."""
    urls = set()

    def walk(x):
        if isinstance(x, list):
            for e in x:
                walk(e)
        elif isinstance(x, dict):
            for v in x.values():
                walk(v)
        elif isinstance(x, str):
            u = _normalize_product_url(x)
            if PRODUCT_URL_RE.match(u):
                urls.add(u)

    walk(obj)
    return sorted(urls)

def _extract_total_from_json(obj) -> int | None:
    found = None
    def walk(x):
        nonlocal found
        if found is not None:
            return
        if isinstance(x, dict):
            for key in ("total","totalHits","totalRecords","recordsTotal","numFound","paginationTotal","totalCount"):
                if key in x and isinstance(x[key], (int, float)):
                    found = int(x[key]); return
            for v in x.values():
                walk(v)
        elif isinstance(x, list):
            for e in x:
                walk(e)
    walk(obj)
    return found

def _parse_pagination_from_url(u: str):
    """Detecta patrón de paginación en la query (?page, ?from+size, ?offset+limit)."""
    pu = urlparse(u)
    qs = dict(parse_qsl(pu.query, keep_blank_values=True))
    if "page" in qs:
        base = qs.copy()
        page0 = int(re.findall(r"\d+", qs.get("page","1"))[0]) if re.search(r"\d+", qs.get("page","1")) else 1
        return {"kind": "page", "base": base, "page_param": "page", "start": page0}
    for o, s in (("from","size"), ("offset","limit"), ("start","rows")):
        if o in qs and s in qs:
            try:
                start = int(qs[o]); size = int(qs[s])
            except Exception:
                return None
            base = qs.copy()
            return {"kind": "offset", "base": base, "offset_param": o, "size_param": s, "start": start, "size": size}
    return None

async def _browser_fetch_json(page, url: str, method: str = "GET", headers=None, body=None):
    """Ejecuta fetch desde el contexto de la página (hereda cookies/CORS)."""
    script = """
    async (u, m, h, b) => {
      const opts = { method: m || "GET", headers: h || {} };
      if (b) opts.body = b;
      const r = await fetch(u, opts);
      const ct = r.headers.get("content-type") || "";
      const text = await r.text();
      return { status: r.status, ok: r.ok, url: r.url, ct, text };
    }
    """
    res = await page.evaluate(script, url, method, headers or {}, body or None)
    try:
        data = json.loads(res["text"])
    except Exception:
        data = None
    return res, data

async def detect_and_paginate_api(page, max_pages: int = 500) -> tuple[list[str], dict]:
    """Captura respuestas JSON, elige endpoint de catálogo válido y pagina."""
    captured = []

    async def on_response(resp):
        try:
            ct = (resp.headers or {}).get("content-type","").lower()
            host = (urlparse(resp.url).hostname or "").lower()
            # Solo JSON y descartar hosts "malos"
            if ("json" in ct) and not any(b in host for b in BAD_HOSTS):
                captured.append({
                    "url": resp.url,
                    "method": resp.request.method,
                    "headers": dict(resp.request.headers),
                    "text": await resp.text()
                })
        except Exception:
            pass

    page.on("response", on_response)

    # Dispara tráfico para "pescar" el endpoint del catálogo
    await page.wait_for_timeout(800)
    for _ in range(25):
        await page.mouse.wheel(0, 1500)
        await page.wait_for_timeout(350)

    # Evaluar candidatos
    candidates = []
    for item in captured:
        try:
            data = json.loads(item["text"])
        except Exception:
            continue
        urls = _extract_product_urls_from_json(data)
        pag  = _parse_pagination_from_url(item["url"])
        total = _extract_total_from_json(data)
        # Requisitos mínimos: varias URLs válidas o tiene paginación
        if len(urls) >= 30 or pag:
            score = len(urls) + (10 if pag else 0) + (2 if total else 0)
            candidates.append({"seed": item, "urls": urls, "pag": pag, "total": total, "score": score})

    if not candidates:
        return [], {"reason": "no_candidates"}

    candidates.sort(key=lambda x: (x["score"], len(x["urls"])), reverse=True)
    best = candidates[0]
    seed = best["seed"]; pag = best["pag"]; total = best["total"]

    collected = set(best["urls"])
    meta = {"seed_url": seed["url"], "method": seed["method"], "has_pagination": bool(pag), "total_hint": total}

    # Si NO hay paginación y la semilla es pobre, devolvemos vacío para forzar fallback
    if not pag and len(collected) < 100:
        return [], meta

    # Paginar si hay patrón
    if pag:
        pu = urlparse(seed["url"])
        base_headers = dict(seed["headers"])
        base_headers.pop("content-length", None)

        async def build_url_for_index(i):
            if pag["kind"] == "page":
                qs = pag["base"].copy(); qs[pag["page_param"]] = str(i)
            else:
                qs = pag["base"].copy(); size = pag["size"]
                qs[pag["offset_param"]] = str((i-1)*size); qs[pag["size_param"]] = str(size)
            return urlunparse(pu._replace(query=urlencode(qs, doseq=True)))

        pages_done = 1
        for i in range(2, max_pages+1):
            url_i = await build_url_for_index(i)
            res, data = await _browser_fetch_json(page, url_i, method=seed["method"], headers=base_headers)
            if not data or res["status"] >= 400:
                break
            new_urls = _extract_product_urls_from_json(data)
            if not new_urls:
                break
            before = len(collected)
            for u in new_urls:
                collected.add(u)
            pages_done += 1
            if total and len(collected) >= total:
                break
            if len(collected) == before:
                break
        meta.update({"pages_done": pages_done, "collected": len(collected)})

    # Seguridad: si aún es muy poco, que el main haga fallback
    if len(collected) < 50:
        return [], meta

    return sorted(collected), meta

# --------------------- MAIN ---------------------

async def main_async(out_dir: str, headless: bool, pause_ms: int, product_limit: int | None, concurrency: int, resume: bool, max_pages: int, links_only: bool):
    os.makedirs(out_dir, exist_ok=True)
    visited_path = os.path.join(out_dir, "visited_urls.txt")

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=headless,
            args=[
                "--disable-background-timer-throttling",
                "--disable-renderer-backgrounding",
                "--disable-dev-shm-usage",
                "--no-sandbox",
            ]
        )
        context = await browser.new_context(
            viewport={"width": 1280, "height": 2000},
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122 Safari/537.36"
        )

        # Handler async correcto para bloquear recursos pesados
        async def handle_route(route):
            try:
                if (route.request.resource_type in BLOCK_RESOURCE_TYPES) or any(p in route.request.url for p in BLOCK_URL_PATTERNS):
                    await route.abort()
                else:
                    await route.continue_()
            except Exception:
                try:
                    await route.continue_()
                except Exception:
                    pass

        await context.route("**/*", handle_route)

        page = await context.new_page()
        await page.goto(CATEGORY_URL, timeout=60_000)
        await page.wait_for_selector("a[href*='/producto/']", timeout=15000)

        # 1) API-first
        urls, meta = await detect_and_paginate_api(page, max_pages=max_pages)

        # 2) Forzar fallback si no hubo API útil o si devolvió pocos links
        if not urls or len(urls) < 50:
            total = await parse_total_products(page)
            await scroll_until_no_growth(page, pause_ms=max(250, pause_ms), max_rounds=2000, stable_needed=12, total_target=total)
            urls = await collect_product_links_from_dom(page)
            meta = {"fallback": True, "collected": len(urls), "total_hint": total}

        # Normalizar y limitar
        urls = [_normalize_product_url(u) for u in urls]
        urls = [u for u in urls if PRODUCT_URL_RE.match(u)]
        urls = sorted(set(urls))
        if product_limit:
            urls = urls[:product_limit]

        # Guardar links y meta
        pd.DataFrame({"url": urls}).to_csv(os.path.join(out_dir, "product_links_api.csv"), index=False)
        with open(os.path.join(out_dir, "meta.json"), "w", encoding="utf-8") as f:
            json.dump(meta, f, ensure_ascii=False, indent=2)

        if links_only:
            await browser.close()
            return os.path.abspath(os.path.join(out_dir, "product_links_api.csv"))

        # Reanudar: filtra ya visitados
        visited = load_visited(visited_path) if resume else set()
        if resume and visited:
            urls = [u for u in urls if u not in visited]

        # Visita productos en paralelo
        results = []
        sem = asyncio.Semaphore(max(1, concurrency))

        async def worker(u):
            async with sem:
                return await visit_and_save(context, u, out_dir, pause_ms, visited_path, resume)

        tasks = [asyncio.create_task(worker(u)) for u in urls]
        for t in asyncio.as_completed(tasks):
            results.append(await t)

        df = pd.DataFrame(results)
        excel_path = os.path.join(out_dir, "casaideas_products_api.xlsx")
        if resume and os.path.exists(excel_path):
            try:
                old = pd.read_excel(excel_path)
                df = pd.concat([old, df], ignore_index=True)
                df.drop_duplicates(subset=["url", "saved_html"], inplace=True)
            except Exception:
                pass
        df.to_excel(excel_path, index=False)

        await browser.close()
    return os.path.abspath(excel_path)

def parse_args():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default="./casaideas_api", help="Directorio de salida")
    ap.add_argument("--delay", type=int, default=200, help="Delay (ms) tras abrir cada producto")
    ap.add_argument("--headless", action="store_true", help="Ejecutar headless")
    ap.add_argument("--show", dest="headless", action="store_false", help="Mostrar navegador")
    ap.set_defaults(headless=True)
    ap.add_argument("--limit", type=int, default=None, help="Limita número de productos (pruebas)")
    ap.add_argument("--concurrency", type=int, default=8, help="Pestañas paralelas para visitar productos")
    ap.add_argument("--resume", action="store_true", help="Reanudar con visited_urls.txt y Excel existente")
    ap.add_argument("--max-pages", type=int, default=500, help="Máximo de páginas a pedir a la API")
    ap.add_argument("--links-only", action="store_true", help="Solo obtener links de producto y salir")
    return ap.parse_args()

def main():
    args = parse_args()
    excel_path = asyncio.run(main_async(
        args.out, args.headless, args.delay, args.limit, args.concurrency, args.resume, args.max_pages, args.links_only
    ))
    print(excel_path)

if __name__ == "__main__":
    main()
