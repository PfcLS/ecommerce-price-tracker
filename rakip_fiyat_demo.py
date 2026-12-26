"""
Universal E-Commerce Competitor Price & Stock Tracker (Demo & Client Outreach Tool)
Supports: Shopify, WooCommerce, Ticimax, IdeaSoft, T-Soft, JSON-LD, OpenGraph & generic HTML stores.
Outputs: Styled Excel (.xlsx), UTF-8-SIG CSV (.csv), and JSON (.json) summary.
"""
from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
import csv
from dataclasses import asdict, dataclass
from datetime import datetime
import json
from pathlib import Path
import re
import statistics
import time
from typing import Any, Dict, List, Optional
from urllib.parse import quote, urljoin

from bs4 import BeautifulSoup
from curl_cffi import requests as cffi_requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


TR_MAP = str.maketrans({
    "ç": "c", "ğ": "g", "ı": "i", "İ": "i", "I": "i", "ö": "o", "ş": "s", "ü": "u",
    "Ç": "c", "Ğ": "g", "Ö": "o", "Ş": "s", "Ü": "u",
})

SOLD_OUT_RE = re.compile(
    r"(tukendi|stokta\s+yok|stokta\s+bulunmamaktadir|out\s+of\s+stock|sold\s*out|unavailable)",
    re.IGNORECASE,
)

PRICE_RE = re.compile(r"(\d{1,3}(?:[.,]\d{3})*(?:[.,]\d{1,2})?|\d+(?:[.,]\d{1,2})?)")


@dataclass
class ProductRow:
    store: str
    platform: str
    title: str
    price: float
    currency: str
    in_stock: bool
    url: str
    scraped_at: str


def norm_tr(text: str) -> str:
    return (text or "").translate(TR_MAP).lower().strip()


def parse_price(raw: Any) -> Optional[float]:
    if raw is None:
        return None
    if isinstance(raw, (int, float)):
        val = float(raw)
        return round(val, 2) if val > 0 else None
    text = str(raw).replace("\xa0", " ").strip()
    matches = PRICE_RE.findall(text)
    if not matches:
        return None
    token = matches[0]
    if "," in token and "." in token:
        if token.rfind(",") > token.rfind("."):
            token = token.replace(".", "").replace(",", ".")
        else:
            token = token.replace(",", "")
    elif "," in token:
        parts = token.split(",")
        if len(parts[-1]) in (1, 2):
            token = token.replace(",", ".")
        else:
            token = token.replace(",", "")
    elif "." in token:
        parts = token.split(".")
        if len(parts[-1]) == 3 and len(parts[0]) >= 1:
            token = token.replace(".", "")
    try:
        val = float(token)
        return round(val, 2) if val > 0 else None
    except ValueError:
        return None


def fetch_text(url: str, timeout: int = 18) -> str:
    resp = cffi_requests.get(
        url,
        impersonate="chrome124",
        timeout=timeout,
        headers={
            "Accept-Language": "tr-TR,tr;q=0.9,en-US;q=0.8,en;q=0.7",
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        },
        allow_redirects=True,
    )
    resp.raise_for_status()
    return resp.text


def extract_json_ld_products(soup: BeautifulSoup, store: str, platform: str, base_url: str, currency: str, now_iso: str) -> List[ProductRow]:
    rows: List[ProductRow] = []
    for tag in soup.select('script[type="application/ld+json"]'):
        raw = tag.string or tag.get_text() or ""
        if not raw.strip():
            continue
        try:
            data = json.loads(raw)
        except Exception:
            continue
        nodes = data if isinstance(data, list) else [data]
        flat: List[Dict[str, Any]] = []
        for node in nodes:
            if not isinstance(node, dict):
                continue
            if "@graph" in node and isinstance(node["@graph"], list):
                flat.extend(x for x in node["@graph"] if isinstance(x, dict))
            elif node.get("@type") == "ItemList" and isinstance(node.get("itemListElement"), list):
                for el in node["itemListElement"]:
                    if isinstance(el, dict):
                        item = el.get("item", el)
                        if isinstance(item, dict):
                            flat.append(item)
            else:
                flat.append(node)
        for item in flat:
            typ = item.get("@type", "")
            if isinstance(typ, list):
                is_prod = any("Product" in str(t) for t in typ)
            else:
                is_prod = "Product" in str(typ)
            if not is_prod:
                continue
            title = str(item.get("name") or "").strip()
            offers = item.get("offers")
            if isinstance(offers, list) and offers:
                offers = offers[0]
            if not isinstance(offers, dict):
                continue
            price = parse_price(offers.get("price") or offers.get("lowPrice"))
            if not title or not price:
                continue
            avail = str(offers.get("availability") or "")
            in_stock = "OutOfStock" not in avail and "SoldOut" not in avail
            href = urljoin(base_url, str(offers.get("url") or item.get("url") or base_url))
            rows.append(ProductRow(
                store=store,
                platform=platform,
                title=title,
                price=price,
                currency=str(offers.get("priceCurrency") or currency),
                in_stock=in_stock,
                url=href,
                scraped_at=now_iso,
            ))
    return rows


def extract_cards(
    soup: BeautifulSoup,
    store: str,
    platform: str,
    base_url: str,
    currency: str,
    now_iso: str,
    custom_selectors: Optional[Dict[str, str]] = None,
) -> List[ProductRow]:
    selector_map = {
        "ticimax": (
            ".productItem, .ItemOrj",
            ".productName a, .productName, a[title]",
            ".discountPriceSpan, .discountPrice span, .currentPrice, .productPrice",
        ),
        "ideasoft": (
            ".showcase, .product-item, .product-box",
            ".showcase-title a, .product-title a, a[title]",
            ".showcase-price-new, .product-price-new, .showcase-price, .product-price",
        ),
        "tsoft": (
            ".product-item, .col-6.product-item, .productItem, .fl.col-12.product-detail-card, .product-list-item",
            ".product-title, a.product-title, .product-name a, a[title]",
            ".current-price, .product-price, .discount-price, .price-sales",
        ),
        "opencart": (
            ".product-thumb, .product-layout, .product-grid",
            "h4 a, .name a, .caption a, a[title]",
            ".price-new, .price",
        ),
        "woocommerce": (
            "li.product, .product-small, .product",
            ".woocommerce-loop-product__title, h2, h3, a",
            ".price ins .amount, .price .amount, .price",
        ),
    }

    card_sel, title_sel, price_sel = selector_map.get(
        platform,
        (
            "[class*='product-item'], [class*='productItem'], .product-thumb, .product-card, .product, article",
            "h2 a, h3 a, h4 a, [class*='title'] a, [class*='name'] a, a[title]",
            "[class*='discount'][class*='price'], [class*='current'][class*='price'], .price-new, [class*='price'], [class*='fiyat']",
        ),
    )
    if custom_selectors:
        card_sel = custom_selectors.get("card") or card_sel
        title_sel = custom_selectors.get("title") or title_sel
        price_sel = custom_selectors.get("price") or price_sel

    rows: List[ProductRow] = []
    seen_urls = set()
    for card in soup.select(card_sel):
        title_el = card.select_one(title_sel)
        link_el = title_el if (title_el and title_el.name == "a") else card.select_one("a[href]")
        if not title_el or not link_el:
            continue
        title = (title_el.get("title") or title_el.get_text(" ", strip=True) or "").strip()
        href = urljoin(base_url, link_el.get("href", "").strip())
        if not title or len(title) < 4 or href in seen_urls:
            continue

        price_el = card.select_one(price_sel)
        price = parse_price(price_el.get_text(" ", strip=True) if price_el else "")
        if not price:
            continue

        card_text = norm_tr(card.get_text(" ", strip=True))
        in_stock = not bool(SOLD_OUT_RE.search(card_text))
        seen_urls.add(href)
        rows.append(ProductRow(
            store=store,
            platform=platform,
            title=title,
            price=price,
            currency=currency,
            in_stock=in_stock,
            url=href,
            scraped_at=now_iso,
        ))
    return rows


def scrape_store(store_cfg: Dict[str, Any], query: str, currency: str, max_items: int) -> Dict[str, Any]:
    name = store_cfg["name"]
    platform = store_cfg.get("platform", "generic").lower()
    base_url = store_cfg["base_url"]
    now_iso = datetime.now().strftime("%Y-%m-%d %H:%M")
    t0 = time.perf_counter()

    try:
        if platform == "shopify":
            api_url = urljoin(base_url.rstrip("/") + "/", "products.json?limit=250")
            data = json.loads(fetch_text(api_url))
            q_tokens = [tok for tok in norm_tr(query).split() if len(tok) >= 2]
            rows: List[ProductRow] = []
            for p in data.get("products", []):
                title = str(p.get("title") or "").strip()
                if q_tokens and not all(tok in norm_tr(title) for tok in q_tokens):
                    continue
                variants = p.get("variants") or []
                if not variants:
                    continue
                v0 = variants[0]
                price = parse_price(v0.get("price"))
                if not price:
                    continue
                in_stock = any(bool(v.get("available", True)) for v in variants)
                rows.append(ProductRow(
                    store=name,
                    platform="shopify",
                    title=title,
                    price=price,
                    currency=currency,
                    in_stock=in_stock,
                    url=urljoin(base_url.rstrip("/") + "/", f"products/{p.get('handle', '')}"),
                    scraped_at=now_iso,
                ))
        else:
            search_url = store_cfg["search_url"].format(query=quote(query))
            html = fetch_text(search_url)
            soup = BeautifulSoup(html, "lxml")
            rows = extract_cards(soup, name, platform, base_url, currency, now_iso, store_cfg.get("selectors"))
            if not rows:
                rows = extract_json_ld_products(soup, name, platform, base_url, currency, now_iso)

        q_tokens = [tok for tok in norm_tr(query).split() if len(tok) >= 2]
        if q_tokens:
            filtered = [r for r in rows if all(tok in norm_tr(r.title) for tok in q_tokens)]
            if filtered:
                rows = filtered

        rows = rows[:max_items]
        elapsed = round(time.perf_counter() - t0, 2)
        return {"store": name, "platform": platform, "ok": True, "count": len(rows), "elapsed_s": elapsed, "error": "", "rows": rows}
    except Exception as exc:
        elapsed = round(time.perf_counter() - t0, 2)
        return {"store": name, "platform": platform, "ok": False, "count": 0, "elapsed_s": elapsed, "error": str(exc)[:140], "rows": []}


def build_excel(
    report_title: str,
    query: str,
    currency: str,
    store_stats: List[Dict[str, Any]],
    all_rows: List[ProductRow],
    out_xlsx: Path,
) -> Dict[str, Any]:
    wb = Workbook()

    # Palette
    navy_fill = PatternFill("solid", fgColor="0F172A")
    slate_fill = PatternFill("solid", fgColor="1E293B")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    green_fill = PatternFill("solid", fgColor="DCFCE7")
    red_fill = PatternFill("solid", fgColor="FEE2E2")
    amber_fill = PatternFill("solid", fgColor="FEF3C7")

    title_font = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
    sub_font = Font(name="Calibri", size=10, color="CBD5E1")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    bold_font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    body_font = Font(name="Calibri", size=10, color="1E293B")
    green_font = Font(name="Calibri", size=10, bold=True, color="166534")
    red_font = Font(name="Calibri", size=10, bold=True, color="991B1B")
    amber_font = Font(name="Calibri", size=10, bold=True, color="92400E")
    link_font = Font(name="Calibri", size=10, color="2563EB", underline="single")

    thin = Side(style="thin", color="E2E8F0")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    price_fmt = '#,##0.00 "TL"' if currency == "TRY" else '$#,##0.00'

    prices_in_stock = sorted(r.price for r in all_rows if r.in_stock)
    prices_all = sorted(r.price for r in all_rows)
    ref_prices = prices_in_stock or prices_all

    summary_metrics = {
        "total_items": len(all_rows),
        "in_stock_items": sum(1 for r in all_rows if r.in_stock),
        "stores_ok": sum(1 for s in store_stats if s["ok"]),
        "stores_total": len(store_stats),
        "min_price": round(min(ref_prices), 2) if ref_prices else 0.0,
        "median_price": round(statistics.median(ref_prices), 2) if ref_prices else 0.0,
        "mean_price": round(statistics.mean(ref_prices), 2) if ref_prices else 0.0,
        "max_price": round(max(ref_prices), 2) if ref_prices else 0.0,
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "query": query,
        "currency": currency,
    }

    # --- Sheet 1: Ozet_Analiz ---
    ws1 = wb.active
    ws1.title = "Ozet_Analiz"
    ws1.views.sheetView[0].showGridLines = True

    ws1.merge_cells("A1:G1")
    ws1["A1"] = report_title
    ws1["A1"].font = title_font
    ws1["A1"].fill = navy_fill
    ws1["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws1.row_dimensions[1].height = 32

    ws1.merge_cells("A2:G2")
    ws1["A2"] = f"Arama: '{query}'  |  Tarih: {summary_metrics['generated_at']}  |  Basarili Magaza: {summary_metrics['stores_ok']}/{summary_metrics['stores_total']}  |  Toplam Urun: {summary_metrics['total_items']}"
    ws1["A2"].font = sub_font
    ws1["A2"].fill = slate_fill
    ws1["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws1.row_dimensions[2].height = 22

    # KPI Row
    kpis = [
        ("En Dusuk Fiyat", summary_metrics["min_price"], price_fmt),
        ("Piyasa Medyani", summary_metrics["median_price"], price_fmt),
        ("Piyasa Ortalamasi", summary_metrics["mean_price"], price_fmt),
        ("En Yuksek Fiyat", summary_metrics["max_price"], price_fmt),
        ("Stokta Urun", summary_metrics["in_stock_items"], "#,##0"),
        ("Toplam Kayit", summary_metrics["total_items"], "#,##0"),
    ]
    ws1.row_dimensions[4].height = 20
    ws1.row_dimensions[5].height = 26
    for idx, (label, val, num_fmt) in enumerate(kpis, start=1):
        c_lbl = ws1.cell(row=4, column=idx, value=label)
        c_lbl.font = Font(name="Calibri", size=10, bold=True, color="475569")
        c_lbl.fill = zebra_fill
        c_lbl.alignment = Alignment(horizontal="center", vertical="center")
        c_lbl.border = border

        c_val = ws1.cell(row=5, column=idx, value=val)
        c_val.font = Font(name="Calibri", size=13, bold=True, color="0F172A")
        c_val.number_format = num_fmt
        c_val.alignment = Alignment(horizontal="center", vertical="center")
        c_val.border = border

    # Per-Store Table
    headers1 = ["Magaza", "Altyapi", "Durum", "Urun Sayisi", "En Dusuk", "Medyan Fiyat", "Sure (sn)"]
    ws1.row_dimensions[7].height = 24
    for col_idx, h in enumerate(headers1, start=1):
        c = ws1.cell(row=7, column=col_idx, value=h)
        c.font = hdr_font
        c.fill = navy_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    for r_idx, st in enumerate(store_stats, start=8):
        s_rows = [r for r in all_rows if r.store == st["store"]]
        s_prices = [r.price for r in s_rows]
        vals = [
            st["store"],
            st["platform"].upper(),
            "BASARILI" if st["ok"] else "HATA",
            st["count"],
            round(min(s_prices), 2) if s_prices else None,
            round(statistics.median(s_prices), 2) if s_prices else None,
            st["elapsed_s"],
        ]
        ws1.row_dimensions[r_idx].height = 21
        for c_idx, val in enumerate(vals, start=1):
            cell = ws1.cell(row=r_idx, column=c_idx, value=val)
            cell.font = body_font
            cell.border = border
            if r_idx % 2 == 1:
                cell.fill = zebra_fill
            if c_idx == 3:
                cell.fill = green_fill if st["ok"] else red_fill
                cell.font = green_font if st["ok"] else red_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx in (5, 6) and val is not None:
                cell.number_format = price_fmt
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx in (4, 7):
                cell.alignment = Alignment(horizontal="center", vertical="center")

    widths1 = [24, 14, 14, 14, 18, 18, 13]
    for i, w in enumerate(widths1, start=1):
        ws1.column_dimensions[get_column_letter(i)].width = w

    # --- Sheet 2: Tum_Urunler ---
    ws2 = wb.create_sheet("Tum_Urunler")
    ws2.freeze_panes = "A2"
    headers2 = ["Magaza", "Urun Adi", "Fiyat", "Medyana Gore Fark %", "Pozisyon", "Stok", "Link", "Tarih"]
    ws2.row_dimensions[1].height = 25
    for col_idx, h in enumerate(headers2, start=1):
        c = ws2.cell(row=1, column=col_idx, value=h)
        c.font = hdr_font
        c.fill = navy_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    median_ref = summary_metrics["median_price"] or 1.0
    sorted_rows = sorted(all_rows, key=lambda r: (not r.in_stock, r.price))

    for r_idx, row in enumerate(sorted_rows, start=2):
        diff_pct = (row.price - median_ref) / median_ref
        if diff_pct <= -0.10:
            pos_label = "Rekabetci (Ucuz)"
        elif diff_pct >= 0.10:
            pos_label = "Piyasa Ustu (Pahali)"
        else:
            pos_label = "Piyasa Bandinda"

        ws2.row_dimensions[r_idx].height = 20
        vals = [
            row.store,
            row.title,
            row.price,
            diff_pct,
            pos_label,
            "Stokta" if row.in_stock else "Tukendi",
            row.url,
            row.scraped_at,
        ]
        for c_idx, val in enumerate(vals, start=1):
            cell = ws2.cell(row=r_idx, column=c_idx, value=val)
            cell.font = body_font
            cell.border = border
            if r_idx % 2 == 1:
                cell.fill = zebra_fill
            if c_idx == 3:
                cell.number_format = price_fmt
                cell.font = bold_font
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx == 4:
                cell.number_format = "+0.0%;-0.0%;0.0%"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx == 5:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if "Ucuz" in pos_label:
                    cell.fill = green_fill
                    cell.font = green_font
                elif "Pahali" in pos_label:
                    cell.fill = red_fill
                    cell.font = red_font
                else:
                    cell.fill = amber_fill
                    cell.font = amber_font
            elif c_idx == 6:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.fill = green_fill if row.in_stock else red_fill
                cell.font = green_font if row.in_stock else red_font
            elif c_idx == 7:
                cell.hyperlink = row.url
                cell.value = "Urunu Ac"
                cell.font = link_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx == 8:
                cell.alignment = Alignment(horizontal="center", vertical="center")

    ws2.auto_filter.ref = f"A1:H{max(2, len(sorted_rows) + 1)}"
    widths2 = [20, 54, 16, 20, 22, 12, 13, 18]
    for i, w in enumerate(widths2, start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    wb.save(out_xlsx)
    return summary_metrics


def main() -> None:
    parser = argparse.ArgumentParser(description="E-Ticaret Rakip Fiyat & Stok Analiz Demo Araci")
    parser.add_argument("--config", default="ornek_config.json", help="Magaza ayar JSON dosyasi")
    parser.add_argument("--query", default=None, help="Config icindeki aramayi gecersiz kil")
    parser.add_argument("--out-prefix", default="ornek_rakip_fiyat_raporu", help="Cikti dosya oneki")
    args = parser.parse_args()

    cfg_path = Path(args.config)
    cfg = json.loads(cfg_path.read_text(encoding="utf-8"))
    query = args.query or cfg["query"]
    currency = cfg.get("currency", "TRY")
    max_items = int(cfg.get("max_items_per_store", 12))
    stores = cfg["stores"]

    print(f"[*] '{query}' icin {len(stores)} magaza paralel taraniyor...")
    t0 = time.perf_counter()
    store_stats: List[Dict[str, Any]] = []
    all_rows: List[ProductRow] = []

    with ThreadPoolExecutor(max_workers=min(12, max(1, len(stores)))) as pool:
        futs = {pool.submit(scrape_store, st, query, currency, max_items): st["name"] for st in stores}
        for fut in as_completed(futs):
            res = fut.result()
            rows = res.pop("rows")
            store_stats.append(res)
            all_rows.extend(rows)
            status = f"OK ({res['count']} urun, {res['elapsed_s']}s)" if res["ok"] else f"HATA: {res['error']}"
            print(f"    - {res['store']}: {status}")

    store_stats.sort(key=lambda s: s["store"])
    total_elapsed = round(time.perf_counter() - t0, 2)

    out_dir = cfg_path.parent
    out_xlsx = out_dir / f"{args.out_prefix}.xlsx"
    out_csv = out_dir / f"{args.out_prefix}.csv"
    out_json = out_dir / "demo_data.json"

    summary = build_excel(
        report_title=cfg.get("report_title", "Rakip Fiyat Analizi"),
        query=query,
        currency=currency,
        store_stats=store_stats,
        all_rows=all_rows,
        out_xlsx=out_xlsx,
    )
    summary["elapsed_total_s"] = total_elapsed

    with out_csv.open("w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=["store", "platform", "title", "price", "currency", "in_stock", "url", "scraped_at"])
        w.writeheader()
        for r in sorted(all_rows, key=lambda x: x.price):
            w.writerow(asdict(r))

    out_json.write_text(
        json.dumps(
            {
                "summary": summary,
                "stores": store_stats,
                "items": [asdict(r) for r in sorted(all_rows, key=lambda x: (not x.in_stock, x.price))],
            },
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )

    print(f"\n[+] Tamamlandi ({total_elapsed}s): {len(all_rows)} urun | Medyan: {summary['median_price']} {currency}")
    print(f"    Excel : {out_xlsx}")
    print(f"    CSV   : {out_csv}")
    print(f"    JSON  : {out_json}")


if __name__ == "__main__":
    main()
