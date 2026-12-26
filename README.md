# E-Commerce Competitor Price & Stock Tracker

Fast, parallel Python competitor price & stock monitoring engine that extracts live product data across multiple online stores and generates **executive-ready Excel (`.xlsx`)**, **CSV**, and **JSON** market reports.

![Python](https://img.shields.io/badge/Python-3.10+-3776AB?style=flat-square&logo=python&logoColor=white)
![Output](https://img.shields.io/badge/Output-Excel%20%7C%20CSV%20%7C%20JSON-10B981?style=flat-square)
![Platforms](https://img.shields.io/badge/Platforms-Shopify%20%7C%20WooCommerce%20%7C%20Ticimax%20%7C%20IdeaSoft%20%7C%20T--Soft-6366F1?style=flat-square)

---

## Key Features

- **Parallel Multi-Store Engine:** Scans multiple competitor stores concurrently (`ThreadPoolExecutor`) instead of sequentially.
- **Multi-Platform Parser:** Built-in extractors for **Shopify**, **WooCommerce**, **Ticimax**, **IdeaSoft**, **T-Soft**, plus **JSON-LD (`schema.org/Product`)** fallback.
- **Executive Excel Output (`.xlsx`):**
  - **Sheet 1 (`Ozet_Analiz`):** Market Min, Median, Mean, Max KPIs + per-store breakdown and response times.
  - **Sheet 2 (`Tum_Urunler`):** Sortable, auto-filtered catalog with `% Gap vs. Market Median`, color-coded price positioning (`Competitive` / `Market Band` / `Above Market`), stock badges, and clickable product URLs.
- **Interactive Portfolio Showcase (`index.html`):** Standalone static dashboard ready for **GitHub Pages** hosting.

---

## Quick Start

```bash
pip install -r requirements.txt
python rakip_fiyat_demo.py --config oto_yedek_parca_config.json --out-prefix oto_yedek_parca_rakip_fiyat
```

### Generated Files
- `oto_yedek_parca_rakip_fiyat.xlsx` — Styled multi-sheet Excel report
- `oto_yedek_parca_rakip_fiyat.csv` — Clean UTF-8-SIG CSV
- `demo_data.json` — Structured JSON payload

---

## Custom Automation & Desktop Apps

Need a custom **1-click Windows `.exe` price tracker**, **weekly automated competitor Excel report**, or **Shopify/WooCommerce catalog extractor** tailored to your store?

- **Live Interactive Demo:** https://pfcls.github.io/ecommerce-price-tracker/
- **Contact:** mhmetemin5412@gmail.com
- **Repository:** https://github.com/PfcLS/ecommerce-price-tracker
