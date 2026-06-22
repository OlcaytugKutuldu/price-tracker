# 🛒 E-commerce Price & Stock Tracker — Web Scraping Demo

A Python scraper that monitors an online store, exports all products to **CSV/Excel**,
and — on every run — **detects price changes** against the previous snapshot.
Target: [scrapeme.live](https://scrapeme.live/shop/) (a public WooCommerce scraping sandbox, 755 products).

> Real-world use: competitor price monitoring, stock alerts, repricing data feeds.

![Sample output](screenshot.png)

## ✨ Features
- Crawls **all product pages** (handles pagination).
- Extracts: `product_id`, `name`, `price`, `stock` (optional), `product URL`, `image URL`.
- **Price-change detection:** compares each run to the last snapshot and writes a
  `changes.csv` listing every price increase/decrease with the difference.
- **History log:** appends a timestamped row per product to `price_history.csv`
  (so you can chart price over time).
- Retry + timeout handling, polite rate-limiting.
- Outputs CSV (Excel-friendly) and a styled `.xlsx`.

## 🚀 Usage
```bash
pip install -r requirements.txt

python scraper.py                 # scrape all + report price changes vs last run
python scraper.py --max-pages 3   # quick test
python scraper.py --stock         # also fetch stock level per product (slower)
```
Schedule it (cron / Task Scheduler) to run daily → you get an automatic price-change report.

## 📊 Sample change report (`changes.csv`)
| name | old_price | new_price | diff | direction |
|------|-----------|-----------|------|-----------|
| Bulbasaur | 999.00 | 63.00 | -936.00 | ↓ drop |
| Ivysaur | 1.00 | 87.00 | +86.00 | ↑ rise |

**755 products scraped per run.**

## 🛠️ What I can build for you
- Monitor competitor / supplier prices and **alert on changes** (email, Telegram, Sheet).
- Daily/weekly scheduled scrapers that keep a live dataset.
- Stock availability tracking & low-stock alerts.
- Export to Excel, Google Sheets, database, or API.
- Works on Cloudflare / login-protected stores.

📩 Send me your target store — I'll send a free sample of the first ~20 products.

---
*Target site (scrapeme.live) is a public scraping sandbox. Always respect each site's Terms of Service and robots.txt.*
