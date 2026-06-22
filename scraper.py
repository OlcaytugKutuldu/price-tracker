#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
price-tracker — E-ticaret fiyat & stok izleyici (demo).

scrapeme.live (legal WooCommerce scraping sandbox) üzerindeki tüm ürünleri çeker,
fiyatlarını kaydeder ve HER ÇALIŞTIRMADA bir önceki snapshot ile karşılaştırıp
FİYAT DEĞİŞİKLİKLERİNİ raporlar. Gerçek hayatta: rakip fiyat izleme, stok alarmı.

Kullanım:
    python scraper.py                 # tüm ürünleri çek + fiyat değişimlerini raporla
    python scraper.py --max-pages 3   # hızlı test
    python scraper.py --stock         # stok adedini de çek (detay sayfaları, yavaş)

Çıktılar:
    products.csv / products.xlsx   — güncel snapshot
    price_history.csv              — her çalıştırma (zaman damgalı) eklenir
    changes.csv                    — son çalıştırmadaki fiyat değişiklikleri
"""
import argparse
import csv
import os
import sys
import time
from datetime import datetime
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

BASE = "https://scrapeme.live/shop/"
session = requests.Session()
session.headers.update({"User-Agent": "Mozilla/5.0 (demo price-tracker; portfolio)"})


def get_soup(url, retries=3):
    for attempt in range(retries):
        try:
            r = session.get(url, timeout=20)
            r.raise_for_status()
            r.encoding = "utf-8"
            return BeautifulSoup(r.text, "html.parser")
        except requests.RequestException as e:
            if attempt == retries - 1:
                raise
            print(f"  ! {e} — tekrar ({attempt + 1}/{retries})", file=sys.stderr)
            time.sleep(2)


def parse_price(text):
    """'£63.00' → 63.00 (float). Sembol/boşlukları temizler."""
    cleaned = "".join(c for c in text if c.isdigit() or c == ".")
    try:
        return float(cleaned)
    except ValueError:
        return None


def product_id(li):
    for cls in li.get("class", []):
        if cls.startswith("post-"):
            return cls.replace("post-", "")
    return ""


def fetch_stock(url):
    try:
        soup = get_soup(url)
        el = soup.select_one("p.stock")
        return el.get_text(strip=True) if el else ""
    except Exception:
        return ""


def scrape(max_pages, with_stock):
    products = []
    page_url, page_no = BASE, 1
    while page_url:
        if max_pages and page_no > max_pages:
            break
        soup = get_soup(page_url)
        items = soup.select("li.product")
        for li in items:
            name_el = li.select_one("h2")
            price_el = li.select_one(".price")
            link_el = li.select_one("a.woocommerce-LoopProduct-link")
            img_el = li.select_one("img")
            url = link_el["href"] if link_el else ""
            products.append({
                "product_id": product_id(li),
                "name": name_el.get_text(strip=True) if name_el else "",
                "price_gbp": parse_price(price_el.get_text(strip=True)) if price_el else None,
                "stock": "",
                "product_url": url,
                "image_url": img_el.get("src", "") if img_el else "",
            })
        print(f"  Sayfa {page_no}: {len(items)} ürün (toplam {len(products)})")
        nxt = soup.select_one("a.next")
        page_url = nxt["href"] if nxt else None
        page_no += 1
        time.sleep(0.3)

    if with_stock:
        print(f"\n  Stok bilgisi çekiliyor ({len(products)} detay)...")
        for i, p in enumerate(products, 1):
            p["stock"] = fetch_stock(p["product_url"])
            if i % 25 == 0:
                print(f"    {i}/{len(products)}")
            time.sleep(0.2)
    return products


def load_previous(path):
    """Önceki products.csv'yi {product_id: price} olarak yükler."""
    prev = {}
    if not os.path.exists(path):
        return prev
    with open(path, encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            try:
                prev[row["product_id"]] = float(row["price_gbp"])
            except (ValueError, KeyError, TypeError):
                pass
    return prev


def detect_changes(products, prev):
    changes = []
    for p in products:
        old = prev.get(p["product_id"])
        new = p["price_gbp"]
        if old is not None and new is not None and old != new:
            changes.append({
                "product_id": p["product_id"], "name": p["name"],
                "old_price": old, "new_price": new,
                "diff": round(new - old, 2),
                "direction": "↑ zam" if new > old else "↓ indirim",
            })
    return changes


def write_csv(rows, path, fields):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=fields)
        w.writeheader()
        w.writerows(rows)


def write_xlsx(products, path):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    wb = Workbook(); ws = wb.active; ws.title = "Products"
    fields = list(products[0].keys())
    ws.append(fields)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="14B8A6")
    for p in products:
        ws.append([p[k] for k in fields])
    for i, k in enumerate(fields, 1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = \
            {"name": 22, "product_url": 45, "image_url": 50}.get(k, 14)
    ws.freeze_panes = "A2"; wb.save(path)


def append_history(products, path):
    ts = datetime.now().isoformat(timespec="seconds")
    new_file = not os.path.exists(path)
    with open(path, "a", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        if new_file:
            w.writerow(["timestamp", "product_id", "name", "price_gbp"])
        for p in products:
            w.writerow([ts, p["product_id"], p["name"], p["price_gbp"]])


def main():
    ap = argparse.ArgumentParser(description="E-ticaret fiyat & stok izleyici (demo)")
    ap.add_argument("--max-pages", type=int, default=None)
    ap.add_argument("--stock", action="store_true", help="Detay sayfalarından stok adedi (yavaş)")
    args = ap.parse_args()

    print("🛒 scrapeme.live fiyatları taranıyor...\n")
    prev = load_previous("products.csv")   # değişimi yakalamak için ÖNCE oku
    t0 = time.time()
    products = scrape(args.max_pages, args.stock)
    if not products:
        print("Ürün bulunamadı.", file=sys.stderr); sys.exit(1)
    print(f"\n  {len(products)} ürün ({time.time() - t0:.1f} sn)\n")

    fields = list(products[0].keys())
    write_csv(products, "products.csv", fields)
    write_xlsx(products, "products.xlsx")
    append_history(products, "price_history.csv")
    print(f"  ✔ products.csv / products.xlsx / price_history.csv")

    changes = detect_changes(products, prev)
    if prev:
        if changes:
            write_csv(changes, "changes.csv",
                      ["product_id", "name", "old_price", "new_price", "diff", "direction"])
            print(f"\n  💰 {len(changes)} fiyat değişikliği → changes.csv")
            for c in changes[:10]:
                print(f"    {c['direction']}  {c['name']}: {c['old_price']} → {c['new_price']} ({c['diff']:+})")
        else:
            print("\n  Fiyatlar bir önceki çalıştırmaya göre değişmedi.")
    else:
        print("\n  (İlk çalıştırma — sonraki çalıştırmada fiyat değişimleri raporlanacak.)")
    print("\n✅ Bitti.")


if __name__ == "__main__":
    main()
