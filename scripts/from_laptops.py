"""Build the public site's data.json and meta.json from the daily HUBX laptops list.

Usage: python3 from_laptops.py <hubx.csv> <site_dir> <usd_ils> <rate_date YYYY-MM-DD> "<updated YYYY-MM-DD HH:MM:SS>"
hubx.csv is the file the daily task makes for the private dashboard (read from the HUBX
"All Laptops" page); its price_x2 column is already the selling price in USD.
Only the selling price is written: the supplier price and the formula never reach this public repo.
"""
import csv
import json
import os
import sys


def main(src, site, rate, rate_date, updated):
    out = []
    with open(src, encoding='utf-8') as f:
        for r in csv.DictReader(f):
            try:
                qty, price = int(r['qty']), float(r['price_x2'])
            except (KeyError, ValueError):
                continue
            if qty <= 0 or price <= 0:
                continue
            out.append({'qty': qty, 'condition': r['condition'], 'category': r['category'] or 'All Laptops',
                        'brand': r['brand'], 'sku': r['sku'], 'description': r['description'],
                        'price': round(price, 2)})
    if len(out) < 800:
        sys.exit(f'only {len(out)} laptops - page format changed? nothing written')
    with open(os.path.join(site, 'data.json'), 'w', encoding='utf-8') as f:
        f.write('[\n' + ',\n'.join(json.dumps(x, ensure_ascii=False) for x in out) + '\n]\n')
    meta = {'updated': updated, 'count': len(out), 'usd_ils': float(rate), 'rate_date': rate_date}
    with open(os.path.join(site, 'meta.json'), 'w', encoding='utf-8') as f:
        json.dump(meta, f, ensure_ascii=False)
    print(f'rows={len(out)} updated={updated} rate={rate} ({rate_date})')


if __name__ == '__main__':
    main(*sys.argv[1:6])
