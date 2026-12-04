"""Diagnostic: open the price-list page and record what it shows (no secrets printed)."""
import json, os, sys
from urllib.parse import urlsplit
from playwright.sync_api import sync_playwright

out = sys.argv[1]
os.makedirs(out, exist_ok=True)
url = json.loads(os.environ['PRICING'])['url']
log = []
with sync_playwright() as p:
    b = p.chromium.launch()
    ctx = b.new_context(accept_downloads=True, viewport={'width': 1400, 'height': 900},
                        user_agent=('Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 '
                                    '(KHTML, like Gecko) Chrome/131.0 Safari/537.36'))
    page = ctx.new_page()
    page.on('response', lambda r: log.append(f'{r.status} {urlsplit(r.url).netloc}{urlsplit(r.url).path}'))
    page.on('download', lambda d: log.append(f'DOWNLOAD {d.suggested_filename}'))
    page.goto(url, wait_until='domcontentloaded', timeout=120_000)
    page.wait_for_timeout(45_000)
    u = urlsplit(page.url)
    info = {'final': u.netloc + u.path, 'title': page.title(),
            'text': page.inner_text('body')[:3000],
            'clickables': page.eval_on_selector_all('button,a,[role=button]',
                "els => els.map(e => (e.innerText||e.getAttribute('aria-label')||'').trim()).filter(t => t).slice(0,150)")}
    page.screenshot(path=f'{out}/page.png', full_page=True)
    json.dump(info, open(f'{out}/info.json', 'w'), ensure_ascii=False, indent=1)
    open(f'{out}/responses.txt', 'w').write('\n'.join(log))
    b.close()
print(json.dumps(info, ensure_ascii=False, indent=1)); print("\n".join(sorted(set(log))))
