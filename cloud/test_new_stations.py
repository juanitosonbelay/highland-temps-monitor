"""Read-only diagnostic: inspect public weather responses and replay GETs."""
import json
from datetime import datetime, timezone
from urllib.parse import urlsplit, parse_qsl
from urllib.request import Request, urlopen
from playwright.sync_api import sync_playwright

STATIONS = {'Cairngorm Summit': '0-20000-0-03065', 'Kinlochewe': '0-20000-0-99092'}
PATHS = {'/api/station-latest.php', '/weather-stations/proxy.php'}

def sample(value, depth=0):
    if depth > 8: return '<nested>'
    if isinstance(value, dict):
        return {k: sample(v, depth+1) for k,v in value.items() if not any(s in k.lower() for s in ('token','secret','password','cookie','authorization','apikey','api_key'))}
    if isinstance(value, list):
        return {'count': len(value), 'first': [sample(v, depth+1) for v in value[:3]], 'last': [sample(v, depth+1) for v in value[-1:]]}
    return value[:300] if isinstance(value,str) else value

def show(data):
    print(json.dumps(sample(data), ensure_ascii=False, default=str)[:16000])

def main():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        for name, sid in STATIONS.items():
            print(f'\n=== {name} {sid} | {datetime.now(timezone.utc).isoformat()} ===')
            url = f'https://meteo365.es/weather-stations/meteogate/{sid}/'
            context = browser.new_context(locale='en-GB', timezone_id='Europe/London')
            page = context.new_page()
            responses = []
            def capture(r):
                u = urlsplit(r.url)
                if u.hostname == 'meteo365.es' and u.path in PATHS:
                    responses.append(r)
            page.on('response', capture)
            try:
                page.goto(url, wait_until='domcontentloaded', timeout=60000)
                page.wait_for_timeout(8000)
                print('OVERVIEW:', page.locator('body').inner_text()[:2200])
                for tab in ('Recent', 'History'):
                    try:
                        page.get_by_text(tab, exact=True).first.click(timeout=5000)
                        page.wait_for_timeout(5000)
                        print(tab.upper(), page.locator('body').inner_text()[:7000])
                        for table in page.locator('table').all()[:3]:
                            print('TABLE:', table.inner_text()[:7000])
                    except Exception as e:
                        print(tab, 'unavailable:', type(e).__name__)
                seen = set()
                for r in responses:
                    if r.url in seen: continue
                    seen.add(r.url)
                    u = urlsplit(r.url)
                    params = parse_qsl(u.query, keep_blank_values=True)
                    sensitive = any(any(s in k.lower() for s in ('token','key','secret','auth','signature','session','password')) for k,v in params)
                    print('\nFEED:', u.path, 'HTTP', r.status, 'method', r.request.method, 'query keys', [k for k,v in params], 'target ID in URL:', sid in r.url)
                    try: show(r.json())
                    except Exception as e: print('JSON unavailable:', type(e).__name__)
                    if r.request.method != 'GET' or sensitive: continue
                    try:
                        req = Request(r.url, headers={'User-Agent':'Highland Temps Monitor diagnostic', 'Accept':'application/json'})
                        with urlopen(req, timeout=15) as direct:
                            raw = direct.read(5_000_001)
                            if len(raw)>5_000_000: raise ValueError('Response too large')
                            print('DIRECT HTTP:', direct.status)
                            show(json.loads(raw))
                    except Exception as e: print('DIRECT failed:', type(e).__name__)
                print('Unique candidate feeds:', len(seen))
            except Exception as e: print('Station failed:', type(e).__name__)
            finally: context.close()
        browser.close()
    print('Diagnostic only: no CSV or website changes. Validate station identity, units and timestamps before use.')

if __name__ == '__main__': main()
