from playwright.sync_api import sync_playwright
from pathlib import Path
import json
from datetime import datetime, timezone

STATIONS = {
    'Cairngorm Summit': 'https://meteo365.es/weather-stations/meteogate/0-20000-0-03065/',
    'Crianlarich': 'https://www.benmorewebcam.co.uk/weather/',
    'Kinlochewe': 'https://meteo365.es/weather-stations/meteogate/0-20000-0-99092/',
}

def main():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        for name, url in STATIONS.items():
            print(f'\n=== {name} | {datetime.now(timezone.utc).isoformat()} ===', flush=True)
            context = browser.new_context(locale='en-GB', timezone_id='Europe/London')
            page = context.new_page()
            feeds = []
            def response(r):
                if r.request.resource_type in ('xhr', 'fetch'):
                    # Log only host/path, not query strings or credentials.
                    from urllib.parse import urlsplit
                    u = urlsplit(r.url)
                    feeds.append({'endpoint': u.hostname + u.path, 'status': r.status, 'type': r.headers.get('content-type', '')})
            page.on('response', response)
            try:
                r = page.goto(url, wait_until='domcontentloaded', timeout=60000)
                print('HTTP:', r.status if r else 'unknown')
                page.wait_for_timeout(12000)
                for frame in page.frames:
                    try:
                        print('Visible page/frame text:')
                        print(frame.locator('body').inner_text(timeout=10000)[:18000])
                        for table in frame.locator('table').all()[:4]:
                            print('TABLE:', table.inner_text(timeout=5000)[:5000])
                    except Exception as e:
                        print('Frame unavailable:', type(e).__name__)
                print('Observed data endpoints:', json.dumps(feeds[:80], indent=2))
            except Exception as e:
                print('Capture failed:', type(e).__name__, str(e)[:300])
            finally:
                context.close()
        browser.close()
    print('\nDiagnostic complete. Values require manual validation; no production data written.')

if __name__ == '__main__':
    main()
