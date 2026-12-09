"""Read-only V20 feed validation; no production writes."""
import json, csv, math
from pathlib import Path
from datetime import datetime, timezone
from urllib.parse import urlsplit, parse_qs, urlencode
from urllib.request import urlopen, Request
from playwright.sync_api import sync_playwright

STATIONS = {'Cairngorm Summit':'0-20000-0-03065','Kinlochewe':'0-20000-0-99092'}

def fetch(url):
    with urlopen(Request(url, headers={'User-Agent':'Highland Temps Monitor diagnostic','Accept':'application/json'}), timeout=30) as r:
        return json.load(r)

def main():
    with sync_playwright() as p:
        browser=p.chromium.launch(headless=True)
        for name,sid in STATIONS.items():
            page=browser.new_page(locale='en-GB',timezone_id='Europe/London')
            urls=set()
            def capture(r):
                u=urlsplit(r.url)
                if u.hostname=='meteo365.es' and u.path in ('/api/station-latest.php','/weather-stations/proxy.php') and sid in r.url and r.request.method=='GET':
                    if set(parse_qs(u.query)) <= {'uid','ep','days','resolution','months'}: urls.add(r.url)
            page.on('response',capture)
            page.goto(f'https://meteo365.es/weather-stations/meteogate/{sid}/',wait_until='domcontentloaded',timeout=60000)
            page.wait_for_timeout(8000)
            for tab in ('Recent','History'):
                page.get_by_text(tab,exact=True).first.click(timeout=10000)
                page.wait_for_timeout(5000)
            histories=[]
            for url in sorted(urls):
                data=fetch(url)
                print(name,'DIRECT URL',url,flush=True)
                if not isinstance(data,dict): continue
                if isinstance(data.get('history'),list):
                    assert data.get('station',{}).get('source_station_id')==sid, 'Wrong station'
                    if data.get('days')==30: histories.append(data['history'])
                elif '/api/station-latest.php' in url:
                    print('LATEST',json.dumps(data),flush=True)
            if not histories: raise RuntimeError(f'{name}: no 30-day history')
            history=max(histories,key=len)
            unique={}
            for row in history:
                stamp=datetime.fromisoformat(row['observation_time'].replace('Z','+00:00'))
                assert stamp.tzinfo is not None and stamp<=datetime.now(timezone.utc), 'Invalid observation time'
                temp=row.get('air_temperature')
                if temp is not None and (not isinstance(temp,(int,float)) or not math.isfinite(temp)): raise ValueError('Invalid temperature')
                if stamp in unique and unique[stamp]!=row: raise ValueError('Conflicting duplicate')
                unique[stamp]=row
            rows=[unique[t] for t in sorted(unique)]
            assert rows and any(r.get('air_temperature') is not None for r in rows)
            print(name,'history rows',len(history),'unique',len(rows),'valid temperatures',sum(r.get('air_temperature') is not None for r in rows),flush=True)
            print('FIRST',json.dumps(rows[0]),'LAST',json.dumps(rows[-1]),flush=True)
            if name=='Kinlochewe':
                for row in rows: print('KINLOCHEWE_BACKFILL',json.dumps(row,separators=(',',':')),flush=True)
            page.close()
        browser.close()
    path=Path(__file__).resolve().parent/'Temperature_Raw_Log_v1_9.csv'
    with path.open(encoding='utf-8-sig',newline='') as f:
        reader=csv.DictReader(f); rows=list(reader)
        assert {'Collected At (UK)','Location','Measurement','Temperature (°C)'}<=set(reader.fieldnames or [])
    print('Existing CSV read-only check:',len(rows),'rows; last row:',rows[-1]['Collected At (UK)'])
    print('PASS: diagnostic only; no production writes or deployment')

if __name__=='__main__': main()
