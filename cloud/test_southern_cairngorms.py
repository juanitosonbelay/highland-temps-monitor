"""Read-only MeteoGate diagnostic. Never writes production history."""
import json, math, hashlib
from pathlib import Path
from datetime import datetime, timezone
import requests

STATIONS = {'Balmoral':'0-20000-0-99145', 'Braemar No 2 Automat':'0-20000-0-99089', 'Cairnwell':'0-20000-0-03072'}
ROOT = Path(__file__).resolve().parent

def probe(name, sid):
    print('\nSTATION', name, sid, flush=True)
    r = requests.get('https://meteo365.es/weather-stations/proxy.php', params={'ep':'history','uid':'meteogate:'+sid,'days':30}, headers={'User-Agent':'Highland Temps Monitor diagnostic','Accept':'application/json'}, timeout=30)
    print('HTTP', r.status_code, 'URL', r.url, flush=True)
    r.raise_for_status()
    data = r.json()
    station = data.get('station', {})
    print('METADATA', json.dumps(station), flush=True)
    if station.get('source_station_id') != sid: raise ValueError('Station ID mismatch')
    raw = data.get('history')
    if not isinstance(raw,list) or not raw: raise ValueError('Empty or invalid history')
    now = datetime.now(timezone.utc)
    unique = {}
    for row in raw:
        t = datetime.fromisoformat(row['observation_time'].replace('Z','+00:00'))
        if t.tzinfo is None or t > now: raise ValueError('Invalid timestamp')
        for key in ('air_temperature','wind_speed','wind_direction','wind_gust','relative_humidity'):
            v = row.get(key)
            if v is not None and (isinstance(v,bool) or not isinstance(v,(int,float)) or not math.isfinite(v)): raise ValueError(f'Invalid {key}: {v!r}')
        if t in unique and unique[t] != row: raise ValueError('Conflicting duplicate')
        unique[t] = row
    times = sorted(unique)
    valid = [t for t in times if unique[t].get('air_temperature') is not None]
    print('ROWS',len(raw),'UNIQUE',len(times),'DUPLICATES',len(raw)-len(times),flush=True)
    print('FIELD COUNTS',json.dumps({k:sum(row.get(k) is not None for row in unique.values()) for k in ('air_temperature','wind_speed','wind_direction','wind_gust','relative_humidity')}),flush=True)
    print('FIRST',json.dumps(unique[times[0]]),'LAST',json.dumps(unique[times[-1]]),flush=True)
    if not valid: raise ValueError('No valid temperature')
    age=(now-valid[-1]).total_seconds()/3600
    print('LATEST VALID',json.dumps(unique[valid[-1]]),'AGE HOURS',round(age,2),flush=True)
    print('MEDIAN INTERVAL HOURS',__import__('statistics').median([(b-a).total_seconds()/3600 for a,b in zip(times,times[1:])]) if len(times)>1 else None,flush=True)
    out=ROOT/'southern_diagnostic_output'; out.mkdir(exist_ok=True)
    (out/f'{sid}.json').write_text(json.dumps(data,indent=2),encoding='utf-8')
    if age>8: raise ValueError('Latest valid temperature older than 8 hours (diagnostic threshold)')

def main():
    path=ROOT/'Temperature_Raw_Log_v1_9.csv'
    before=hashlib.sha256(path.read_bytes()).hexdigest()
    failed=[]
    for name,sid in STATIONS.items():
        try: probe(name,sid)
        except Exception as exc:
            failed.append(name); print('FAIL',name,repr(exc),flush=True)
    assert hashlib.sha256(path.read_bytes()).hexdigest()==before, 'Production CSV changed'
    print('Production CSV unchanged:',before,flush=True)
    if failed: raise SystemExit('Failed stations: '+', '.join(failed))
    print('PASS: all three diagnostic probes; no production writes or deployment')

if __name__=='__main__': main()
