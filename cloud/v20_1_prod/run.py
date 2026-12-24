"""Stage V20 output without modifying the source history."""
import argparse, csv, json, logging, math, shutil
from pathlib import Path
from datetime import datetime, timezone, timedelta
from zoneinfo import ZoneInfo
import requests
import collector
from render import build
ROOT=Path(__file__).resolve().parent
UK=ZoneInfo('Europe/London')
LOG=logging.getLogger('v20')

def history(sid,days):
    r=requests.get('https://meteo365.es/weather-stations/proxy.php',params={'ep':'history','uid':'meteogate:'+sid,'days':days},headers={'User-Agent':'Highland Temps Monitor','Accept':'application/json'},timeout=30)
    r.raise_for_status(); d=r.json()
    if d.get('station',{}).get('source_station_id')!=sid or not isinstance(d.get('history'),list): raise ValueError('Wrong station or invalid history')
    return d['history']

def number(v):
    if v is None:return None
    if isinstance(v,bool) or not isinstance(v,(int,float)) or not math.isfinite(v):raise ValueError('Invalid numeric field')
    return v

def rows_for(raw,sid,loc,measure,elevation,cutoff=None):
    seen={}
    for r in raw:
        t=datetime.fromisoformat(r['observation_time'].replace('Z','+00:00'))
        if t.tzinfo is None or t>datetime.now(timezone.utc):raise ValueError('Invalid observation timestamp')
        if cutoff and t<=cutoff:continue
        temp=number(r.get('air_temperature')); speed=number(r.get('wind_speed')); gust=number(r.get('wind_gust')); deg=number(r.get('wind_direction')); rh=number(r.get('relative_humidity'))
        speed=round(speed/1.609344,1) if speed is not None else None; gust=round(gust/1.609344,1) if gust is not None else None
        direction=collector.COMPASS[int((deg%360+11.25)//22.5)%16] if deg is not None else None
        row=[t.astimezone(UK).strftime('%Y-%m-%d %H:%M:%S %Z'),loc,measure,temp,t.isoformat(),'OK' if temp is not None else 'Unavailable',f'https://meteo365.es/weather-stations/meteogate/{sid}/',f'Source observation; RH={rh}%' if rh is not None else 'Source observation',elevation,speed,direction,gust,collector.wind_label(speed,direction),'OK' if speed is not None else 'Unavailable']
        if t in seen and seen[t]!=row:raise ValueError('Conflicting observations')
        seen[t]=row
    return [seen[t] for t in sorted(seen)]

def fallback_row(now):
    html=collector.http_get(collector.URL_CAIRNGORM).text
    reading=collector.add_wind(collector.parse_cairngorm(html),html,'cairngorm')
    if reading.temperature_c is None or not -50 <= reading.temperature_c <= 45:
        raise ValueError('Summit temperature missing or implausible')
    t=datetime.now(timezone.utc).replace(microsecond=0)
    return [t.astimezone(UK).strftime('%Y-%m-%d %H:%M:%S %Z'), 'Cairngorm Mountain','Base Station Temperature',reading.temperature_c,'','OK',collector.URL_CAIRNGORM,'Summit Weather Conditions; retrieval time only; observation timestamp unverified',1240,reading.wind_speed,reading.wind_direction,reading.wind_gust,collector.wind_label(reading.wind_speed,reading.wind_direction),reading.wind_status]

def main():
    parser=argparse.ArgumentParser()
    parser.add_argument("--require-cairngorm", action="store_true")
    parser.add_argument("--require-southern", action="store_true")
    parser.add_argument("--cairngorm-fallback", action="store_true")
    args=parser.parse_args()
    logging.basicConfig(level=logging.INFO)
    src=ROOT.parent/collector.NEW_CSV; out=ROOT/collector.NEW_CSV
    shutil.copyfile(src,out)
    with src.open(encoding='utf-8-sig',newline='') as f: before=list(csv.reader(f))
    old=[r for r in before[1:] if r[1]=='Cairngorm Mountain']
    def stamp(r):return datetime.strptime(r[0].removesuffix(' GMT').removesuffix(' BST'),'%Y-%m-%d %H:%M:%S').replace(tzinfo=timezone.utc if not r[0].endswith(' BST') else timezone(__import__('datetime').timedelta(hours=1)))
    cutoff=max(map(stamp,old))
    kin=rows_for(history('0-20000-0-99092',30),'0-20000-0-99092','Kinlochewe','Air Temperature',25)
    try:
        raw_cg=history('0-20000-0-03065',7)
    except Exception:
        if not args.cairngorm_fallback: raise
        LOG.exception('Cairngorm primary request failed')
        raw_cg=[]
    print('Cairngorm historical cutoff:',cutoff.isoformat())
    print('Cairngorm feed count:',len(raw_cg))
    for item in sorted(raw_cg,key=lambda r:r['observation_time'])[-12:]:
        t=datetime.fromisoformat(item['observation_time'].replace('Z','+00:00'))
        print('Cairngorm candidate:',t.isoformat(),item.get('air_temperature'), 'older than history' if t<=cutoff else 'eligible by time')
    candidates=rows_for(raw_cg,'0-20000-0-03065','Cairngorm Mountain','Base Station Temperature',1240,None if args.cairngorm_fallback else cutoff)
    def slot(t):
        t=t.astimezone(timezone.utc)
        return t.replace(hour=t.hour//4*4,minute=0,second=0,microsecond=0)
    if args.cairngorm_fallback:
        primary_old=[stamp(r) for r in old if r[5]=='OK' and 'meteo365.es/' in r[6]]
        if primary_old:
            candidates=[r for r in candidates if datetime.fromisoformat(r[4])>min(primary_old)]
    occupied={slot(stamp(r)) for r in old if r[5]=='OK' and 'meteo365.es/' in r[6]}
    by_slot={}
    for row in candidates:
        key=slot(datetime.fromisoformat(row[4]))
        if row[3] is not None and key not in occupied:
            by_slot[key]=row
    cg=[by_slot[k] for k in sorted(by_slot)]
    if args.cairngorm_fallback:
        now=datetime.now(timezone.utc)
        valid=[datetime.fromisoformat(r[4]) for r in candidates if r[3] is not None]
        latest=max(valid,default=None)
        print('Cairngorm primary latest:',latest)
        if latest is None or now-latest>timedelta(hours=4):
            already=any(r[5]=='OK' and 'cairngormmountain.co.uk' in r[6] and slot(stamp(r))==slot(now) for r in old)
            if not already:
                try:
                    row=fallback_row(now)
                    cg.append(row)
                    print('Cairngorm fallback selected:',row)
                except Exception:
                    LOG.exception('Cairngorm fallback failed; no fabricated observation')
        else:
            print('Cairngorm primary fresh; fallback not needed')
    print('Cairngorm selected:',[(r[4],r[3]) for r in cg], 'occupied source slots:',len(occupied))
    if not kin or not any(r[3] is not None for r in kin):raise RuntimeError('Kinlochewe history empty')
    if args.require_cairngorm and not any(r[3] is not None for r in cg) and not any(r[5]=="OK" and "meteo365.es/" in r[6] for r in old):
        raise RuntimeError("No valid new-source Cairngorm observation yet; live history unchanged")
    southern=[]
    for sid,loc,elev in [('0-20000-0-99145','Balmoral',283),('0-20000-0-99089','Braemar',327),('0-20000-0-03072','Cairnwell',924)]:
        seed=json.loads((ROOT/'backfill'/f'{sid}.json').read_text())
        if seed['station']['source_station_id']!=sid: raise ValueError('Wrong seed station')
        initial=rows_for(seed['history'],sid,loc,'Air Temperature',elev)
        try:
            fresh=rows_for(history(sid,30),sid,loc,'Air Temperature',elev)
            if not any(r[3] is not None for r in fresh): raise ValueError('No valid temperatures')
        except Exception:
            LOG.exception('Southern station fetch failed: %s',loc)
            if args.require_southern: raise
            fresh=[]
        southern.extend(initial+fresh)
        print(loc,'seed:',len(initial),'feed:',len(fresh))
    readings=collector.collect_all(LOG)
    expected={(l,m) for _,l,m,_ in collector.BASE_ITEMS if l!='Cairngorm Mountain'}
    if len(readings)!=9 or {(r.location,r.measurement) for r in readings}!=expected:raise RuntimeError('Unexpected legacy station set')
    if not any(r.temperature_c is not None and r.status=='OK' for r in readings):raise RuntimeError('All legacy readings failed')
    collector.append_csv(ROOT,readings,collector.local_now(),LOG)
    collector.append_rows(out,kin+cg+southern,LOG)
    size=out.stat().st_size;collector.append_rows(out,kin+cg+southern,LOG);assert out.stat().st_size==size,'Duplicate append'
    with out.open(encoding='utf-8-sig',newline='') as f: after=list(csv.reader(f))
    assert after[:len(before)]==before,'Historical rows changed'
    html,n=build(out);(ROOT/'index.html').write_text(html,encoding='utf-8')
    print('PASS: original rows preserved:',len(before)-1,'Kinlochewe observations:',len(kin),'new Cairngorm four-hour observations:',len(cg),'rendered:',n)
    print('Kinlochewe range:',kin[0][0],kin[-1][0]);print('Cairngorm latest eligible:',cg[-1] if cg else 'No new four-hour observation yet')
    print('Staged output ready; source CSV unchanged')
if __name__=='__main__':main()
