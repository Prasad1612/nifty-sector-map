#!/usr/bin/env python3
"""
build_site.py - nifty_map.py + price charts (Yahoo Finance via yfinance).

Output folder:
  site/index.html        sector map with a 1Y and a 1D (1-min) mini line beside every stock
  site/data/SYMBOL.js    full candles, loaded only when you click that stock

Run:  pip install -r requirements.txt
      python build_site.py                  (all indexes)
      python build_site.py --only "Nifty 50"   (quick test)
"""
import argparse, json, os, re, shutil, sys, time
from datetime import datetime, timedelta, timezone

import pandas as pd
import yfinance as yf

import nifty_map as nm

IST = timezone(timedelta(hours=5, minutes=30))
CHUNK = 50          # symbols per Yahoo request batch
PAUSE = 1           # seconds between batches
THREADS = True      # yfinance picks: 1 thread per CPU core in 1.9.0; use a number (e.g. 8) to force more
FEW = 0.05          # this share or less missing = one quick retry, no long waits
MIN_OK = 0.80       # below this share of stocks, fail and keep yesterday's page online
CHART_LIB = "https://unpkg.com/lightweight-charts@5.2.0/dist/lightweight-charts.standalone.production.js"


# ---------- download ----------
def download(symbols, period, interval):
    """returns {symbol: DataFrame[Open,High,Low,Close,Volume]}; retries the missing ones"""
    out, todo = {}, list(symbols)
    for attempt in range(3):
        if not todo:
            break
        if attempt:
            few = len(todo) <= FEW * len(symbols)
            if few and attempt > 1:
                break       # still missing after a retry: probably not on Yahoo
            wait = 5 if few else 60 * attempt
            print(f"  retry {attempt}: {len(todo)} symbols, waiting {wait}s")
            time.sleep(wait)
        for i in range(0, len(todo), CHUNK):
            part = todo[i:i + CHUNK]
            try:
                df = yf.download([s + ".NS" for s in part], period=period, interval=interval,
                                 group_by="ticker", auto_adjust=False, threads=THREADS, progress=False)
            except Exception as e:
                print(f"  batch failed: {e}")
                df = None
            if df is not None and not df.empty:
                for s in part:
                    t = s + ".NS"
                    if t in df.columns.get_level_values(0):
                        d = df[t][["Open", "High", "Low", "Close", "Volume"]].dropna(subset=["Open", "High", "Low", "Close"])
                        if len(d):
                            out[s] = d
            time.sleep(PAUSE)
        todo = [s for s in todo if s not in out]
        print(f"  {interval}: {len(out)}/{len(symbols)} done")
    return out


# ---------- convert ----------
def file_key(sym):
    return re.sub(r"[^A-Za-z0-9-]", "_", sym)       # same rule is used in the page JS


def ist_index(df):
    ix = pd.DatetimeIndex(df.index)
    return ix.tz_convert(IST) if ix.tz is not None else ix


def candles(df, intraday):
    rows = []
    for t, r in zip(ist_index(df), df.itertuples(index=False)):
        # the chart library shows timestamps as UTC, so pass IST clock time as if it were UTC
        key = int(t.replace(tzinfo=timezone.utc).timestamp()) if intraday else t.strftime("%Y-%m-%d")
        vol = 0 if pd.isna(r.Volume) else int(r.Volume)
        rows.append([key, round(float(r.Open), 2), round(float(r.High), 2),
                     round(float(r.Low), 2), round(float(r.Close), 2), vol])
    return rows


def thin(values, n=40):
    """pick about n points (always first and last) for the mini line"""
    if len(values) <= n:
        picked = values
    else:
        picked = [values[round(i * (len(values) - 1) / (n - 1))] for i in range(n)]
    return [round(float(v), 2) for v in picked]


def summarise(daily, minute):
    """mini-line points and % change for one stock"""
    s = {}
    if daily is not None and len(daily) > 1:
        c = list(daily["Close"])
        s["y"] = thin(c)
        s["yc"] = round((c[-1] / c[0] - 1) * 100, 2)
    if minute is not None and len(minute) > 1:
        c = list(minute["Close"])
        day = ist_index(minute)[-1].date()
        prev = None
        if daily is not None:
            older = [v for t, v in zip(ist_index(daily), daily["Close"]) if t.date() < day]
            prev = older[-1] if older else None
        s["d"] = thin(c)
        s["dc"] = round((c[-1] / (prev or c[0]) - 1) * 100, 2)   # vs previous close
    return s


# ---------- page additions ----------
EXTRA_CSS = r'''
.sp2{display:flex;gap:6px;flex:none;margin:0 8px;cursor:pointer}
.sp2 div{width:64px;text-align:center}
.sp2 svg{display:block;width:100%;height:22px}
.sp2 small{display:block;font-size:10.5px;line-height:1.2;color:var(--mute);font-weight:600}
.up{--t:#16a34a}.dn{--t:#e5484d}
.sp2 polyline{fill:none;stroke:var(--t,var(--mute));stroke-width:1.5;vector-effect:non-scaling-stroke}
.sp2 small i{font-style:normal;color:var(--t,var(--mute))}
.stock,.card:not([class*=lv]) .t b{cursor:pointer}
@media(max-width:599px){.sp2{gap:4px;margin:0 5px}.sp2 div{width:50px}.stock{position:relative}.sb{position:absolute;left:12px;top:calc(50% + 12px);width:56px;height:3px;margin:0}.stock .w{min-width:46px}.card{gap:6px}}
dialog{width:min(1100px,96vw);max-height:94vh;padding:14px;border:1px solid var(--line);border-radius:14px;background:var(--surface);color:var(--ink)}
dialog::backdrop{background:rgba(0,0,0,.6)}
.dh{display:flex;align-items:center;justify-content:space-between;gap:10px}
.dh b{font-size:18px}
.dc h3{font-size:13px;color:var(--mute);margin:12px 0 4px}
.ch{height:min(36vh,340px);min-height:220px}
/* Stock view: count, Weight, 1Y, 1D in one row */
.sortbar{position:sticky;top:env(safe-area-inset-top,0px);z-index:4;display:flex;align-items:center;gap:6px;background:var(--bg);padding:8px 0}
.sortbar b{color:var(--c4);font-size:13.5px;white-space:nowrap;margin-right:2px}
.sortbar button{flex:1;border:1px solid var(--line);background:var(--surface);color:var(--ink);font:inherit;font-size:13px;font-weight:600;padding:9px 4px;border-radius:10px;white-space:nowrap;cursor:pointer}
.sortbar button[aria-pressed=true]{border-color:var(--c4);background:color-mix(in srgb,var(--c4) 22%,transparent)}
.sortbar span{margin-left:5px;color:var(--mute)}
.sortbar button[aria-pressed=true] span{color:var(--c4)}
body.stk .row2{display:none}
main.stocks{display:block}
.cards .card{margin-bottom:8px}
/* Bars unticked: hide the tiny bars on level rows and stock rows */
body.nobar .bar,body.nobar .sb{display:none}
/* theme-coloured tick boxes (no white box) */
.tgl input{appearance:none;-webkit-appearance:none;display:grid;place-content:center;flex:none;border:1.5px solid var(--mute);border-radius:5px;background:transparent;cursor:pointer}
.tgl input:checked{border-color:var(--c0);background:color-mix(in srgb,var(--c0) 22%,transparent)}
.tgl input:checked::after{content:"";width:4px;height:8px;margin-top:-2px;border:solid var(--c0);border-width:0 2px 2px 0;transform:rotate(45deg)}
.tgl input:focus{outline:none}.tgl input:focus-visible{outline:2px solid var(--c0);outline-offset:2px}
/* mobile: shorter sort buttons */
@media(max-width:899px){.sortbar button{padding-top:4px;padding-bottom:4px}}
@media(max-width:899px){body.stk header{position:static}}
@media(min-width:900px){.sortbar{padding:10px 0 14px}.sortbar b{margin-right:12px}.sortbar button{flex:none;min-width:110px}
 .cards{display:grid;grid-template-columns:repeat(auto-fill,minmax(390px,1fr));gap:16px;align-items:start}.cards .card{margin:0}}
'''

EXTRA_HTML = r'''
<dialog id="dlg" aria-labelledby="dt">
 <div class="dh"><b id="dt"></b><button class="thm" id="dx">Close</button></div>
 <div class="dc"><h3>1 year · daily candles</h3><div class="ch" id="cy"></div></div>
 <div class="dc"><h3 id="dd">Latest session · 1-minute candles</h3><div class="ch" id="cd"></div></div>
</dialog>
'''

EXTRA_JS = r'''
const SPARK=/*SPARK*/;
const ASOF="/*ASOF*/";
function mini(label,pts,chg){
  const d=document.createElement('div');
  if(!pts){d.innerHTML=`<small>${label} –</small>`;return d}
  const lo=Math.min(...pts),r=Math.max(...pts)-lo||1;
  const line=pts.map((v,i)=>`${(i/(pts.length-1)*100).toFixed(1)},${(20-(v-lo)/r*18).toFixed(1)}`).join(' ');
  d.className=chg>=0?'up':'dn';
  d.innerHTML=`<svg viewBox="0 0 100 22" preserveAspectRatio="none"><polyline points="${line}"/></svg><small>${label} <i>${chg>0?'+':''}${chg.toFixed(1)}%</i></small>`;
  return d;
}
function sparks(sym){
  const s=SPARK[sym]||{},w=document.createElement('div');w.className='sp2';
  w.append(mini('1Y',s.y,s.yc),mini('1D',s.d,s.dc));
  w.onclick=e=>{e.stopPropagation();openChart(sym)};
  return w;
}
function decorate(){
  document.querySelectorAll('#main .stock:not([data-sp])').forEach(el=>{
    el.dataset.sp=1;const sym=el.firstChild.textContent;
    el.insertBefore(sparks(sym),el.querySelector('.sb'));
    el.onclick=()=>openChart(sym);
  });
  document.querySelectorAll('#main .card:not([class*=lv]):not([data-sp])').forEach(el=>{
    el.dataset.sp=1;const b=el.querySelector('.t b'),sym=b.textContent;
    el.insertBefore(sparks(sym),el.querySelector(':scope > .w'));
    b.onclick=e=>{e.stopPropagation();openChart(sym)};
  });
}
/* Bars on/off: tiny weight bar on level rows and beside each stock (remembers choice) */
let barsOn=true;try{barsOn=localStorage.getItem('bars')!=='0'}catch(e){}
const bart=document.createElement('label');bart.className='tgl bart';bart.innerHTML='<input type="checkbox"> Bars';
bart.firstChild.checked=barsOn;document.body.classList.toggle('nobar',!barsOn);
bart.firstChild.onchange=e=>{
  barsOn=e.target.checked;document.body.classList.toggle('nobar',!barsOn);
  try{localStorage.setItem('bars',barsOn?'1':'0')}catch(x){}
};
$('.hlrow').append(bart);
/* Stock view: sort by weight, 1Y return or 1D return */
const SORTS=[['yc','1Y'],['dc','1D'],['w','Weight']];
let sortKey='w',sortDown=true;
try{const [k,d]=(localStorage.getItem('sort')||'').split(':');if(SORTS.some(x=>x[0]===k)){sortKey=k;sortDown=d!=='up'}}catch(e){}
renderTop=function(){
  const m=$('#main');m.innerHTML='';m.className='stocks';
  const val=s=>sortKey==='w'?s.w:(SPARK[s.n]||{})[sortKey];
  const list=flat.slice().sort((a,b)=>{
    const x=val(a),y=val(b);
    if(x==null||y==null)return (x==null)-(y==null)||b.w-a.w;   // no price data: always last
    return (sortDown?y-x:x-y)||b.w-a.w;
  });
  const bar=document.createElement('div');bar.className='sortbar';
  SORTS.forEach(([k,label])=>{
    const on=k===sortKey,b=document.createElement('button');
    b.setAttribute('aria-pressed',on);
    b.setAttribute('aria-label','Sort by '+label+(k==='w'?'':' return')+(on?(sortDown?', high to low':', low to high'):''));
    b.innerHTML=`${label}<span>${ico(on?(sortDown?'down':'up'):'sort')}</span>`;
    b.onclick=()=>{
      sortDown=k===sortKey?!sortDown:true;sortKey=k;
      try{localStorage.setItem('sort',k+':'+(sortDown?'down':'up'))}catch(e){}
      renderTop();
      if(m.getBoundingClientRect().top<0)m.scrollIntoView();
    };
    bar.append(b);
  });
  const total=document.createElement('b');total.textContent=list.length+' stocks';bar.prepend(total);
  const c=document.createElement('div');c.className='count';
  c.textContent='Sorted by '+SORTS.find(x=>x[0]===sortKey)[1].replace('Weight','weight')+(sortKey==='w'?'':' return')+', '+(sortDown?'high to low':'low to high')+' · tap one to find it in its sector';
  const g=document.createElement('div');g.className='cards';
  list.forEach((s,i)=>g.append(stockCard(s,i,true)));
  m.append(bar,c,g);
};
const baseRender=render;
render=function(){
  baseRender();
  document.body.classList.toggle('stk',lvl===4&&!$('#q').value.trim());
};
$('#coll').onclick=()=>render();

new MutationObserver(decorate).observe(document.querySelector('#main'),{childList:true,subtree:true});

const OHLC={};let charts=[],wanted=null;
window.__ohlc=(sym,data)=>{OHLC[sym]=data};
function openChart(sym){
  wanted=sym;clearCharts();
  $('#dt').textContent=sym;$('#dd').textContent='Latest session · 1-minute candles · updated '+ASOF;
  if(!$('#dlg').open)$('#dlg').showModal();
  if(OHLC[sym])return draw(sym);
  $('#cy').textContent=$('#cd').textContent='Loading…';
  const sc=document.createElement('script');
  sc.src='data/'+sym.replace(/[^A-Za-z0-9-]/g,'_')+'.js?v='+encodeURIComponent(ASOF);
  sc.onload=()=>{sc.remove();if(wanted===sym)draw(sym)};
  sc.onerror=()=>{sc.remove();if(wanted===sym)$('#cy').textContent=$('#cd').textContent='No price data for '+sym};
  document.head.append(sc);
}
function clearCharts(){charts.forEach(c=>c.remove());charts=[];$('#cy').textContent=$('#cd').textContent=''}
function draw(sym){
  clearCharts();
  draw1($('#cy'),OHLC[sym].y,false);draw1($('#cd'),OHLC[sym].d,true);
}
function draw1(box,rows,intraday){
  if(!rows.length){box.textContent='No data';return}
  const L=window.LightweightCharts;
  if(!L){box.textContent='Chart library could not load. Check the internet connection.';return}
  const css=getComputedStyle(document.documentElement),v=n=>css.getPropertyValue(n).trim();
  const ch=L.createChart(box,{autoSize:true,
    layout:{background:{color:v('--surface')},textColor:v('--mute')},
    grid:{vertLines:{color:v('--line')},horzLines:{color:v('--line')}},
    timeScale:{timeVisible:intraday,secondsVisible:false,minBarSpacing:0.1}});
  const cs=ch.addSeries(L.CandlestickSeries,{upColor:'#16a34a',downColor:'#e5484d',wickUpColor:'#16a34a',wickDownColor:'#e5484d',borderVisible:false});
  cs.setData(rows.map(r=>({time:r[0],open:r[1],high:r[2],low:r[3],close:r[4]})));
  const vol=ch.addSeries(L.HistogramSeries,{priceScaleId:'',priceFormat:{type:'volume'},lastValueVisible:false,priceLineVisible:false});
  vol.priceScale().applyOptions({scaleMargins:{top:.82,bottom:0}});
  vol.setData(rows.map(r=>({time:r[0],value:r[5],color:r[4]>=r[1]?'rgba(22,163,74,.4)':'rgba(229,72,77,.4)'})));
  ch.timeScale().fitContent();charts.push(ch);
}
$('#dx').insertAdjacentHTML('afterbegin',ico('close'));
$('#dx').onclick=()=>$('#dlg').close();
$('#dlg').addEventListener('close',()=>{wanted=null;clearCharts()});
$('#dlg').onclick=e=>{if(e.target===$('#dlg'))$('#dlg').close()};
'''


def build_html(datasets, spark, asof):
    def put(text, marker, new):
        if marker not in text:
            raise RuntimeError(f"nifty_map.TEMPLATE changed: '{marker}' not found")
        return text.replace(marker, new, 1)

    js = EXTRA_JS.replace("/*SPARK*/", json.dumps(spark, separators=(",", ":"))).replace("/*ASOF*/", asof)
    html = nm.TEMPLATE
    html = put(html, "</style>", EXTRA_CSS + "</style>")
    html = put(html, "<script>", EXTRA_HTML + f'<script src="{CHART_LIB}"></script>\n<script>')
    html = put(html, "load(cur);", js + "\nload(cur);")
    return html.replace("/*DATA*/", json.dumps(datasets, separators=(",", ":")))


# ---------- main ----------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--master", default=nm.MASTER_PATH)
    ap.add_argument("--out", default="site")
    ap.add_argument("--only", nargs="*", choices=list(nm.INDEXES))
    a = ap.parse_args()

    master = nm.load_master(a.master)
    datasets, symbols = {}, {}
    for name, cfg in nm.INDEXES.items():
        if a.only and name not in a.only:
            continue
        print(name, "...")
        w, src = nm.index_weights(name, cfg, master)
        if w is None:
            print("  skipped")
            continue
        datasets[name] = {"src": src, "tree": nm.build_tree(w, master)}
        symbols.update(dict.fromkeys(w))
    if not datasets:
        sys.exit("No index could be built.")

    symbols = list(symbols)
    print(f"Downloading prices for {len(symbols)} stocks ...")
    daily = download(symbols, "1y", "1d")
    minute = download(symbols, "1d", "1m")
    for label, got in (("daily", daily), ("1-minute", minute)):
        if len(got) < MIN_OK * len(symbols):
            sys.exit(f"Only {len(got)}/{len(symbols)} stocks have {label} data. Not publishing.")

    shutil.rmtree(os.path.join(a.out, "data"), ignore_errors=True)
    os.makedirs(os.path.join(a.out, "data"), exist_ok=True)
    spark = {}
    for s in symbols:
        d, m = daily.get(s), minute.get(s)
        spark[s] = summarise(d, m)
        payload = {"y": candles(d, False) if d is not None else [],
                   "d": candles(m, True) if m is not None else []}
        with open(os.path.join(a.out, "data", file_key(s) + ".js"), "w", encoding="utf-8") as f:
            f.write(f"__ohlc({json.dumps(s)},{json.dumps(payload, separators=(',', ':'))})")

    asof = datetime.now(IST).strftime("%d %b %Y %H:%M IST")
    with open(os.path.join(a.out, "index.html"), "w", encoding="utf-8") as f:
        f.write(build_html(datasets, spark, asof))
    missing = [s for s in symbols if s not in daily]
    if missing:
        print(f"No Yahoo data for {len(missing)}: {missing[:15]}")
    print("Saved", os.path.join(a.out, "index.html"))


if __name__ == "__main__":
    main()
