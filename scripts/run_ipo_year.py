import os, sys, re, io, zipfile, csv, subprocess, time
from pathlib import Path
import requests
from bs4 import BeautifulSoup
YEAR=os.environ.get("IPO_YEAR","2020")
KEY=os.environ["DART_API_KEY"]
OUT=Path("output"); OUT.mkdir(exist_ok=True)
def norm(s): return re.sub(r"[^가-힣A-Za-z0-9]","",s).lower()
r=requests.get("https://opendart.fss.or.kr/api/corpCode.xml",params={"crtfc_key":KEY},timeout=90)
with zipfile.ZipFile(io.BytesIO(r.content)) as z:
    soup=BeautifulSoup(z.read(z.namelist()[0]),"xml")
codes={}
for x in soup.find_all("list"):
    n=x.corp_name.get_text(strip=True); c=x.stock_code.get_text(strip=True)
    if re.fullmatch(r"\d{6}",c): codes.setdefault(norm(n),set()).add(c)
rows={}
for page in range(1,101):
    r=requests.get("https://www.38.co.kr/html/fund/index.htm",params={"o":"nw","page":page},headers={"User-Agent":"Mozilla/5.0"},timeout=40)
    r.raise_for_status()
    soup=BeautifulSoup(r.content,"html.parser")
    dates=[]
    for tr in soup.find_all("tr"):
        td=tr.find_all("td",recursive=False)
        if len(td)<8: continue
        date=td[1].get_text(strip=True)
        if not re.fullmatch(r"\d{4}/\d{2}/\d{2}",date): continue
        dates.append(date)
        if not date.startswith(YEAR+"/"): continue
        name=td[0].get_text(" ",strip=True)
        market="KOSPI" if "(유가)" in name else "KOSDAQ"
        name=name.replace("(유가)","").strip()
        a=td[0].find("a"); href=a.get("href","") if a else ""
        m=re.search(r"(?:code|stockcode|no)=([0-9]{6})(?![0-9])",href,re.I)
        options=codes.get(norm(name),set())
        code=m.group(1) if m else next(iter(options)) if len(options)==1 else ""
        rows[(date,name)]=[date,name,market,code,td[4].get_text(strip=True),href]
    if dates and max(dates)<YEAR+"/01/01": break
    time.sleep(.3)
if not rows: raise SystemExit("No IPO rows found; check source layout")
with (OUT/"universe.csv").open("w",encoding="utf-8-sig",newline="") as f:
    w=csv.writer(f);w.writerow(["date","name","market","stock","offer_price","source_href"]);w.writerows(sorted(rows.values()))
shard=int(os.environ.get("SHARD","0")); total=int(os.environ.get("SHARDS","1"))
results=[]
for i,row in enumerate(sorted(rows.values())):
    if i%total!=shard: continue
    date,name,market,code,price,href=row
    if not code: results.append(row+["UNMATCHED"]);continue
    try:
        p=subprocess.run([sys.executable,"scripts/collect_ipo_batch_core.py","--stock",code,"--year",YEAR],timeout=480)
        status="CANDIDATES_ONLY" if p.returncode==0 else "FAILED"
    except subprocess.TimeoutExpired: status="TIMEOUT"
    results.append(row+[status])
    with (OUT/"batch_status.csv").open("w",encoding="utf-8-sig",newline="") as f:
        w=csv.writer(f);w.writerow(["date","name","market","stock","offer_price","source_href","status"]);w.writerows(results)
print("Universe",len(rows),"Shard",shard,"Results",len(results))
