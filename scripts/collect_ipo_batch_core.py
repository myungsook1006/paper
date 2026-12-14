import os, io, zipfile, re, csv, argparse
from pathlib import Path
import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

KEY=os.environ.get("DART_API_KEY")
if not KEY:
    raise SystemExit("DART_API_KEY secret missing")
BASE="https://opendart.fss.or.kr/api/"
def get(endpoint, **params):
    try:
        r=requests.get(BASE+endpoint,params={"crtfc_key":KEY,**params},timeout=90)
        if r.status_code != 200:
            raise RuntimeError("HTTP status "+str(r.status_code))
        return r.content
    except requests.RequestException:
        raise RuntimeError("DART network request failed") from None
def unzip(data):
    if not zipfile.is_zipfile(io.BytesIO(data)):
        s=BeautifulSoup(data,"xml")
        raise RuntimeError("DART ZIP unavailable: "+str(s.find("status").get_text() if s.find("status") else "unknown"))
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return {n:z.read(n) for n in z.namelist() if n.lower().endswith(".xml")}
def norm(s):
    return re.sub(r"[^가-힣a-zA-Z0-9]","",s)
TOPICS=[
("투자설명서","주주별 락업",["유통가능","매각제한","보호예수","의무보유","상장후유통"]),
("투자설명서","수요예측 참여내역",["수요예측참여내역","수요예측참여현황"]),
("투자설명서","수요예측 신청가격 분포",["수요예측신청가격분포","수요예측가격분포","신청가격분포"]),
("투자설명서","의무보유확약 신청내역",["의무보유확약신청내역","의무보유확약신청현황"]),
("투자설명서","공모 후 지분율 변동현황",["공모후지분율변동현황","공모전후지분율","공모후지분율","공모전후주주"]),
("투자설명서","희망공모가액 산출내역",["희망공모가액산출내역","희망공모가액산출","희망공모가격산출","희망공모가액결정"]),
("증권발행실적보고서","기관투자자 의무보유확약기간별 배정현황",["의무보유확약기간별배정현황","의무보유확약기간별배정","의무보유확약배정현황"])]
p=argparse.ArgumentParser()
p.add_argument("--stock",default="226330")
p.add_argument("--year",default="2019")
a=p.parse_args()
if not re.fullmatch(r"\d{6}",a.stock) or not re.fullmatch(r"\d{4}",a.year): raise SystemExit("Invalid inputs")
out=Path("output")/a.year/a.stock
out.mkdir(parents=True,exist_ok=True)
raw=out/"raw"; raw.mkdir(exist_ok=True)
corp=BeautifulSoup(next(iter(unzip(get("corpCode.xml")).values())),"xml")
match=next((x for x in corp.find_all("list") if x.stock_code and x.stock_code.get_text(strip=True)==a.stock),None)
if not match: raise SystemExit("Stock code not found")
name=match.corp_name.get_text(strip=True); code=match.corp_code.get_text(strip=True)
import json
reports=[]; page=1
while True:
    d=json.loads(get("list.json",corp_code=code,bgn_de=str(int(a.year)-1)+"1001",end_de=a.year+"1231",page_no=page,page_count=100))
    if d["status"]=="013": break
    if d["status"]!="000": raise RuntimeError("DART list status "+d["status"])
    reports.extend(d["list"])
    if page>=d["total_page"]: break
    page+=1
selected=[r for r in reports if any(t in r["report_nm"] for t in ("투자설명서","증권발행실적보고서","증권신고서"))]
selected.sort(key=lambda r:r["rcept_no"])
fields=["기업명","종목코드","연도","보고서","공시일","접수번호","출처","원문파일","항목","제목","표번호","행","열","원문","수치","단위","검증상태"]
records=[]; manifest=[]; failures=[]
for r in selected:
    no=r["rcept_no"]; url="https://dart.fss.or.kr/dsaf001/main.do?rcpNo="+no
    manifest.append([name,r["report_nm"],r["rcept_dt"],no,url])
    print("Downloading", no, r["report_nm"], flush=True)
    try:
        documents=unzip(get("document.xml",rcept_no=no))
    except RuntimeError as exc:
        failures.append([name,r["report_nm"],r["rcept_dt"],no,url,str(exc)])
        print("Skipped",no,str(exc),flush=True)
        continue
    for n,content in documents.items():
        filename=no+"_"+Path(n).name; (raw/filename).write_bytes(content)
        soup=BeautifulSoup(content,"xml")
        for report,topic,aliases in TOPICS:
            if report not in r["report_nm"] and not (report=="투자설명서" and "증권신고서" in r["report_nm"]): continue
            # Candidate headings only; preserve source and review status.
            headings=[]
            for tag in soup.find_all(["P","TITLE","SUBTITLE","SPAN","PGBRK"]):
                title=tag.get_text(" ",strip=True)
                if 0<len(title)<180 and any(k in norm(title) for k in aliases):
                    headings.append(tag)
            seen=set()
            for h in headings:
                title=h.get_text(" ",strip=True)
                base=[name,a.stock,a.year,r["report_nm"],r["rcept_dt"],no,url,filename,topic,title]
                for j,table in enumerate(h.find_all_next("TABLE",limit=5),1):
                    if id(table) in seen: continue
                    seen.add(id(table))
                    context=table.find_previous(["P","TITLE","SUBTITLE"])
                    context=context.get_text(" ",strip=True) if context else ""
                    unit="; ".join(re.findall(r"단위\s*[:：]\s*([^\)\]\n]{1,40})",context+" "+table.get_text(" ",strip=True)[:150]))
                    for i,tr in enumerate(table.find_all("TR"),1):
                        for k,cell in enumerate(tr.find_all(["TD","TH","TE"],recursive=False),1):
                            v=cell.get_text(" ",strip=True); num=None
                            if re.fullmatch(r"-?\d[\d,]*(?:\.\d+)?%?",v):
                                num=float(v.replace(",","").rstrip("%"))
                                if num.is_integer(): num=int(num)
                            records.append(base+[j,i,k,v,num,"%" if v.endswith("%") else unit,"후보-원문대조필요"])
                if not seen: records.append(base+[None,None,None,title,None,"","제목만확인"])
with (out/"ipo.csv").open("w",encoding="utf-8-sig",newline="") as f:
    w=csv.writer(f); w.writerow(fields); w.writerows(records)
wb=Workbook(); ws=wb.active; ws.title="통합DB"
ws.append(fields)
for row in records: ws.append(row)
for _,topic,_ in TOPICS:
    sh=wb.create_sheet(topic[:31]); sh.append(fields)
    for row in records:
        if row[8]==topic: sh.append(row)
sh=wb.create_sheet("공시목록"); sh.append(["기업명","보고서","공시일","접수번호","출처"])
for row in manifest: sh.append(row)
sh=wb.create_sheet("다운로드실패"); sh.append(["기업명","보고서","공시일","접수번호","출처","오류"])
for row in failures: sh.append(row)
with (out/"download_failures.csv").open("w",encoding="utf-8-sig",newline="") as f:
    w=csv.writer(f); w.writerow(["기업명","보고서","공시일","접수번호","출처","오류"]); w.writerows(failures)
sh=wb.create_sheet("검증현황"); sh.append(["항목","후보 셀 수","상태"])
for _,topic,_ in TOPICS:
    count=sum(r[8]==topic for r in records)
    sh.append([topic,count,"원문 대조 필요" if count else "미추출"])
for sh in wb:
    sh.freeze_panes="A2"; sh.auto_filter.ref=sh.dimensions
    for cell in sh[1]: cell.font=Font(bold=True,color="FFFFFF"); cell.fill=PatternFill("solid",fgColor="183B56")
    for col in sh.columns:
        sh.column_dimensions[get_column_letter(col[0].column)].width=min(65,max(13,max(len(str(c.value or "")) for c in col)+2))
wb.save(out/"ipo.xlsx")
print("Reports:",len(selected),"Candidate cells:",len(records))
if not selected or len(failures)==len(selected): raise SystemExit("No target report downloaded")
print("Download failures:",len(failures))
