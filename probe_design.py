# 임시 조사용: 경남 설계용역 공고가 어떤 모양인지 본다 (조사 끝나면 지운다)
import os, sys, re, json, datetime, types, requests
import daily_report as dr
stub, _ = dr.build_stub({}, {"SERVICE_KEY": os.environ["SERVICE_KEY"]})
stub.button = lambda *a, **k: False
sys.modules["streamlit"] = stub
g = {"__name__": "__main__"}
try:
    exec(compile(open("app.py", encoding="utf-8").read(), "app.py", "exec"), g)
except stub.StopException:
    pass
today = datetime.date.today()
begin = (today - datetime.timedelta(days=int(os.environ.get("DAYS", "14")))).strftime("%Y%m%d") + "0000"
end = today.strftime("%Y%m%d") + "2359"
class L:
    def write(self, t): pass
op = g["TASKS"]["용역"][0]
diag = []
for base in g["BID_BASES"][:4]:
    try:
        r = requests.get(f"{base}/{op}", params={"serviceKey": g["get_service_key"](), "pageNo": 1, "numOfRows": 5,
                         "type": "json", "inqryDiv": 1, "inqryBgnDt": today.strftime("%Y%m%d") + "0000",
                         "inqryEndDt": today.strftime("%Y%m%d") + "2359"}, headers=g["HEADERS"], timeout=30)
        diag.append([base, r.status_code, r.text[:300]])
    except Exception as e:
        diag.append([base, "exc", str(e)[:200]])
items, err = [], None
d = today - datetime.timedelta(days=int(os.environ.get("DAYS", "14")))
while d <= today:
    part, e = g["call_api"](g["BID_BASES"], op, {"inqryDiv": 1, "inqryBgnDt": d.strftime("%Y%m%d") + "0000",
                                                 "inqryEndDt": d.strftime("%Y%m%d") + "2359"}, L())
    items += part; err = err or e
    d += datetime.timedelta(days=1)
out = {"err": str(err)[:300], "total": len(items), "diag": diag}
if items:
    out["keys"] = sorted(items[0].keys())
kws = g["RGN_NAME_KEYWORDS"]["경상남도"] + [k for k in g["INSTT_KEYWORDS"].get("경상남도", [])]
latest = {}
for it in items:
    no = str(it.get("bidNtceNo", ""))
    if no not in latest or str(it.get("bidNtceOrd", "")) > str(latest[no].get("bidNtceOrd", "")):
        latest[no] = it
gn = [it for it in latest.values()
      if any(k in str(it.get("dminsttNm", "")) + str(it.get("ntceInsttNm", "")) for k in kws)]
design = [it for it in gn if "설계" in str(it.get("bidNtceNm", ""))]
out["gn"] = len(gn); out["gn_design"] = len(design)
rows = []
for it in design:
    rows.append({"no": it.get("bidNtceNo"), "name": it.get("bidNtceNm"),
                 "inst": it.get("dminsttNm"), "kind": it.get("ntceKindNm"),
                 "srvce": it.get("srvceDivNm"), "price": g["price_of"](it),
                 "pub": it.get("pubPrcrmntClsfcNm") or it.get("pubPrcrmntLrgClsfcNm"),
                 "files": [it.get(f"ntceSpecFileNm{i}") for i in range(1, 11) if it.get(f"ntceSpecFileNm{i}")]})
rows.sort(key=lambda r: -(r["price"] or 0))
out["rows"] = rows
if design:
    out["sample_item"] = {k: v for k, v in max(design, key=lambda it: g["price_of"](it)).items() if v}
# 상위 12건 첨부에서 '공사비' 문구 찾기
pat = re.compile(r".{0,40}(추정\s*공사비|총\s*공사비|공사비|사업비|총사업비).{0,60}")
for r, it in zip(rows[:12], sorted(design, key=lambda it: -g["price_of"](it))[:12]):
    hits = []
    for fname, url in g["attachments_of"](it, 3):
        try:
            resp = requests.get(url, headers=g["HEADERS"], timeout=60)
            txt = g["extract_text"](fname, resp.content) or ""
        except Exception as e:
            hits.append(f"{fname}: 실패 {e}"); continue
        found = [m.group(0).replace("\n", " ") for m in pat.finditer(txt)][:4]
        hits.append({"file": fname, "len": len(txt), "hits": found})
    r["attach"] = hits
os.makedirs("out", exist_ok=True)
json.dump(out, open("out/probe.json", "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("total", out["total"], "gn", out["gn"], "design", out["gn_design"])
