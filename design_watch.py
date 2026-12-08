# -*- coding: utf-8 -*-
"""설계용역 공고 모으기 (기본안전보건대장 영업용)

안전보건대장은 공사 '계획·설계' 단계부터 발주자 몫이다.
- 기본안전보건대장: 발주자가 설계 계약 전에 작성해 설계자에게 준다.
- 설계안전보건대장: 설계자가 작성 (설계용역 과업에 들어 있는 경우가 많음).
- 각 대장의 적정성은 안전보건 분야 전문가에게 확인받아야 한다 (법 제67조②).
그래서 개찰이 끝난 공사보다, 설계용역이 공고된 시점에 연락하는 편이 할 수 있는 일이 많다.

이 모듈은 경남 기관이 낸 '설계' 기술용역 공고를 모으고, 첨부(과업지시서·공고문)에서
추정공사비와 안전보건대장 관련 문구를 찾아, 공사비 50억 이상(또는 그럴 가능성이 큰 것)만 남긴다.
"""
import datetime
import html
import json
import os
import re

import requests

THRESHOLD = 5_000_000_000          # 총공사금액 50억
FEE_GUESS_MIN = 100_000_000        # 공사비를 못 찾았을 때: 설계비 1억 이상이면 '확인 필요'로 남김
FEE_SCAN_MIN = 30_000_000          # 설계비 3천만 미만은 50억 공사일 수 없어 첨부도 안 본다
DATA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "docs", "data")

# 금액 문구: "231억", "13,317백만 원", "금 13,317,000,000원", "93억2천만원"
_AMT = re.compile(r"(?:추정\s*공사비|총\s*공사비|예정\s*공사비|공사\s*예정\s*금액|총\s*사업비|추정\s*사업비)"
                  r"[^0-9\n]{0,25}?([0-9][0-9,\.]*\s*(?:억|백만|천원|원)(?:\s*[0-9][0-9,]*\s*(?:천만|백만|만)?\s*원?)?)")
_SAFE = re.compile(r".{0,60}(?:안전보건\s*대장|설계\s*안전성\s*검토|DFS).{0,80}")


def parse_won(s):
    """'231억' → 23100000000. 못 읽으면 0"""
    s = s.replace(",", "").replace(" ", "")
    m = re.match(r"([0-9\.]+)억(?:([0-9]+)(천만|백만|만))?", s)
    if m:
        v = float(m.group(1)) * 1e8
        if m.group(2):
            v += int(m.group(2)) * {"천만": 1e7, "백만": 1e6, "만": 1e4}[m.group(3)]
        return int(v)
    m = re.match(r"([0-9\.]+)백만", s)
    if m:
        return int(float(m.group(1)) * 1e6)
    m = re.match(r"([0-9\.]+)천원", s)
    if m:
        return int(float(m.group(1)) * 1e3)
    m = re.match(r"([0-9]+)원", s)
    if m:
        return int(m.group(1))
    return 0


def _uk(won):
    return f"{won / 1e8:,.1f}억" if won else "-"


def _scan(g, it, log):
    """첨부에서 추정공사비(가장 큰 값)와 안전보건대장 관련 문구를 찾는다"""
    costs, safety = [], []
    for fname, url in g["attachments_of"](it, 4):
        try:
            r = requests.get(url, headers=g["HEADERS"], timeout=60)
            if r.status_code != 200 or len(r.content) > g["MAX_ATTACH_BYTES"]:
                continue
            txt = g["extract_text"](fname, r.content) or ""
        except Exception:
            continue
        txt = re.sub(r"[ \t　]+", " ", txt)
        for m in _AMT.finditer(txt):
            v = parse_won(m.group(1))
            if 1e8 <= v <= 5e12:            # 1억~5조만 공사비로 인정 (오독 방지)
                costs.append(v)
        for m in _SAFE.finditer(txt):
            t = m.group(0).strip()
            if t and t not in safety:
                safety.append(t)
    return (max(costs) if costs else 0), safety[:3]


def find_designs(g, date_from, date_to, region="경상남도", log=print):
    """반환: 대상(공사비 50억↑ 확인), 확인필요(공사비 못 찾았지만 설계비가 큰 것)"""
    op = g["TASKS"]["용역"][0]

    class _L:
        def write(self, t):
            pass

    items, d = [], date_from
    while d <= date_to:                     # 전국 용역은 양이 많아 하루씩 받는다
        part, _ = g["call_api"](g["BID_BASES"], op,
                                {"inqryDiv": 1, "inqryBgnDt": d.strftime("%Y%m%d") + "0000",
                                 "inqryEndDt": d.strftime("%Y%m%d") + "2359"}, _L())
        items += part
        d += datetime.timedelta(days=1)

    latest = {}
    for it in items:
        no = str(it.get("bidNtceNo", ""))
        if no and (no not in latest or str(it.get("bidNtceOrd", "")) > str(latest[no].get("bidNtceOrd", ""))):
            latest[no] = it

    kws = list(g["RGN_NAME_KEYWORDS"].get(region, [region]))
    kws += [k for k in g["INSTT_KEYWORDS"].get(region, []) if k not in kws]
    cands = []
    for no, it in latest.items():
        if "취소" in str(it.get("ntceKindNm", "")):
            continue
        name = str(it.get("bidNtceNm", ""))
        if "설계" not in name or "감리" in name:
            continue
        if str(it.get("srvceDivNm", "")) not in ("기술용역", ""):
            continue                         # 전시·정보시스템 '설계' 같은 일반용역 제외
        blob = str(it.get("dminsttNm", "")) + str(it.get("ntceInsttNm", ""))
        if not any(k in blob for k in kws):
            continue
        if region == "경상남도" and re.search(r"강원|경기|경상북도|전라|충청|제주|서울|부산|울산|대구|인천|광주|대전|세종", blob):
            continue                         # '고성'처럼 다른 지역에도 있는 이름 걸러냄
        fee = g["price_of"](it) or g["fetch_bsis_price"](no, "용역")
        if fee < FEE_SCAN_MIN:
            continue
        cands.append((fee, it))
    log(f"[설계] 전국 용역 공고 {len(latest)}건 중 {region} 설계용역(3천만↑) {len(cands)}건")

    targets, near = [], []
    for fee, it in sorted(cands, key=lambda x: -x[0]):
        cost, safety = _scan(g, it, log)
        if cost and cost < THRESHOLD:
            continue
        if not cost and fee < FEE_GUESS_MIN:
            continue
        name = it.get("bidNtceNm", "")
        try:
            phone, ctx, src, dept, person, via = g["scan_attachments"](it, 4, False, name)
            dept = f"{dept} {person}".strip() if (dept or person) else g["dept_of"](ctx)
        except Exception:
            phone, dept = "", ""
        row = {
            "공고번호": str(it.get("bidNtceNo", "")), "공사명": name,
            "발주기관": it.get("dminsttNm", "") or it.get("ntceInsttNm", ""),
            "공고기관": it.get("ntceInsttNm", ""),
            "용역분류": it.get("pubPrcrmntClsfcNm", ""),
            "설계비": fee, "추정공사비": cost,
            "공고일": str(it.get("bidNtceDt", ""))[:16],
            "입찰마감": str(it.get("bidClseDt", ""))[:16],
            "개찰일시": str(it.get("opengDt", ""))[:16],
            "계약방법": it.get("cntrctCnclsMthdNm", ""),
            "실무담당": dept, "실무전화": phone,
            "계약담당": it.get("ntceInsttOfclNm", ""),
            "계약전화": it.get("ntceInsttOfclTelNo", ""),
            "대장문구": safety,
            "URL": it.get("bidNtceDtlUrl") or it.get("bidNtceUrl") or "",
        }
        (targets if cost else near).append(row)
    log(f"[설계] 공사비 50억↑ {len(targets)}건, 공사비 미확인(설계비 1억↑) {len(near)}건")
    return targets, near


def save_designs(targets, near, log=print):
    os.makedirs(DATA_DIR, exist_ok=True)
    kst = datetime.timezone(datetime.timedelta(hours=9))
    now = datetime.datetime.now(kst).strftime("%Y-%m-%d %H:%M")
    path = os.path.join(DATA_DIR, "design.json")
    try:
        with open(path, encoding="utf-8") as f:
            rows = {r["공고번호"]: r for r in json.load(f)}
    except Exception:
        rows = {}
    for kind, lst in (("대상", targets), ("확인필요", near)):
        for t in lst:
            old = rows.get(t["공고번호"], {})
            if kind == "확인필요" and old.get("구분") == "대상":
                continue
            rows[t["공고번호"]] = {**old, **t, "구분": kind,
                                "처음확인": old.get("처음확인", now), "갱신": now}
    # 재공고로 번호만 바뀐 같은 용역은 하나로 (최근 공고 남김)
    best = {}
    for r in rows.values():
        k = ("".join(str(r.get("공사명", "")).split()), r.get("발주기관", ""), int(r.get("설계비") or 0))
        if k not in best or (r.get("공고일", ""), r["공고번호"]) > (best[k].get("공고일", ""), best[k]["공고번호"]):
            if k in best:
                r = {**r, "이전공고": sorted(set(r.get("이전공고", []) + [best[k]["공고번호"]]))}
            best[k] = r
    out = sorted(best.values(), key=lambda r: (r.get("공고일", ""), r["공고번호"]), reverse=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=1)
    log(f"[설계] 대시보드 기록 저장: 누적 {len(out)}건")


def mail_lines(targets, near, date_from, date_to):
    lines = [f"■ 설계용역 공고 (기본안전보건대장 영업용, 공고일 {date_from}~{date_to}): "
             f"공사비 50억↑ {len(targets)}건 / 확인 필요 {len(near)}건", ""]
    if not (targets or near):
        lines.append("  오늘은 해당 공고가 없습니다.")
    for i, t in enumerate(targets + near, 1):
        lines += [
            f"[{i}] {t['공사명']}" + ("" if t["추정공사비"] else "  (공사비 미확인)"),
            f"  - 발주기관: {t['발주기관']}",
            f"  - 추정공사비: {_uk(t['추정공사비']) if t['추정공사비'] else '첨부에서 못 찾음'}"
            f" / 설계비 {_uk(t['설계비'])}",
            f"  - 입찰마감: {t['입찰마감'] or '-'} / 개찰: {t['개찰일시'] or '-'}",
            f"  - 실무담당: {t['실무담당'] or '-'} {t['실무전화'] or '(공고문에서 못 찾음)'}",
            f"  - 계약담당: {t['계약담당'] or '-'} {t['계약전화'] or ''}",
        ]
        for s in t["대장문구"][:2]:
            lines.append(f"  - 과업 속 대장 문구: {s[:120]}")
        lines += [f"  - 공고: {t['URL']}", ""]
    lines.append("─" * 30)
    return lines


def _e(s):
    return html.escape(str(s or ""), quote=False)


def telegram_messages(targets, near):
    msgs = []
    for t in targets + near:
        lines = ["📐 <b>설계용역 공고</b> (기본안전보건대장 단계)",
                 f"<b>{_e(t['공사명'])}</b>", "",
                 f"🏢 발주: {_e(t['발주기관'])}",
                 f"💰 추정공사비 {_e(_uk(t['추정공사비']) if t['추정공사비'] else '미확인')}"
                 f" · 설계비 {_e(_uk(t['설계비']))}",
                 f"📅 입찰마감 {_e(t['입찰마감'] or '-')}",
                 "",
                 f"📞 <b>실무담당</b>: {_e(t['실무담당'] or '-')} <b>{_e(t['실무전화'] or '공고문 확인 필요')}</b>",
                 f"☎ 계약담당: {_e(t['계약담당'] or '-')} {_e(t['계약전화'])}"]
        if t["대장문구"]:
            lines += ["", f"📝 과업 속 대장 문구: <i>{_e(t['대장문구'][0][:150])}</i>"]
        if t["URL"]:
            lines += ["", f'<a href="{_e(t["URL"])}">나라장터 공고 보기</a>']
        msgs.append("\n".join(lines))
    return msgs
