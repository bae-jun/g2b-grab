# -*- coding: utf-8 -*-
"""
안전보건대장 작성대상 공사 추출 (영업 대상)

산업안전보건법 시행령 제55조: 총공사금액 50억원 이상인 건설공사의 발주자는
안전보건대장(기본·설계·공사)을 작성·확인해야 한다.

- 개찰일 기준으로 '전국' 공사 공고를 받아(지역제한 없는 대형 공사 포함)
  공사현장이 선택 지역(기본 경상남도)인 건만 고른다.
- 공고의 추정가격은 부가세 별도이므로 x1.1 한 값이 50억 이상이면 대상으로 본다.
  (관급자재가 있으면 실제 총공사금액은 더 크다 → 경계 근처 건은 '확인 필요' 표시)
- 대상 건마다 낙찰업체, 발주처 실무담당 연락처, 공사 개요를 붙인다.

app.py의 함수(call_api, scan_attachments, fetch_openg 등)를 그대로 쓴다.
"""
import os
import re
import html
import datetime

import requests

THRESHOLD_TOTAL = 5_000_000_000          # 총공사금액 50억
VAT = 1.1
NEAR_RATIO = 0.8                         # 40억~50억: 관급자재 포함 시 대상일 수 있음

OVERVIEW_RE = re.compile(
    r"(공\s*사\s*위\s*치|공사\s*장소|현장\s*위치|사업\s*위치|공\s*사\s*기\s*간|"
    r"공사\s*개요|사업\s*개요|공사\s*규모|사업\s*규모|주요\s*공사|공사\s*내용|"
    r"주요\s*공종|시설\s*규모|연\s*면\s*적)")


def _uk(won):
    return f"{won / 1e8:,.1f}억"


def _overview(g, notice):
    """공고문 첨부에서 공사위치·기간·규모 같은 개요 줄을 뽑는다 (최대 4줄)"""
    found, seen = [], set()
    for name, url in g["attachments_of"](notice, 2):
        try:
            r = requests.get(url, headers=g["HEADERS"], timeout=60)
            if r.status_code != 200 or len(r.content) > g["MAX_ATTACH_BYTES"]:
                continue
            text = g["extract_text"](name, r.content)
        except Exception:
            continue
        lines = [re.sub(r"\s{2,}", " ", l).strip() for l in text.splitlines()]
        lines = [l for l in lines if l]
        for i, line in enumerate(lines):
            m = OVERVIEW_RE.search(line)
            if not m:
                continue
            label = re.sub(r"\s", "", m.group(1))
            if label in seen:
                continue
            val = line[m.end():].strip(" :：-·○●□■")
            if len(val) < 4 and i + 1 < len(lines):      # 표: 값이 다음 칸
                val = lines[i + 1].strip(" :：-·")
            # 앞머리 번호표시(1. / 1.1. / 가. / (1) / 1))만 지운다 — 날짜는 건드리지 않음
            val = re.sub(r"^(?:\d{1,2}(?:\.\d{1,2})*\.|[가-하]\.|\(\d{1,2}\)|"
                         r"\d{1,2}\))\s+", "", val).strip()
            if (len(val) < 2 or g["PHONE_RE"].search(val)
                    or re.search(r"관리번호|공고번호|입찰번호", val)):
                continue
            seen.add(label)
            found.append(f"{label}: {val[:90]}")
            if len(found) >= 4:
                return found
        if found:
            break
    return found


# ------------------------------------------------------------
# AI 정밀 추출 (대장 대상 건만 — 하루 0~몇 건이라 비용이 작다)
# ------------------------------------------------------------
AI_MODEL = "claude-opus-5-5"
AI_MAX_CHARS = 150_000          # 첨부 합계 상한 (보통 공고문+설명서는 이보다 훨씬 작다)

AI_SCHEMA = {
    "type": "object",
    "properties": {
        "실무담당": {
            "type": "object",
            "properties": {
                "부서": {"type": "string"},
                "성명": {"type": "string"},
                "전화": {"type": "string"},
                "근거": {"type": "string"},
            },
            "required": ["부서", "성명", "전화", "근거"],
            "additionalProperties": False,
        },
        "기타연락처": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "구분": {"type": "string"},
                    "부서": {"type": "string"},
                    "성명": {"type": "string"},
                    "전화": {"type": "string"},
                },
                "required": ["구분", "부서", "성명", "전화"],
                "additionalProperties": False,
            },
        },
        "공사요약": {"type": "string"},
        "공사위치": {"type": "string"},
        "공사기간": {"type": "string"},
        "주요규모": {"type": "string"},
    },
    "required": ["실무담당", "기타연락처", "공사요약", "공사위치", "공사기간",
                 "주요규모"],
    "additionalProperties": False,
}

AI_PROMPT = """너는 건설 안전 컨설턴트의 영업 보조다. 아래는 나라장터 공사 입찰공고의 첨부문서들이다.
이 공사는 총공사금액 50억 이상이라 발주자가 안전보건대장을 작성·확인해야 하는 공사다.
영업 담당자가 발주처에 전화하려고 한다. 문서에서 아래를 찾아 JSON으로 답하라.

[실무담당] 발주기관(수요기관)에서 이 공사를 실제로 맡은 사람.
  우선순위: 공사감독·사업담당·설계/과업 담당·주무관 > 수요기관 문의처.
  제외: 조달청 직원(계약·원가·입찰집행), 부패·비리 신고, 감사관, 클린페이,
  하도급 대금, 콜센터(1588/1577), 팩스번호.
  문서에 실제로 적힌 것만 쓴다. 못 찾은 칸은 빈 문자열.
  근거에는 그 번호가 적힌 원문 한 줄을 그대로 옮긴다.
[기타연락처] 계약담당, 설계사무소 등 참고할 다른 연락처 (최대 3개, 위 제외 대상은 넣지 않음).
[공사요약] 어떤 공사인지 영업 통화 전에 알면 좋을 내용을 1~2문장으로
  (무엇을 짓거나 고치는지, 건물 용도·층수·연면적 등). 문서에 없는 내용은 지어내지 않는다.
[공사위치] [공사기간] [주요규모] 문서에 적힌 그대로 짧게. 없으면 빈 문자열.

공사명: {name}
발주기관: {inst}
"""


def ai_detail(g, notice, name, inst, log=print):
    """공고 첨부(최대 3개)를 Claude가 읽고 실무담당·공사요약을 정리. 실패 시 None"""
    if not os.environ.get("ANTHROPIC_API_KEY"):
        return None
    docs, total = [], 0
    for fname, url in g["attachments_of"](notice, 3):
        try:
            r = requests.get(url, headers=g["HEADERS"], timeout=60)
            if r.status_code != 200 or len(r.content) > g["MAX_ATTACH_BYTES"]:
                continue
            text = g["extract_text"](fname, r.content)
        except Exception:
            continue
        text = re.sub(r"[ \t]{2,}", " ", text or "").strip()
        if not text:
            continue
        room = AI_MAX_CHARS - total
        if room <= 0:
            log(f"[대장] 첨부가 길어 '{fname}'은 AI에 넣지 못함")
            break
        if len(text) > room:
            log(f"[대장] '{fname}' 앞부분 {room:,}자만 AI에 전달 "
                f"(전체 {len(text):,}자)")
            text = text[:room]
        docs.append(f"=== 첨부: {fname} ===\n{text}")
        total += len(text)
    if not docs:
        return None
    try:
        import json
        import anthropic
        client = anthropic.Anthropic()
        resp = client.beta.messages.create(
            model=AI_MODEL,
            max_tokens=16000,
            betas=["server-side-fallback-2026-07-01"],
            fallbacks="default",          # 안전 분류로 거절되면 다른 모델이 이어받음
            output_config={"effort": "medium",
                           "format": {"type": "json_schema",
                                      "schema": AI_SCHEMA}},
            messages=[{"role": "user", "content":
                       AI_PROMPT.format(name=name, inst=inst)
                       + "\n\n" + "\n\n".join(docs)}],
        )
        if resp.stop_reason == "refusal":
            log("[대장] AI가 응답을 거절함 → 규칙 기반 결과 사용")
            return None
        text = next((b.text for b in resp.content if b.type == "text"), "")
        info = json.loads(text)
        u = resp.usage
        log(f"[대장] AI 추출 완료 ({name[:20]}): 입력 {u.input_tokens:,} / "
            f"출력 {u.output_tokens:,} 토큰")
        return info
    except Exception as e:
        log(f"[대장] AI 추출 실패 ({name[:20]}): {str(e)[:200]}")
        return None


def _region_keywords(g, region):
    kws = list(g["RGN_NAME_KEYWORDS"].get(region, [region]))
    kws += [k for k in g["INSTT_KEYWORDS"].get(region, []) if k not in kws]
    return kws


def _work_key(name, inst, prc):
    """같은 공사인지 가르는 열쇠: 공사명(공백 무시)·발주기관·추정가격"""
    n = "".join(str(name or "").split())
    try:
        p = int(float(prc or 0))
    except (TypeError, ValueError):
        p = 0
    return (n, str(inst or "").strip(), p)


def _one_per_work(lst):
    """재공고로 공고번호만 바뀐 같은 공사는 가장 최근 공고 하나만 남긴다"""
    best = {}
    for total, prc, it in lst:
        k = _work_key(it.get("bidNtceNm"), it.get("dminsttNm") or it.get("ntceInsttNm"), prc)
        rank = (str(it.get("opengDt", "")), str(it.get("bidNtceNo", "")))
        if k not in best or rank > best[k][0]:
            best[k] = (rank, (total, prc, it))
    return [v[1] for v in best.values()]


def _merge_dupes(rows):
    """누적 기록에서 같은 공사가 여러 공고번호로 있으면 하나로 합친다.
    낙찰업체가 나온 것 > 개찰일 늦은 것 > 공고번호 큰 것 순으로 남기고,
    나머지 번호는 '이전공고'에 적어 둔다 (대시보드 표시를 옮겨 붙이는 데 씀)."""
    groups = {}
    for r in rows:
        groups.setdefault(_work_key(r.get("공사명"), r.get("발주기관"), r.get("추정가격")), []).append(r)
    out = []
    for g in groups.values():
        g.sort(key=lambda r: (bool(r.get("낙찰업체")), r.get("구분") == "대상",
                              str(r.get("개찰일시", "")), str(r.get("공고번호", ""))), reverse=True)
        keep = dict(g[0])
        if len(g) > 1:
            prev = set(keep.get("이전공고") or [])
            for r in g[1:]:
                prev.add(r["공고번호"])
                prev.update(r.get("이전공고") or [])
            prev.discard(keep["공고번호"])
            keep["이전공고"] = sorted(prev)
            firsts = [r.get("처음확인") for r in g if r.get("처음확인")]
            if firsts:
                keep["처음확인"] = min(firsts)
        out.append(keep)
    return out


def find_targets(g, date_from, date_to, region, task="공사", log=print):
    """반환: 대상 목록(dict), 경계 목록(dict) — 금액 큰 순"""
    begin = date_from.strftime("%Y%m%d") + "0000"
    end = date_to.strftime("%Y%m%d") + "2359"

    class _Log:
        def write(self, t):
            pass

    items, err = g["call_api"](g["BID_BASES"], g["TASKS"][task][0],
                               {"inqryDiv": 2, "inqryBgnDt": begin,
                                "inqryEndDt": end}, _Log())
    if err and not items:
        raise RuntimeError(f"전국 공고 조회 실패: {str(err)[:200]}")

    # 공고번호별 최신 차수만
    latest = {}
    for it in items:
        no = str(it.get("bidNtceNo", ""))
        if no and (no not in latest or str(it.get("bidNtceOrd", "")) >
                   str(latest[no].get("bidNtceOrd", ""))):
            latest[no] = it

    # 취소공고는 버린다 (취소 후 재공고하면 공고번호가 새로 붙어 같은 공사가 두 번 잡힘)
    latest = {no: it for no, it in latest.items()
              if "취소" not in str(it.get("ntceKindNm", ""))}

    site_kws = g["RGN_NAME_KEYWORDS"].get(region, [region])
    inst_kws = _region_keywords(g, region)
    targets, near = [], []
    for no, it in latest.items():
        site = str(it.get("cnstrtsiteRgnNm", "") or "")
        if site:
            if not any(k in site for k in site_kws):
                continue
        else:
            blob = str(it.get("dminsttNm", "")) + str(it.get("ntceInsttNm", ""))
            if not any(k in blob for k in inst_kws):
                continue
        prc = g["price_of"](it) or g["fetch_bsis_price"](no, task)
        if not prc:
            continue
        total = prc * VAT
        if total >= THRESHOLD_TOTAL:
            targets.append((total, prc, it))
        elif total >= THRESHOLD_TOTAL * NEAR_RATIO:
            near.append((total, prc, it))
    targets, near = _one_per_work(targets), _one_per_work(near)
    log(f"[대장] 전국 공고 {len(latest)}건 중 {region} 현장 "
        f"50억 이상 {len(targets)}건, 40~50억 {len(near)}건")

    def detail(total, prc, it):
        no = str(it.get("bidNtceNo", ""))
        name = it.get("bidNtceNm", "")
        inst = it.get("dminsttNm", "") or it.get("ntceInsttNm", "")
        w = g["winner_of"](g["fetch_openg"](no, task) or {})
        # ① AI가 첨부를 통째로 읽어 정리 (키가 있을 때)
        ai = ai_detail(g, it, name, inst, log)
        # ② 규칙 기반 (AI가 없거나 실패했을 때의 기본값)
        phone, ctx, src, dept, person, via = g["scan_attachments"](
            it, 4, False, name)
        dept = (f"{dept} {person}".strip() if (dept or person)
                else g["dept_of"](ctx))
        overview, summary, others, how = None, "", [], "규칙"
        if ai:
            how = "AI"
            p = ai.get("실무담당") or {}
            if str(p.get("전화", "")).strip():
                phone = p["전화"].strip()
                dept = f"{p.get('부서', '')} {p.get('성명', '')}".strip()
                ctx = p.get("근거", "")
            summary = ai.get("공사요약", "").strip()
            overview = [f"{k}: {ai[k].strip()}"
                        for k in ("공사위치", "공사기간", "주요규모")
                        if str(ai.get(k, "")).strip()]
            others = [o for o in ai.get("기타연락처", [])
                      if str(o.get("전화", "")).strip()][:3]
        return {
            "추출방식": how, "공사요약": summary, "기타연락처": others,
            "공고번호": no, "공사명": name,
            "발주기관": it.get("dminsttNm", "") or it.get("ntceInsttNm", ""),
            "공고기관": it.get("ntceInsttNm", ""),
            "현장": it.get("cnstrtsiteRgnNm", ""),
            "공종": it.get("mainCnsttyNm", ""),
            "추정가격": prc, "총공사금액추정": total,
            "개찰일시": it.get("opengDt", ""),
            "낙찰업체": w[0], "낙찰구분": w[5], "낙찰률": w[4], "대표자": w[2],
            "실무담당": dept, "실무전화": phone, "근거": ctx,
            "계약담당": it.get("ntceInsttOfclNm", ""),
            "계약전화": it.get("ntceInsttOfclTelNo", ""),
            "개요": overview if overview else _overview(g, it),
            "URL": it.get("bidNtceDtlUrl") or it.get("bidNtceUrl") or "",
        }

    targets.sort(key=lambda x: -x[0])
    near.sort(key=lambda x: -x[0])
    out = []
    for t in targets:
        try:
            out.append(detail(*t))
        except Exception as e:
            log(f"[대장] {t[2].get('bidNtceNm', '')[:20]} 상세 조회 실패: {e}")
    near_out = [{"공고번호": str(it.get("bidNtceNo", "")),
                 "공사명": it.get("bidNtceNm", ""),
                 "발주기관": it.get("dminsttNm", ""),
                 "현장": it.get("cnstrtsiteRgnNm", ""),
                 "공종": it.get("mainCnsttyNm", ""),
                 "개찰일시": it.get("opengDt", ""),
                 "계약담당": it.get("ntceInsttOfclNm", ""),
                 "계약전화": it.get("ntceInsttOfclTelNo", ""),
                 "추정가격": prc, "총공사금액추정": total,
                 "URL": it.get("bidNtceDtlUrl") or ""} for total, prc, it in near]
    return out, near_out


# ------------------------------------------------------------
# 대시보드용 기록 (docs/data/*.json → GitHub Pages가 그대로 보여준다)
# ------------------------------------------------------------
DATA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                        "docs", "data")


def _load(path, default):
    import json
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default


def save_history(targets, near, date_from, date_to, region, log=print):
    """대상·경계 공사를 누적 저장하고, 오늘 확인했다는 기록을 남긴다"""
    import json
    os.makedirs(DATA_DIR, exist_ok=True)
    kst = datetime.timezone(datetime.timedelta(hours=9))
    now = datetime.datetime.now(kst).strftime("%Y-%m-%d %H:%M")
    path = os.path.join(DATA_DIR, "ledger.json")
    rows = {r["공고번호"]: r for r in _load(path, [])}
    for t in targets:
        old = rows.get(t["공고번호"], {})
        rows[t["공고번호"]] = {**t, "구분": "대상",
                            "처음확인": old.get("처음확인", now), "갱신": now}
    for t in near:
        if rows.get(t["공고번호"], {}).get("구분") == "대상":
            continue
        old = rows.get(t["공고번호"], {})
        rows[t["공고번호"]] = {**old, **t, "구분": "확인필요",
                            "처음확인": old.get("처음확인", now), "갱신": now}
    out = sorted(_merge_dupes(list(rows.values())),
                 key=lambda r: (str(r.get("개찰일시", "")), r["공고번호"]),
                 reverse=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=1)

    rpath = os.path.join(DATA_DIR, "runs.json")
    runs = _load(rpath, [])
    runs.append({"확인시각": now, "조회기간": f"{date_from} ~ {date_to}",
                 "지역": region, "대상": len(targets), "확인필요": len(near)})
    with open(rpath, "w", encoding="utf-8") as f:
        json.dump(runs[-120:], f, ensure_ascii=False, indent=1)
    log(f"[대장] 대시보드 기록 저장: 누적 {len(out)}건")


# ------------------------------------------------------------
# 메일 본문 / 텔레그램
# ------------------------------------------------------------
def mail_section(targets, near, date_from, date_to):
    head = (f"■ 안전보건대장 작성대상 공사 (총공사금액 50억 이상, "
            f"개찰일 {date_from}~{date_to}): {len(targets)}건")
    lines = [head, ""]
    if not targets:
        lines.append("  오늘은 대상 공사가 없습니다.")
    for i, t in enumerate(targets, 1):
        lines += [f"[{i}] {t['공사명']}"]
        if t.get("공사요약"):
            lines.append(f"  ▶ {t['공사요약']}")
        lines += [
            f"  - 발주기관: {t['발주기관']}",
            f"  - 현장/공종: {t['현장'] or '-'} / {t['공종'] or '-'}",
            f"  - 금액: 추정가격 {_uk(t['추정가격'])} "
            f"(부가세 포함 약 {_uk(t['총공사금액추정'])})",
            f"  - 개찰: {str(t['개찰일시'])[:16]} / 낙찰업체: "
            f"{t['낙찰업체'] or '미정'}"
            + (f" ({t['낙찰구분']}, {t['낙찰률']}%)" if t['낙찰업체'] else ""),
            f"  - 실무담당(통화): {t['실무담당'] or '-'} "
            f"{t['실무전화'] or '(공고문에서 못 찾음)'}",
            f"  - 계약담당: {t['계약담당'] or '-'} {t['계약전화'] or ''}",
        ]
        for o in t.get("기타연락처", []):
            lines.append(f"  - {o.get('구분', '기타')}: {o.get('부서', '')} "
                         f"{o.get('성명', '')} {o.get('전화', '')}".rstrip())
        if t.get("추출방식") == "AI" and t.get("근거"):
            lines.append(f"  - (실무담당 근거: {str(t['근거'])[:100]})")
        for o in t["개요"]:
            lines.append(f"  - {o}")
        lines += [f"  - 공고: {t['URL']}", ""]
    if near:
        lines.append("※ 40~50억 (관급자재 포함 시 50억 넘을 수 있음 — 확인 필요)")
        for t in near:
            lines.append(f"  · {t['공사명']} / {t['발주기관']} / "
                         f"추정가격 {_uk(t['추정가격'])}")
        lines.append("")
    lines.append("─" * 30)
    return lines


def _esc(s):
    return html.escape(str(s or ""), quote=False)


def telegram_messages(targets, near, date_from, date_to):
    msgs = []
    for t in targets:
        lines = [
            "🏗 <b>안전보건대장 대상 공사</b>",
            f"<b>{_esc(t['공사명'])}</b>",
        ]
        if t.get("공사요약"):
            lines.append(f"<i>{_esc(t['공사요약'])}</i>")
        lines += [
            "",
            f"🏢 발주: {_esc(t['발주기관'])}",
            f"📍 현장: {_esc(t['현장'] or '-')} · {_esc(t['공종'] or '-')}",
            f"💰 추정가격 {_uk(t['추정가격'])} (부가세 포함 약 "
            f"{_uk(t['총공사금액추정'])})",
            f"📅 개찰 {_esc(str(t['개찰일시'])[:16])}",
            f"🏆 낙찰: {_esc(t['낙찰업체'] or '미정')}"
            + (f" ({_esc(t['낙찰구분'])}, {_esc(t['낙찰률'])}%)"
               if t['낙찰업체'] else ""),
            "",
            f"📞 <b>실무담당</b>: {_esc(t['실무담당'] or '-')} "
            f"<b>{_esc(t['실무전화'] or '공고문 확인 필요')}</b>",
            f"☎ 계약담당: {_esc(t['계약담당'] or '-')} "
            f"{_esc(t['계약전화'] or '')}",
        ]
        for o in t.get("기타연락처", []):
            lines.append(f"☎ {_esc(o.get('구분', '기타'))}: "
                         f"{_esc(o.get('부서', ''))} {_esc(o.get('성명', ''))} "
                         f"{_esc(o.get('전화', ''))}".rstrip())
        if t["개요"]:
            lines.append("")
            lines += [f"• {_esc(o)}" for o in t["개요"]]
        if t["URL"]:
            lines += ["", f'<a href="{_esc(t["URL"])}">나라장터 공고 보기</a>']
        msgs.append("\n".join(lines))
    if near:
        lines = ["ℹ️ <b>40~50억 공사</b> (관급자재 포함 시 대장 대상일 수 있음)"]
        lines += [f"• {_esc(t['공사명'])} / {_esc(t['발주기관'])} / "
                  f"{_uk(t['추정가격'])}" for t in near]
        msgs.append("\n".join(lines))
    return msgs


def send_telegram(msgs, log=print):
    token = os.environ.get("TELEGRAM_BOT_TOKEN")
    chat = os.environ.get("TELEGRAM_CHAT_ID")
    if not token or not chat:
        log("[대장] 텔레그램 설정 없음 → 메일만 발송")
        return 0
    sent = 0
    for m in msgs:
        payload = {"chat_id": chat, "text": m[:4000], "parse_mode": "HTML",
                   "disable_web_page_preview": True}
        try:
            r = requests.post(f"https://api.telegram.org/bot{token}/sendMessage",
                              data=payload, timeout=30)
            if r.status_code != 200:            # 서식 오류 시 서식 없이 재전송
                payload.pop("parse_mode")
                payload["text"] = re.sub(r"<[^>]+>", "", m)[:4000]
                r = requests.post(
                    f"https://api.telegram.org/bot{token}/sendMessage",
                    data=payload, timeout=30)
            if r.status_code == 200:
                sent += 1
            else:
                log(f"[대장] 텔레그램 전송 실패: HTTP {r.status_code}")
        except Exception as e:
            log(f"[대장] 텔레그램 전송 오류: {e}")
    return sent
