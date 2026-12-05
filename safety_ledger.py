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


def _region_keywords(g, region):
    kws = list(g["RGN_NAME_KEYWORDS"].get(region, [region]))
    kws += [k for k in g["INSTT_KEYWORDS"].get(region, []) if k not in kws]
    return kws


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
    log(f"[대장] 전국 공고 {len(latest)}건 중 {region} 현장 "
        f"50억 이상 {len(targets)}건, 40~50억 {len(near)}건")

    use_ai = bool(os.environ.get("ANTHROPIC_API_KEY"))

    def detail(total, prc, it):
        no = str(it.get("bidNtceNo", ""))
        name = it.get("bidNtceNm", "")
        w = g["winner_of"](g["fetch_openg"](no, task) or {})
        phone, ctx, src, dept, person, via = g["scan_attachments"](
            it, 4, use_ai, name)
        dept = (f"{dept} {person}".strip() if (dept or person)
                else g["dept_of"](ctx))
        return {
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
            "개요": _overview(g, it),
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
                 "추정가격": prc, "총공사금액추정": total,
                 "URL": it.get("bidNtceDtlUrl") or ""} for total, prc, it in near]
    return out, near_out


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
        lines += [
            f"[{i}] {t['공사명']}",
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
