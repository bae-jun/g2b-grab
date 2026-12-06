"""대시보드에서 누른 '바로 발송'을 처리한다.

대시보드가 보낸 견적서(HTML)를 크롬으로 PDF로 만들고, 받는 사람에게 메일로 보낸다.
저장소가 공개라 실행 기록(로그)도 공개된다. 그래서 받는 사람·내용은 절대 출력하지 않는다.
입력값은 이벤트 파일(GITHUB_EVENT_PATH)에서 직접 읽는다 (env로 넘기면 로그에 찍힘).

보내는 계정: QUOTE_SMTP_* 가 있으면 그것, 없으면 리포트용 SMTP_* 를 쓴다.
→ 나중에 사업자 메일로 바꿀 때는 QUOTE_SMTP_* 만 등록하면 된다.
"""
import base64
import gzip
import html
import json
import os
import re
import shutil
import smtplib
import ssl
import subprocess
import sys
import tempfile
from email.headerregistry import Address
from email.message import EmailMessage
from email.utils import formataddr

MAIL_RE = re.compile(r"^[^@\s,;<>]+@[^@\s,;<>]+\.[A-Za-z]{2,}$")


def env(name, fallback=None):
    v = os.environ.get("QUOTE_" + name) or os.environ.get(name)
    return v if v else fallback


def load_payload():
    with open(os.environ["GITHUB_EVENT_PATH"], encoding="utf-8") as f:
        ev = json.load(f)
    raw = ev["inputs"]["payload"]
    data = gzip.decompress(base64.b64decode(raw)).decode("utf-8")
    return json.loads(data)


def chrome():
    for c in ("google-chrome", "google-chrome-stable", "chromium", "chromium-browser"):
        p = shutil.which(c)
        if p:
            return p
    sys.exit("크롬을 찾지 못함")


def to_pdf(html_doc, out):
    with tempfile.TemporaryDirectory() as d:
        src = os.path.join(d, "q.html")
        with open(src, "w", encoding="utf-8") as f:
            f.write(html_doc)
        subprocess.run([chrome(), "--headless=new", "--disable-gpu", "--no-sandbox",
                        "--no-pdf-header-footer", "--virtual-time-budget=8000",
                        f"--print-to-pdf={out}", "file://" + src],
                       check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=120)
    if not os.path.exists(out) or os.path.getsize(out) < 2000:
        sys.exit("PDF 생성 실패")


HERE = os.path.dirname(os.path.abspath(__file__))
YT_URL = "https://www.youtube.com/@%EC%95%8C%EC%93%B8%EC%95%88%EC%A0%84"   # @알쓸안전
BLOG_URL = "https://blog.naver.com/07safety"


def body_html(text):
    paras = [html.escape(x).replace("\n", "<br>") for x in text.strip().split("\n\n")]
    return ('<div style="font-family:\'Malgun Gothic\',\'Apple SD Gothic Neo\',sans-serif;'
            'font-size:14px;line-height:1.7;color:#222">'
            + "".join(f'<p style="margin:0 0 14px">{x}</p>' for x in paras) + "</div>")


def sig_text(sig):
    who = " / ".join(x for x in (sig.get("name"), sig.get("ceo") and "대표 " + sig["ceo"],
                                  sig.get("tel"), sig.get("mail")) if x)
    out = ["--", who] if who else []
    if sig.get("channel"):
        out += ["", "알쓸안전 · 알아두면 쓸모있는 안전지식",
                "유튜브 youtube.com/@알쓸안전 : " + YT_URL, "블로그 blog.naver.com/07safety : " + BLOG_URL]
    return "\n".join(out)


def sig_html(sig):
    e = lambda v: html.escape(str(v or ""))
    font = "font-family:'Malgun Gothic','Apple SD Gothic Neo',sans-serif;"
    who = ""
    if sig.get("name"):
        line2 = " &nbsp;|&nbsp; ".join(x for x in (
            e(sig.get("tel")),
            f'<a href="mailto:{e(sig.get("mail"))}" style="color:#1a56db;text-decoration:none">{e(sig.get("mail"))}</a>' if sig.get("mail") else "",
        ) if x)
        who = (f'<div style="font-size:15px;font-weight:700;color:#111">{e(sig["name"])}'
               + (f' <span style="font-weight:400;color:#555;font-size:13px">대표 {e(sig.get("ceo"))}</span>' if sig.get("ceo") else "")
               + "</div>"
               + (f'<div style="font-size:13px;color:#444;margin-top:2px">{line2}</div>' if line2 else "")
               + (f'<div style="font-size:12px;color:#777;margin-top:1px">{e(sig.get("addr"))}</div>' if sig.get("addr") else ""))
    ch = ""
    if sig.get("channel"):
        lines = "".join(f'<div style="font-size:12.5px;color:#444;line-height:1.6">· {e(x)}</div>' for x in (sig.get("lines") or []))

        def qr(cid, url, tag, color, label, shown):
            return (f'<td style="padding:0 0 0 14px;text-align:center;vertical-align:top;{font}">'
                    f'<a href="{url}" style="text-decoration:none"><img src="cid:{cid}" width="78" height="78" alt="{label} QR" style="display:block;margin:0 auto 4px;border:0"></a>'
                    f'<span style="display:inline-block;background:{color};color:#fff;font-size:10.5px;font-weight:700;border-radius:3px;padding:0 6px">{tag}</span>'
                    f'<div style="font-size:12px;font-weight:700;color:#222;margin-top:2px">{label}</div>'
                    f'<a href="{url}" style="font-size:11px;color:#1a56db;text-decoration:none">{shown}</a></td>')
        ch = (f'<table role="presentation" cellpadding="0" cellspacing="0" style="margin-top:12px;border-collapse:collapse"><tr>'
              f'<td style="vertical-align:middle;padding-right:6px;{font}">'
              f'<div style="font-size:14.5px;font-weight:700;color:#111">알쓸안전 <span style="font-weight:400;font-size:12px;color:#555">알아두면 쓸모있는 안전지식</span></div>'
              f'{lines}</td>'
              + qr("ytqr", YT_URL, "YouTube", "#e00", "짧은 영상으로 보기", "youtube.com/@알쓸안전")
              + qr("blogqr", BLOG_URL, "blog", "#03c75a", "법령·실무 해설 읽기", "blog.naver.com/07safety")
              + "</tr></table>")
    if not (who or ch):
        return ""
    return (f'<div style="{font}margin-top:22px;padding-top:12px;border-top:2px solid #333;max-width:620px">'
            f"{who}{ch}</div>")


def main():
    p = load_payload()
    to = [a.strip() for a in re.split(r"[,;\s]+", p.get("to", "")) if a.strip()]
    if not to or not all(MAIL_RE.match(a) for a in to) or len(to) > 5:
        sys.exit("받는 메일 주소가 올바르지 않음")

    pdf = os.path.join(tempfile.gettempdir(), "quote.pdf")
    to_pdf(p["html"], pdf)
    print(f"PDF 생성: {os.path.getsize(pdf):,} bytes")

    host, port = env("SMTP_HOST"), int(env("SMTP_PORT", "465"))
    user, pw = env("SMTP_USER"), env("SMTP_PASS")
    sender = env("MAIL_FROM", user)
    if not (host and user and pw):
        sys.exit("메일 계정 설정 없음")

    msg = EmailMessage()
    msg["Subject"] = p.get("subject") or "견적서"
    msg["From"] = formataddr((p.get("from_name") or "", sender))
    msg["To"] = ", ".join(to)
    reply = (p.get("reply_to") or "").strip()
    if reply and MAIL_RE.match(reply) and reply.lower() != sender.lower():
        msg["Reply-To"] = reply
    body = p.get("body") or "견적서를 보내드립니다."
    sig = p.get("sig") or {}
    msg.set_content(body + "\n\n" + sig_text(sig))          # 글자만 보이는 메일 앱용
    msg.add_alternative(body_html(body) + sig_html(sig), subtype="html")
    if sig.get("channel"):                                  # 서명 속 QR 그림 (메일 안에 붙임)
        html_part = msg.get_payload()[-1]
        for cid, fn in (("ytqr", "yt-qr.png"), ("blogqr", "blog-qr.png")):
            with open(os.path.join(HERE, "docs", fn), "rb") as f:
                html_part.add_related(f.read(), maintype="image", subtype="png", cid=f"<{cid}>",
                                      filename=fn, disposition="inline")
    with open(pdf, "rb") as f:
        msg.add_attachment(f.read(), maintype="application", subtype="pdf",
                           filename=p.get("filename") or "견적서.pdf")

    # 보낸 기록을 남기려고 내 주소로 숨은참조
    bcc = [b for b in {sender, os.environ.get("QUOTE_BCC") or ""} if b]
    rcpts = to + [b for b in bcc if b.lower() not in {a.lower() for a in to}]

    ctx = ssl.create_default_context()
    if port == 465:
        with smtplib.SMTP_SSL(host, port, context=ctx) as s:
            s.login(user, pw)
            s.send_message(msg, to_addrs=rcpts)
    else:
        with smtplib.SMTP(host, port) as s:
            s.starttls(context=ctx)
            s.login(user, pw)
            s.send_message(msg, to_addrs=rcpts)
    print(f"발송 완료 (받는 사람 {len(to)}명)")


if __name__ == "__main__":
    main()
