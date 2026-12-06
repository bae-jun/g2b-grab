"""대시보드에서 누른 '바로 발송'을 처리한다.

대시보드가 보낸 견적서(HTML)를 크롬으로 PDF로 만들고, 받는 사람에게 메일로 보낸다.
저장소가 공개라 실행 기록(로그)도 공개된다. 그래서 받는 사람·내용은 절대 출력하지 않는다.
입력값은 이벤트 파일(GITHUB_EVENT_PATH)에서 직접 읽는다 (env로 넘기면 로그에 찍힘).

보내는 계정: QUOTE_SMTP_* 가 있으면 그것, 없으면 리포트용 SMTP_* 를 쓴다.
→ 나중에 사업자 메일로 바꿀 때는 QUOTE_SMTP_* 만 등록하면 된다.
"""
import base64
import gzip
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
    msg.set_content(p.get("body") or "견적서를 보내드립니다.")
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
