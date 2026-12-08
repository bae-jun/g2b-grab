# 임시: 설계용역 수집을 실제 데이터로 시험 (최근 N일). 끝나면 지운다
import os, sys, datetime
import daily_report as dr
stub, _ = dr.build_stub({}, {"SERVICE_KEY": os.environ["SERVICE_KEY"]})
stub.button = lambda *a, **k: False
sys.modules["streamlit"] = stub
g = {"__name__": "__main__"}
try:
    exec(compile(open("app.py", encoding="utf-8").read(), "app.py", "exec"), g)
except stub.StopException:
    pass
import design_watch as dw
today = datetime.date.today()
d_from = today - datetime.timedelta(days=int(os.environ.get("DAYS", "21")))
t, n = dw.find_designs(g, d_from, today, "경상남도")
dw.save_designs(t, n)
os.makedirs("out", exist_ok=True)
open("out/mail.txt", "w", encoding="utf-8").write("\n".join(dw.mail_lines(t, n, d_from, today)))
import shutil; shutil.copy("docs/data/design.json", "out/design.json")
