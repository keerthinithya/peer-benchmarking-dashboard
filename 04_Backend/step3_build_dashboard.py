"""
STEP 3: build the HTML dashboard.

dashboard_template.html holds the page (HTML, CSS, JavaScript) with a placeholder  __DATA__ .
This script replaces the placeholder with the cleaned values (12 companies x 25 metrics, as arrays) and writes
  03_Output/peer_dashboard.html      (the file you open or send)
  04_Backend/_work/dash.js           (just the JavaScript, used by the test in step 4)
Run after step 1:  python step3_build_dashboard.py
"""
import json, re
from pathlib import Path
BASE=Path(__file__).resolve().parent.parent
WORK=BASE/"04_Backend"/"_work"
d=json.load(open(WORK/"clean.json"))
companies=[[c[0],c[1]] for c in d["companies"]]                 # [name, tier]
metrics=[[m[0],m[1],m[2],m[3]] for m in d["metrics"]]           # [name, category, unit, better when]
names=[m[0] for m in metrics]
values={c:[None if d["data"][c][m] is None else round(d["data"][c][m],6) for m in names] for c in d["data"]}   # None = blank
payload=json.dumps({"c":companies,"m":metrics,"q":"Sep'26","v":values},separators=(",",":"))
html=(BASE/"04_Backend"/"dashboard_template.html").read_text(encoding="utf-8").replace("__DATA__",payload)
(BASE/"03_Output").mkdir(exist_ok=True)
(BASE/"03_Output"/"peer_dashboard.html").write_text(html,encoding="utf-8")
script=re.findall(r"<script>(.*?)</script>",html,re.S)[0]
(WORK/"dash.js").write_text(script,encoding="utf-8")
print("dashboard written:",len(html),"characters")
