"""
OPTIONAL backend route: builds the report when it is asked for and returns it as a download. No PDF is stored anywhere.

How it works
  1. The browser (or a link) calls   /report?quarter=Sep'26   (quarter is optional; default is the latest quarter)
  2. This route runs step5_generate_report.py, which reads the quarter files in 02_Incoming_Quarters,
     applies the same checks as the dashboard and builds the PDF in a temporary folder.
  3. The PDF is sent back with "attachment", so the browser downloads it, and the temporary folder is deleted.

Run:  python -m pip install flask openpyxl matplotlib reportlab
      python report_api.py        then open  http://localhost:5000/report
Limit: it reads the files in 02_Incoming_Quarters. Files uploaded in the browser are not sent here unless you add an upload route.
"""
import io, os, subprocess, sys, tempfile
from pathlib import Path
from flask import Flask, request, send_file, abort

HERE = Path(__file__).resolve().parent
app = Flask(__name__)

@app.get("/report")
def report():
    quarter = request.args.get("quarter", "").strip()
    with tempfile.TemporaryDirectory() as tmp:
        cmd = [sys.executable, str(HERE / "step5_generate_report.py")] + ([quarter] if quarter else [])
        done = subprocess.run(cmd, env={**os.environ, "REPORT_DIR": tmp}, capture_output=True, text=True)
        pdfs = sorted(Path(tmp).glob("*.pdf"))
        if done.returncode != 0 or not pdfs:
            abort(500, description=done.stderr[-500:] or "Report could not be built")
        data, name = pdfs[0].read_bytes(), pdfs[0].name
    return send_file(io.BytesIO(data), mimetype="application/pdf", as_attachment=True, download_name=name)

if __name__ == "__main__":
    app.run(port=5000)
