"""
STEP 4: test the dashboard's upload checks without opening a browser.

Converts the three quarter files to JSON rows, then runs test_upload_checks.js with Node.js, which loads the
dashboard's own JavaScript and feeds it those rows.
Expected result: the clean Dec'26 file raises 0 flags; the FAULTY file raises 3
(TCS EBITDA % out of range, Wipro DSO text, unknown company Mphasis); Infosys's blank ROCE counts as missing.
Needs Node.js installed (node --version). Run after steps 1 to 3:  python step4_test_upload_checks.py
"""
import json, subprocess
from pathlib import Path
from openpyxl import load_workbook
BASE=Path(__file__).resolve().parent.parent
WORK=BASE/"04_Backend"/"_work"
for n in ["Sep26_Peer_Data","TEST_Dec26_Peer_Data","TEST_Dec26_FAULTY_Peer_Data"]:
    ws=load_workbook(BASE/"02_Incoming_Quarters"/f"{n}.xlsx")["Data"]
    json.dump([list(r) for r in ws.iter_rows(values_only=True)],open(WORK/f"{n}.json","w"))
subprocess.run(["node",str(BASE/"04_Backend"/"test_upload_checks.js"),str(WORK)],check=True)
