"""
STEP 2: create the quarter files in the upload layout (one row per company: Company, Quarter, 25 metrics).

Creates
  02_Incoming_Quarters/Sep26_Peer_Data.xlsx          real values from their sheet
  02_Incoming_Quarters/TEST_Dec26_Peer_Data.xlsx     SAMPLE numbers (Sep'26 moved by up to 3 percent), not real data
  02_Incoming_Quarters/TEST_Dec26_FAULTY_Peer_Data.xlsx   deliberate faults to show the checks
        (TCS EBITDA % = 24, Infosys ROCE blank, Wipro DSO = "n/a", unknown company Mphasis)
  03_Output/Quarter_File_Template.xlsx                empty layout + instructions (keep it OUT of 02_Incoming_Quarters)
The sheet must be called "Data" and the header row must not change: the dashboard and Power BI match columns by name.
Run after step 1:  python step2_make_quarter_files.py
"""
import json, copy
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
from pathlib import Path
BASE=Path(__file__).resolve().parent.parent
WORK=BASE/"04_Backend"/"_work"
d=json.load(open(WORK/"clean.json")); CO=[c[0] for c in d["companies"]]; M=[m[0] for m in d["metrics"]]; U={m[0]:m[2] for m in d["metrics"]}; data=d["data"]
F="Arial"; hf=Font(name=F,bold=True,color="FFFFFF",size=10); fill=PatternFill("solid",fgColor="1F3A5F"); bf=Font(name=F,size=10)
FMT={"%":"0.0%","x":'0.0"x"',"INR Cr":"#,##0","days":"0","ratio":"0.00","count":"#,##0","Cr per emp":"0.00","Bn (confirm USD)":"0.00"}
def write(path, quarter, rows, note):
    wb=Workbook(); ws=wb.active; ws.title="Data"
    hdr=["Company","Quarter"]+M
    for i,h in enumerate(hdr,1):
        c=ws.cell(1,i,h); c.font=hf; c.fill=fill; c.alignment=Alignment(wrap_text=True,horizontal="center",vertical="center"); ws.column_dimensions[L(i)].width=14 if i>2 else 24
    ws.row_dimensions[1].height=42; ws.freeze_panes="C2"
    for r,(co,vals) in enumerate(rows,2):
        ws.cell(r,1,co).font=bf; ws.cell(r,2,quarter).font=bf
        for k,m in enumerate(M,3):
            v=vals.get(m); c=ws.cell(r,k,v); c.font=bf
            if isinstance(v,(int,float)): c.number_format=FMT[U[m]]
    rd=wb.create_sheet("README")
    for i,t in enumerate(note,1): rd.cell(i,1,t).font=bf
    rd.column_dimensions["A"].width=110
    wb.save(path)
base=[(c,dict(data[c])) for c in CO]
OUT=str(BASE/"02_Incoming_Quarters")+"/"; (BASE/"02_Incoming_Quarters").mkdir(exist_ok=True)
write(OUT+"Sep26_Peer_Data.xlsx","Sep'26",base,["Real values copied from 'Sample File - Peer Data Reference.xlsx'. Blank means NA or an error in their sheet.","Sheet 'Data' is the only sheet the query reads. Keep the header row exactly as it is."])
# TEST Dec'26: deterministic small moves (+/-3%), clearly labelled
def tweak(co,m,v):
    if v is None: return None
    k=(sum(ord(ch) for ch in co+m))%7-3
    nv=v*(1+k/100)
    if U[m]=="count": return round(nv)
    return round(nv,4)
test=[(c,{m:tweak(c,m,data[c][m]) for m in M}) for c in CO]
write(OUT+"TEST_Dec26_Peer_Data.xlsx","Dec'26",test,["TEST FILE. These are not real Dec'26 results.","Each Sep'26 value was moved by up to 3 percent so the refresh demo shows a new quarter. Delete this file after the demo."])
# faulty variant
bad=copy.deepcopy(test)
bad[0][1]["EBITDA %"]=24            # TCS typed as 24 instead of 0.24
bad[1][1]["ROCE%"]=None             # Infosys blank
bad[3][1]["DSO (AR)"]="n/a"         # Wipro text in a number cell
bad.append(("Mphasis",{m:test[0][1][m] for m in M}))  # unknown company
write(OUT+"TEST_Dec26_FAULTY_Peer_Data.xlsx","Dec'26",bad,["TEST FILE WITH DELIBERATE FAULTS. Use it instead of TEST_Dec26_Peer_Data.xlsx, never together.","TCS EBITDA % = 24 (should be 0.24); Infosys ROCE% blank; Wipro DSO = 'n/a' text; Mphasis is not in Company_Master."])
# template (keep OUTSIDE the incoming folder)
wb=Workbook(); ws=wb.active; ws.title="Data"
for i,h in enumerate(["Company","Quarter"]+M,1):
    c=ws.cell(1,i,h); c.font=hf; c.fill=fill; c.alignment=Alignment(wrap_text=True,horizontal="center",vertical="center"); ws.column_dimensions[L(i)].width=14 if i>2 else 24
ws.row_dimensions[1].height=42; ws.freeze_panes="C2"
rd=wb.create_sheet("README")
lines=["How to use this template","1. Fill one row per company on sheet 'Data' (rows 2 to 13). Type the quarter label like Dec'26 in the Quarter column.",
"2. Percentages as fractions (0.24 for 24 percent). Leave a cell empty when the company did not report it. Do not type NA.",
"3. Keep the header row exactly as it is. Save as QuarterName_Peer_Data.xlsx and drop it in 02_Incoming_Quarters.",
"4. Do not store this template in 02_Incoming_Quarters.","","Example row (format only, TCS Sep'26 values):"]
for i,t in enumerate(lines,1): rd.cell(i,1,t).font=bf
for k,h in enumerate(["Company","Quarter"]+M,1): rd.cell(9,k,h).font=Font(name=F,bold=True,size=10)
ex=["TCS","Sep'26"]+[data["TCS"][m] for m in M]
for k,v in enumerate(ex,1): rd.cell(10,k,v).font=bf
rd.column_dimensions["A"].width=110
(BASE/"03_Output").mkdir(exist_ok=True); wb.save(BASE/"03_Output"/"Quarter_File_Template.xlsx")
print("ok")
