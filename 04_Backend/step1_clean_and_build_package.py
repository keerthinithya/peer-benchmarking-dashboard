"""
STEP 1: read their sheet, clean it, and build the verified data package.

What it does, in order
  1. Opens 01_Raw/Sample File - Peer Data Reference.xlsx (values only, no formulas).
  2. Finds the real header row (the row where column B says "Particulars") and maps the 25 metric names to columns.
  3. Picks the 12 company rows by name. NA, #REF! and #DIV/0! cells become blank (None). Nothing is turned into zero.
  4. Saves the clean values to _work/clean.json (used by steps 2 and 3).
  5. Writes 03_Output/Peer_Data_Package.xlsx with: Fact_Metrics (300 rows), the three master tables,
     Reconciliation (every cell compared with their sheet), Tier_Avg_Check, Issues_Log, Summary.
     Status, Reconciliation and Tier_Avg_Check are live Excel formulas, so they calculate when opened in Excel.
Run:  python step1_clean_and_build_package.py     (needs: pip install openpyxl)
"""
import json, math
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L

from pathlib import Path
BASE=Path(__file__).resolve().parent.parent          # Peer_Dashboard folder (this script lives in 04_Backend)
SRC=BASE/"01_Raw"/"Sample File - Peer Data Reference.xlsx"   # their sheet, never edited
WORK=BASE/"04_Backend"/"_work"; WORK.mkdir(exist_ok=True)     # intermediate files
OUTDIR=BASE/"03_Output"; OUTDIR.mkdir(exist_ok=True)
wb = load_workbook(SRC, data_only=True); ws = wb["Benchmarking - Peers"]
norm = lambda s: " ".join(str(s).split()) if s is not None else ""
H=4; cols={}
for c in range(1, ws.max_column+1):
    h=norm(ws.cell(H,c).value)
    if h and h not in cols: cols[h]=c

# master data (same as built in Power BI)
M=[("Revenue Multiple","Valuation","x","Neutral"),("EBITDA Multiple","Valuation","x","Neutral"),("PE (as on 3 December 2026)","Valuation","x","Neutral"),
("Revenue","Financial","INR Cr","Higher"),("Rev CAGR 5Y","Financial","%","Higher"),("Rev CAGR 3Y","Financial","%","Higher"),("Constant currency YoY%","Financial","%","Higher"),
("Annual Rev Growth - TTM","Financial","%","Higher"),("GM%","Financial","%","Higher"),("SG&A %","Financial","%","Lower"),("EBITDA %","Financial","%","Higher"),("PAT %","Financial","%","Higher"),
("GM% / SG&A %","Financial","x","Higher"),("ROCE%","Financial","%","Higher"),("Debt Equity Ratio (LT)","Financial","ratio","Lower"),("Div Yld%","Financial","%","Neutral"),
("Rev/Emp in Rs. Cr.","Business","Cr per emp","Higher"),("DSO (AR)","Business","days","Lower"),("West %","Business","%","Neutral"),("Top 5 %","Business","%","Neutral"),
("Women %","Business","%","Higher"),("LTM Attrition %","Business","%","Lower"),("TTM Revenue","Helper","INR Cr","Neutral"),("No. of employees","Helper","count","Neutral"),("Revenue in Bn","Helper","Bn (confirm USD)","Neutral")]
METRICS=[m[0] for m in M]; UNIT={m[0]:m[2] for m in M}
CO=[("TCS","Tier I","Mar"),("Infosys","Tier I","Mar"),("HCL","Tier I","Mar"),("Wipro","Tier I","Mar"),("Tech Mahindra","Tier I","Mar"),("LTM","Tier I","Mar"),
("Co-Forge","Tier II","Mar"),("Persistent Systems","Tier II","Mar"),("Hexaware","Tier II","Dec"),("Happiest minds","Tier III","Mar"),("Fractal Analytics","Tier III","Mar"),("Latent View Analytics","Tier III","Mar")]
TIER={c[0]:c[1] for c in CO}
FMT={"%":"0.0%","x":'0.0"x"',"INR Cr":"#,##0","days":"0","ratio":"0.00","count":"#,##0","Cr per emp":"0.00","Bn (confirm USD)":"0.00"}

rows={}; avgs={}
for r in range(H+1, ws.max_row+1):
    name=norm(ws.cell(r,2).value)
    if name in TIER: rows[name]=r
    elif name.startswith("Average of Tier"): avgs[name.replace("Average of ","")]=r
assert len(rows)==12, rows

def val(r,m):
    v=ws.cell(r,cols[m]).value
    return float(v) if isinstance(v,(int,float)) and not isinstance(v,bool) else None
def raw(r,m):
    return ws.cell(r,cols[m]).value

data={}  # company -> metric -> value/None
for co,r in rows.items():
    data[co]={m:val(r,m) for m in METRICS}
json.dump({"companies":CO,"metrics":M,"data":data}, open(WORK/"clean.json","w"))
miss=[(c,m) for c in data for m in METRICS if data[c][m] is None]
print("cells",12*25,"missing",len(miss))
from collections import Counter
print(Counter(m for c,m in miss))

# ---------- package workbook
F="Arial"
hf=Font(name=F,bold=True,color="FFFFFF",size=10); hfill=PatternFill("solid",fgColor="1F3A5F")
bf=Font(name=F,size=10); bold=Font(name=F,size=10,bold=True)
def head(ws_,row,vals,widths=None):
    for i,v in enumerate(vals,1):
        c=ws_.cell(row,i,v); c.font=hf; c.fill=hfill; c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
    if widths:
        for i,w in enumerate(widths,1): ws_.column_dimensions[L(i)].width=w
    ws_.freeze_panes=ws_.cell(row+1,1)

out=Workbook()
# Summary
S=out.active; S.title="Summary"
# Fact
Fm=out.create_sheet("Fact_Metrics")
head(Fm,1,["Company","Period","Tier","Metric","Value","Quarter","Status"],[24,10,10,32,14,10,10])
r=2; fact_row={}
for co,tier,_ in CO:
    for m in METRICS:
        v=data[co][m]
        period=norm(ws.cell(rows[co],3).value)
        Fm.cell(r,1,co); Fm.cell(r,2,period); Fm.cell(r,3,tier); Fm.cell(r,4,m)
        c=Fm.cell(r,5,v); c.number_format=FMT[UNIT[m]]
        Fm.cell(r,6,"Sep'26")
        Fm.cell(r,7,f'=IF(E{r}="","Missing","OK")')
        for k in range(1,8): Fm.cell(r,k).font=bf
        fact_row[(co,m)]=r; r+=1
LASTF=r-1
# masters
Cm=out.create_sheet("Company_Master"); head(Cm,1,["Company","Tier","FYE"],[26,12,8])
for i,(a,b,c_) in enumerate(CO,2):
    for k,v in enumerate((a,b,c_),1): Cm.cell(i,k,v).font=bf
Mm=out.create_sheet("Metric_Master"); head(Mm,1,["Metric","Category","Unit","Better_When","Sort_Order"],[32,12,18,12,10])
for i,(a,b,c_,d) in enumerate(M,2):
    for k,v in enumerate((a,b,c_,d,i-1),1): Mm.cell(i,k,v).font=bf
Qm=out.create_sheet("Quarter_Calendar"); head(Qm,1,["Quarter","Quarter_End","Sort_Order","FY_Label"],[12,14,10,12])
import datetime as dt
Q=[("Jun'25",dt.date(2025,6,30),"Q1 FY26"),("Sep'25",dt.date(2025,9,30),"Q2 FY26"),("Dec'25",dt.date(2025,12,31),"Q3 FY26"),("Mar'26",dt.date(2026,3,31),"Q4 FY26"),
("Jun'26",dt.date(2026,6,30),"Q1 FY27"),("Sep'26",dt.date(2026,9,30),"Q2 FY27"),("Dec'26",dt.date(2026,12,31),"Q3 FY27"),("Mar'27",dt.date(2027,3,31),"Q4 FY27")]
for i,(a,b,c_) in enumerate(Q,2):
    Qm.cell(i,1,a); x=Qm.cell(i,2,b); x.number_format="dd-mmm-yyyy"; Qm.cell(i,3,i-1); Qm.cell(i,4,c_)
    for k in range(1,5): Qm.cell(i,k).font=bf

# Reconciliation (every one of the 300 cells)
Rc=out.create_sheet("Reconciliation")
head(Rc,1,["Company","Metric","Source cell","Value in their sheet","Value in cleaned table","Result"],[24,32,12,20,20,14])
for i,(co,m) in enumerate(fact_row.keys(),2):
    sr=rows[co]; sc=cols[m]
    Rc.cell(i,1,co); Rc.cell(i,2,m); Rc.cell(i,3,f"{L(sc)}{sr}")
    rv=raw(sr,m)
    if isinstance(rv,str) and rv.startswith("#"): rv="(error in source)"
    Rc.cell(i,4, rv if rv is not None else "(blank)")
    fr=fact_row[(co,m)]
    Rc.cell(i,5,f'=IF(Fact_Metrics!E{fr}="","",Fact_Metrics!E{fr})')
    Rc.cell(i,6,f'=IF(AND(ISNUMBER(D{i}),ISNUMBER(E{i})),IF(ABS(D{i}-E{i})<0.0000001,"Match","DIFF"),IF(AND(NOT(ISNUMBER(D{i})),E{i}=""),"Blank kept","CHECK"))')
    for k in range(1,7): Rc.cell(i,k).font=bf
    Rc.cell(i,4).number_format="0.0000"; Rc.cell(i,5).number_format="0.0000"
LASTR=Rc.max_row

# Tier averages check
T=out.create_sheet("Tier_Avg_Check")
head(T,1,["Tier","Metric","Dashboard average (blanks ignored)","Average in their sheet","Difference","Comment"],[10,32,22,20,12,44])
i=2
for tier in ["Tier I","Tier II","Tier III"]:
    ar=avgs[tier]
    for m in METRICS:
        T.cell(i,1,tier); T.cell(i,2,m)
        T.cell(i,3,f'=IFERROR(AVERAGEIFS(Fact_Metrics!$E$2:$E${LASTF},Fact_Metrics!$C$2:$C${LASTF},A{i},Fact_Metrics!$D$2:$D${LASTF},B{i}),"")')
        tv=raw(ar,m)
        if isinstance(tv,str) and tv.startswith("#"): tv="(error in source)"
        T.cell(i,4, tv if tv is not None else "(blank)")
        T.cell(i,5,f'=IF(AND(ISNUMBER(C{i}),ISNUMBER(D{i})),C{i}-D{i},"n/a")')
        T.cell(i,6,f'=IF(AND(ISNUMBER(C{i}),NOT(ISNUMBER(D{i}))),"Their sheet shows no average; dashboard calculates one",IF(ISNUMBER(E{i}),IF(ABS(E{i})>0.0005,"Differs: check rounding or source","OK"),"OK"))')
        for k in range(1,7): T.cell(i,k).font=bf
        for k in (3,4,5): T.cell(i,k).number_format="0.0000"
        i+=1
LASTT=i-1

# Issues log
I=out.create_sheet("Issues_Log")
head(I,1,["#","Location in their sheet","Issue","Impact","Handling in the build","Confirm with them?"],[5,28,46,34,40,14])
issues=[
("Column J, all 12 rows","Constant currency YoY% shows a broken-reference error (REF error) for every company","Metric has no data","Kept as a Missing metric; shown on the Data Quality page","Yes"),
("Column K to Y, scattered","NA entries: "+", ".join(sorted({f"{c}: {m}" for c,m in miss if m!="Constant currency YoY%"})),"Blank values in some averages","Loaded as null with Status = Missing; averages ignore blanks and show the count used","Yes"),
("Fractal Analytics, In INR cr. column","Divide-by-zero error in a helper column","Helper column not used","Column dropped","No"),
("Period column","Mixed labels: H1'27 for 11 companies and Q3 CY26 for Hexaware (December year-end)","Quarters would not align","Both mapped to the quarter ending Sep'26; Hexaware calendar noted in Company_Master","Yes"),
("Requirement text","Jun'25 is called FY25, but under an April to March year it is Q1 FY26","Fiscal label may be wrong","Quarter_Calendar uses Q1 FY26; flagged for confirmation","Yes"),
("Index link (cell R1)","Link opens a file that does not exist","Unknown extra definitions","Ignored","Yes"),
("Company name 'LTM'","Probably LTIMindtree","Name mismatch with filings","Kept as 'LTM' until confirmed","Yes"),
("Latent View row","Revenue 1,148 but TTM revenue 1,111","Two revenue figures for one company","Both loaded as separate metrics","Yes"),
("Tier III average row","GM%, SG&A % and GM%/SG&A show NA although all three companies have GM% and SG&A %","Their average understates available data","Dashboard calculates the averages (see Tier_Avg_Check)","Info"),
("Definitions block","No formulas given for EBITDA %, multiples, DSO, West %, Top 5 %, Women %, attrition, TTM growth, constant currency","Cannot recalculate from filings yet","Listed as to confirm","Yes"),
("Rev/Emp and employees","Employee counts have decimals, which suggests an average headcount","Rev/Emp basis unclear","Loaded as given","Yes"),
("Revenue in Bn","Looks like a USD figure, unit not stated","Unit ambiguity","Loaded as given and labelled 'Bn (confirm USD)'","Yes"),
("Whole sheet","One snapshot only (Sep'26); Jun'25 to Jun'26 history is not in the file","Trend page has one real point","Quarters left empty, not invented","Yes"),
]
for n,t in enumerate(issues,2):
    I.cell(n,1,n-1)
    for k,v in enumerate(t,2):
        c=I.cell(n,k,v); c.alignment=Alignment(wrap_text=True,vertical="top")
    for k in range(1,7): I.cell(n,k).font=bf

# Summary sheet
S["A1"]="Peer benchmarking: verified data package"; S["A1"].font=Font(name=F,bold=True,size=14,color="1F3A5F")
S["A2"]="Source: Sample File - Peer Data Reference.xlsx (sheet 'Benchmarking - Peers'). Only their sheet was used; nothing was added from outside."; S["A2"].font=bf
rowsS=[("Cells expected (12 companies x 25 metrics)",f"=COUNTA(Fact_Metrics!A2:A{LASTF})"),
("Cells with a number",f'=COUNTIF(Fact_Metrics!G2:G{LASTF},"OK")'),
("Cells missing (blank in the cleaned table)",f'=COUNTIF(Fact_Metrics!G2:G{LASTF},"Missing")'),
("Reconciliation: numbers matching their sheet exactly",f'=COUNTIF(Reconciliation!F2:F{LASTR},"Match")'),
("Reconciliation: numbers that differ",f'=COUNTIF(Reconciliation!F2:F{LASTR},"DIFF")'),
("Reconciliation: blanks kept as blank (NA or error values)",f'=COUNTIF(Reconciliation!F2:F{LASTR},"Blank kept")'),
("Reconciliation: cells needing a manual look",f'=COUNTIF(Reconciliation!F2:F{LASTR},"CHECK")'),
("Tier averages where their sheet shows none but data exists",f'=COUNTIF(Tier_Avg_Check!F2:F{LASTT},"Their sheet shows no average*")'),
("Tier averages that differ from their sheet",f'=COUNTIF(Tier_Avg_Check!F2:F{LASTT},"Differs*")')]
for i,(a,b) in enumerate(rowsS,4):
    S.cell(i,1,a).font=bf; c=S.cell(i,2,b); c.font=bold; c.number_format="0"
S["A14"]="What this proves: the cleaning changed no number. It does not prove their numbers match company filings."; S["A14"].font=Font(name=F,italic=True,size=10)
S["A15"]="Sheets: Fact_Metrics (clean long table), Company_Master, Metric_Master, Quarter_Calendar, Reconciliation, Tier_Avg_Check, Issues_Log."; S["A15"].font=bf
S.column_dimensions["A"].width=64; S.column_dimensions["B"].width=12
out.save(OUTDIR/"Peer_Data_Package.xlsx")
print("saved")
