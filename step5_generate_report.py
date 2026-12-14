"""
STEP 5: generate a separate PDF report (KPI cards, charts, tables, key observations) from the same quarter files the dashboard uses.

Reads    02_Incoming_Quarters/*.xlsx   (one row per company: Company, Quarter, 25 metrics; sheet "Data")
         04_Backend/_work/clean.json   (company tiers and metric details, created by step 1)
Applies  the same checks as the dashboard upload: blanks stay blank, text in number cells and out-of-range values are
         excluded and listed, unknown companies and duplicates are skipped and listed.
Writes   03_Output/Peer_Benchmark_Report_<Quarter>.pdf   (default: latest quarter; or pass a quarter:  python step5_generate_report.py "Sep'26")
The "Key observations" are rule-based sentences computed from the numbers (no AI), so every figure in them is exact.
Needs:   python -m pip install openpyxl matplotlib reportlab
"""
import json, sys, datetime as dt
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from openpyxl import load_workbook
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image, PageBreak, KeepTogether

BASE=Path(__file__).resolve().parent.parent
WORK=BASE/"04_Backend"/"_work"; INQ=BASE/"02_Incoming_Quarters"; OUT=BASE/"03_Output"
(WORK/"charts").mkdir(parents=True,exist_ok=True); OUT.mkdir(exist_ok=True)
NAVY,TEAL,AMBER,RED,GREY,LIGHT="#1F3A5F","#1D9E75","#E3A008","#C0392B","#5F6B7A","#F4F6F8"
TIERS=["Tier I","Tier II","Tier III"]; TCOL={"Tier I":NAVY,"Tier II":TEAL,"Tier III":AMBER}
QO=["Jun'25","Sep'25","Dec'25","Mar'26","Jun'26","Sep'26","Dec'26","Mar'27","Jun'27","Sep'27","Dec'27","Mar'28"]

# ---------- masters
master=json.load(open(WORK/"clean.json"))
COMP=[(c[0],c[1]) for c in master["companies"]]; MET=[(m[0],m[1],m[2],m[3]) for m in master["metrics"]]
CN=[c[0] for c in COMP]; TIER=dict(COMP); MN=[m[0] for m in MET]; MI={n:i for i,n in enumerate(MN)}; UNIT={m[0]:m[2] for m in MET}

# ---------- load quarter files with the same checks as the dashboard
store,issues={},[]
norm=lambda s:" ".join(str(s).replace("\u2018","'").replace("\u2019","'").split()) if s is not None else ""
for f in sorted(INQ.glob("*.xlsx")):
    if f.name.startswith("~$"): continue
    wb=load_workbook(f,data_only=True); ws=wb["Data"] if "Data" in wb.sheetnames else wb[wb.sheetnames[0]]
    rows=[list(r) for r in ws.iter_rows(values_only=True)]
    if not rows: continue
    h=[norm(x) for x in rows[0]]
    if "Company" not in h or "Quarter" not in h: issues.append((f.name,"","","Company or Quarter column missing; file skipped")); continue
    ci,qi=h.index("Company"),h.index("Quarter"); lh=[x.lower() for x in h]
    col=[lh.index(n.lower()) if n.lower() in lh else -1 for n in MN]
    for i,k in enumerate(col):
        if k<0: issues.append((f.name,"",MN[i],"Column missing; treated as blank"))
    for r in rows[1:]:
        c,q=norm(r[ci]),norm(r[qi])
        if not c and not q: continue
        if c not in CN: issues.append((f.name,c,"","Unknown company; row skipped")); continue
        if not q: issues.append((f.name,c,"","Quarter blank; row skipped")); continue
        store.setdefault(q,{})
        if c in store[q]: issues.append((f.name,c,q,"Duplicate company and quarter; first kept")); continue
        vals=[]
        for i,n in enumerate(MN):
            v=None if col[i]<0 else r[col[i]]
            if v is None or v=="": vals.append(None); continue
            if isinstance(v,str):
                try: t=float(v.replace(",","")); assert all(ch in "-0123456789.,  " for ch in v)
                except Exception: issues.append((f.name,c,n,f"Text in a number cell ({v}); treated as blank")); vals.append(None); continue
                v=t
            u=UNIT[n]
            if (u=="%" and (v<-1 or v>1.5)) or (u!="%" and v<0): issues.append((f.name,c,n,f"Out of range ({v}); excluded until reviewed")); vals.append(None); continue
            vals.append(float(v))
        store[q][c]=vals
if not store: raise SystemExit("No quarter data found in "+str(INQ))
qs=sorted(store,key=lambda x:QO.index(x) if x in QO else 99)
CUR=sys.argv[1] if len(sys.argv)>1 else qs[-1]
if CUR not in store: raise SystemExit(f"Quarter {CUR} not found. Loaded: {qs}")
get=lambda c,n,q=CUR:(store[q].get(c) or [None]*len(MN))[MI[n]]
def avg(cs,n,q=CUR):
    a=[get(c,n,q) for c in cs if get(c,n,q) is not None]; return (sum(a)/len(a) if a else None,len(a))
tiers_cs={t:[c for c in CN if TIER[c]==t] for t in TIERS}

# ---------- formatting
def rnd(v,d=1):   # round half up (12.05 -> 12.1), same as the dashboard
    return float(Decimal(repr(round(v,9))).quantize(Decimal(1).scaleb(-d),ROUND_HALF_UP))
def ind(n):
    s=f"{abs(int(rnd(n,0))):d}"; 
    if len(s)>3: s=(lambda a,b:(",".join([a[max(i-2,0):i] for i in range(len(a),0,-2)][::-1])+","+b))(s[:-3],s[-3:])
    return ("-" if n<0 else "")+s
def fmt(v,n):
    if v is None: return "-"
    u=UNIT[n]
    return {"%":lambda:f"{rnd(v*100,1):.1f}%","x":lambda:f"{rnd(v,1):.1f}x","INR Cr":lambda:"INR "+ind(v)+" Cr","Cr per emp":lambda:f"INR {rnd(v,2):.2f} Cr",
            "Bn (confirm USD)":lambda:f"US${rnd(v,2):.2f} bn","count":lambda:ind(v),"days":lambda:f"{int(rnd(v,0))} d"}.get(u,lambda:f"{rnd(v,2):.2f}")()

# ---------- charts
plt.rcParams.update({"font.size":9,"axes.spines.top":False,"axes.spines.right":False,"axes.edgecolor":"#B8C0CA"})
def save(fig,name): p=WORK/"charts"/name; fig.savefig(p,dpi=200,bbox_inches="tight"); plt.close(fig); return p
def chart_margins():
    ms=["GM%","EBITDA %","PAT %"]; fig,ax=plt.subplots(figsize=(7.2,3.0)); w=0.25
    for k,t in enumerate(TIERS):
        vals=[(avg(tiers_cs[t],m)[0] or 0)*100 for m in ms]; xs=[i+(k-1)*w for i in range(3)]
        b=ax.bar(xs,vals,w,color=TCOL[t],label=t)
        for x,v in zip(xs,vals): ax.text(x,v+0.6,f"{rnd(v,1):.1f}%",ha="center",fontsize=7.5)
    ax.set_xticks(range(3)); ax.set_xticklabels(ms); ax.set_ylabel("Tier average (%)"); ax.legend(frameon=False,ncol=3,loc="upper right"); ax.set_ylim(0,max(ax.get_ylim()[1],1)*1.1)
    return save(fig,"margins.png")
def hbar(metric,title,name,pct=True,xlabel=""):
    d=sorted([(c,get(c,metric)) for c in CN if get(c,metric) is not None],key=lambda x:x[1]); fig,ax=plt.subplots(figsize=(7.2,3.3))
    k=100 if pct else 1
    ax.barh([c for c,_ in d],[v*k for _,v in d],color=[TCOL[TIER[c]] for c,_ in d])
    for i,(c,v) in enumerate(d): ax.text(v*k,i,"  "+(f"{rnd(v*100,1):.1f}%" if pct else f"{rnd(v,1):.1f}x"),va="center",fontsize=7.5)
    ax.set_title(title,loc="left",fontsize=10,color=NAVY); ax.set_xlabel(xlabel); ax.set_xlim(0,max(v*k for _,v in d)*1.15)
    miss=[c for c in CN if get(c,metric) is None]
    if miss: ax.text(1,-0.2,"Blank in source: "+", ".join(miss),transform=ax.transAxes,ha="right",fontsize=7,color=GREY)
    from matplotlib.patches import Patch; ax.legend(handles=[Patch(color=TCOL[t],label=t) for t in TIERS],frameon=False,loc="lower right",fontsize=8)
    return save(fig,name)
def chart_trend():
    fig,ax=plt.subplots(figsize=(7.2,2.8))
    for t in TIERS:
        pts=[(q,avg(tiers_cs[t],"EBITDA %",q)[0]) for q in qs]; pts=[(q,v*100) for q,v in pts if v is not None]
        ax.plot([p[0] for p in pts],[p[1] for p in pts],marker="o",color=TCOL[t],label=t)
    ax.set_ylabel("EBITDA % (tier average)"); ax.legend(frameon=False,ncol=3); ax.set_title("EBITDA % by tier over quarters",loc="left",fontsize=10,color=NAVY)
    return save(fig,"trend.png")

# ---------- observations (rule based)
def top(metric,hi=True):
    d=[(c,get(c,metric)) for c in CN if get(c,metric) is not None]; return (max if hi else min)(d,key=lambda x:x[1]) if d else None
obs=[]
a,b=top("EBITDA %"),top("EBITDA %",False)
if a: obs.append(f"Highest EBITDA %: {a[0]} at {fmt(a[1],'EBITDA %')}. Lowest: {b[0]} at {fmt(b[1],'EBITDA %')}.")
ta={t:avg(tiers_cs[t],"EBITDA %")[0] for t in TIERS}; ta={t:v for t,v in ta.items() if v is not None}
if ta: hi,lo=max(ta,key=ta.get),min(ta,key=ta.get); obs.append(f"Tier averages for EBITDA %: {hi} is highest at {fmt(ta[hi],'EBITDA %')} and {lo} is lowest at {fmt(ta[lo],'EBITDA %')}.")
v=top("EBITDA Multiple")
if v: obs.append(f"Highest EBITDA multiple: {v[0]} at {fmt(v[1],'EBITDA Multiple')}; the peer average is {fmt(avg(CN,'EBITDA Multiple')[0],'EBITDA Multiple')}.")
g=top("Rev CAGR 3Y")
if g: obs.append(f"Fastest 3-year revenue growth (CAGR): {g[0]} at {fmt(g[1],'Rev CAGR 3Y')}.")
l=top("LTM Attrition %",False)
if l: obs.append(f"Lowest attrition (last twelve months): {l[0]} at {fmt(l[1],'LTM Attrition %')}.")
allblank=[n for n in MN if all(get(c,n) is None for c in CN)]
nmiss=sum(1 for c in CN for n in MN if get(c,n) is None)
obs.append(f"{nmiss} of {len(CN)*len(MN)} values are blank in this quarter"+(f"; {', '.join(allblank)} is blank for every company." if allblank else "."))
if issues: obs.append(f"{len(issues)} item(s) were flagged by the upload checks; see the data quality page.")

# ---------- document
ss=getSampleStyleSheet()
H1=ParagraphStyle("H1",parent=ss["Heading1"],fontSize=15,textColor=colors.HexColor(NAVY),spaceAfter=6)
H2=ParagraphStyle("H2",parent=ss["Heading2"],fontSize=11.5,textColor=colors.HexColor(NAVY),spaceBefore=8,spaceAfter=4)
BD=ParagraphStyle("BD",parent=ss["BodyText"],fontSize=9,leading=12.5)
SM=ParagraphStyle("SM",parent=BD,fontSize=7.5,leading=10,textColor=colors.HexColor(GREY))
def card(val,label,red=False):
    return Table([[Paragraph(f'<font size="17" color="{RED if red else NAVY}"><b>{val}</b></font>',BD)],[Paragraph(f'<font size="7.5" color="{GREY}">{label}</font>',BD)]],colWidths=[122],
        style=[("BOX",(0,0),(-1,-1),0.6,colors.HexColor("#D5DAE0")),("BACKGROUND",(0,0),(-1,-1),colors.white),("TOPPADDING",(0,0),(-1,-1),5),("BOTTOMPADDING",(0,0),(-1,-1),4),("LEFTPADDING",(0,0),(-1,-1),8)])
def grid(data,widths,head=1,tier_rows=()):
    t=Table(data,colWidths=widths,repeatRows=head)
    st=[("BACKGROUND",(0,0),(-1,head-1),colors.HexColor(NAVY)),("TEXTCOLOR",(0,0),(-1,head-1),colors.white),("FONTNAME",(0,0),(-1,head-1),"Helvetica-Bold"),("FONTSIZE",(0,0),(-1,-1),7.8),
        ("ALIGN",(1,0),(-1,-1),"CENTER"),("VALIGN",(0,0),(-1,-1),"MIDDLE"),("LINEBELOW",(0,head),(-1,-1),0.3,colors.HexColor("#E1E6EC")),("TOPPADDING",(0,0),(-1,-1),3),("BOTTOMPADDING",(0,0),(-1,-1),3)]
    for r in tier_rows: st+= [("BACKGROUND",(0,r),(-1,r),colors.HexColor(LIGHT)),("FONTNAME",(0,r),(-1,r),"Helvetica-Bold")]
    t.setStyle(TableStyle(st)); return t
def footer(c,d):
    c.saveState(); c.setFont("Helvetica",7.5); c.setFillColor(colors.HexColor(GREY))
    c.drawString(36,22,f"Peer benchmarking report, quarter ending {CUR}. Source: supplied sample sheet and uploaded quarter files. Generated {dt.date.today():%d %b %Y}.")
    c.drawRightString(559,22,f"Page {d.page}"); c.restoreState()

story=[]
band=Table([[Paragraph(f'<font color="white" size="18"><b>Peer benchmarking: IT services</b></font><br/><font color="white" size="9">Quarter ending {CUR}  |  {len(CN)} companies in 3 tiers  |  {len(MN)} metrics</font>',BD)]],colWidths=[523],
    style=[("BACKGROUND",(0,0),(-1,-1),colors.HexColor(NAVY)),("TOPPADDING",(0,0),(-1,-1),12),("BOTTOMPADDING",(0,0),(-1,-1),12),("LEFTPADDING",(0,0),(-1,-1),14)])
story+=[band,Spacer(1,10)]
pa=lambda n:fmt(avg(CN,n)[0],n)
k1=[card(len(CN),"Companies tracked"),card(len(MN),"Metrics tracked"),card(nmiss,"Missing values this quarter",nmiss>0),card(len(issues),"Items flagged by checks",len(issues)>0)]
k2=[card(pa("EBITDA %"),"Peer average EBITDA %"),card(pa("PAT %"),"Peer average PAT %"),card(pa("ROCE%"),"Peer average ROCE"),card(pa("LTM Attrition %"),"Peer average attrition (LTM)")]
for row in (k1,k2): story+=[Table([row],colWidths=[130]*4,style=[("VALIGN",(0,0),(-1,-1),"TOP")]),Spacer(1,6)]
story+=[Paragraph("Peer averages are simple averages across companies with a value; blanks are ignored.",SM),Paragraph("Key observations",H2)]
story+=[Paragraph("&bull; "+o,BD) for o in obs]
story+=[Paragraph("Tier averages: headline metrics",H2)]
head=["Metric"]+TIERS+["All peers"]; hm=["Revenue Multiple","EBITDA Multiple","PE (as on 3 December 2026)","Rev CAGR 3Y","Annual Rev Growth - TTM","GM%","EBITDA %","PAT %","ROCE%","Debt Equity Ratio (LT)","DSO (AR)","LTM Attrition %","Women %"]
rows=[head]+[[m.replace(" (as on 3 December 2026)","")]+[fmt(avg(tiers_cs[t],m)[0],m) for t in TIERS]+[fmt(avg(CN,m)[0],m)] for m in hm]
story+=[grid(rows,[170,88,88,88,89]),Paragraph("Tier averages ignore blanks, so a tier average can cover fewer companies than the tier has. See the company table for the underlying values.",SM),PageBreak()]
story+=[Paragraph("Charts: margins and valuation",H1),Image(str(chart_margins()),width=500,height=500*3.0/7.2*0.98),Spacer(1,6),
        Image(str(hbar("EBITDA %","EBITDA % by company","ebitda_pct.png",True,"EBITDA % of revenue")),width=500,height=500*3.3/7.2),Spacer(1,6),
        Image(str(hbar("EBITDA Multiple","EBITDA multiple by company (times)","ebitda_mult.png",False,"EBITDA multiple (x)")),width=500,height=500*3.3/7.2),PageBreak()]
story+=[Paragraph("Charts: retention and trend",H1),
        Image(str(hbar("LTM Attrition %","Attrition by company, last twelve months (lower is better)","attr.png",True,"LTM attrition %")),width=500,height=500*3.3/7.2)]
if len(qs)>1: story+=[Spacer(1,6),Image(str(chart_trend()),width=500,height=500*2.8/7.2)]
else: story+=[Paragraph(f"Trend chart: only one quarter ({CUR}) is loaded, so no trend is shown. It appears automatically when two or more quarter files are present.",SM)]
story+=[PageBreak(),Paragraph("Company table",H1)]
cols=[("TTM Revenue","TTM revenue"),("EBITDA Multiple","EBITDA mult."),("EBITDA %","EBITDA %"),("PAT %","PAT %"),("ROCE%","ROCE"),("Rev CAGR 3Y","Rev CAGR 3Y"),("LTM Attrition %","Attrition")]
rows=[["Company","Tier"]+[b for _,b in cols]]; tr=[]
for t in TIERS:
    rows.append([f"{t} average",""]+[fmt(avg(tiers_cs[t],n)[0],n) if n!="TTM Revenue" else "" for n,_ in cols]); tr.append(len(rows)-1)
    for c in tiers_cs[t]: rows.append([c,t]+[fmt(get(c,n),n) for n,_ in cols])
story+=[grid(rows,[108,42]+[53]*7,1,tr),Paragraph("Revenue is TTM revenue in INR crore (1 crore = 10 million). A dash means the value is blank in the source or was excluded by a check.",SM),Spacer(1,8)]
story+=[Paragraph("Data quality",H2)]
by={}
for c in CN:
    for n in MN:
        if get(c,n) is None: by.setdefault(n,[]).append(c)
dq=[["Metric","Missing","Companies affected"]]+[[n,str(len(v)),"All companies" if len(v)==len(CN) else ", ".join(v)] for n,v in by.items()]
if len(dq)>1: story+=[grid([dq[0]]+[[x if j<2 else Paragraph(str(x),SM) for j,x in enumerate(r)] for r in dq[1:]],[150,45,328])]
else: story+=[Paragraph("Nothing is missing this quarter.",BD)]
if issues:
    story+=[Spacer(1,6),Paragraph("Items flagged by the upload checks (excluded from averages until reviewed)",H2),
            grid([["File","Company","Item","What the check found"]]+[[Paragraph(str(x),SM) for x in r] for r in issues],[110,70,70,273])]
story+=[KeepTogether([Spacer(1,8),Paragraph("Short forms",H2),Paragraph("EBITDA: earnings before interest, tax, depreciation and amortisation. PAT: profit after tax. ROCE: return on capital employed. TTM: trailing twelve months. CAGR: compound annual growth rate. "
        "DSO: days sales outstanding. LTM attrition: employees who left in the last twelve months. Multiples are shown in times (x). Definitions for several metrics are still to be confirmed with the finance team.",SM)])]
out=OUT/f"Peer_Benchmark_Report_{CUR.replace(chr(39),'')}.pdf"
SimpleDocTemplate(str(out),pagesize=A4,leftMargin=36,rightMargin=36,topMargin=36,bottomMargin=40,title=f"Peer benchmarking report {CUR}").build(story,onFirstPage=footer,onLaterPages=footer)
print("report written:",out)
