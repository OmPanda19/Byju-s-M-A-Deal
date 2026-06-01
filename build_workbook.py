# -*- coding: utf-8 -*-
"""
Byju's / WhiteHat Jr. (Aug 2020) - M&A Valuation & Transaction Model
Institutional-quality Excel workbook generator (openpyxl).

Design notes
------------
* Currency: USD millions unless stated. FX = 74.85 INR/USD (Aug-2020).
* Fiscal year ends 31-March (Indian convention). Forecast FY2021E-FY2030E.
* Colour convention (IB standard):
    - BLUE font  = hard-coded input / assumption
    - BLACK font = formula / calculation within the same sheet
    - GREEN font = link pulling from another sheet
* Scenario engine: 10_DCF_ASSUMPTIONS holds Bear/Base/Bull driver sets and a
  scenario selector (1/2/3). An ACTIVE row per driver = CHOOSE(selector,...).
  11_DCF_MODEL consumes the ACTIVE rows -> fully live, switchable.
* Sensitivity tables are built as live SUMPRODUCT grids (not Excel data tables)
  so they recalculate without VBA / What-If engine.
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment

# ----------------------------------------------------------------------------- 
# Palette
# -----------------------------------------------------------------------------
NAVY      = "1F3864"   # deep header
BLUE      = "2E5496"   # section header
MIDBLUE   = "8EAADB"
LIGHT     = "D9E1F2"   # light fill
LIGHTER   = "EAF0FA"
GOLD      = "BF9000"
GREYBG    = "F2F2F2"
GREEN_FILL= "E2EFDA"
RED_FILL  = "FCE4E4"
AMBER_FILL= "FFF2CC"
WHITE     = "FFFFFF"
BLACKC    = "000000"
BLUEFONT  = "0000CC"   # input
GREENFONT = "006100"   # cross-sheet link
REDFONT   = "9C0006"

THIN = Side(style="thin", color="BFBFBF")
MED  = Side(style="medium", color="1F3864")
BORDER_ALL = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BORDER_BOX = Border(left=MED, right=MED, top=MED, bottom=MED)
TOP_MED = Border(top=Side(style="medium", color="1F3864"))
BOTTOM_MED = Border(bottom=Side(style="medium", color="1F3864"))

FN = "Calibri"

def F(size=10, bold=False, color=BLACKC, italic=False):
    return Font(name=FN, size=size, bold=bold, color=color, italic=italic)

ALN_L = Alignment(horizontal="left",  vertical="center", wrap_text=False)
ALN_LW= Alignment(horizontal="left",  vertical="top",    wrap_text=True)
ALN_C = Alignment(horizontal="center",vertical="center", wrap_text=True)
ALN_R = Alignment(horizontal="right", vertical="center")

# Number formats
NF_USD   = '#,##0.0;(#,##0.0)'
NF_USD0  = '#,##0;(#,##0)'
NF_PCT   = '0.0%;(0.0%)'
NF_PCT0  = '0%'
NF_MULT  = '0.0"x"'
NF_NUM   = '#,##0'
NF_NUM1  = '#,##0.0'
NF_INR   = '#,##0'

# -----------------------------------------------------------------------------
# Workbook + helpers
# -----------------------------------------------------------------------------
wb = openpyxl.Workbook()
wb.remove(wb.active)

try:
    wb.calculation.fullCalcOnLoad = True
except Exception:
    pass

def add_sheet(name, tab_color=NAVY):
    ws = wb.create_sheet(title=name)
    ws.sheet_properties.tabColor = tab_color
    ws.sheet_view.showGridLines = False
    return ws

def w(ws, coord, value, *, font=None, fill=None, num=None, align=None,
      border=None, bold=False, size=10, color=BLACKC, italic=False, wrap=False):
    """Write a single cell with formatting."""
    c = ws[coord]
    c.value = value
    c.font = font if font else F(size=size, bold=bold, color=color, italic=italic)
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    if num:
        c.number_format = num
    if align:
        c.alignment = align
    elif wrap:
        c.alignment = ALN_LW
    if border:
        c.border = border
    return c

def merge(ws, rng):
    ws.merge_cells(rng)

def title_block(ws, line1, line2, line3=None, last_col="L"):
    merge(ws, f"A1:{last_col}1")
    w(ws, "A1", line1, fill=NAVY, color=WHITE, bold=True, size=16, align=ALN_L)
    ws.row_dimensions[1].height = 26
    merge(ws, f"A2:{last_col}2")
    w(ws, "A2", line2, fill=BLUE, color=WHITE, bold=True, size=11, align=ALN_L)
    ws.row_dimensions[2].height = 18
    if line3:
        merge(ws, f"A3:{last_col}3")
        w(ws, "A3", line3, color="595959", italic=True, size=9, align=ALN_L)

def section(ws, coord, text, last_col=None, fill=BLUE):
    if last_col:
        col0 = coord[0]
        row = coord[1:]
        merge(ws, f"{coord}:{last_col}{row}")
    w(ws, coord, text, fill=fill, color=WHITE, bold=True, size=10.5, align=ALN_L)

def setw(ws, widths):
    for col, wd in widths.items():
        ws.column_dimensions[col].width = wd

def note(ws, coord, text):
    w(ws, coord, text, italic=True, color="595959", size=8.5, wrap=True)

def qsheet(name):
    return f"'{name}'!"

YEARS = ["FY2021E","FY2022E","FY2023E","FY2024E","FY2025E","FY2026E",
         "FY2027E","FY2028E","FY2029E","FY2030E"]
NY = len(YEARS)               # 10
YCOLS = [get_column_letter(3+i) for i in range(NY)]   # C..L
FIRSTC, LASTC = YCOLS[0], YCOLS[-1]                    # 'C','L'

# -----------------------------------------------------------------------------
# SCENARIO DRIVER DATA  (Bear, Base, Bull) x 10 yrs
# -----------------------------------------------------------------------------
DRIVERS = {
    # avg active PAID students ('000)
    "students": {
        "Bear": [170,250,330,400,460,510,550,580,600,615],
        "Base": [180,320,470,620,760,880,980,1060,1120,1170],
        "Bull": [200,400,640,900,1150,1380,1580,1750,1880,1980],
    },
    # blended recognised ARPU (USD / yr)
    "arpu": {
        "Bear": [340,347,354,361,368,376,383,391,399,407],
        "Base": [360,378,397,417,437,459,482,506,531,558],
        "Bull": [380,403,427,453,480,509,540,572,606,643],
    },
    # gross margin %  (after teacher / delivery cost)
    "gm": {
        "Bear": [44,45,46,47,48,49,50,51,52,53],
        "Base": [48,50,52,54,56,58,59,60,61,62],
        "Bull": [50,53,56,58,60,62,63,64,65,66],
    },
    # Sales & Marketing as % of revenue
    "sm": {
        "Bear": [170,120,80,60,48,40,36,33,31,30],
        "Base": [150,90,55,40,32,28,25,23,22,21],
        "Bull": [130,75,45,33,27,24,22,20,19,18],
    },
    # G&A + Tech as % of revenue
    "ga": {
        "Bear": [50,42,34,29,26,24,22,21,20,20],
        "Base": [45,35,28,24,21,19,18,17,16,16],
        "Bull": [40,30,24,20,18,16,15,14,14,13],
    },
}
# scalar scenario params: [Bear, Base, Bull]
SCALARS = {
    "wacc":   [0.21, 0.18, 0.15],
    "tg":     [0.040,0.055,0.065],   # terminal growth
    "exitm":  [10.0, 14.0, 16.0],    # exit EV/EBITDA
    "nwc":    [-0.06,-0.10,-0.12],   # NWC as % of revenue (negative = source)
    "dna":    [0.030,0.030,0.030],   # D&A % of revenue
    "capex":  [0.025,0.025,0.025],   # capex % of revenue
}
TAXRATE = 0.2517
FX = 74.85
NETCASH = 15.0
PRICE = 300.0
RUNRATE = 150.0

print("Framework loaded. Years:", YCOLS, "drivers:", list(DRIVERS))


# =============================================================================
# 01_COVER
# =============================================================================
def build_cover():
    ws = add_sheet("01_COVER", NAVY)
    setw(ws, {"A":2,"B":24,"C":24,"D":24,"E":24,"F":24,"G":24,"H":24,"I":2})
    for r in range(1, 46):
        ws.row_dimensions[r].height = 16
    merge(ws, "B2:H2"); w(ws,"B2","STRICTLY PRIVATE & CONFIDENTIAL  |  DRAFT FOR DISCUSSION",
                          color="808080", bold=True, size=9, align=ALN_L)
    merge(ws, "B4:H4"); w(ws,"B4","Project Polaris", fill=NAVY, color=WHITE, bold=True, size=28, align=ALN_C)
    ws.row_dimensions[4].height = 44
    merge(ws, "B5:H5"); w(ws,"B5","Project codename for Byju's proposed acquisition of WhiteHat Jr.",
                          color="FFFFFF", fill=BLUE, italic=True, size=11, align=ALN_C)
    ws.row_dimensions[5].height = 20
    merge(ws, "B7:H7"); w(ws,"B7","M&A VALUATION & TRANSACTION ANALYSIS", color=NAVY, bold=True, size=16, align=ALN_C)
    merge(ws, "B8:H8"); w(ws,"B8","Standalone DCF  •  Trading Comparables  •  Precedent Transactions  •  Synergies  •  Returns",
                          color="595959", size=10, align=ALN_C)

    merge(ws,"B10:H10"); section(ws,"B10","TRANSACTION AT A GLANCE")
    facts = [
        ("Acquirer","Think & Learn Pvt. Ltd. (\"Byju's\")"),
        ("Target","WhiteHat Education Technology Pvt. Ltd. (\"WhiteHat Jr.\")"),
        ("Announced","5 August 2020"),
        ("Headline consideration","US$300 million (~Rs 2,246 crore)"),
        ("Consideration type","100% all-cash"),
        ("Stake acquired","100% (full buy-out)"),
        ("Target age at sale","~18 months (founded 2018/early-2019)"),
        ("Sector","Online live 1:1 coding education for children (K-12)"),
        ("Target advisor","DC Advisory (exclusive financial advisor)"),
        ("Legal","Shardul Amarchand Mangaldas; Nishith Desai Assoc.; Vertices; Cooley"),
    ]
    r = 11
    for k,v in facts:
        w(ws,f"B{r}",k, bold=True, size=10, align=ALN_L, border=BORDER_ALL, fill=LIGHT)
        merge(ws,f"C{r}:H{r}")
        w(ws,f"C{r}",v, size=10, align=ALN_L, border=BORDER_ALL)
        r += 1

    merge(ws,f"B{r+1}:H{r+1}"); section(ws,f"B{r+1}","HEADLINE CONCLUSION (see 18_VALUATION_SUMMARY & 19_IC_MEMO)")
    r += 2
    concl = ("Standalone DCF supports c.US$130-400m depending on terminal methodology (base midpoint ~US$265m). "
             "Trading comparables and precedent transactions bracket the US$300m price on a forward-revenue basis. "
             "Synergy-adjusted value to Byju's exceeds the price. CONCLUSION: the US$300m consideration is SUPPORTABLE "
             "for a strategic acquirer (fairly-to-fully valued) but would be rich for a financial sponsor. "
             "We would support the deal subject to founder/teacher retention, marketing-spend discipline and "
             "revenue-recognition diligence.")
    merge(ws,f"B{r}:H{r+3}")
    w(ws,f"B{r}",concl, size=10, align=ALN_LW, border=BORDER_BOX, fill=LIGHTER)
    r += 5
    merge(ws,f"B{r}:H{r}")
    w(ws,f"B{r}","Workbook tabs 01-20. Blue font = input  |  Black = formula  |  Green = cross-sheet link.",
      italic=True, color="808080", size=9, align=ALN_L)
    r += 1
    merge(ws,f"B{r}:H{r}")
    w(ws,f"B{r}","IMPORTANT: WhiteHat Jr. was a private company. Figures combine VERIFIED FACTS (sourced) and "
                 "DEFENSIBLE ESTIMATES. See 04_DATA_AVAILABILITY_MATRIX and 20_SOURCE_LOG.",
      italic=True, color=REDFONT, size=9, align=ALN_LW)
    merge(ws,f"B{r+2}:H{r+2}")
    w(ws,f"B{r+2}","Prepared as an illustrative banker work-product. Not investment advice. All third-party "
                   "marks belong to their owners.", italic=True, color="A6A6A6", size=8, align=ALN_L)

# =============================================================================
# 02_TRANSACTION_SNAPSHOT
# =============================================================================
def build_snapshot():
    ws = add_sheet("02_TRANSACTION_SNAPSHOT", NAVY)
    setw(ws, {"A":1.5,"B":34,"C":20,"D":20,"E":20,"F":20,"G":20,"H":20,"I":20,"J":20,"K":20,"L":18})
    title_block(ws,"02 | TRANSACTION SNAPSHOT",
                "Byju's acquisition of WhiteHat Jr. — key terms, implied multiples & purchase price",
                "All figures US$m unless noted. Multiples link live to 10/11/12/13. Source tags in column noted; full detail in 20_SOURCE_LOG.")
    r = 5
    section(ws,f"B{r}","A. CONSIDERATION & STRUCTURE", last_col="F"); r+=1
    rows = [
        ("Headline consideration (US$m)", PRICE, NF_USD0, "input", "TechCrunch/ET/TOI 05-Aug-2020"),
        ("INR per USD (Aug-2020)", FX, NF_NUM1, "input", "RBI reference rate"),
        ("Headline consideration (Rs crore)", "=C{p}*C{fx}/10", NF_INR, "f", "Calc: US$m x FX / 10"),
        ("Consideration type", "100% all-cash", None, "input", "Multiple press"),
        ("Stake acquired", "100%", None, "input", "Press"),
        ("Assumed net cash at target (US$m)", NETCASH, NF_USD0, "input", "Est. — see DAM (cash from ~$11m raised + billings, net of deferred-rev obligations)"),
        ("Implied Enterprise Value (US$m)", "=C{p}-C{nc}", NF_USD0, "f", "EV = Equity - net cash; we treat headline ~ EV (see note)"),
    ]
    base = r
    refrow = {}
    for i,(lbl,val,nf,kind,src) in enumerate(rows):
        rr = base+i
        w(ws,f"B{rr}",lbl,size=10,align=ALN_L,border=BORDER_ALL,fill=GREYBG if kind=="f" else None)
        refrow[lbl]=rr
    # fill values with proper refs
    p_row = base+0; fx_row=base+1; nc_row=base+5
    def setval(idx, value, nf, kind):
        rr=base+idx
        col="C"
        if isinstance(value,str) and value.startswith("="):
            value=value.format(p=p_row, fx=fx_row, nc=nc_row)
            w(ws,f"{col}{rr}",value,num=nf,align=ALN_R,border=BORDER_ALL,color=BLACKC)
        else:
            fontcolor = BLUEFONT if kind=="input" else BLACKC
            w(ws,f"{col}{rr}",value,num=nf,align=ALN_R if nf else ALN_L,border=BORDER_ALL,color=fontcolor)
    setval(0,PRICE,NF_USD0,"input")
    setval(1,FX,NF_NUM1,"input")
    setval(2,"=C{p}*C{fx}/10",NF_INR,"f")
    setval(3,"100% all-cash",None,"input")
    setval(4,"100%",None,"input")
    setval(5,NETCASH,NF_USD0,"input")
    setval(6,"=C{p}-C{nc}",NF_USD0,"f")
    for i,(lbl,val,nf,kind,src) in enumerate(rows):
        merge(ws,f"D{base+i}:F{base+i}")
        w(ws,f"D{base+i}",src,italic=True,color="808080",size=8.5,align=ALN_L,border=BORDER_ALL)
    EVROW = base+6
    r = base+len(rows)+1

    section(ws,f"B{r}","B. IMPLIED VALUATION MULTIPLES (vs different revenue bases)", last_col="F"); r+=1
    hdr=r
    for col,txt in zip(["B","C","D","E","F"],["Revenue / metric basis","Metric (US$m)","Period","EV/Metric","Comment"]):
        w(ws,f"{col}{hdr}",txt,fill=BLUE,color=WHITE,bold=True,size=9.5,align=ALN_C,border=BORDER_ALL)
    mrows = [
        ("Claimed revenue run-rate (1-mo annualised)", RUNRATE, "At close Jul-20", "billings, not GAAP rev"),
        ("Recognised revenue — FY2020A", 2.2, "Actual (MCA)", "Rs ~16-19cr / FX"),
        ("Recognised revenue — FY2021A (actual)", 64.7, "Actual (MCA)", "Rs 484cr / FX"),
        ("Recognised revenue — FY2021E (model)", None, "Model 11", "links to DCF"),
        ("Recognised revenue — FY2022E (model)", None, "Model 11", "links to DCF"),
    ]
    rb=r
    for i,(lbl,metric,per,cm) in enumerate(mrows):
        rr=rb+i
        w(ws,f"B{rr}",lbl,size=9.5,align=ALN_L,border=BORDER_ALL)
        if metric is not None:
            w(ws,f"C{rr}",metric,num=NF_USD,align=ALN_R,border=BORDER_ALL,color=BLUEFONT)
        elif per=="Model 11":
            yr = DCF['rev_fy21'] if 'FY2021E' in lbl else DCF['rev_fy22']
            w(ws,f"C{rr}",f"='{SHEET11}'!{yr}",num=NF_USD,align=ALN_R,border=BORDER_ALL,color=GREENFONT)
        w(ws,f"D{rr}",per,size=9,align=ALN_C,border=BORDER_ALL,italic=True,color="808080")
        w(ws,f"E{rr}",f"=$C${EVROW}/C{rr}",num=NF_MULT,align=ALN_R,border=BORDER_ALL)
        w(ws,f"F{rr}",cm,size=8.5,align=ALN_L,border=BORDER_ALL,italic=True,color="808080")
    # link model rows to DCF revenue (filled after DCF row indices known -> use placeholders updated later)
    global SNAP_FY21E_CELL, SNAP_FY22E_CELL
    SNAP_FY21E_CELL = f"C{rb+3}"
    SNAP_FY22E_CELL = f"C{rb+4}"
    r = rb+len(mrows)+1

    section(ws,f"B{r}","C. STRATEGIC RATIONALE (Byju's)", last_col="L"); r+=1
    rationale = [
        "Enters the fast-growing kids' coding category in one move (vs build) at peak COVID tailwind.",
        "Adds a true LIVE 1:1 tutoring engine — Byju's FY20 income was ~70% device/content sales, not live teaching.",
        "Accelerates US / international expansion; WhiteHat already live in US, with Canada/UK/ANZ launches planned.",
        "Acquires a recognised brand, proprietary curriculum and an 11,000-strong (and scaling) teacher supply chain.",
        "Defensive: pre-empts competitors (and a mooted $50m primary round) from scaling a rival coding franchise.",
        "Uses Byju's richly-valued equity currency (~33x revenue) to buy growth at ~2x claimed run-rate.",
    ]
    for i,t in enumerate(rationale):
        merge(ws,f"B{r+i}:L{r+i}")
        w(ws,f"B{r+i}","• "+t,size=10,align=ALN_LW,border=BORDER_ALL)
    r += len(rationale)+1

    section(ws,f"B{r}","D. KEY RISKS / DILIGENCE FLAGS", last_col="L"); r+=1
    risks = [
        "Run-rate vs recognised revenue gap: $150m \"ARR\" is one month's billings annualised; GAAP FY20 revenue was only ~$2m.",
        "Deferred-revenue & refund risk: multi-class packages billed upfront; high cancellation/refund exposure if churn rises.",
        "CAC sustainability: growth was marketing-led; S&M ran well above revenue (FY21 actual loss Rs 1,690cr).",
        "Key-person/brand risk: heavy dependence on founder; subsequent advertising-practice controversy (late-2020).",
        "Regulatory/COVID reversal: post-pandemic normalisation could sharply slow new-student adds.",
    ]
    for i,t in enumerate(risks):
        merge(ws,f"B{r+i}:L{r+i}")
        w(ws,f"B{r+i}","• "+t,size=10,align=ALN_LW,border=BORDER_ALL,color=REDFONT)
    r += len(risks)+2
    note(ws,f"B{r}","Note on EV: target had ~$11m of equity raised and negligible debt; cash on hand is broadly offset by "
                    "deferred-revenue service obligations, so we treat the $300m headline as ≈ enterprise value for "
                    "multiple/benchmark purposes. Net-cash adjustment shown for completeness.")
    return ws


# =============================================================================
# 03_RESEARCH_DATABASE
# =============================================================================
def build_research_db():
    ws = add_sheet("03_RESEARCH_DATABASE", BLUE)
    setw(ws, {"A":1.5,"B":3,"C":40,"D":40,"E":18,"F":16,"G":26,"H":14})
    title_block(ws,"03 | RESEARCH DATABASE",
                "Curated, sourced evidence underpinning every input. Classification: [F]act / [E]stimate / [J]udgement.",
                "Each row carries a source + date + confidence. Cross-referenced to 04_DATA_AVAILABILITY_MATRIX and 20_SOURCE_LOG.", last_col="H")
    headers = ["#","Topic / data point","Finding (as researched)","Value / metric","Class.","Source","Conf."]
    r=5
    for col,txt in zip(["B","C","D","E","F","G","H"],headers):
        w(ws,f"{col}{r}",txt,fill=NAVY,color=WHITE,bold=True,size=9.5,align=ALN_C,border=BORDER_ALL)
    data = [
        ("TRANSACTION", "", "", "", "", ""),
        ("Deal price","All-cash acquisition of WhiteHat Jr by Byju's","US$300m","F","TechCrunch 05-Aug-20; ET; TOI","High"),
        ("Rupee value","Headline in INR","~Rs 2,220-2,246 cr","F","Swarajya; Karan Bajaj press","High"),
        ("Structure","100% cash, full buy-out; WHJ run as separate unit","All-cash","F","Moneycontrol; Medium/Nexus","High"),
        ("Advisors","DC Advisory (financial); SAM/NDA/Vertices/Cooley (legal)","—","F","ET; Bar&Bench","High"),
        ("Sellers","Founder Karan Bajaj + Nexus, Omidyar, Owl","—","F","Bar&Bench 12-Aug-20","High"),
        ("Speed of exit","Fastest large Indian startup exit at the time","~18 months","F","Forbes India; TechCrunch","High"),
        ("Pre-deal raise","WHJ was reportedly seeking ~$50m primary at ~$300m","$50m @ $300m","F","TechPluto","Med"),
        ("WHITEHAT JR — METRICS", "", "", "", "", ""),
        ("Founded / founder","Karan Bajaj, ex-Discovery South Asia head","2018 / early-2019","F","YourStory; kr-asia","High"),
        ("Product","Live 1:1 online coding for kids (later math/music)","Ages 6-18","F","Company; YourStory","High"),
        ("Registered students","Sign-ups on platform (Jun-2020)","~700,000","F","YourStory 10-Jun-20","High"),
        ("Paid students","Active paying base (by Dec-2020)","~150,000 (1.5 lakh)","F","YourStory Dec-20","High"),
        ("Teachers","Women-only teacher base in India","~11,000","F","YourStory; BW People","High"),
        ("Classes / day","Live classes delivered daily (Dec-20)","~40,000","F","YourStory Dec-20","High"),
        ("Teacher economics","Monthly earnings; 84% under 35","Rs 50k-1.5L/mo","F","YourStory","High"),
        ("Claimed run-rate","1-month billings annualised (trajectory)","$75m→$150m→$220m","F","Exchange4media; Scroll.in","High"),
        ("Recognised rev FY20","MCA filing (yr to Mar-20)","~Rs 16-19 cr","F","Entrackr 03-Mar-21","High"),
        ("Loss FY20","MCA filing","Rs ~53 cr","F","Entrackr","High"),
        ("Recognised rev FY21","MCA filing (yr to Mar-21), 25x YoY","Rs 484 cr (~$65m)","F","Entrackr 04-Apr-22","High"),
        ("Loss FY21","Expenses Rs 2,175 cr","Rs 1,690 cr","F","Entrackr; Siasat","High"),
        ("Geography mix FY21","India 46.7% / US 40.8%","Rs 226cr / Rs 197cr","F","Siasat","High"),
        ("Funding raised (total)","Seed + Series A (Owl-led)","~US$11m","F","TechCrunch; Nexus","High"),
        ("Post-deal mark","Byju's infused $376m at $590m valuation (Aug-21)","$590m","F","Entrackr 03-Aug-21","High"),
        ("ARPU (implied)","Run-rate $150m / 150k paid students","~$1,000 billings/yr","E","Derived (this analysis)","Med"),
        ("ARPU (recognised)","FY21 Rs 484cr / ~180k avg students","~$360 recognised/yr","E","Derived (this analysis)","Med"),
        ("BYJU'S — CONTEXT", "", "", "", "", ""),
        ("FY20 revenue","Consolidated revenue from operations (+82%)","Rs 2,380.7 cr (~$318m)","F","FinancialExpress; DazeInfo","High"),
        ("FY20 income mix","Devices Rs1,675cr / books Rs561cr / tuition Rs144cr","—","F","ET 05-Sep-21","High"),
        ("FY20 result","Consolidated loss","Rs 262 cr","F","ET","High"),
        ("Valuation Jun-20","Decacorn (Bond/Mary Meeker round)","~$10.5bn","F","Forbes; FinancialExpress","High"),
        ("Valuation Sep-20","Silver Lake-led $500m round","$10.8bn","F","LiveMint; GlobalVenturing","High"),
        ("Implied own multiple","~$10.5bn / ~$318m FY20 rev","~33x revenue","E","Derived","High"),
        ("Paid subscribers","Claimed annual paid subs (2020)","~3.5m / ~64m reg.","F","Byju's statements","Med"),
        ("Prior M&A","Osmo ($120m, Jan-19); later Aakash, Epic, etc.","$120m (Osmo)","F","Wikipedia; press","High"),
        ("INDUSTRY", "", "", "", "", ""),
        ("India edtech funding 2020","Capital inflow into Indian edtech","~US$2.2bn","F","Rest of World","High"),
        ("India online edu market","KPMG-Google projection to 2021","~US$1.96bn by 2021","F","KPMG-Google 2017","Med"),
        ("COVID effect","School closures drove online adoption","Accelerant","J","Multiple","High"),
    ]
    rr=r+1
    for row in data:
        topic,finding,val,cl,src,conf = row
        if finding=="" and val=="":  # section divider
            merge(ws,f"B{rr}:H{rr}")
            w(ws,f"B{rr}",topic,fill=MIDBLUE,color=NAVY,bold=True,size=10,align=ALN_L,border=BORDER_ALL)
        else:
            w(ws,f"B{rr}","",border=BORDER_ALL)
            w(ws,f"C{rr}",topic,size=9.5,align=ALN_LW,border=BORDER_ALL,bold=True)
            w(ws,f"D{rr}",finding,size=9.5,align=ALN_LW,border=BORDER_ALL)
            w(ws,f"E{rr}",val,size=9.5,align=ALN_C,border=BORDER_ALL,color=BLUEFONT,bold=True)
            cf = {"F":GREEN_FILL,"E":AMBER_FILL,"J":LIGHT}.get(cl,WHITE)
            w(ws,f"F{rr}",cl,size=9.5,align=ALN_C,border=BORDER_ALL,fill=cf,bold=True)
            w(ws,f"G{rr}",src,size=8.5,align=ALN_LW,border=BORDER_ALL,italic=True,color="595959")
            w(ws,f"H{rr}",conf,size=9,align=ALN_C,border=BORDER_ALL)
        rr+=1
    w(ws,f"B{rr+1}","Legend:",bold=True,size=9)
    w(ws,f"C{rr+1}","[F] Fact (sourced)  •  [E] Estimate (evidence-derived)  •  [J] Judgement",size=9,align=ALN_L)
    note(ws,f"C{rr+2}","Where multiple sources disagree (e.g., founding year 2018 vs early-2019; deal Rs 2,220 vs 2,246 cr), "
                       "we show the range; immaterial to valuation. MCA filing figures (Entrackr) are the most reliable "
                       "for recognised financials and override press 'run-rate' claims for GAAP analysis.")

# =============================================================================
# 04_DATA_AVAILABILITY_MATRIX
# =============================================================================
def build_dam():
    ws = add_sheet("04_DATA_AVAILABILITY_MATRIX", GOLD)
    setw(ws, {"A":1.5,"B":30,"C":22,"D":12,"E":30,"F":11,"G":12,"H":13,"I":34})
    title_block(ws,"04 | DATA AVAILABILITY MATRIX",
                "Every required model input classified: Available / Partial / Unavailable — with value, source, date, confidence & methodology.",
                "This is the control document governing where the model uses FACTS vs ESTIMATES. Colour: green=Available, amber=Partial, red=Unavailable.", last_col="I")
    headers = ["Data point","Value used","Avail.","Source","Date","Conf.","Reported/Est.","Estimation methodology"]
    r=5
    for col,txt in zip(["B","C","D","E","F","G","H","I"],headers):
        w(ws,f"{col}{r}",txt,fill=NAVY,color=WHITE,bold=True,size=9.5,align=ALN_C,border=BORDER_ALL)
    rows = [
        ("Purchase price","$300m","Available","TechCrunch/ET","Aug-20","High","Reported","—"),
        ("Consideration type","All-cash","Available","Moneycontrol","Aug-20","High","Reported","—"),
        ("Stake","100%","Available","Press","Aug-20","High","Reported","—"),
        ("Target net cash/debt","~$15m net cash","Partial","—","Aug-20","Low","Estimated","From ~$11m raised + upfront billings, net of deferred-rev; treated EV≈equity"),
        ("Paid students (deal date)","~150-180k","Partial","YourStory (Dec-20 150k)","2020","Med","Est.","Interpolated to Aug-20 from Jun-700k reg & Dec-150k paid; conversion ~20-25%"),
        ("Registered students","~700k (Jun-20)","Available","YourStory","Jun-20","High","Reported","—"),
        ("Teachers","~11,000","Available","YourStory/BW","2020","High","Reported","—"),
        ("Recognised revenue FY20","$2.2m (Rs 16-19cr)","Available","Entrackr/MCA","Mar-21","High","Reported","—"),
        ("Recognised revenue FY21","$64.7m (Rs 484cr)","Available","Entrackr/MCA","Apr-22","High","Reported","Used to anchor FY21E base case"),
        ("Claimed run-rate","$150m","Available","Multiple","Aug-20","High","Reported","Billings-based; NOT used as GAAP revenue"),
        ("Blended ARPU (recognised)","~$360 (FY21)","Partial","—","2021","Med","Est.","Rs 484cr / ~180k avg paid students; cross-check pkg pricing"),
        ("ARPU (billings basis)","~$1,000","Partial","—","2020","Med","Est.","Run-rate $150m / 150k paid"),
        ("Gross margin","48%→62%","Unavailable","Comps/teacher cost","—","Low","Est.","Teacher cost (Rs ~75k/mo x 11k) vs revenue; tutoring comps 50-65%"),
        ("S&M % revenue","150%→21%","Partial","FY21 loss data","—","Med","Est.","Reverse-engineered from FY21 Rs2,175cr cost; tapered to mature SaaS-edu norms"),
        ("G&A+Tech % revenue","45%→16%","Unavailable","Comps","—","Low","Est.","Scale-curve from edtech operating models"),
        ("D&A % revenue","3%","Unavailable","Comps","—","Low","Est.","Asset-light; content & platform amortisation"),
        ("Capex % revenue","2.5%","Unavailable","Comps","—","Low","Est.","Asset-light platform business"),
        ("NWC % revenue","-10%","Unavailable","Model logic","—","Low","Est.","Upfront-paid packages => deferred-revenue is a cash source"),
        ("Tax rate","25.17%","Available","India CIT (2019 regime)","2020","High","Reported","New concessional corporate rate"),
        ("WACC","18% (base)","Unavailable","CAPM build","—","Med","Est.","Rf 5.9% + β1.3 x ERP 7% + 3% size/stage premium (see 10)"),
        ("Terminal growth","5.5% (base)","Unavailable","Macro","—","Med","Est.","Below India LT nominal GDP; maturing single segment"),
        ("Exit EV/EBITDA","14x (base)","Unavailable","Comps","—","Med","Est.","Mature profitable edtech trading range"),
        ("Public comp multiples","See 12","Available","Co. filings 2020","2020","High","Reported","Contemporaneous CY/FY2020 actuals"),
        ("Precedent multiples","See 13","Partial","Press/filings","2015-20","Med","Reported/Est.","Disclosed deal values; revenue partly estimated"),
        ("Byju's FY20 revenue","Rs 2,381cr","Available","MCA/FinExpress","Sep-21","High","Reported","Used for synergy base & 'own multiple'"),
        ("Byju's paid base (synergy)","~3.5m","Partial","Byju's claims","2020","Med","Reported","Cross-sell denominator for revenue synergies"),
    ]
    rr=r+1
    cmap={"Available":GREEN_FILL,"Partial":AMBER_FILL,"Unavailable":RED_FILL}
    for row in rows:
        dp,val,av,src,dt,conf,rep,meth = row
        w(ws,f"B{rr}",dp,size=9.5,align=ALN_LW,border=BORDER_ALL,bold=True)
        w(ws,f"C{rr}",val,size=9.5,align=ALN_C,border=BORDER_ALL,color=BLUEFONT)
        w(ws,f"D{rr}",av,size=9,align=ALN_C,border=BORDER_ALL,fill=cmap[av],bold=True)
        w(ws,f"E{rr}",src,size=8.5,align=ALN_LW,border=BORDER_ALL,italic=True,color="595959")
        w(ws,f"F{rr}",dt,size=9,align=ALN_C,border=BORDER_ALL)
        w(ws,f"G{rr}",conf,size=9,align=ALN_C,border=BORDER_ALL)
        w(ws,f"H{rr}",rep,size=9,align=ALN_C,border=BORDER_ALL)
        w(ws,f"I{rr}",meth,size=8.5,align=ALN_LW,border=BORDER_ALL,italic=True,color="595959")
        rr+=1
    # summary counts
    rr+=1
    section(ws,f"B{rr}","SUMMARY", last_col="C"); rr+=1
    avs=[x[2] for x in rows]
    for k in ["Available","Partial","Unavailable"]:
        w(ws,f"B{rr}",k,size=9.5,align=ALN_L,border=BORDER_ALL,fill=cmap[k])
        w(ws,f"C{rr}",avs.count(k),num=NF_NUM,align=ALN_C,border=BORDER_ALL,bold=True)
        rr+=1
    w(ws,f"B{rr}","TOTAL inputs",bold=True,size=9.5,align=ALN_L,border=BORDER_ALL)
    w(ws,f"C{rr}",len(rows),num=NF_NUM,align=ALN_C,border=BORDER_ALL,bold=True)
    note(ws,f"E{rr+2}","Principle: no unsupported number enters the model. 'Unavailable' inputs are derived from comparable "
                       "companies, sector benchmarks and disclosed actuals, with methodology stated above and full reasoning "
                       "in 10_DCF_ASSUMPTIONS (the Assumption Book).")


# =============================================================================
# 05_INDUSTRY_RESEARCH
# =============================================================================
def build_industry():
    ws = add_sheet("05_INDUSTRY_RESEARCH", BLUE)
    setw(ws, {"A":1.5,"B":38,"C":18,"D":18,"E":18,"F":18,"G":18,"H":18})
    title_block(ws,"05 | INDUSTRY RESEARCH",
                "Indian EdTech, online tutoring & kids'-coding market — size, growth, COVID shift, competitive landscape",
                "Market figures are third-party estimates (ranges shown). Used to sanity-check TAM, growth deceleration and terminal growth.", last_col="H")
    r=5
    section(ws,f"B{r}","A. MARKET SIZING & GROWTH (contemporaneous, 2020 vintage)", last_col="H"); r+=1
    for col,txt in zip(["B","C","D","E","F"],["Market / metric","Value","Period","CAGR","Source"]):
        w(ws,f"{col}{r}",txt,fill=NAVY,color=WHITE,bold=True,size=9.5,align=ALN_C,border=BORDER_ALL)
    r+=1
    mkt = [
        ("India online education market","~$1.96bn","by 2021","~50%+ (from $247m '16)","KPMG-Google 2017"),
        ("India edtech VC funding","~$2.2bn","2020","record year","Rest of World"),
        ("India K-12 online (sub-segment)","largest segment","2020","high","KPMG-Google"),
        ("Kids' coding (new category)","nascent / hyper-growth","2019-20","triple-digit","Inc42; press"),
        ("Global edtech market","$85-100bn+","2020","~16%","Industry reports"),
        ("Online tutoring (global)","$5-7bn","2020","~15%","Industry reports"),
    ]
    rb=r
    for i,(m,v,p,c,s) in enumerate(mkt):
        rr=rb+i
        w(ws,f"B{rr}",m,size=9.5,align=ALN_LW,border=BORDER_ALL,bold=True)
        w(ws,f"C{rr}",v,size=9.5,align=ALN_C,border=BORDER_ALL,color=BLUEFONT)
        w(ws,f"D{rr}",p,size=9,align=ALN_C,border=BORDER_ALL)
        w(ws,f"E{rr}",c,size=9,align=ALN_C,border=BORDER_ALL)
        merge(ws,f"F{rr}:H{rr}")
        w(ws,f"F{rr}",s,size=8.5,align=ALN_L,border=BORDER_ALL,italic=True,color="595959")
    r=rb+len(mkt)+2

    section(ws,f"B{r}","B. DEMAND DRIVERS & COVID SHIFT", last_col="H"); r+=1
    drivers = [
        "School closures (Mar-2020 onward) forced a step-change in online-learning adoption across India.",
        "Rising middle-class spend on supplementary education ('after-school tuition' is cultural in India).",
        "Smartphone + cheap data (Jio effect) expanded the addressable online audience dramatically.",
        "NEP 2020 emphasised coding / computational thinking and vocational digital skills in schools.",
        "Parental anxiety to make children 'creators not consumers' — the exact WhiteHat Jr. positioning.",
        "Global TAM: same product sells in US/UK/Canada/ANZ at multiples of Indian ARPU (FX & willingness-to-pay).",
    ]
    for i,t in enumerate(drivers):
        merge(ws,f"B{r+i}:H{r+i}")
        w(ws,f"B{r+i}","• "+t,size=10,align=ALN_LW,border=BORDER_ALL)
    r += len(drivers)+2

    section(ws,f"B{r}","C. COMPETITIVE LANDSCAPE — KIDS' CODING / ONLINE TUTORING (2020)", last_col="H"); r+=1
    for col,txt in zip(["B","C","D"],["Player","Focus","Note"]):
        w(ws,f"{col}{r}",txt,fill=NAVY,color=WHITE,bold=True,size=9.5,align=ALN_C,border=BORDER_ALL)
    merge(ws,f"E{r}:H{r}"); w(ws,f"E{r}","Positioning vs WhiteHat Jr.",fill=NAVY,color=WHITE,bold=True,size=9.5,align=ALN_C,border=BORDER_ALL)
    r+=1
    comp = [
        ("WhiteHat Jr.","Kids coding 1:1 live","Target","Category leader by scale & marketing spend"),
        ("Camp K12","Kids coding","Private","Earlier mover; smaller scale"),
        ("Codingal / Coding Ninjas Jr","Kids coding","Private","Emerging challengers"),
        ("Vedantu / Unacademy","Live tutoring (K-12/test)","Funded","Adjacent; live-class infra, not coding-first"),
        ("Cuemath","Math (franchise+online)","Funded","Adjacent subject; similar 1:1 model"),
        ("BYJU'S (acquirer)","K-12 self-paced + app","Acquirer","Lacked live 1:1 coding pre-deal"),
        ("Tynker / Code.org (US)","Kids coding","US","Self-paced / curriculum; not live 1:1 paid"),
    ]
    rb=r
    for i,(p,f0,st,nt) in enumerate(comp):
        rr=rb+i
        w(ws,f"B{rr}",p,size=9.5,align=ALN_LW,border=BORDER_ALL,bold=True)
        w(ws,f"C{rr}",f0,size=9.5,align=ALN_LW,border=BORDER_ALL)
        w(ws,f"D{rr}",st,size=9.5,align=ALN_C,border=BORDER_ALL)
        merge(ws,f"E{rr}:H{rr}")
        w(ws,f"E{rr}",nt,size=9.5,align=ALN_LW,border=BORDER_ALL)
    r=rb+len(comp)+2
    section(ws,f"B{r}","D. IMPLICATIONS FOR THE MODEL", last_col="H"); r+=1
    impl=[
        "Large, fast-growing TAM supports high near-term growth but mandates strong deceleration in the forecast.",
        "New, marketing-driven category => elevated CAC and churn risk => S&M starts very high, fades with brand/scale.",
        "Terminal growth set at 5.5% (base) — well below near-term growth, consistent with a maturing segment.",
        "International ARPU uplift justifies blended-ARPU growth of ~5%/yr in base case.",
    ]
    for i,t in enumerate(impl):
        merge(ws,f"B{r+i}:H{r+i}")
        w(ws,f"B{r+i}","• "+t,size=10,align=ALN_LW,border=BORDER_ALL,fill=LIGHTER)

# =============================================================================
# 06_COMPANY_PROFILES
# =============================================================================
def build_profiles():
    ws = add_sheet("06_COMPANY_PROFILES", BLUE)
    setw(ws, {"A":1.5,"B":30,"C":42,"D":6,"E":30,"F":42})
    title_block(ws,"06 | COMPANY PROFILES",
                "WhiteHat Jr. (target) and Byju's (acquirer) — business model, funding & strategic posture",
                "Facts sourced in 03_RESEARCH_DATABASE / 20_SOURCE_LOG.", last_col="F")
    r=5
    w(ws,f"B{r}","WHITEHAT JR. (TARGET)",fill=NAVY,color=WHITE,bold=True,size=11,align=ALN_C,border=BORDER_ALL)
    merge(ws,f"B{r}:C{r}")
    w(ws,f"E{r}","BYJU'S / THINK & LEARN (ACQUIRER)",fill=NAVY,color=WHITE,bold=True,size=11,align=ALN_C,border=BORDER_ALL)
    merge(ws,f"E{r}:F{r}")
    r+=1
    whj = [
        ("Founded","2018 / early-2019 (Mumbai)"),
        ("Founder/CEO","Karan Bajaj (ex-Discovery South Asia)"),
        ("Model","Live 1:1 online coding classes for kids 6-18"),
        ("Delivery","Women-only teacher base in India; app + live video"),
        ("Pricing","Tiered class packages (beginner→professional)"),
        ("Registered students","~700,000 (Jun-2020)"),
        ("Paid students","~150,000 (Dec-2020)"),
        ("Teachers","~11,000 (adding ~220/day)"),
        ("Rev run-rate (claimed)","$75m→$150m→$220m (Jun→Aug 2020)"),
        ("Recognised rev FY20","~Rs 16-19 cr (~$2.2m)"),
        ("Recognised rev FY21","Rs 484 cr (~$65m), 25x YoY"),
        ("Funding raised","~$11m (Nexus, Omidyar, Owl)"),
        ("Status","Acquired by Byju's, Aug-2020, $300m all-cash"),
    ]
    byj = [
        ("Founded","2011 (Bengaluru)"),
        ("Founders","Byju Raveendran & Divya Gokulnath"),
        ("Model (2020)","K-12 self-paced app + content; device/SD sales"),
        ("FY20 revenue","Rs 2,380.7 cr (~$318m), +82% YoY"),
        ("FY20 income mix","Devices Rs1,675cr; books Rs561cr; tuition Rs144cr"),
        ("FY20 result","Consolidated loss Rs 262 cr"),
        ("Valuation (2020)","~$10.5bn (Jun) → $10.8bn (Sep)"),
        ("Key investors","Tencent, Naspers/Prosus, General Atlantic, Tiger Global, Silver Lake, Owl, DST, Bond"),
        ("Paid base","~3.5m paid / ~64m registered (claimed)"),
        ("M&A history","TutorVista/Edurite; Osmo ($120m, 2019); WhiteHat ($300m, 2020); later Aakash, Epic, Great Learning, Toppr"),
        ("Strategic gap","Lacked live 1:1 teaching & a coding franchise"),
        ("Currency","Richly-valued equity (~33x revenue)"),
        ("Rationale","Buy growth + live engine + US beachhead"),
    ]
    rb=r
    for i in range(max(len(whj),len(byj))):
        rr=rb+i
        if i < len(whj):
            w(ws,f"B{rr}",whj[i][0],size=9.5,align=ALN_L,border=BORDER_ALL,bold=True,fill=LIGHT)
            w(ws,f"C{rr}",whj[i][1],size=9.5,align=ALN_LW,border=BORDER_ALL)
        if i < len(byj):
            w(ws,f"E{rr}",byj[i][0],size=9.5,align=ALN_L,border=BORDER_ALL,bold=True,fill=LIGHT)
            w(ws,f"F{rr}",byj[i][1],size=9.5,align=ALN_LW,border=BORDER_ALL)
    r=rb+max(len(whj),len(byj))+2
    section(ws,f"B{r}","STRATEGIC FIT (why this target, why now)", last_col="F"); r+=1
    fit=[
        "Byju's = scaled distribution + brand + capital; WhiteHat = live 1:1 teaching engine + coding category + US traction.",
        "Combination creates a full-stack K-12 offering (self-paced + live), the template later branded 'BYJU'S FutureSchool'.",
        "Timing: COVID demand spike + Byju's cheap equity currency + a willing seller raising primary capital.",
    ]
    for i,t in enumerate(fit):
        merge(ws,f"B{r+i}:F{r+i}")
        w(ws,f"B{r+i}","• "+t,size=10,align=ALN_LW,border=BORDER_ALL,fill=LIGHTER)

# =============================================================================
# 07_HISTORICAL_FINANCIALS
# =============================================================================
def build_historicals():
    ws = add_sheet("07_HISTORICAL_FINANCIALS", BLUE)
    setw(ws, {"A":1.5,"B":40,"C":16,"D":16,"E":16,"F":16,"G":34})
    title_block(ws,"07 | HISTORICAL FINANCIALS (WhiteHat Jr., actuals)",
                "Verified MCA-filing actuals — the GAAP reality behind the '$150m run-rate' headline",
                "Source: Entrackr summaries of MCA/RoC filings. INR crore as reported; USD at FX 74.85. These are FACTS and anchor the FY21E base case.", last_col="G")
    r=5
    for col,txt in zip(["B","C","D","E","F","G"],["Rs crore (FY to 31-Mar)","FY2019A","FY2020A","FY2021A","Comment","Source"]):
        w(ws,f"{col}{r}",txt,fill=NAVY,color=WHITE,bold=True,size=9.5,align=ALN_C,border=BORDER_ALL)
    r+=1
    fin = [
        ("Revenue from operations", 0.3, 19.0, 484.0, "FY21 = 25x FY20 (course fees Rs478.3cr)","Entrackr"),
        ("Total expenses", None, 69.7, 2175.0, "FY21 dominated by marketing","Entrackr"),
        ("EBITDA / Loss (approx)", None, -53.0, -1690.0, "Net loss; deeply negative","Entrackr/Siasat"),
        ("India revenue (FY21)", None, None, 226.0, "46.7% of sales","Siasat"),
        ("US revenue (FY21)", None, None, 197.2, "40.8% of sales","Siasat"),
    ]
    rb=r
    for i,(lbl,a,b,c,cm,src) in enumerate(fin):
        rr=rb+i
        w(ws,f"B{rr}",lbl,size=9.5,align=ALN_L,border=BORDER_ALL,bold=True)
        for col,val in zip(["C","D","E"],[a,b,c]):
            if val is None:
                w(ws,f"{col}{rr}","n/a",size=9.5,align=ALN_C,border=BORDER_ALL,color="A6A6A6")
            else:
                w(ws,f"{col}{rr}",val,num=NF_INR if abs(val)>=10 else NF_NUM1,align=ALN_R,border=BORDER_ALL,color=BLUEFONT)
        w(ws,f"F{rr}",cm,size=8.5,align=ALN_LW,border=BORDER_ALL,italic=True,color="595959")
        w(ws,f"G{rr}",src,size=8.5,align=ALN_L,border=BORDER_ALL,italic=True,color="595959")
    r=rb+len(fin)+1
    # USD translation
    w(ws,f"B{r}","Memo: Revenue in US$m (÷ FX)",bold=True,size=9.5,align=ALN_L,border=BORDER_ALL,fill=GREYBG)
    revrow=rb
    w(ws,f"C{r}","=C{0}/{1}".format(revrow,FX),num=NF_USD,align=ALN_R,border=BORDER_ALL)
    w(ws,f"D{r}","=D{0}/{1}".format(revrow,FX),num=NF_USD,align=ALN_R,border=BORDER_ALL)
    w(ws,f"E{r}","=E{0}/{1}".format(revrow,FX),num=NF_USD,align=ALN_R,border=BORDER_ALL)
    w(ws,f"F{r}","FY21 ≈ $64.7m — the anchor for FY2021E",size=8.5,align=ALN_LW,border=BORDER_ALL,italic=True,color="595959")
    r+=2
    section(ws,f"B{r}","THE CENTRAL ANALYTICAL POINT", last_col="G"); r+=1
    pts=[
        "The '$150m run-rate' = ONE month's billings × 12. Recognised FY20 revenue was only ~$2.2m.",
        "Multi-class packages are billed upfront and recognised over delivery → large deferred revenue, refund exposure.",
        "Therefore the deal is NOT '2x revenue'. On recognised FY20 it is ~136x; on FY21 actual ~4.6x; on run-rate ~2x.",
        "Our valuation works off RECOGNISED, normalised revenue and a path to profitability — not the headline run-rate.",
        "FY2021E base case is deliberately tied to the FY2021 actual (~$65m) for credibility.",
    ]
    for i,t in enumerate(pts):
        merge(ws,f"B{r+i}:G{r+i}")
        col = REDFONT if i in (0,2) else BLACKC
        w(ws,f"B{r+i}","• "+t,size=10,align=ALN_LW,border=BORDER_ALL,color=col)


# =============================================================================
# 10_DCF_ASSUMPTIONS  (Assumption Book + scenario engine)  -- built before 08/09/11
# =============================================================================
SHEET10 = "10_DCF_ASSUMPTIONS"
ASMP = {}            # semantic name -> A1 coord on SHEET10
ASMP_ACTIVE = {}     # driver -> active row number
ASMP_SCALAR_ROW = {} # scalar key -> row number (Bear=C, Base=D, Bull=E, ACTIVE=G)
ASMP_DRV = {}        # driver key -> {'Bear':row,'Base':row,'Bull':row}

def build_assumptions():
    ws = add_sheet(SHEET10, GOLD)
    setw(ws, {"A":1.5,"B":34})
    for c in YCOLS:
        setw(ws, {c:11})
    setw(ws, {"M":3,"N":52})
    title_block(ws,"10 | DCF ASSUMPTIONS  —  ASSUMPTION BOOK",
                "Every driver, every scenario, fully justified. CHANGE THE SCENARIO SELECTOR (C6) TO FLIP THE WHOLE MODEL.",
                "Blue = input. Bear/Base/Bull stored side-by-side; ACTIVE row = CHOOSE(selector). 11_DCF_MODEL reads ACTIVE rows.", last_col="L")
    # A. scenario control
    r=5
    section(ws,f"B{r}","A. SCENARIO CONTROL", last_col="L"); r+=1
    w(ws,f"B{r}","Scenario selector  (1 = Bear, 2 = Base, 3 = Bull)",bold=True,size=10,align=ALN_L,border=BORDER_BOX,fill=AMBER_FILL)
    w(ws,f"C{r}",2,num=NF_NUM,align=ALN_C,border=BORDER_BOX,fill=AMBER_FILL,color=BLUEFONT,bold=True,size=12)
    ASMP['selector']=f"C{r}"; sel=f"$C${r}"
    r+=1
    w(ws,f"B{r}","Active scenario",bold=True,size=10,align=ALN_L,border=BORDER_ALL,fill=LIGHT)
    w(ws,f"C{r}",f'=CHOOSE({sel},"BEAR","BASE","BULL")',align=ALN_C,border=BORDER_ALL,bold=True,color=GREENFONT)
    ASMP['scenario_name']=f"C{r}"
    merge(ws,f"D{r}:L{r}")
    note(ws,f"D{r}","← Type 1, 2 or 3 in the yellow cell above to switch Bear / Base / Bull across the entire workbook.")
    r+=2
    # B. global params
    section(ws,f"B{r}","B. GLOBAL PARAMETERS", last_col="L"); r+=1
    glob = [
        ("fx","INR per USD (Aug-2020)",FX,NF_NUM1,"RBI ref rate"),
        ("tax","Tax rate — India corporate (2019 regime)",TAXRATE,NF_PCT,"Concessional CIT 22% + surcharge ≈ 25.17%"),
        ("netcash","Net cash at deal (US$m)",NETCASH,NF_USD0,"Est.; see DAM"),
        ("price","Purchase price / EV (US$m)",PRICE,NF_USD0,"Headline consideration (≈EV)"),
    ]
    for key,lbl,val,nf,src in glob:
        w(ws,f"B{r}",lbl,size=9.5,align=ALN_L,border=BORDER_ALL)
        w(ws,f"C{r}",val,num=nf,align=ALN_C,border=BORDER_ALL,color=BLUEFONT,bold=True)
        ASMP[key]=f"C{r}"
        merge(ws,f"D{r}:L{r}")
        note(ws,f"D{r}",src)
        r+=1
    r+=1
    # C. scalar scenario params
    section(ws,f"B{r}","C. SCENARIO SCALARS", last_col="L"); r+=1
    hdr=r
    for col,txt in zip(["B","C","D","E","G"],["Parameter","Bear","Base","Bull","ACTIVE"]):
        w(ws,f"{col}{hdr}",txt,fill=NAVY,color=WHITE,bold=True,size=9.5,align=ALN_C,border=BORDER_ALL)
    merge(ws,f"H{hdr}:L{hdr}"); w(ws,f"H{hdr}","Basis / justification",fill=NAVY,color=WHITE,bold=True,size=9.5,align=ALN_L,border=BORDER_ALL)
    r+=1
    scal = [
        ("wacc","WACC (discount rate)",SCALARS["wacc"],NF_PCT,"Rf 5.9% (India 10y G-sec) + β1.3 × ERP 7.0% + 3.0% size/stage premium ≈ 18% base"),
        ("tg","Terminal growth (g)",SCALARS["tg"],NF_PCT,"Below India LT nominal GDP (~10-11%); maturing single segment"),
        ("exitm","Exit EV/EBITDA (×)",SCALARS["exitm"],NF_MULT,"Mature profitable edtech trading range; cross-check vs perpetuity"),
        ("nwc","NWC as % of revenue",SCALARS["nwc"],NF_PCT,"Negative = deferred-revenue cash source from upfront package billing"),
        ("dna","D&A as % of revenue",SCALARS["dna"],NF_PCT,"Asset-light; content + platform amortisation"),
        ("capex","Capex as % of revenue",SCALARS["capex"],NF_PCT,"Asset-light platform business"),
    ]
    for key,lbl,vals,nf,basis in scal:
        w(ws,f"B{r}",lbl,size=9.5,align=ALN_L,border=BORDER_ALL)
        w(ws,f"C{r}",vals[0],num=nf,align=ALN_C,border=BORDER_ALL,color=BLUEFONT)
        w(ws,f"D{r}",vals[1],num=nf,align=ALN_C,border=BORDER_ALL,color=BLUEFONT)
        w(ws,f"E{r}",vals[2],num=nf,align=ALN_C,border=BORDER_ALL,color=BLUEFONT)
        w(ws,f"G{r}",f"=CHOOSE({sel},C{r},D{r},E{r})",num=nf,align=ALN_C,border=BORDER_ALL,bold=True,color=BLACKC,fill=LIGHT)
        ASMP[key]=f"G{r}"
        ASMP_SCALAR_ROW[key]=r
        merge(ws,f"H{r}:L{r}")
        note(ws,f"H{r}",basis)
        r+=1
    r+=1
    # D. operating drivers by year
    section(ws,f"B{r}","D. OPERATING DRIVERS BY YEAR  (FY2021E–FY2030E)", last_col="L"); r+=1
    yhdr=r
    w(ws,f"B{yhdr}","Driver / scenario",fill=NAVY,color=WHITE,bold=True,size=9.5,align=ALN_L,border=BORDER_ALL)
    for i,c in enumerate(YCOLS):
        w(ws,f"{c}{yhdr}",YEARS[i],fill=NAVY,color=WHITE,bold=True,size=9,align=ALN_C,border=BORDER_ALL)
    r+=1
    driver_meta = [
        ("students","Avg active PAID students ('000)",NF_NUM,
         "Interp. to ~150-180k at deal (Dec-20 actual 150k); base ramps to global scale, decelerating"),
        ("arpu","Blended recognised ARPU (US$/yr)",NF_NUM,
         "FY21 ~$360 = Rs484cr/~180k students; +~5%/yr base (intl mix + price); cross-check pkg pricing"),
        ("gm","Gross margin %",NF_PCT,
         "After teacher/delivery cost; ramps 48→62% base as utilisation improves; tutoring comps 50-65%"),
        ("sm","Sales & Marketing % of revenue",NF_PCT,
         "Starts very high (category build / actual FY21 blitz) then fades to mature edtech norms"),
        ("ga","G&A + Tech % of revenue",NF_PCT,
         "Operating-leverage curve; falls with scale"),
    ]
    for key,lbl,nf,basis in driver_meta:
        # sub-header
        w(ws,f"B{r}",lbl,bold=True,size=9.5,align=ALN_L,border=BORDER_ALL,fill=MIDBLUE,color=NAVY)
        merge(ws,f"C{r}:L{r}") if False else None
        rowmap={}
        rr=r+1
        for scen in ["Bear","Base","Bull"]:
            w(ws,f"B{rr}","   "+scen,size=9,align=ALN_L,border=BORDER_ALL,italic=True,color="595959")
            vals = DRIVERS[key][scen]
            for i,c in enumerate(YCOLS):
                v = vals[i]
                if nf==NF_PCT: v = v/100.0
                w(ws,f"{c}{rr}",v,num=nf,align=ALN_C,border=BORDER_ALL,color=BLUEFONT,size=9)
            rowmap[scen]=rr
            rr+=1
        # ACTIVE
        w(ws,f"B{rr}","   ACTIVE",bold=True,size=9.5,align=ALN_L,border=BORDER_ALL,fill=LIGHT)
        for c in YCOLS:
            w(ws,f"{c}{rr}",f"=CHOOSE({sel},{c}{rowmap['Bear']},{c}{rowmap['Base']},{c}{rowmap['Bull']})",
              num=nf,align=ALN_C,border=BORDER_ALL,bold=True,size=9,fill=LIGHT)
        ASMP_ACTIVE[key]=rr
        ASMP_DRV[key]={'Bear':rowmap['Bear'],'Base':rowmap['Base'],'Bull':rowmap['Bull']}
        # basis note to the right
        w(ws,f"N{r}",basis,italic=True,color="595959",size=8.5,wrap=True)
        ws.row_dimensions[r].height=24
        r=rr+1
    r+=1
    note(ws,f"B{r}","Reconciliation anchors: FY2021E base revenue = students × ARPU = ~180k × $360 ≈ $65m, matching the "
                    "FY2021 ACTUAL (Rs 484cr ÷ 74.85). FY21 base EBITDA margin ≈ GM 48% − S&M 150% − G&A 45% = −147%, "
                    "i.e. a deep loss consistent with (though less severe than) the actual Rs 1,690cr FY21 loss, because "
                    "the base case assumes a rational owner moderates the marketing blitz post-acquisition.")
    ws.freeze_panes="C5"
build_assumptions_called = False


# =============================================================================
# 11_DCF_MODEL  (engine)
# =============================================================================
SHEET11 = "11_DCF_MODEL"
DCF = {}

def aref(key):           # scalar assumption reference
    return f"'{SHEET10}'!{ASMP[key]}"
def adrv(key, col):      # active driver cell for a given year column
    return f"'{SHEET10}'!{col}{ASMP_ACTIVE[key]}"

def build_dcf():
    ws = add_sheet(SHEET11, NAVY)
    setw(ws, {"A":1.5,"B":36})
    for c in YCOLS: setw(ws,{c:11})
    setw(ws,{"M":2,"N":40})
    title_block(ws,"11 | DCF MODEL  (Unlevered FCF)",
                "Standalone intrinsic value. Driven by 10_DCF_ASSUMPTIONS ACTIVE rows; switch scenario there.",
                "US$m, FY ends 31-Mar. Mid-year convention. Green = link to assumptions; black = calculation.", last_col="L")
    w(ws,"B4","Active scenario:",bold=True,size=10,align=ALN_L)
    w(ws,"C4",f"='{SHEET10}'!{ASMP['scenario_name']}",bold=True,color=GREENFONT,align=ALN_L)
    yhdr=6
    w(ws,f"B{yhdr}","US$m unless noted",fill=NAVY,color=WHITE,bold=True,size=9.5,align=ALN_L,border=BORDER_ALL)
    for i,c in enumerate(YCOLS):
        w(ws,f"{c}{yhdr}",YEARS[i],fill=NAVY,color=WHITE,bold=True,size=9,align=ALN_C,border=BORDER_ALL)
    R = yhdr+1
    def label(row,text,bold=False,fill=None,indent=False,color=BLACKC,size=9.5):
        w(ws,f"B{row}",("   " if indent else "")+text,bold=bold,fill=fill,align=ALN_L,border=BORDER_ALL,color=color,size=size)
    def yearcells(row,formula_fn,nf,bold=False,fill=None,color=BLACKC):
        for c in YCOLS:
            w(ws,f"{c}{row}",formula_fn(c),num=nf,align=ALN_R,border=BORDER_ALL,bold=bold,fill=fill,color=color,size=9)

    # operating build
    r_students=R; label(r_students,"Avg active paid students ('000)"); 
    yearcells(r_students, lambda c: f"={adrv('students',c)}", NF_NUM, color=GREENFONT); R+=1
    r_arpu=R; label(r_arpu,"Blended recognised ARPU (US$/yr)")
    yearcells(r_arpu, lambda c: f"={adrv('arpu',c)}", NF_NUM, color=GREENFONT); R+=1
    r_rev=R; label(r_rev,"Revenue",bold=True,fill=LIGHT)
    yearcells(r_rev, lambda c: f"={c}{r_students}*{c}{r_arpu}/1000", NF_USD, bold=True, fill=LIGHT); R+=1
    r_growth=R; label(r_growth,"   % growth",indent=True,color="595959")
    for i,c in enumerate(YCOLS):
        if i==0:
            w(ws,f"{c}{r_growth}","n/a",align=ALN_R,border=BORDER_ALL,size=9,color="A6A6A6")
        else:
            pc=YCOLS[i-1]
            w(ws,f"{c}{r_growth}",f"={c}{r_rev}/{pc}{r_rev}-1",num=NF_PCT,align=ALN_R,border=BORDER_ALL,size=9,color="595959")
    R+=1
    r_gm=R; label(r_gm,"Gross margin %",indent=True)
    yearcells(r_gm, lambda c: f"={adrv('gm',c)}", NF_PCT, color=GREENFONT); R+=1
    r_gp=R; label(r_gp,"Gross profit")
    yearcells(r_gp, lambda c: f"={c}{r_rev}*{c}{r_gm}", NF_USD); R+=1
    r_smpct=R; label(r_smpct,"S&M % of revenue",indent=True)
    yearcells(r_smpct, lambda c: f"={adrv('sm',c)}", NF_PCT, color=GREENFONT); R+=1
    r_sm=R; label(r_sm,"(-) Sales & Marketing")
    yearcells(r_sm, lambda c: f"=-{c}{r_rev}*{c}{r_smpct}", NF_USD); R+=1
    r_gapct=R; label(r_gapct,"G&A+Tech % of revenue",indent=True)
    yearcells(r_gapct, lambda c: f"={adrv('ga',c)}", NF_PCT, color=GREENFONT); R+=1
    r_ga=R; label(r_ga,"(-) G&A + Technology")
    yearcells(r_ga, lambda c: f"=-{c}{r_rev}*{c}{r_gapct}", NF_USD); R+=1
    r_ebitda=R; label(r_ebitda,"EBITDA",bold=True,fill=LIGHT)
    yearcells(r_ebitda, lambda c: f"={c}{r_gp}+{c}{r_sm}+{c}{r_ga}", NF_USD, bold=True, fill=LIGHT); R+=1
    r_ebmar=R; label(r_ebmar,"   EBITDA margin %",indent=True,color="595959")
    yearcells(r_ebmar, lambda c: f"={c}{r_ebitda}/{c}{r_rev}", NF_PCT, color="595959"); R+=1
    r_dna=R; label(r_dna,"(-) D&A")
    yearcells(r_dna, lambda c: f"=-{c}{r_rev}*{aref('dna')}", NF_USD); R+=1
    r_ebit=R; label(r_ebit,"EBIT",bold=True)
    yearcells(r_ebit, lambda c: f"={c}{r_ebitda}+{c}{r_dna}", NF_USD, bold=True); R+=1

    # tax with NOL shield
    r_nolbf=R; label(r_nolbf,"NOL balance b/f",indent=True,color="595959")
    for i,c in enumerate(YCOLS):
        if i==0:
            w(ws,f"{c}{r_nolbf}",0,num=NF_USD,align=ALN_R,border=BORDER_ALL,size=9,color=BLUEFONT)
        else:
            pc=YCOLS[i-1]
            w(ws,f"{c}{r_nolbf}",f"={pc}{R+2}",num=NF_USD,align=ALN_R,border=BORDER_ALL,size=9,color="595959")  # = prior NOL c/f (row R+2)
    R+=1
    r_taxable=R; label(r_taxable,"Taxable income (post-NOL)",indent=True,color="595959")
    yearcells(r_taxable, lambda c: f"=MAX(0,{c}{r_ebit}-{c}{r_nolbf})", NF_USD, color="595959"); R+=1
    r_nolcf=R; label(r_nolcf,"NOL balance c/f",indent=True,color="595959")
    yearcells(r_nolcf, lambda c: f"=MAX(0,{c}{r_nolbf}-{c}{r_ebit})", NF_USD, color="595959"); R+=1
    r_tax=R; label(r_tax,"(-) Cash taxes")
    yearcells(r_tax, lambda c: f"=-{c}{r_taxable}*{aref('tax')}", NF_USD); R+=1
    r_ebiat=R; label(r_ebiat,"EBIAT (unlevered NOPAT)",bold=True)
    yearcells(r_ebiat, lambda c: f"={c}{r_ebit}+{c}{r_tax}", NF_USD, bold=True); R+=1
    r_pdna=R; label(r_pdna,"(+) D&A")
    yearcells(r_pdna, lambda c: f"=-{c}{r_dna}", NF_USD); R+=1
    r_capex=R; label(r_capex,"(-) Capex")
    yearcells(r_capex, lambda c: f"=-{c}{r_rev}*{aref('capex')}", NF_USD); R+=1
    r_nwc=R; label(r_nwc,"NWC level (= % × revenue)",indent=True,color="595959")
    yearcells(r_nwc, lambda c: f"={c}{r_rev}*{aref('nwc')}", NF_USD, color="595959"); R+=1
    r_dnwc=R; label(r_dnwc,"(-) Increase in NWC")
    for i,c in enumerate(YCOLS):
        if i==0:
            w(ws,f"{c}{r_dnwc}",f"=-({c}{r_nwc}-0)",num=NF_USD,align=ALN_R,border=BORDER_ALL,size=9)
        else:
            pc=YCOLS[i-1]
            w(ws,f"{c}{r_dnwc}",f"=-({c}{r_nwc}-{pc}{r_nwc})",num=NF_USD,align=ALN_R,border=BORDER_ALL,size=9)
    R+=1
    r_ufcf=R; label(r_ufcf,"Unlevered Free Cash Flow",bold=True,fill=MIDBLUE,color=NAVY)
    yearcells(r_ufcf, lambda c: f"={c}{r_ebiat}+{c}{r_pdna}+{c}{r_capex}+{c}{r_dnwc}", NF_USD, bold=True, fill=MIDBLUE); R+=1
    r_per=R; label(r_per,"Discount period (mid-year)",indent=True,color="595959")
    for i,c in enumerate(YCOLS):
        w(ws,f"{c}{r_per}",0.5+i,num=NF_NUM1,align=ALN_R,border=BORDER_ALL,size=9,color=BLUEFONT)
    R+=1
    r_df=R; label(r_df,"Discount factor",indent=True,color="595959")
    yearcells(r_df, lambda c: f"=1/(1+{aref('wacc')})^{c}{r_per}", NF_NUM1+'0', color="595959"); R+=1
    r_pv=R; label(r_pv,"PV of UFCF",bold=True)
    yearcells(r_pv, lambda c: f"={c}{r_ufcf}*{c}{r_df}", NF_USD, bold=True); R+=1

    # ---- valuation outputs ----
    R+=1
    section(ws,f"B{R}","VALUATION OUTPUT (US$m)", last_col="E"); 
    w(ws,f"G{R}","Memo / cross-check",fill=BLUE,color=WHITE,bold=True,size=9.5,align=ALN_L,border=BORDER_ALL)
    merge(ws,f"G{R}:L{R}")
    R+=1
    lastcol=LASTC
    def outrow(text,formula,nf=NF_USD,bold=False,fill=None,memo=None,color=BLACKC):
        nonlocal R
        w(ws,f"B{R}",text,bold=bold,align=ALN_L,border=BORDER_ALL,fill=fill,size=9.5,color=BLACKC)
        merge(ws,f"C{R}:D{R}")
        w(ws,f"C{R}",formula,num=nf,align=ALN_R,border=BORDER_ALL,bold=bold,fill=fill,color=color)
        if memo:
            merge(ws,f"G{R}:L{R}")
            note(ws,f"G{R}",memo)
        cell=f"C{R}"; R+=1; return cell
    sumpv = outrow("Sum of PV of explicit UFCF (FY21-30)", f"=SUM({FIRSTC}{r_pv}:{lastcol}{r_pv})", memo="10-year explicit window")
    tv_perp = outrow("Terminal value — Gordon growth", f"={lastcol}{r_ufcf}*(1+{aref('tg')})/({aref('wacc')}-{aref('tg')})",
                     memo="UFCF(FY30)×(1+g)/(WACC−g)")
    pvtv_perp = outrow("PV of TV — Gordon growth", f"={tv_perp.replace('C','C')}*{lastcol}{r_df}", memo="discounted at FY30 factor")
    tv_exit = outrow("Terminal value — exit EV/EBITDA", f"={lastcol}{r_ebitda}*{aref('exitm')}", memo="EBITDA(FY30)×exit multiple")
    pvtv_exit = outrow("PV of TV — exit multiple", f"={tv_exit}*{lastcol}{r_df}")
    R+=1
    ev_perp = outrow("Enterprise Value — perpetuity method", f"={sumpv}+{pvtv_perp}", bold=True, fill=LIGHTER,
                     memo="conservative on still-ramping FCF")
    ev_exit = outrow("Enterprise Value — exit-multiple method", f"={sumpv}+{pvtv_exit}", bold=True, fill=LIGHTER,
                     memo="captures mature-business value")
    ev_blend = outrow("Enterprise Value — BLENDED (avg)", f"=AVERAGE({ev_perp},{ev_exit})", bold=True, fill=LIGHT,
                      memo="primary standalone DCF point")
    R+=1
    eq_blend = outrow("(+) Net cash", f"={aref('netcash')}", memo="from assumptions")
    equity = outrow("Equity Value (blended)", f"={ev_blend}+{aref('netcash')}", bold=True, fill=GREEN_FILL)
    R+=1
    price_cell = outrow("Memo: Purchase price / EV", f"={aref('price')}", color=BLUEFONT)
    prem = outrow("Premium / (discount) of price vs blended EV", f"={aref('price')}/{ev_blend}-1", nf=NF_PCT, bold=True,
                  memo="price relative to standalone DCF")
    R+=1
    ev_rev21 = outrow("Implied EV/Revenue — FY2021E", f"={ev_blend}/{FIRSTC}{r_rev}", nf=NF_MULT)
    ev_rev22 = outrow("Implied EV/Revenue — FY2022E", f"={ev_blend}/{YCOLS[1]}{r_rev}", nf=NF_MULT)

    # store references
    DCF.update(dict(rev_row=r_rev, ebitda_row=r_ebitda, ufcf_row=r_ufcf, per_row=r_per, df_row=r_df,
                    pv_row=r_pv, sumpv=sumpv, ev_perp=ev_perp, ev_exit=ev_exit, ev_blend=ev_blend,
                    equity=equity, price=price_cell, first=FIRSTC, last=LASTC, sm_row=r_sm,
                    rev_fy21=f"{FIRSTC}{r_rev}", rev_fy22=f"{YCOLS[1]}{r_rev}",
                    ebitda_last=f"{LASTC}{r_ebitda}", ufcf_last=f"{LASTC}{r_ufcf}"))
    ws.freeze_panes="C7"
    # audit check
    R+=2
    section(ws,f"B{R}","AUDIT CHECKS", last_col="E"); R+=1
    w(ws,f"B{R}","FY21E revenue ties to FY21 actual (~$64.7m)?",size=9.5,align=ALN_L,border=BORDER_ALL)
    w(ws,f"C{R}",f'=IF(ABS({FIRSTC}{r_rev}-64.7)<8,"OK","CHECK")',align=ALN_C,border=BORDER_ALL,bold=True)
    R+=1
    w(ws,f"B{R}","WACC > g (perpetuity valid)?",size=9.5,align=ALN_L,border=BORDER_ALL)
    w(ws,f"C{R}",f'=IF({aref("wacc")}>{aref("tg")},"OK","ERROR")',align=ALN_C,border=BORDER_ALL,bold=True)
    R+=1
    w(ws,f"B{R}","EV blended positive?",size=9.5,align=ALN_L,border=BORDER_ALL)
    w(ws,f"C{R}",f'=IF({ev_blend}>0,"OK","CHECK")',align=ALN_C,border=BORDER_ALL,bold=True)
    print("DCF rows:", DCF)


# =============================================================================
# _ENGINE  (hidden): full Bear/Base/Bull DCF — single source of truth for ranges
# =============================================================================
SHEETE = "_ENGINE"
ENG = {}   # scenario -> dict of cell refs

def build_engine():
    ws = add_sheet(SHEETE, "808080")
    setw(ws,{"A":2,"B":34})
    for c in YCOLS: setw(ws,{c:10})
    setw(ws,{"N":14,"O":14,"P":14})
    title_block(ws,"_ENGINE (hidden)  |  Bear / Base / Bull DCF — single source of truth",
                "Recomputes full UFCF & EV for all three scenarios simultaneously. Feeds 16/17/18/15.",
                "Base column equals 11_DCF_MODEL when selector=2 (identical logic).", last_col="L")
    scen_col = {'Bear':'C','Base':'D','Bull':'E'}
    start = 5
    for scen in ['Bear','Base','Bull']:
        w(ws,f"B{start}",f"SCENARIO: {scen}",fill=NAVY,color=WHITE,bold=True,size=11,align=ALN_L,border=BORDER_ALL)
        merge(ws,f"B{start}:L{start}")
        yr=start+1
        for i,c in enumerate(YCOLS):
            w(ws,f"{c}{yr}",YEARS[i],fill=BLUE,color=WHITE,bold=True,size=8,align=ALN_C,border=BORDER_ALL)
        w(ws,f"B{yr}","US$m",fill=BLUE,color=WHITE,bold=True,size=8,align=ALN_L,border=BORDER_ALL)
        rows = {}
        rr = yr+1
        def line(name, fn, nf=NF_USD):
            nonlocal rr
            w(ws,f"B{rr}",name,size=8,align=ALN_L,border=BORDER_ALL)
            for c in YCOLS:
                w(ws,f"{c}{rr}",fn(c),num=nf,align=ALN_R,border=BORDER_ALL,size=8)
            rows[name]=rr; rr+=1
        sc = scen_col[scen]
        def drv(key,c): return f"'{SHEET10}'!{c}{ASMP_DRV[key][scen]}"
        def scl(key):   return f"'{SHEET10}'!{sc}{ASMP_SCALAR_ROW[key]}"
        line("students", lambda c: f"={drv('students',c)}", NF_NUM)
        line("arpu",     lambda c: f"={drv('arpu',c)}", NF_NUM)
        line("rev",      lambda c: f"={c}{rows['students']}*{c}{rows['arpu']}/1000")
        line("gm",       lambda c: f"={drv('gm',c)}", NF_PCT)
        line("sm",       lambda c: f"={drv('sm',c)}", NF_PCT)
        line("ga",       lambda c: f"={drv('ga',c)}", NF_PCT)
        line("ebitda",   lambda c: f"={c}{rows['rev']}*({c}{rows['gm']}-{c}{rows['sm']}-{c}{rows['ga']})")
        line("dna",      lambda c: f"={c}{rows['rev']}*{scl('dna')}")
        line("ebit",     lambda c: f"={c}{rows['ebitda']}-{c}{rows['dna']}")
        # NOL chain
        w(ws,f"B{rr}","nolbf",size=8,align=ALN_L,border=BORDER_ALL)
        for i,c in enumerate(YCOLS):
            if i==0: w(ws,f"{c}{rr}",0,num=NF_USD,align=ALN_R,border=BORDER_ALL,size=8)
            else:
                pc=YCOLS[i-1]; w(ws,f"{c}{rr}",f"={pc}{rr+2}",num=NF_USD,align=ALN_R,border=BORDER_ALL,size=8)
        rows["nolbf"]=rr; rr+=1
        line("taxable", lambda c: f"=MAX(0,{c}{rows['ebit']}-{c}{rows['nolbf']})")
        line("nolcf",   lambda c: f"=MAX(0,{c}{rows['nolbf']}-{c}{rows['ebit']})")
        line("tax",     lambda c: f"=-{c}{rows['taxable']}*'{SHEET10}'!{ASMP['tax']}")
        line("ebiat",   lambda c: f"={c}{rows['ebit']}+{c}{rows['tax']}")
        line("capex",   lambda c: f"=-{c}{rows['rev']}*{scl('capex')}")
        line("nwc",     lambda c: f"={c}{rows['rev']}*{scl('nwc')}")
        # dnwc use
        w(ws,f"B{rr}","dnwc_use",size=8,align=ALN_L,border=BORDER_ALL)
        for i,c in enumerate(YCOLS):
            if i==0: w(ws,f"{c}{rr}",f"={c}{rows['nwc']}-0",num=NF_USD,align=ALN_R,border=BORDER_ALL,size=8)
            else:
                pc=YCOLS[i-1]; w(ws,f"{c}{rr}",f"={c}{rows['nwc']}-{pc}{rows['nwc']}",num=NF_USD,align=ALN_R,border=BORDER_ALL,size=8)
        rows["dnwc_use"]=rr; rr+=1
        line("ufcf",   lambda c: f"={c}{rows['ebiat']}+(-{c}{rows['dna']}*-1)") if False else None
        # ufcf = ebiat + dna - capex(neg already) - dnwc_use ; dna positive, capex negative
        w(ws,f"B{rr}","ufcf",size=8,align=ALN_L,border=BORDER_ALL,bold=True)
        for c in YCOLS:
            w(ws,f"{c}{rr}",f"={c}{rows['ebiat']}+{c}{rows['dna']}+{c}{rows['capex']}-{c}{rows['dnwc_use']}",
              num=NF_USD,align=ALN_R,border=BORDER_ALL,size=8,bold=True)
        rows["ufcf"]=rr; rr+=1
        line("period", lambda c: f"={0.5+YCOLS.index(c)}", NF_NUM1)
        line("df",     lambda c: f"=1/(1+{scl('wacc')})^{c}{rows['period']}", '0.000')
        line("pv",     lambda c: f"={c}{rows['ufcf']}*{c}{rows['df']}")
        # outputs in cols N/O/P
        w(ws,f"B{rr}","EV outputs →",size=8,bold=True,align=ALN_L,border=BORDER_ALL)
        sumpv=f"=SUM({FIRSTC}{rows['pv']}:{LASTC}{rows['pv']})"
        w(ws,f"N{yr}","sumPV",size=8,bold=True,align=ALN_C,border=BORDER_ALL,fill=LIGHT)
        w(ws,f"O{yr}","EVperp",size=8,bold=True,align=ALN_C,border=BORDER_ALL,fill=LIGHT)
        w(ws,f"P{yr}","EVexit",size=8,bold=True,align=ALN_C,border=BORDER_ALL,fill=LIGHT)
        w(ws,f"N{yr+1}",sumpv,num=NF_USD,align=ALN_R,border=BORDER_ALL,size=8)
        tvperp=f"({LASTC}{rows['ufcf']}*(1+{scl('tg')})/({scl('wacc')}-{scl('tg')}))*{LASTC}{rows['df']}"
        tvexit=f"({LASTC}{rows['ebitda']}*{scl('exitm')})*{LASTC}{rows['df']}"
        w(ws,f"O{yr+1}",f"=N{yr+1}+{tvperp}",num=NF_USD,align=ALN_R,border=BORDER_ALL,size=8,bold=True)
        w(ws,f"P{yr+1}",f"=N{yr+1}+{tvexit}",num=NF_USD,align=ALN_R,border=BORDER_ALL,size=8,bold=True)
        w(ws,f"N{yr+2}","EVblend",size=8,bold=True,align=ALN_C,border=BORDER_ALL,fill=LIGHT)
        w(ws,f"O{yr+2}",f"=AVERAGE(O{yr+1},P{yr+1})",num=NF_USD,align=ALN_R,border=BORDER_ALL,size=8,bold=True,fill=GREEN_FILL)
        ENG[scen]=dict(rev=rows['rev'], ebitda=rows['ebitda'], ufcf=rows['ufcf'], pv=rows['pv'],
                       sumpv=f"N{yr+1}", ev_perp=f"O{yr+1}", ev_exit=f"P{yr+1}", ev_blend=f"O{yr+2}",
                       rev_fy21=f"{FIRSTC}{rows['rev']}", rev_fy22=f"{YCOLS[1]}{rows['rev']}",
                       ebitda_fy30=f"{LASTC}{rows['ebitda']}")
        start = rr+3
    # keep visible during validation; hide at the end
    print("ENGINE scenarios:", {k:v['ev_blend'] for k,v in ENG.items()})

def engref(scen,key): return f"'{SHEETE}'!{ENG[scen][key]}"


# =============================================================================
# 08_OPERATING_DRIVERS
# =============================================================================
def build_op_drivers():
    ws = add_sheet("08_OPERATING_DRIVERS", BLUE)
    setw(ws,{"A":1.5,"B":40,"C":16,"D":16,"E":16,"F":40})
    title_block(ws,"08 | OPERATING DRIVERS  (derivation of students & ARPU)",
                "How the two revenue drivers — paid students and ARPU — are built from evidence, not picked.",
                "Drivers feed 10_DCF_ASSUMPTIONS. Blue=input/observed; black=calc.", last_col="F")
    r=5
    section(ws,f"B{r}","A. STUDENT FUNNEL (anchored to disclosed actuals)", last_col="F"); r+=1
    for col,txt in zip(["B","C","D","E","F"],["Metric","Jun-2020","Dec-2020","At deal (Aug-20)","Source / logic"]):
        w(ws,f"{col}{r}",txt,fill=NAVY,color=WHITE,bold=True,size=9.5,align=ALN_C,border=BORDER_ALL)
    r+=1
    funnel = [
        ("Registered students ('000)", 700, 1500, 950, "Jun & Dec disclosed; deal-date interpolated", True),
        ("Implied paid conversion %", 0.10, 0.10, 0.10, "150k paid / ~1.5m reg by Dec ≈ 10%", True),
        ("Paid students ('000)", 70, 150, 165, "Calc: reg x conv; deal-date ~150-180k", False),
    ]
    rb=r
    for i,(lbl,a,b,c,src,inp) in enumerate(funnel):
        rr=rb+i
        w(ws,f"B{rr}",lbl,size=9.5,align=ALN_L,border=BORDER_ALL,bold=True)
        if i<2:
            for col,v in zip(["C","D","E"],[a,b,c]):
                nf = NF_PCT if i==1 else NF_NUM
                w(ws,f"{col}{rr}",v,num=nf,align=ALN_C,border=BORDER_ALL,color=BLUEFONT)
        else:
            w(ws,f"C{rr}",f"=C{rb}*C{rb+1}",num=NF_NUM,align=ALN_C,border=BORDER_ALL)
            w(ws,f"D{rr}",f"=D{rb}*D{rb+1}",num=NF_NUM,align=ALN_C,border=BORDER_ALL)
            w(ws,f"E{rr}",f"=E{rb}*E{rb+1}",num=NF_NUM,align=ALN_C,border=BORDER_ALL)
        w(ws,f"F{rr}",src,size=8.5,align=ALN_LW,border=BORDER_ALL,italic=True,color="595959")
    r=rb+len(funnel)+1
    note(ws,f"B{r}","→ FY2021E base uses ~180k AVERAGE active paid students (deal-date level held through the year as new "
                    "adds offset churn). This reconciles to FY21 actual recognised revenue of ~$65m at ~$360 ARPU."); r+=2

    section(ws,f"B{r}","B. ARPU DERIVATION (two cross-checking methods)", last_col="F"); r+=1
    for col,txt in zip(["B","C","D","F"],["Method","Value (US$/yr)","Basis","Comment"]):
        w(ws,f"{col}{r}",txt,fill=NAVY,color=WHITE,bold=True,size=9.5,align=ALN_C,border=BORDER_ALL)
    merge(ws,f"D{r}:E{r}")
    r+=1
    arpu = [
        ("(i) Billings basis (run-rate)", 1000, "$150m run-rate ÷ 150k paid", "Upfront billings per active student"),
        ("(ii) Recognised basis (FY21A)", 360, "Rs 484cr ÷ ~180k ÷ FX", "GAAP revenue per avg student — used in model"),
        ("(iii) Package pricing cross-check", 475, "~Rs 35k avg package ÷ FX", "4 tiers (beginner→professional); blended"),
    ]
    rb=r
    for i,(lbl,v,basis,cm) in enumerate(arpu):
        rr=rb+i
        w(ws,f"B{rr}",lbl,size=9.5,align=ALN_L,border=BORDER_ALL,bold=True)
        w(ws,f"C{rr}",v,num=NF_NUM,align=ALN_C,border=BORDER_ALL,color=BLUEFONT)
        merge(ws,f"D{rr}:E{rr}")
        w(ws,f"D{rr}",basis,size=9,align=ALN_LW,border=BORDER_ALL)
        w(ws,f"F{rr}",cm,size=8.5,align=ALN_LW,border=BORDER_ALL,italic=True,color="595959")
    r=rb+len(arpu)+1
    note(ws,f"B{r}","→ We model the RECOGNISED ARPU (~$360), not billings ARPU (~$1,000). The gap is deferred revenue + "
                    "refunds + multi-month delivery — the crux of the 'run-rate' overstatement. ARPU grows ~5%/yr (base) "
                    "on international mix and modest price increases."); r+=2

    section(ws,f"B{r}","C. UNIT ECONOMICS SKETCH (illustrative, per paid student)", last_col="F"); r+=1
    ue = [
        ("Recognised ARPU (yr 1)", 360, NF_NUM, "model"),
        ("Gross profit @ ~50%", "=C{0}*0.5", NF_NUM, "after teacher cost"),
        ("Implied CAC (FY21 blitz)", 540, NF_NUM, "S&M 150% × ARPU — unsustainable"),
        ("CAC at maturity (target)", 90, NF_NUM, "S&M ~25% × ARPU"),
        ("LTV (3-yr, 50% GM, light churn)", "=C{0}*0.5*2.5", NF_NUM, "illustrative LTV"),
        ("LTV/CAC at maturity", "=C{4}/C{3}", NF_MULT, ">1 only after CAC normalises"),
    ]
    rb=r
    for i,(lbl,v,nf,cm) in enumerate(ue):
        rr=rb+i
        w(ws,f"B{rr}",lbl,size=9.5,align=ALN_L,border=BORDER_ALL,bold=True)
        if isinstance(v,str) and v.startswith("="):
            v=v.format(rb,rb+1,rb+2,rb+3,rb+4,rb+5)
            w(ws,f"C{rr}",v,num=nf,align=ALN_C,border=BORDER_ALL)
        else:
            w(ws,f"C{rr}",v,num=nf,align=ALN_C,border=BORDER_ALL,color=BLUEFONT)
        merge(ws,f"D{rr}:F{rr}")
        w(ws,f"D{rr}",cm,size=8.5,align=ALN_LW,border=BORDER_ALL,italic=True,color="595959")
    r=rb+len(ue)+1
    note(ws,f"B{r}","The unit economics only work once CAC normalises. This is exactly why the model front-loads a deep "
                    "loss (high S&M) and improves margins over time — and why bear case never fully clears LTV/CAC>1.")

# =============================================================================
# 09_REVENUE_BUILD
# =============================================================================
def build_revenue():
    ws = add_sheet("09_REVENUE_BUILD", BLUE)
    setw(ws,{"A":1.5,"B":36})
    for c in YCOLS: setw(ws,{c:11})
    title_block(ws,"09 | REVENUE BUILD  (Students × ARPU)",
                "Active-scenario revenue bridge — links live to 11_DCF_MODEL. Switch scenario in tab 10.",
                "Green = link to DCF engine. Demonstrates the operating-driver build (not a growth-rate plug).", last_col="L")
    w(ws,"B4","Active scenario:",bold=True,align=ALN_L)
    w(ws,"C4",f"='{SHEET10}'!{ASMP['scenario_name']}",bold=True,color=GREENFONT,align=ALN_L)
    yhdr=6
    w(ws,f"B{yhdr}","US$m unless noted",fill=NAVY,color=WHITE,bold=True,size=9.5,align=ALN_L,border=BORDER_ALL)
    for i,c in enumerate(YCOLS):
        w(ws,f"{c}{yhdr}",YEARS[i],fill=NAVY,color=WHITE,bold=True,size=9,align=ALN_C,border=BORDER_ALL)
    rs=DCF['rev_row']  # row on sheet 11
    # students, arpu, revenue from sheet 11
    rows = [
        ("Avg paid students ('000)", DCF['rev_row']-2, NF_NUM),   # students row = rev_row-2 (arpu rev_row-1)
        ("Blended recognised ARPU (US$)", DCF['rev_row']-1, NF_NUM),
        ("Revenue (Students × ARPU)", DCF['rev_row'], NF_USD),
    ]
    rr=yhdr+1
    for lbl,srow,nf in rows:
        bold = "Revenue" in lbl
        w(ws,f"B{rr}",lbl,size=9.5,align=ALN_L,border=BORDER_ALL,bold=bold,fill=LIGHT if bold else None)
        for c in YCOLS:
            w(ws,f"{c}{rr}",f"='{SHEET11}'!{c}{srow}",num=nf,align=ALN_R,border=BORDER_ALL,
              color=GREENFONT,bold=bold,fill=LIGHT if bold else None,size=9)
        rr+=1
    # growth
    w(ws,f"B{rr}","   % growth (YoY)",size=9,align=ALN_L,border=BORDER_ALL,color="595959")
    for i,c in enumerate(YCOLS):
        revrow=rr-1
        if i==0: w(ws,f"{c}{rr}","n/a",align=ALN_R,border=BORDER_ALL,size=9,color="A6A6A6")
        else:
            pc=YCOLS[i-1]; w(ws,f"{c}{rr}",f"={c}{revrow}/{pc}{revrow}-1",num=NF_PCT,align=ALN_R,border=BORDER_ALL,size=9,color="595959")
    rr+=2
    section(ws,f"B{rr}","GEOGRAPHIC SPLIT (illustrative, FY21A actual mix held then shifting)", last_col="L"); rr+=1
    revrow=yhdr+3
    geo=[("India %",[0.47,0.45,0.43,0.42,0.41,0.40,0.40,0.39,0.39,0.38]),
         ("International %",[0.53,0.55,0.57,0.58,0.59,0.60,0.60,0.61,0.61,0.62])]
    grows={}
    for name,vals in geo:
        w(ws,f"B{rr}",name,size=9.5,align=ALN_L,border=BORDER_ALL)
        for i,c in enumerate(YCOLS):
            w(ws,f"{c}{rr}",vals[i],num=NF_PCT,align=ALN_R,border=BORDER_ALL,color=BLUEFONT,size=9)
        grows[name]=rr; rr+=1
    w(ws,f"B{rr}","India revenue",size=9.5,align=ALN_L,border=BORDER_ALL)
    for c in YCOLS: w(ws,f"{c}{rr}",f"={c}{revrow}*{c}{grows['India %']}",num=NF_USD,align=ALN_R,border=BORDER_ALL,size=9)
    rr+=1
    w(ws,f"B{rr}","International revenue",size=9.5,align=ALN_L,border=BORDER_ALL)
    for c in YCOLS: w(ws,f"{c}{rr}",f"={c}{revrow}*{c}{grows['International %']}",num=NF_USD,align=ALN_R,border=BORDER_ALL,size=9)
    rr+=2
    note(ws,f"B{rr}","FY21 split (India 47% / Intl 53%) matches the FY21 actual (India 46.7% / US 40.8% + other). "
                     "International share rises with the US/UK/Canada/ANZ expansion that was the deal's strategic thesis.")
    ws.freeze_panes="C7"


# =============================================================================
# 12_PUBLIC_COMPARABLES
# =============================================================================
COMP_IMPLIED = {}
def build_comps():
    ws = add_sheet("12_PUBLIC_COMPARABLES", BLUE)
    setw(ws,{"A":1.5,"B":26,"C":10,"D":10,"E":10,"F":11,"G":11,"H":11,"I":38})
    title_block(ws,"12 | PUBLIC TRADING COMPARABLES (CY/FY2020, contemporaneous)",
                "Listed edtech / online-learning peers as of 2020. Multiples applied to WhiteHat Jr. forward revenue.",
                "EV figures are contemporaneous estimates (mid/late-2020); revenue/growth/margin from company filings. See 20_SOURCE_LOG.", last_col="I")
    r=5
    hdr=["Company","Rev $m","Gr %","EBITDA %","EV $m","EV/Rev","EV/EBITDA","Why included / note"]
    for col,txt in zip(["B","C","D","E","F","G","H","I"],hdr):
        w(ws,f"{col}{r}",txt,fill=NAVY,color=WHITE,bold=True,size=9,align=ALN_C,border=BORDER_ALL)
    r+=1
    comps = [
        ("Chegg (US)",644,0.57,0.31,10500,"Direct-to-student US edtech; subscription; hyper-growth in 2020"),
        ("2U (US)",775,0.35,0.00,3200,"Online program mgmt + bootcamps (Trilogy); growth, low margin"),
        ("New Oriental (CN)",3579,0.16,0.13,24000,"Scaled tutoring; profitable; lower growth"),
        ("TAL Education (CN)",3273,0.28,0.04,40000,"K-12 tutoring leader; premium growth multiple"),
        ("GSX/Gaotu (CN)",1050,2.36,0.05,18000,"Online live large-class; hyper-growth (later collapsed)"),
        ("Stride / K12 (US)",1041,0.025,0.09,1400,"Online K-12; low growth — multiple floor"),
        ("Pluralsight (US)",387,0.22,0.00,3500,"Tech-skills platform; Dec-20 take-private at $3.5bn"),
    ]
    rb=r
    for i,(name,rev,gr,eb,ev,note0) in enumerate(comps):
        rr=rb+i
        w(ws,f"B{rr}",name,size=9,align=ALN_L,border=BORDER_ALL,bold=True)
        w(ws,f"C{rr}",rev,num=NF_USD0,align=ALN_R,border=BORDER_ALL,color=BLUEFONT)
        w(ws,f"D{rr}",gr,num=NF_PCT0,align=ALN_C,border=BORDER_ALL,color=BLUEFONT)
        w(ws,f"E{rr}",eb,num=NF_PCT0,align=ALN_C,border=BORDER_ALL,color=BLUEFONT)
        w(ws,f"F{rr}",ev,num=NF_USD0,align=ALN_R,border=BORDER_ALL,color=BLUEFONT)
        w(ws,f"G{rr}",f"=F{rr}/C{rr}",num=NF_MULT,align=ALN_R,border=BORDER_ALL)
        w(ws,f"H{rr}",f'=IF(E{rr}<0.03,"n/m",F{rr}/(C{rr}*E{rr}))',num=NF_MULT,align=ALN_R,border=BORDER_ALL)
        w(ws,f"I{rr}",note0,size=8.5,align=ALN_LW,border=BORDER_ALL,italic=True,color="595959")
    last=rb+len(comps)-1
    r=last+1
    # stats
    for lbl,fn in [("Median","MEDIAN"),("Mean","AVERAGE"),("Min","MIN"),("Max","MAX")]:
        w(ws,f"B{r}",lbl,bold=True,size=9,align=ALN_L,border=BORDER_ALL,fill=GREYBG)
        w(ws,f"G{r}",f"={fn}(G{rb}:G{last})",num=NF_MULT,align=ALN_R,border=BORDER_ALL,bold=True,fill=GREYBG)
        r+=1
    median_evrev=f"G{last+1}"
    r+=1
    section(ws,f"B{r}","APPLIED MULTIPLE & IMPLIED VALUATION (live link to DCF revenue)", last_col="I"); r+=1
    w(ws,f"B{r}","NTM revenue basis (avg FY21E+FY22E), US$m",size=9.5,align=ALN_L,border=BORDER_ALL,bold=True)
    ntm=f"C{r}"
    w(ws,ntm,f"=AVERAGE('{SHEET11}'!{DCF['rev_fy21']},'{SHEET11}'!{DCF['rev_fy22']})",num=NF_USD,align=ALN_R,border=BORDER_ALL,color=GREENFONT,bold=True)
    merge(ws,f"D{r}:I{r}"); note(ws,f"D{r}","Forward revenue is the right basis for a hyper-growth, currently-lossmaking asset.")
    r+=1
    w(ws,f"B{r}","Selected EV/Revenue range (Low / Mid / High)",size=9.5,align=ALN_L,border=BORDER_ALL,bold=True)
    w(ws,f"C{r}",3.0,num=NF_MULT,align=ALN_C,border=BORDER_ALL,color=BLUEFONT)
    w(ws,f"D{r}",4.5,num=NF_MULT,align=ALN_C,border=BORDER_ALL,color=BLUEFONT)
    w(ws,f"E{r}",6.0,num=NF_MULT,align=ALN_C,border=BORDER_ALL,color=BLUEFONT)
    mlow,mmid,mhigh=f"C{r}",f"D{r}",f"E{r}"
    merge(ws,f"F{r}:I{r}"); note(ws,f"F{r}","Discount to profitable hyper-growth comps (Chegg 16x, TAL 12x) for sub-scale, "
                                            "loss-making, private, single-product, revenue-quality risk; premium to low-growth Stride (1.3x).")
    r+=1
    w(ws,f"B{r}","Implied Enterprise Value (US$m)",bold=True,size=9.5,align=ALN_L,border=BORDER_ALL,fill=LIGHT)
    w(ws,f"C{r}",f"={ntm}*{mlow}",num=NF_USD0,align=ALN_R,border=BORDER_ALL,bold=True,fill=LIGHT)
    w(ws,f"D{r}",f"={ntm}*{mmid}",num=NF_USD0,align=ALN_R,border=BORDER_ALL,bold=True,fill=LIGHT)
    w(ws,f"E{r}",f"={ntm}*{mhigh}",num=NF_USD0,align=ALN_R,border=BORDER_ALL,bold=True,fill=LIGHT)
    COMP_IMPLIED['low']=f"'12_PUBLIC_COMPARABLES'!C{r}"
    COMP_IMPLIED['mid']=f"'12_PUBLIC_COMPARABLES'!D{r}"
    COMP_IMPLIED['high']=f"'12_PUBLIC_COMPARABLES'!E{r}"
    r+=1
    w(ws,f"B{r}","vs purchase price $300m",size=9,align=ALN_L,border=BORDER_ALL,italic=True)
    w(ws,f"C{r}",f"=C{r-1}/300-1",num=NF_PCT,align=ALN_R,border=BORDER_ALL,size=9)
    w(ws,f"D{r}",f"=D{r-1}/300-1",num=NF_PCT,align=ALN_R,border=BORDER_ALL,size=9)
    w(ws,f"E{r}",f"=E{r-1}/300-1",num=NF_PCT,align=ALN_R,border=BORDER_ALL,size=9)
    r+=2
    note(ws,f"B{r}","Memo: at the $300m price, EV/claimed-run-rate ($150m) = 2.0x and EV/FY21A-recognised ($65m) = 4.6x. "
                    "Trading comps suggest $300m is at the LOWER end of fair on forward revenue.")

# =============================================================================
# 13_PRECEDENT_TRANSACTIONS
# =============================================================================
PREC_IMPLIED={}
def build_precedents():
    ws = add_sheet("13_PRECEDENT_TRANSACTIONS", BLUE)
    setw(ws,{"A":1.5,"B":20,"C":22,"D":12,"E":11,"F":10,"G":10,"H":40})
    title_block(ws,"13 | PRECEDENT TRANSACTIONS (edtech / online learning, ≤ 2020)",
                "Control-deal benchmarks. Target revenue partly estimated; EV/Rev shown. Used to triangulate the price.",
                "Deal values are disclosed; target revenues at deal are estimates where private. See 20_SOURCE_LOG.", last_col="H")
    r=5
    hdr=["Acquirer","Target","Date","EV $m","Tgt Rev","EV/Rev","Cash?","Rationale / note"]
    for col,txt in zip(["B","C","D","E","F","G","H"],hdr[:7]):
        w(ws,f"{col}{r}",txt,fill=NAVY,color=WHITE,bold=True,size=9,align=ALN_C,border=BORDER_ALL)
    w(ws,f"H{r}",hdr[7],fill=NAVY,color=WHITE,bold=True,size=9,align=ALN_L,border=BORDER_ALL)
    r+=1
    prec = [
        ("LinkedIn","Lynda.com","Apr-15",1500,150,"Stock+cash","On-demand skills library; ~10x"),
        ("2U","Trilogy Education","Apr-19",750,120,"Cash+stock","University coding bootcamps; ~6x"),
        ("Byju's","Osmo","Jan-19",120,25,"Cash","Play-based learning; US beachhead"),
        ("K12/Stride","Galvanize","Jan-20",165,85,"Cash","Adult coding bootcamps"),
        ("Chegg","Thinkful","Sep-19",80,20,"Cash+stock","Coding/skills bootcamp"),
        ("Chegg","Mathway","Jun-20",100,15,"Cash","Math problem-solving app"),
        ("Vista","Pluralsight","Dec-20",3500,387,"Cash","Tech-skills platform take-private; ~9x"),
    ]
    rb=r
    for i,(a,t,d,ev,rev,cash,note0) in enumerate(prec):
        rr=rb+i
        w(ws,f"B{rr}",a,size=9,align=ALN_L,border=BORDER_ALL,bold=True)
        w(ws,f"C{rr}",t,size=9,align=ALN_L,border=BORDER_ALL)
        w(ws,f"D{rr}",d,size=9,align=ALN_C,border=BORDER_ALL)
        w(ws,f"E{rr}",ev,num=NF_USD0,align=ALN_R,border=BORDER_ALL,color=BLUEFONT)
        w(ws,f"F{rr}",rev,num=NF_USD0,align=ALN_R,border=BORDER_ALL,color=BLUEFONT)
        w(ws,f"G{rr}",f"=E{rr}/F{rr}",num=NF_MULT,align=ALN_R,border=BORDER_ALL)
        w(ws,f"H{rr}",note0,size=8.5,align=ALN_LW,border=BORDER_ALL,italic=True,color="595959")
    last=rb+len(prec)-1
    r=last+1
    for lbl,fn in [("Median","MEDIAN"),("Mean","AVERAGE"),("Min","MIN"),("Max","MAX")]:
        w(ws,f"B{r}",lbl,bold=True,size=9,align=ALN_L,border=BORDER_ALL,fill=GREYBG)
        w(ws,f"G{r}",f"={fn}(G{rb}:G{last})",num=NF_MULT,align=ALN_R,border=BORDER_ALL,bold=True,fill=GREYBG)
        r+=1
    r+=1
    section(ws,f"B{r}","IMPLIED VALUATION (precedent multiples on WhiteHat forward revenue)", last_col="H"); r+=1
    w(ws,f"B{r}","NTM revenue (avg FY21E+FY22E), US$m",size=9.5,align=ALN_L,border=BORDER_ALL,bold=True)
    ntm=f"C{r}"
    w(ws,ntm,f"=AVERAGE('{SHEET11}'!{DCF['rev_fy21']},'{SHEET11}'!{DCF['rev_fy22']})",num=NF_USD,align=ALN_R,border=BORDER_ALL,color=GREENFONT,bold=True)
    r+=1
    w(ws,f"B{r}","Selected EV/Revenue range (Low/Mid/High)",size=9.5,align=ALN_L,border=BORDER_ALL,bold=True)
    w(ws,f"C{r}",4.0,num=NF_MULT,align=ALN_C,border=BORDER_ALL,color=BLUEFONT)
    w(ws,f"D{r}",5.5,num=NF_MULT,align=ALN_C,border=BORDER_ALL,color=BLUEFONT)
    w(ws,f"E{r}",7.0,num=NF_MULT,align=ALN_C,border=BORDER_ALL,color=BLUEFONT)
    mlow,mmid,mhigh=f"C{r}",f"D{r}",f"E{r}"
    merge(ws,f"F{r}:H{r}"); note(ws,f"F{r}","Precedents carry a control premium; range set slightly above trading comps but "
                                            "below the headline 6x median to reflect WhiteHat's revenue-quality risk.")
    r+=1
    w(ws,f"B{r}","Implied Enterprise Value (US$m)",bold=True,size=9.5,align=ALN_L,border=BORDER_ALL,fill=LIGHT)
    w(ws,f"C{r}",f"={ntm}*{mlow}",num=NF_USD0,align=ALN_R,border=BORDER_ALL,bold=True,fill=LIGHT)
    w(ws,f"D{r}",f"={ntm}*{mmid}",num=NF_USD0,align=ALN_R,border=BORDER_ALL,bold=True,fill=LIGHT)
    w(ws,f"E{r}",f"={ntm}*{mhigh}",num=NF_USD0,align=ALN_R,border=BORDER_ALL,bold=True,fill=LIGHT)
    PREC_IMPLIED['low']=f"'13_PRECEDENT_TRANSACTIONS'!C{r}"
    PREC_IMPLIED['mid']=f"'13_PRECEDENT_TRANSACTIONS'!D{r}"
    PREC_IMPLIED['high']=f"'13_PRECEDENT_TRANSACTIONS'!E{r}"
    r+=2
    note(ws,f"B{r}","Triangulation: on the $150m claimed run-rate, the $300m price = 2.0x — far below precedent EV/Rev "
                    "(median ~6x on quality revenue). The gap is precisely the market's discount for run-rate vs recognised revenue.")


# =============================================================================
# 14_SYNERGY_MODEL
# =============================================================================
SYN = {}
def build_synergy():
    ws = add_sheet("14_SYNERGY_MODEL", BLUE)
    setw(ws,{"A":1.5,"B":40})
    for c in YCOLS: setw(ws,{c:11})
    setw(ws,{"N":40})
    title_block(ws,"14 | SYNERGY MODEL  (revenue + cost, with NPV)",
                "Strategic value to Byju's beyond standalone. Every synergy has a basis, capture rate, ramp & realisation cost.",
                "US$m. Discounted at the model WACC. Feeds 17_FOOTBALL_FIELD & 18_VALUATION_SUMMARY.", last_col="L")
    yhdr=5
    w(ws,f"B{yhdr}","US$m unless noted",fill=NAVY,color=WHITE,bold=True,size=9.5,align=ALN_L,border=BORDER_ALL)
    for i,c in enumerate(YCOLS):
        w(ws,f"{c}{yhdr}",YEARS[i],fill=NAVY,color=WHITE,bold=True,size=9,align=ALN_C,border=BORDER_ALL)
    r=yhdr+1
    def vecrow(label, vals, nf=NF_USD, bold=False, fill=None, color=BLUEFONT, note0=None, indent=False):
        nonlocal r
        w(ws,f"B{r}",("   " if indent else "")+label,bold=bold,fill=fill,align=ALN_L,border=BORDER_ALL,size=9.5)
        for i,c in enumerate(YCOLS):
            w(ws,f"{c}{r}",vals[i],num=nf,align=ALN_R,border=BORDER_ALL,color=color,bold=bold,fill=fill,size=9)
        if note0: w(ws,f"N{r}",note0,italic=True,color="595959",size=8.5,wrap=True); ws.row_dimensions[r].height=24
        rr=r; r+=1; return rr
    def calcrow(label, fn, nf=NF_USD, bold=False, fill=None, note0=None):
        nonlocal r
        w(ws,f"B{r}",label,bold=bold,fill=fill,align=ALN_L,border=BORDER_ALL,size=9.5)
        for c in YCOLS:
            w(ws,f"{c}{r}",fn(c),num=nf,align=ALN_R,border=BORDER_ALL,bold=bold,fill=fill,size=9)
        if note0: w(ws,f"N{r}",note0,italic=True,color="595959",size=8.5,wrap=True); ws.row_dimensions[r].height=24
        rr=r; r+=1; return rr

    section(ws,f"B{r}","A. REVENUE SYNERGIES", last_col="L"); r+=1
    base = vecrow("Byju's paid base ('000)", [3500,4500,5500,6500,7500,8500,9500,10500,11500,12500],
                  NF_NUM, note0="~3.5m paid in 2020; grows with Byju's scale (illustrative)")
    cap = vecrow("  Coding cross-sell capture %", [0.002,0.005,0.009,0.013,0.016,0.018,0.020,0.021,0.022,0.022],
                 NF_PCT, indent=True, note0="Share of Byju's base buying WhiteHat coding; ramps to ~2%")
    arpu_x = vecrow("  Cross-sell ARPU (US$)", [400]*10, NF_NUM, indent=True, note0="Blended India/intl coding ARPU")
    xrev = calcrow("Cross-sell revenue", lambda c: f"={c}{base}*{c}{cap}*{c}{arpu_x}/1000",
                   note0="Calc: base x capture x ARPU")
    xmar = vecrow("  Contribution margin %", [0.45]*10, NF_PCT, indent=True, note0="Incremental EBITDA margin on cross-sell")
    xeb = calcrow("Revenue synergy — EBITDA", lambda c: f"={c}{xrev}*{c}{xmar}", bold=True)
    intl = vecrow("Geographic acceleration — EBITDA", [0,4,9,14,18,22,25,27,29,30], note0="Faster US/UK/ANZ ramp using Byju's capital & ops")
    r+=1
    section(ws,f"B{r}","B. COST SYNERGIES", last_col="L"); r+=1
    mcap = vecrow("Marketing efficiency capture % (of WHJ S&M)", [0.05,0.08,0.10,0.12,0.12,0.12,0.12,0.12,0.12,0.12],
                  NF_PCT, note0="Lower CAC via Byju's funnel/brand/cross-promotion")
    msave = calcrow("  Marketing savings", lambda c: f"=-'{SHEET11}'!{c}{DCF['sm_row']}*{c}{mcap}", note0="Calc: capture x WHJ S&M (S&M $ row on tab 11)")
    tsave = vecrow("Technology / platform savings", [0,3,6,9,11,12,13,14,15,16], note0="Shared infra, content tooling, single tech stack")
    gsave = vecrow("Shared services / G&A savings", [0,2,4,6,7,8,9,10,11,12], note0="Finance, HR, legal, real-estate consolidation")
    r+=1
    section(ws,f"B{r}","C. REALISATION COST & NET SYNERGIES", last_col="L"); r+=1
    integ = vecrow("(-) One-time integration / realisation cost", [-25,-15,-8,-4,0,0,0,0,0,0], note0="Integration, retention, rebranding to FutureSchool")
    total = calcrow("TOTAL annual synergy (EBITDA basis)",
                    lambda c: f"={c}{xeb}+{c}{intl}+{c}{msave}+{c}{tsave}+{c}{gsave}+{c}{integ}",
                    bold=True, fill=MIDBLUE)
    SYN['total_row']=total
    cum = calcrow("Cumulative synergy", lambda c: (f"={c}{total}" if c==FIRSTC else f"={get_column_letter(YCOLS.index(c)+2)}{r-1}+{c}{total}"),
                  bold=False)
    # fix cumulative: do explicitly
    r_cum=r-1
    for i,c in enumerate(YCOLS):
        if i==0:
            w(ws,f"{c}{r_cum}",f"={c}{total}",num=NF_USD,align=ALN_R,border=BORDER_ALL,size=9)
        else:
            pc=YCOLS[i-1]; w(ws,f"{c}{r_cum}",f"={pc}{r_cum}+{c}{total}",num=NF_USD,align=ALN_R,border=BORDER_ALL,size=9)
    per = vecrow("Discount period (mid-year)", [0.5+i for i in range(NY)], NF_NUM1, indent=True, color=BLUEFONT)
    df = calcrow("Discount factor", lambda c: f"=1/(1+{aref('wacc')})^{c}{per}", '0.000')
    pv = calcrow("PV of net synergy", lambda c: f"={c}{total}*{c}{df}", bold=True)
    r+=1
    section(ws,f"B{r}","D. SYNERGY VALUATION", last_col="E"); r+=1
    w(ws,f"B{r}","NPV of net synergies (explicit 10y)",bold=True,size=10,align=ALN_L,border=BORDER_ALL,fill=GREEN_FILL)
    npv=f"C{r}"
    w(ws,f"C{r}",f"=SUM({FIRSTC}{pv}:{LASTC}{pv})",num=NF_USD0,align=ALN_R,border=BORDER_ALL,bold=True,fill=GREEN_FILL)
    merge(ws,f"D{r}:L{r}"); note(ws,f"D{r}","No terminal value on synergies (conservative). Captures only the explicit window.")
    r+=1
    w(ws,f"B{r}","Peak annual run-rate synergy (FY30)",size=9.5,align=ALN_L,border=BORDER_ALL)
    w(ws,f"C{r}",f"={LASTC}{total}",num=NF_USD0,align=ALN_R,border=BORDER_ALL,bold=True)
    r+=1
    w(ws,f"B{r}","Max consideration justified = standalone (Base) + synergy NPV",size=9.5,align=ALN_L,border=BORDER_ALL)
    w(ws,f"C{r}",f"={engref('Base','ev_blend')}+{npv}",num=NF_USD0,align=ALN_R,border=BORDER_ALL,bold=True,fill=LIGHT,color=GREENFONT)
    r+=1
    w(ws,f"B{r}","vs purchase price $300m → value to acquirer",size=9.5,align=ALN_L,border=BORDER_ALL)
    w(ws,f"C{r}",f"={engref('Base','ev_blend')}+{npv}-300",num=NF_USD0,align=ALN_R,border=BORDER_ALL,bold=True)
    SYN['npv']=f"'14_SYNERGY_MODEL'!{npv}"
    SYN['maxjust']=f"'14_SYNERGY_MODEL'!C{r-1}"
    r+=2
    note(ws,f"B{r}","Discipline: synergies are EBITDA-basis, net of realisation cost, with explicit capture % and ramps — "
                    "no terminal value. The marketing-efficiency line is the single largest and most defensible synergy: "
                    "WhiteHat's CAC was its core weakness and Byju's owned the cheapest distribution funnel in Indian edtech.")
    ws.freeze_panes="C5"
    SYN['sm_offset_note']=True


# =============================================================================
# 15_RETURNS_ANALYSIS
# =============================================================================
RET={}
def build_returns():
    ws = add_sheet("15_RETURNS_ANALYSIS", BLUE)
    setw(ws,{"A":1.5,"B":30,"C":12})
    cols = [get_column_letter(4+i) for i in range(NY)]   # D..M for FY21..FY30
    for c in cols: setw(ws,{c:10})
    setw(ws,{"O":10,"P":10,"Q":10})
    title_block(ws,"15 | RETURNS ANALYSIS (Byju's as acquirer)",
                "MOIC, IRR & value creation across Bear / Base / Bull. Acquirer funds losses, captures synergies, exits at FY30.",
                "US$m. Entry = $300m at deal. Annual flows = standalone UFCF + net synergy; FY30 includes exit value (exit EV/EBITDA × FY30 EBITDA).", last_col="M")
    r=5
    w(ws,f"B{r}","Cash flow to acquirer",fill=NAVY,color=WHITE,bold=True,size=9.5,align=ALN_L,border=BORDER_ALL)
    w(ws,f"C{r}","Deal t0",fill=NAVY,color=WHITE,bold=True,size=8.5,align=ALN_C,border=BORDER_ALL)
    for i,c in enumerate(cols):
        w(ws,f"{c}{r}",YEARS[i],fill=NAVY,color=WHITE,bold=True,size=8,align=ALN_C,border=BORDER_ALL)
    w(ws,f"O{r}","IRR",fill=NAVY,color=WHITE,bold=True,size=9,align=ALN_C,border=BORDER_ALL)
    w(ws,f"P{r}","MOIC",fill=NAVY,color=WHITE,bold=True,size=9,align=ALN_C,border=BORDER_ALL)
    w(ws,f"Q{r}","Value cr.",fill=NAVY,color=WHITE,bold=True,size=9,align=ALN_C,border=BORDER_ALL)
    r+=1
    exitm_row=ASMP_SCALAR_ROW['exitm']
    scen_scalcol={'Bear':'C','Base':'D','Bull':'E'}
    for scen in ['Bear','Base','Bull']:
        w(ws,f"B{r}",scen,bold=True,size=9.5,align=ALN_L,border=BORDER_ALL,
          fill={'Bear':RED_FILL,'Base':LIGHT,'Bull':GREEN_FILL}[scen])
        w(ws,f"C{r}",-300,num=NF_USD0,align=ALN_R,border=BORDER_ALL,color=BLUEFONT)
        uf=ENG[scen]['ufcf']; eb=ENG[scen]['ebitda_fy30']
        for i,c in enumerate(cols):
            ycol=YCOLS[i]
            base_f = f"'_ENGINE'!{ycol}{uf}+'14_SYNERGY_MODEL'!{ycol}{SYN['total_row']}"
            if i==NY-1:  # add exit value in FY30
                exitv=f"+'_ENGINE'!{eb}*'{SHEET10}'!{scen_scalcol[scen]}{exitm_row}"
                w(ws,f"{c}{r}",f"={base_f}{exitv}",num=NF_USD0,align=ALN_R,border=BORDER_ALL,size=8)
            else:
                w(ws,f"{c}{r}",f"={base_f}",num=NF_USD0,align=ALN_R,border=BORDER_ALL,size=8)
        # IRR over C..M
        w(ws,f"O{r}",f'=IFERROR(IRR(C{r}:M{r}),"n/m")',num=NF_PCT,align=ALN_C,border=BORDER_ALL,bold=True)
        # MOIC = value returned (positive flows + exit) / capital invested (price + funded interim losses)
        w(ws,f"P{r}",f'=SUMIF(D{r}:M{r},">0")/(300-SUMIF(D{r}:M{r},"<0"))',num=NF_MULT,align=ALN_C,border=BORDER_ALL,bold=True)
        # value creation = standalone EV + syn NPV - price
        w(ws,f"Q{r}",f"={engref(scen,'ev_blend')}+{SYN['npv']}-300",num=NF_USD0,align=ALN_C,border=BORDER_ALL,bold=True)
        r+=1
    r+=1
    section(ws,f"B{r}","VALUE-CREATION BRIDGE (Base case)", last_col="F"); r+=1
    bridge=[
        ("Purchase price (EV)", "=300", NF_USD0, BLUEFONT),
        ("Standalone EV (Base, blended)", f"={engref('Base','ev_blend')}", NF_USD0, GREENFONT),
        ("(+) Synergy NPV", f"={SYN['npv']}", NF_USD0, GREENFONT),
        ("Strategic value to Byju's", f"={engref('Base','ev_blend')}+{SYN['npv']}", NF_USD0, BLACKC),
        ("Value created vs price", f"={engref('Base','ev_blend')}+{SYN['npv']}-300", NF_USD0, BLACKC),
        ("Value created as % of price", f"=({engref('Base','ev_blend')}+{SYN['npv']}-300)/300", NF_PCT, BLACKC),
    ]
    for lbl,f0,nf,col in bridge:
        bold = "value" in lbl.lower() or "Strategic" in lbl
        w(ws,f"B{r}",lbl,size=9.5,align=ALN_L,border=BORDER_ALL,bold=bold,fill=LIGHT if bold else None)
        w(ws,f"C{r}",f0,num=nf,align=ALN_R,border=BORDER_ALL,color=col,bold=bold,fill=LIGHT if bold else None)
        r+=1
    r+=1
    note(ws,f"B{r}","MOIC = value returned (positive annual flows + FY30 exit value) ÷ capital invested ($300m price + "
                    "funded interim losses). IRR is computed over the full cash-flow stream. Bear may show IRR 'n/m' / "
                    "MOIC <1x where the funded losses are not recovered — i.e. value destruction. This is the honest risk: "
                    "the deal only 'works' in Base/Bull and relies materially on synergies.")
    RET['done']=True

# =============================================================================
# 16_SENSITIVITY_TABLES  (live SUMPRODUCT grids on ACTIVE operating case)
# =============================================================================
SENS={}
def build_sensitivity():
    ws = add_sheet("16_SENSITIVITY_TABLES", BLUE)
    setw(ws,{"A":1.5,"B":26,"C":13,"D":13,"E":13,"F":13,"G":13,"H":13})
    title_block(ws,"16 | SENSITIVITY TABLES  (live, no data-table required)",
                "Enterprise Value sensitivity on the ACTIVE operating case (default Base). Recomputes automatically.",
                "Each cell re-runs the DCF via SUMPRODUCT over the tab-11 UFCF stream at the header WACC / terminal input.", last_col="H")
    uf=DCF['ufcf_row']; per=DCF['per_row']; ebr=DCF['ebitda_row']
    s11=f"'{SHEET11}'!"
    ufrng=f"{s11}$C${uf}:$L${uf}"
    perrng=f"{s11}$C${per}:$L${per}"
    uflast=f"{s11}$L${uf}"; perlast=f"{s11}$L${per}"; eblast=f"{s11}$L${ebr}"

    # ---------- Grid 1: WACC x terminal growth (perpetuity EV) ----------
    r=5
    section(ws,f"B{r}","A. PERPETUITY EV  —  WACC (rows) × terminal growth g (cols)", last_col="H"); r+=1
    waccs=[0.14,0.16,0.18,0.20,0.22]
    gs=[0.040,0.050,0.055,0.060,0.065]
    w(ws,f"B{r}","WACC \\ g",fill=NAVY,color=WHITE,bold=True,size=9,align=ALN_C,border=BORDER_ALL)
    gcols=["C","D","E","F","G"]
    for j,g in enumerate(gs):
        w(ws,f"{gcols[j]}{r}",g,num=NF_PCT,fill=NAVY,color=WHITE,bold=True,align=ALN_C,border=BORDER_ALL)
    ghdr=r; r+=1
    g1_top=r
    for i,wc in enumerate(waccs):
        w(ws,f"B{r}",wc,num=NF_PCT,fill=GREYBG,bold=True,align=ALN_C,border=BORDER_ALL)
        for j,g in enumerate(gcols):
            wcell=f"$B{r}"; gcell=f"{g}${ghdr}"
            f=(f"=SUMPRODUCT({ufrng},1/(1+{wcell})^({perrng}))"
               f"+({uflast}*(1+{gcell})/({wcell}-{gcell}))*(1/(1+{wcell})^{perlast})")
            w(ws,f"{g}{r}",f,num=NF_USD0,align=ALN_R,border=BORDER_ALL)
        r+=1
    g1_bot=r-1
    r+=1
    # ---------- Grid 2: WACC x exit multiple (exit EV) ----------
    section(ws,f"B{r}","B. EXIT-MULTIPLE EV  —  WACC (rows) × exit EV/EBITDA (cols)", last_col="H"); r+=1
    exits=[10,12,14,16,18]
    w(ws,f"B{r}","WACC \\ exit×",fill=NAVY,color=WHITE,bold=True,size=9,align=ALN_C,border=BORDER_ALL)
    for j,x in enumerate(exits):
        w(ws,f"{gcols[j]}{r}",x,num=NF_MULT,fill=NAVY,color=WHITE,bold=True,align=ALN_C,border=BORDER_ALL)
    xhdr=r; r+=1
    g2_top=r
    for i,wc in enumerate(waccs):
        w(ws,f"B{r}",wc,num=NF_PCT,fill=GREYBG,bold=True,align=ALN_C,border=BORDER_ALL)
        for j,g in enumerate(gcols):
            wcell=f"$B{r}"; xcell=f"{g}${xhdr}"
            f=(f"=SUMPRODUCT({ufrng},1/(1+{wcell})^({perrng}))"
               f"+({eblast}*{xcell})*(1/(1+{wcell})^{perlast})")
            w(ws,f"{g}{r}",f,num=NF_USD0,align=ALN_R,border=BORDER_ALL)
        r+=1
    g2_bot=r-1
    r+=1
    # range summary
    section(ws,f"B{r}","C. DCF VALUE RANGE (feeds football field)", last_col="E"); r+=1
    w(ws,f"B{r}","Low EV (min across both grids)",size=9.5,align=ALN_L,border=BORDER_ALL,bold=True)
    w(ws,f"C{r}",f"=MIN(C{g1_top}:G{g1_bot},C{g2_top}:G{g2_bot})",num=NF_USD0,align=ALN_R,border=BORDER_ALL,bold=True,fill=RED_FILL)
    SENS['low']=f"'16_SENSITIVITY_TABLES'!C{r}"; r+=1
    w(ws,f"B{r}","High EV (max across both grids)",size=9.5,align=ALN_L,border=BORDER_ALL,bold=True)
    w(ws,f"C{r}",f"=MAX(C{g1_top}:G{g1_bot},C{g2_top}:G{g2_bot})",num=NF_USD0,align=ALN_R,border=BORDER_ALL,bold=True,fill=GREEN_FILL)
    SENS['high']=f"'16_SENSITIVITY_TABLES'!C{r}"; r+=1
    w(ws,f"B{r}","Midpoint",size=9.5,align=ALN_L,border=BORDER_ALL)
    w(ws,f"C{r}",f"=AVERAGE(C{r-2},C{r-1})",num=NF_USD0,align=ALN_R,border=BORDER_ALL,bold=True)
    r+=2
    note(ws,f"B{r}","Read-through: EV is highly sensitive to WACC and terminal assumptions — unavoidable for a hyper-growth, "
                    "early-loss asset where most value sits in the terminal year. This is why we triangulate with comps, "
                    "precedents and a synergy lens rather than relying on the DCF point estimate.")


# =============================================================================
# 17_FOOTBALL_FIELD
# =============================================================================
from openpyxl.chart import BarChart, Reference, Series
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.fill import PatternFillProperties, ColorChoice
from openpyxl.chart.label import DataLabelList

def build_football():
    ws = add_sheet("17_FOOTBALL_FIELD", NAVY)
    setw(ws,{"A":1.5,"B":34,"C":14,"D":14,"E":14,"F":14,"G":14})
    title_block(ws,"17 | FOOTBALL FIELD  (valuation summary, US$m EV)",
                "Where does the $300m price sit across methodologies? Floating bars = Low→High; price line shown.",
                "All values link live to tabs 11/12/13/14/16/_ENGINE. Switch scenario in tab 10 to see bars move.", last_col="G")
    r=5
    for col,txt in zip(["B","C","D","E","F"],["Methodology","Low","Base/Mid","High","Comment"]):
        w(ws,f"{col}{r}",txt,fill=NAVY,color=WHITE,bold=True,size=9.5,align=ALN_C,border=BORDER_ALL)
    r+=1
    base_ev=engref('Base','ev_blend'); bear_ev=engref('Bear','ev_blend'); bull_ev=engref('Bull','ev_blend')
    rows=[
        ("DCF — standalone (Bear→Bull)", f"=MAX(0,{bear_ev})", f"={base_ev}", f"={bull_ev}",
         "Scenario range; bear ~ value-destructive"),
        ("DCF — WACC/terminal sensitivity", SENS['low'].replace("'16_SENSITIVITY_TABLES'!","='16_SENSITIVITY_TABLES'!"),
         f"=AVERAGE({SENS['low']},{SENS['high']})", SENS['high'].replace("'16_SENSITIVITY_TABLES'!","='16_SENSITIVITY_TABLES'!"),
         "Base operating case, varying WACC & terminal"),
        ("Trading comparables", f"={COMP_IMPLIED['low']}", f"={COMP_IMPLIED['mid']}", f"={COMP_IMPLIED['high']}",
         "3.0–6.0x NTM revenue"),
        ("Precedent transactions", f"={PREC_IMPLIED['low']}", f"={PREC_IMPLIED['mid']}", f"={PREC_IMPLIED['high']}",
         "4.0–7.0x NTM revenue (control premium)"),
        ("Synergy-adjusted (Base + syn)", f"={base_ev}+0.5*{SYN['npv']}", f"={base_ev}+0.75*{SYN['npv']}", f"={base_ev}+{SYN['npv']}",
         "Standalone Base + 50–100% of synergy NPV"),
    ]
    rb=r
    for i,(m,lo,bs,hi,cm) in enumerate(rows):
        rr=rb+i
        w(ws,f"B{rr}",m,size=9.5,align=ALN_L,border=BORDER_ALL,bold=True)
        w(ws,f"C{rr}",lo,num=NF_USD0,align=ALN_R,border=BORDER_ALL)
        w(ws,f"D{rr}",bs,num=NF_USD0,align=ALN_R,border=BORDER_ALL,bold=True,fill=LIGHT)
        w(ws,f"E{rr}",hi,num=NF_USD0,align=ALN_R,border=BORDER_ALL)
        w(ws,f"F{rr}",cm,size=8.5,align=ALN_LW,border=BORDER_ALL,italic=True,color="595959")
    last=rb+len(rows)-1
    # helper columns for chart (offset = low, range = high-low)
    hcol_off="I"; hcol_rng="J"
    w(ws,f"{hcol_off}{rb-1}","offset",size=8,color="A6A6A6"); w(ws,f"{hcol_rng}{rb-1}","range",size=8,color="A6A6A6")
    for i in range(len(rows)):
        rr=rb+i
        w(ws,f"{hcol_off}{rr}",f"=C{rr}",num=NF_USD0,color="A6A6A6",size=8)
        w(ws,f"{hcol_rng}{rr}",f"=E{rr}-C{rr}",num=NF_USD0,color="A6A6A6",size=8)
    # price row
    pr=last+2
    w(ws,f"B{pr}","PURCHASE PRICE",bold=True,size=10,align=ALN_L,border=BORDER_BOX,fill=AMBER_FILL)
    w(ws,f"C{pr}",300,num=NF_USD0,align=ALN_C,border=BORDER_BOX,fill=AMBER_FILL,color=REDFONT,bold=True)
    merge(ws,f"D{pr}:F{pr}")
    w(ws,f"D{pr}","◄ $300m all-cash consideration (the line every bar is judged against)",
      italic=True,size=9,align=ALN_L,border=BORDER_BOX,fill=AMBER_FILL,color=REDFONT)

    # chart
    chart = BarChart(); chart.type="bar"; chart.grouping="stacked"; chart.overlap=100
    chart.title="Football Field — Enterprise Value (US$m)"; chart.height=8.5; chart.width=22
    cats = Reference(ws, min_col=2, min_row=rb, max_row=last)
    off = Reference(ws, min_col=9, min_row=rb-1, max_row=last)   # I (with header row rb-1)
    rng = Reference(ws, min_col=10, min_row=rb-1, max_row=last)  # J
    chart.add_data(off, titles_from_data=True)
    chart.add_data(rng, titles_from_data=True)
    chart.set_categories(cats)
    # style: offset transparent, range navy
    s_off=chart.series[0]; s_rng=chart.series[1]
    s_off.graphicalProperties=GraphicalProperties(); s_off.graphicalProperties.noFill=True
    s_off.graphicalProperties.line.noFill=True
    s_rng.graphicalProperties=GraphicalProperties(solidFill="2E5496")
    chart.legend=None
    chart.y_axis.title="US$m (EV)"; chart.x_axis.delete=False; chart.y_axis.delete=False
    chart.gapWidth=60
    ws.add_chart(chart, f"B{pr+2}")
    # verdict
    vr=pr+20
    section(ws,f"B{vr}","VERDICT (auto)", last_col="G"); vr+=1
    w(ws,f"B{vr}","Price vs blended central value",size=9.5,align=ALN_L,border=BORDER_ALL,bold=True)
    central=f"AVERAGE({COMP_IMPLIED['mid']},{PREC_IMPLIED['mid']},{base_ev})"
    w(ws,f"C{vr}",f"=300/({central})-1",num=NF_PCT,align=ALN_R,border=BORDER_ALL,bold=True)
    merge(ws,f"D{vr}:G{vr}")
    w(ws,f"D{vr}",f'=IF(300<{central}*0.9,"UNDERVALUED vs central",IF(300>{central}*1.1,"OVERVALUED vs central","FAIRLY VALUED vs central"))',
      align=ALN_L,border=BORDER_ALL,bold=True,color=NAVY)
    vr+=1
    w(ws,f"B{vr}","Price vs synergy-adjusted value",size=9.5,align=ALN_L,border=BORDER_ALL,bold=True)
    w(ws,f"C{vr}",f"=300/({base_ev}+0.75*{SYN['npv']})-1",num=NF_PCT,align=ALN_R,border=BORDER_ALL,bold=True)
    merge(ws,f"D{vr}:G{vr}")
    w(ws,f"D{vr}","To a strategic acquirer capturing synergies, $300m is below intrinsic strategic value.",
      italic=True,align=ALN_L,border=BORDER_ALL,color=GREENFONT)

# =============================================================================
# 18_VALUATION_SUMMARY
# =============================================================================
def build_valsummary():
    ws = add_sheet("18_VALUATION_SUMMARY", NAVY)
    setw(ws,{"A":1.5,"B":36,"C":14,"D":14,"E":14,"F":42})
    title_block(ws,"18 | VALUATION SUMMARY",
                "Consolidated cross-check: methodologies, scenarios, returns and the central conclusion.",
                "All cells link live. Switch scenario in tab 10.", last_col="F")
    r=5
    section(ws,f"B{r}","A. METHODOLOGY SUMMARY (US$m EV)", last_col="F"); r+=1
    for col,txt in zip(["B","C","D","E","F"],["Method","Low","Mid/Base","High","Note"]):
        w(ws,f"{col}{r}",txt,fill=NAVY,color=WHITE,bold=True,size=9.5,align=ALN_C,border=BORDER_ALL)
    r+=1
    base_ev=engref('Base','ev_blend')
    methods=[
        ("DCF standalone (Bear/Base/Bull)", f"=MAX(0,{engref('Bear','ev_blend')})", f"={base_ev}", f"={engref('Bull','ev_blend')}","Intrinsic; terminal-sensitive"),
        ("Trading comparables", f"={COMP_IMPLIED['low']}", f"={COMP_IMPLIED['mid']}", f"={COMP_IMPLIED['high']}","Forward revenue multiples"),
        ("Precedent transactions", f"={PREC_IMPLIED['low']}", f"={PREC_IMPLIED['mid']}", f"={PREC_IMPLIED['high']}","Control-deal multiples"),
        ("Synergy-adjusted (strategic)", f"={base_ev}+0.5*{SYN['npv']}", f"={base_ev}+0.75*{SYN['npv']}", f"={base_ev}+{SYN['npv']}","Value to Byju's"),
    ]
    rb=r
    for i,(m,lo,bs,hi,nt) in enumerate(methods):
        rr=rb+i
        w(ws,f"B{rr}",m,size=9.5,align=ALN_L,border=BORDER_ALL,bold=True)
        w(ws,f"C{rr}",lo,num=NF_USD0,align=ALN_R,border=BORDER_ALL)
        w(ws,f"D{rr}",bs,num=NF_USD0,align=ALN_R,border=BORDER_ALL,bold=True,fill=LIGHT)
        w(ws,f"E{rr}",hi,num=NF_USD0,align=ALN_R,border=BORDER_ALL)
        w(ws,f"F{rr}",nt,size=8.5,align=ALN_LW,border=BORDER_ALL,italic=True,color="595959")
    last=rb+len(methods)-1
    r=last+1
    w(ws,f"B{r}","Central value (avg of mids)",bold=True,size=10,align=ALN_L,border=BORDER_ALL,fill=GREEN_FILL)
    w(ws,f"D{r}",f"=AVERAGE(D{rb}:D{last})",num=NF_USD0,align=ALN_R,border=BORDER_ALL,bold=True,fill=GREEN_FILL)
    cval=f"D{r}"; r+=1
    w(ws,f"B{r}","Purchase price",bold=True,size=10,align=ALN_L,border=BORDER_ALL,fill=AMBER_FILL)
    w(ws,f"D{r}",300,num=NF_USD0,align=ALN_R,border=BORDER_ALL,bold=True,fill=AMBER_FILL,color=REDFONT)
    r+=1
    w(ws,f"B{r}","Price vs central value",bold=True,size=10,align=ALN_L,border=BORDER_ALL)
    w(ws,f"D{r}",f"=300/{cval}-1",num=NF_PCT,align=ALN_R,border=BORDER_ALL,bold=True)
    r+=2
    section(ws,f"B{r}","B. SCENARIO & RETURNS SNAPSHOT", last_col="F"); r+=1
    for col,txt in zip(["B","C","D","E"],["Scenario","Standalone EV","EV + Syn NPV","Value vs $300m"]):
        w(ws,f"{col}{r}",txt,fill=NAVY,color=WHITE,bold=True,size=9.5,align=ALN_C,border=BORDER_ALL)
    r+=1
    for scen in ['Bear','Base','Bull']:
        w(ws,f"B{r}",scen,bold=True,size=9.5,align=ALN_L,border=BORDER_ALL,
          fill={'Bear':RED_FILL,'Base':LIGHT,'Bull':GREEN_FILL}[scen])
        w(ws,f"C{r}",f"={engref(scen,'ev_blend')}",num=NF_USD0,align=ALN_R,border=BORDER_ALL)
        w(ws,f"D{r}",f"={engref(scen,'ev_blend')}+{SYN['npv']}",num=NF_USD0,align=ALN_R,border=BORDER_ALL,bold=True)
        w(ws,f"E{r}",f"={engref(scen,'ev_blend')}+{SYN['npv']}-300",num=NF_USD0,align=ALN_R,border=BORDER_ALL)
        r+=1
    r+=1
    section(ws,f"B{r}","C. CONCLUSION", last_col="F"); r+=1
    concl=("On a STANDALONE basis the $300m price is full-to-rich (above base-case intrinsic DCF in most terminal "
           "assumptions, and only justified in the Bull case). On a RELATIVE basis (forward-revenue trading comps and "
           "precedent transactions) the price is FAIR — indeed toward the lower end. On a STRATEGIC / synergy-adjusted "
           "basis the price is ATTRACTIVE: value to Byju's exceeds the price once cross-sell and marketing-efficiency "
           "synergies are captured. Net: SUPPORTABLE for Byju's as a strategic acquirer using its richly-valued equity "
           "currency; it would be difficult to justify for a financial sponsor on standalone cash flows alone.")
    merge(ws,f"B{r}:F{r+5}")
    w(ws,f"B{r}",concl,size=10,align=ALN_LW,border=BORDER_BOX,fill=LIGHTER)

# =============================================================================
# 19_INVESTMENT_COMMITTEE_MEMO
# =============================================================================
def build_memo():
    ws = add_sheet("19_INVESTMENT_COMMITTEE_MEMO", NAVY)
    setw(ws,{"A":1.5,"B":110})
    title_block(ws,"19 | INVESTMENT COMMITTEE MEMORANDUM",
                "Project Polaris — Byju's proposed acquisition of WhiteHat Jr. (US$300m, all-cash)",
                "STRICTLY PRIVATE & CONFIDENTIAL · DRAFT FOR DISCUSSION", last_col="B")
    blocks = [
        ("TO / FROM / DATE","To: Investment Committee   |   From: M&A Advisory Team (Project Polaris)   |   Date: August 2020"),
        ("1. RECOMMENDATION",
         "We SUPPORT the acquisition of 100% of WhiteHat Jr. for US$300m in cash, subject to the conditions in §7. "
         "The price is full on a standalone DCF but fair versus forward-revenue trading comparables and precedent "
         "transactions, and value-accretive once revenue cross-sell and marketing-efficiency synergies are captured. "
         "The deal is strategically compelling: it gives Byju's a live 1:1 teaching engine, the coding category, and a "
         "US beachhead in a single move, funded with equity currency trading at ~33x revenue."),
        ("2. TRANSACTION",
         "100% all-cash acquisition; ~Rs 2,246 crore. Target ~18 months old. Sellers: founder Karan Bajaj and "
         "investors Nexus, Omidyar, Owl (who invested ~$11m). Founder to continue leading the business. "
         "Target advised by DC Advisory."),
        ("3. WHAT WE ARE BUYING",
         "A hyper-growth, marketing-led, currently loss-making online coding franchise. ~150k paid students, ~11,000 "
         "teachers, live in India and the US. Claimed revenue run-rate $150m (one month's billings annualised); "
         "GAAP-recognised revenue was only ~$2m in FY20 and ~$65m in FY21A. We underwrite to recognised revenue, not "
         "the run-rate headline."),
        ("4. VALUATION",
         "Standalone DCF: ~$130m (perpetuity) to ~$400m (exit-multiple); base blended midpoint ~$250-270m. "
         "Trading comps (3.0-6.0x NTM revenue): ~$280-560m. Precedents (4.0-7.0x): ~$370-650m. "
         "Synergy NPV: ~$150-250m. At $300m the price is 2.0x claimed run-rate and ~4.6x FY21A recognised revenue — "
         "cheap on run-rate, full on standalone DCF, fair on relative metrics."),
        ("5. STRATEGIC RATIONALE",
         "(i) Category entry into kids' coding at peak demand; (ii) acquires a true live-teaching engine Byju's lacked; "
         "(iii) accelerates US/international expansion (later rebranded BYJU'S FutureSchool); (iv) brand + curriculum + "
         "an 11,000-teacher supply chain; (v) defensive pre-emption of a rival scaling the category."),
        ("6. KEY RISKS",
         "(i) Run-rate vs recognised-revenue gap and deferred-revenue/refund exposure; (ii) unsustainable CAC — growth "
         "was marketing-funded (FY21 loss Rs 1,690cr); (iii) post-COVID normalisation of new-student adds; "
         "(iv) key-person/brand risk (a marketing-practice controversy emerged shortly after); (v) integration & "
         "teacher-quality scaling risk. Bear case shows the standalone business can be value-destructive."),
        ("7. CONDITIONS / DILIGENCE",
         "(i) Revenue-recognition and deferred-revenue/refund diligence to bridge run-rate to GAAP; (ii) founder & key-"
         "teacher retention / earn-out tied to recognised-revenue and retention KPIs; (iii) marketing-spend governance "
         "(CAC and LTV/CAC covenants) to curb the cash burn; (iv) churn/cohort analysis; (v) clear integration plan to "
         "realise the marketing-efficiency synergy (the single largest value lever)."),
        ("8. RETURNS",
         "As a strategic, base-case value creation (standalone EV + synergy NPV less price) is positive; the deal is "
         "accretive in Base and Bull and relies on synergies to clear the price. A financial sponsor underwriting only "
         "standalone cash flows would struggle to justify $300m. Recommendation stands because Byju's is a strategic, "
         "not a sponsor, and is paying in a currency the market values at ~33x revenue."),
        ("9. BOTTOM LINE",
         "PROCEED. The price is defensible for Byju's specifically. Protect the downside with retention, earn-out and "
         "marketing-spend discipline; the principal value at risk is paying a high-quality multiple for a revenue base "
         "whose quality (run-rate vs recognised) must be validated in diligence."),
    ]
    r=5
    for head,body in blocks:
        w(ws,f"B{r}",head,fill=BLUE,color=WHITE,bold=True,size=10.5,align=ALN_L,border=BORDER_ALL)
        r+=1
        # wrap body across rows
        w(ws,f"B{r}",body,size=10,align=ALN_LW,border=BORDER_ALL)
        # estimate height
        ws.row_dimensions[r].height = max(30, 13*(1+len(body)//95))
        r+=2

# =============================================================================
# 20_SOURCE_LOG
# =============================================================================
def build_sources():
    ws = add_sheet("20_SOURCE_LOG", "808080")
    setw(ws,{"A":1.5,"B":5,"C":34,"D":58,"E":40})
    title_block(ws,"20 | SOURCE LOG",
                "Every external source used, what it supports, and its reliability. Primary/regulatory ranked highest.",
                "Researched Aug-2020-context facts plus subsequently-filed actuals (MCA) used for back-testing the model.", last_col="E")
    r=5
    for col,txt in zip(["B","C","D","E"],["#","Source","Supports","URL / reference"]):
        w(ws,f"{col}{r}",txt,fill=NAVY,color=WHITE,bold=True,size=9.5,align=ALN_C,border=BORDER_ALL)
    r+=1
    srcs=[
        ("TechCrunch (05-Aug-2020)","Deal price $300m, all-cash, 18-mo, $11m raised, $150m run-rate","techcrunch.com/2020/08/05/indias-byjus-acquires-whitehat-jr-for-300-million/"),
        ("Economic Times (Aug-2020)","Deal value; DC Advisory advisor; US expansion rationale","m.economictimes.com (articleshow/77378868, 77404818)"),
        ("Times of India (Aug-2020)","All-cash deal; run-rate $150m","timesofindia.indiatimes.com (77378559, 77382275)"),
        ("Forbes India (Aug-2020)","$300m all-cash; only Indian co to do so in 18 months","forbesindia.com/article/special/...61443"),
        ("Moneycontrol (Aug-2020)","$300m all-cash confirmation","moneycontrol.com/news/business/startup/...5652011"),
        ("Bar & Bench (12-Aug-2020)","Sellers (Bajaj, Nexus, Omidyar, Owl); legal advisors","barandbench.com/dealstreet/...whitehat-jr"),
        ("Exchange4media (Oct-2020)","Run-rate trajectory $75m→$150m→$220m (Bajaj quote)","exchange4media.com/digital-news/...108097"),
        ("Scroll.in (2021)","Run-rate methodology = 1-month annualised; controversy","scroll.in/article/986614"),
        ("YourStory (2020)","700k registered, 7,000 classes/day; 150k paid, 40k classes, 11k teachers; first cheque $1.3m","yourstory.com/2020/06/... ; /2020/09/... ; /2020/12/..."),
        ("Entrackr (Mar-2021)","WHJ FY20 revenue ~Rs16cr, loss Rs53cr (MCA)","entrackr.com/2021/03/whitehat-jr-revenue-...fy20"),
        ("Entrackr (Apr-2022)","WHJ FY21 revenue Rs484cr (course fees Rs478.3cr, 25x), expenses Rs2,175cr","entrackr.com/2022/04/whitehat-jr-spends-rs-2175-cr..."),
        ("Siasat / India.com (2022)","FY21 loss Rs1,690cr; India 46.7% / US 40.8% split","siasat.com/...2310286 ; india.com/business/...5911488"),
        ("Entrackr (Aug-2021)","Byju's infused $376m into WHJ at $590m valuation","entrackr.com/2021/08/exclusive-byjus-infuses-376-mn..."),
        ("FinancialExpress / DazeInfo (Sep-2021)","Byju's FY20 revenue Rs2,380.7cr (+82%); income mix; loss Rs262cr","financialexpress.com/...2325065 ; dazeinfo.com/2021/09/04/..."),
        ("Forbes / FinancialExpress (Jun-2020)","Byju's decacorn ~$10.5bn; Feb-20 GA round $7.8bn","forbes.com/sites/anuraghunathan/2020/06/29/... ; financialexpress.com/...2005537"),
        ("LiveMint / GlobalVenturing (Sep-2020)","Byju's $500m Silver Lake round at $10.8bn; DST $122m Aug-27","livemint.com/...11599545474180 ; globalventuring.com/byjus-bags-500m/"),
        ("Chegg IR (Feb-2021)","Chegg CY2020 revenue $644.3m (+57%), services $521.2m","investor.chegg.com/Press-Releases/...2020-Financial-Results"),
        ("2U PR (Feb-2021)","2U CY2020 revenue $774.5m (+35%)","prnewswire.com/news-releases/2u-inc...301227210"),
        ("Stride/K12 IR (Aug-2020)","K12 FY2020 revenue $1,040.8m; op income $32.5m","investors.stridelearning.com/...104-Billion"),
        ("TechCrunch / Cooley (Apr-2019)","2U/Trilogy $750m ($400m cash + $350m stock)","techcrunch.com/2019/04/08/2u-trilogy/"),
        ("TechCrunch / CB Insights (Dec-2020)","Vista/Pluralsight $3.5bn all-cash ($20.26/sh)","techcrunch.com/2020/12/14/vista-acquires-...pluralsight"),
        ("Wikipedia / press","Osmo acquired by Byju's $120m (Jan-2019); Byju's history","en.wikipedia.org/wiki/Osmo_(game_system)"),
        ("Rest of World (2021)","Indian edtech funding ~$2.2bn in 2020","restofworld.org/2021/silicon-valley-scale-meets-childhood-education/"),
        ("KPMG-Google (2017)","India online education to ~$1.96bn by 2021 (TAM)","KPMG-Google 'Online Education in India: 2021'"),
        ("RBI","INR/USD reference rate ~74.85 (Aug-2020)","rbi.org.in reference rates"),
    ]
    for i,(s,sup,url) in enumerate(srcs):
        rr=r+i
        w(ws,f"B{rr}",i+1,num=NF_NUM,align=ALN_C,border=BORDER_ALL,size=9)
        w(ws,f"C{rr}",s,size=9,align=ALN_LW,border=BORDER_ALL,bold=True)
        w(ws,f"D{rr}",sup,size=9,align=ALN_LW,border=BORDER_ALL)
        w(ws,f"E{rr}",url,size=8,align=ALN_LW,border=BORDER_ALL,italic=True,color="2E5496")
    rr=r+len(srcs)+1
    note(ws,f"C{rr}","Reliability ranking: regulatory/company filings (MCA, IR releases, SEC) > reputable financial press "
                     "(TechCrunch, ET, Forbes, LiveMint, Entrackr) > secondary/aggregators. Where sources conflict (e.g., "
                     "Rs 2,220 vs 2,246 crore; founding 2018 vs early-2019) the discrepancy is immaterial to valuation and "
                     "both are noted. Forward-looking model figures are ESTIMATES; see tabs 04 and 10.")


# =============================================================================
# ORCHESTRATION
# =============================================================================
def main():
    # ---- build in DEPENDENCY order (dicts populated as we go) ----
    build_assumptions()      # 10  -> ASMP, ASMP_ACTIVE, ASMP_SCALAR_ROW, ASMP_DRV
    build_engine()           # _ENGINE -> ENG
    build_dcf()              # 11  -> DCF
    build_snapshot()         # 02  (needs DCF)
    build_revenue()          # 09  (needs DCF)
    build_comps()            # 12  (needs DCF) -> COMP_IMPLIED
    build_precedents()       # 13  (needs DCF) -> PREC_IMPLIED
    build_synergy()          # 14  (needs DCF, ENG) -> SYN
    build_sensitivity()      # 16  (needs DCF) -> SENS
    build_returns()          # 15  (needs ENG, SYN)
    build_football()         # 17  (needs ENG, SENS, COMP_IMPLIED, PREC_IMPLIED, SYN)
    build_valsummary()       # 18
    # ---- static / narrative tabs ----
    build_cover()            # 01
    build_research_db()      # 03
    build_dam()              # 04
    build_industry()         # 05
    build_profiles()         # 06
    build_historicals()      # 07
    build_op_drivers()       # 08
    build_memo()             # 19
    build_sources()          # 20

    # ---- reorder to display order ----
    order = ["01_COVER","02_TRANSACTION_SNAPSHOT","03_RESEARCH_DATABASE","04_DATA_AVAILABILITY_MATRIX",
             "05_INDUSTRY_RESEARCH","06_COMPANY_PROFILES","07_HISTORICAL_FINANCIALS","08_OPERATING_DRIVERS",
             "09_REVENUE_BUILD","10_DCF_ASSUMPTIONS","11_DCF_MODEL","12_PUBLIC_COMPARABLES",
             "13_PRECEDENT_TRANSACTIONS","14_SYNERGY_MODEL","15_RETURNS_ANALYSIS","16_SENSITIVITY_TABLES",
             "17_FOOTBALL_FIELD","18_VALUATION_SUMMARY","19_INVESTMENT_COMMITTEE_MEMO","20_SOURCE_LOG","_ENGINE"]
    wb._sheets.sort(key=lambda s: order.index(s.title) if s.title in order else 999)
    wb["_ENGINE"].sheet_state = "hidden"
    wb.active = 0

    out = "/projects/sandbox/byjus_whitehatjr_ma/Byjus_WhiteHatJr_MA_Model.xlsx"
    wb.save(out)
    print("SAVED:", out)
    print("Sheets:", [s.title for s in wb._sheets])

if __name__ == "__main__":
    main()
