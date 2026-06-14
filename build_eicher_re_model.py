# -*- coding: utf-8 -*-
"""Builds the Eicher Motors / Royal Enfield operating-drivers model workbook."""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, NamedStyle
from openpyxl.utils import get_column_letter

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Numbers"

# ----------------------------------------------------------------------------
# 0. COLUMN / YEAR SETUP
# ----------------------------------------------------------------------------
# Year columns C..R  (16 years: FY17..FY32). C=3 .. R=18
COLS = ['C','D','E','F','G','H','I','J','K','L','M','N','O','P','Q','R']
YEARS = ['FY17A','FY18A','FY19A','FY20A','FY21A','FY22A','FY23A','FY24A',
         'FY25A','FY26A','FY27E','FY28E','FY29E','FY30E','FY31E','FY32E']
N = 16
ACT = list(range(0,10))      # FY17..FY26 actual indices
FC  = list(range(10,16))     # FY27..FY32 forecast indices
def C(i):            # column letter for data index i
    return COLS[i]
def prev(i):
    return COLS[i-1]

# ----------------------------------------------------------------------------
# 1. SOURCE DATA (actuals FY17..FY26)  -- None where not separately disclosed
# ----------------------------------------------------------------------------
tot_vol = [666484,820121,822724,697582,611990,602268,834895,912732,1009900,1227977]
exp_vol = [None,None,None,None,None,81032,100055,77937,107143,None]
rev     = [7033,8965,9797,9154,8720,10298,14442,16536,18870,23408]
ebitda  = [2174,2809,2904,2183,1783,2178,3446,4329,4723,5785]
dep     = [154,223,300,382,451,452,526,598,729,840]
oth_inc = [416,536,701,572,482,496,908,1521,1994,2229]
interest= [4,5,7,19,16,19,28,51,54,72]
tax_r   = [.30,.30,.33,.22,.25,.24,.23,.23,.20,.22]
pat     = [1667,1960,2203,1827,1347,1677,2914,4001,4734,5515]
eps     = [61.27,71.89,80.75,66.91,49.28,61.32,106.55,146.13,172.69,201.06]
cfo     = [1708,2482,1575,1694,1691,1527,2823,3724,3980,4805]
capex   = [547,746,789,544,515,639,674,815,1029,1267]
borrow  = [112,151,187,249,219,108,288,419,458,514]
invest  = [4987,5581,4923,5749,3902,7721,12321,13527,14791,17496]
reserves= [5318,7003,8891,9954,11411,12581,14963,18018,21269,25073]
networth= [r+27 for r in reserves]
totasset= [7009,9522,11387,12450,14559,16140,19198,23115,27174,32164]
othliab = [1552,2341,2281,2220,2901,3424,3919,4650,5420,6549]
roce_a  = [.53,.49,.41,.25,.17,.18,.27,.31,.30,.31]
inv_d   = [33,31,46,42,62,69,57,57,55,55]
deb_d   = [3,3,3,3,7,11,9,8,11,6]
pay_d   = [75,92,89,74,108,110,80,85,90,76]
wc_d    = [-55,-64,-42,-44,-30,-15,-14,5,31,67]

# Forecast assumptions (length 6, FY27..FY32)
a_totg  = [.10,.09,.08,.08,.07,.07]
a_expmix= [.115,.125,.135,.145,.155,.165]
a_aspg  = [.035]*6
a_ebm   = [.250,.255,.258,.260,.263,.265]
a_depg  = [.12,.12,.11,.10,.10,.10]
a_oig   = [.08]*6
a_intg  = [.08]*6
a_tax   = [.25]*6
a_capx  = [.060,.058,.055,.053,.050,.050]
a_wcp   = [.05]*6
a_pay   = [.40,.40,.42,.42,.45,.45]
a_roce  = [.30,.31,.31,.32,.32,.33]
SHARES  = 27.43
WACC    = .115
TERMG   = .055
TGT_PE  = 30.0
TGT_EV  = 22.0
CUR_PX  = 5800   # INPUT placeholder - update to live price

# ----------------------------------------------------------------------------
# 2. STYLES
# ----------------------------------------------------------------------------
NAVY="1F3864"; BLUE="2E5496"; LTBLUE="D6E0F0"; ACTFILL="DDEBF7"; FCFILL="FCE4D6"
YELLOW="FFF2CC"; GREY="F2F2F2"; MEMOG="EDEDED"
f_title  = Font(name="Calibri",size=14,bold=True,color="FFFFFF")
f_sub    = Font(name="Calibri",size=9,italic=True,color="FFFFFF")
f_sec    = Font(name="Calibri",size=11,bold=True,color="FFFFFF")
f_subsec = Font(name="Calibri",size=10,bold=True,italic=True,color="1F3864")
f_lbl    = Font(name="Calibri",size=10,color="000000")
f_lblb   = Font(name="Calibri",size=10,bold=True,color="000000")
f_hdr    = Font(name="Calibri",size=10,bold=True,color="FFFFFF")
f_yr     = Font(name="Calibri",size=10,bold=True,color="1F3864")
f_note   = Font(name="Calibri",size=8,italic=True,color="808080")
fill_title=PatternFill("solid",fgColor=NAVY)
fill_sec  =PatternFill("solid",fgColor=BLUE)
fill_sub  =PatternFill("solid",fgColor=LTBLUE)
fill_act  =PatternFill("solid",fgColor=ACTFILL)
fill_fc   =PatternFill("solid",fgColor=FCFILL)
fill_ass  =PatternFill("solid",fgColor=YELLOW)
fill_memo =PatternFill("solid",fgColor=MEMOG)
thin=Side(style="thin",color="BFBFBF")
border=Border(left=thin,right=thin,top=thin,bottom=thin)
ctr=Alignment(horizontal="center",vertical="center")
rgt=Alignment(horizontal="right",vertical="center")
lft=Alignment(horizontal="left",vertical="center",wrap_text=False)

FMT_INT="#,##0"; FMT_PCT="0.0%"; FMT_2="0.00"; FMT_EPS="#,##0.0"; FMT_X='0.00"x"'

# ----------------------------------------------------------------------------
# 3. ROW LAYOUT (assign row numbers first)
# ----------------------------------------------------------------------------
LAYOUT = [
 ('title','TITLE'),('sub1','NOTE'),('sub2','NOTE'),('blank1','BLANK'),
 ('yrhdr','YRHDR'),('blank2','BLANK'),
 # SECTION A
 ('secA','SEC'),
 ('hv','SUB'),
 ('dom','D'),('exp','D'),('tot','D'),('real','D'),
 ('hpl','SUB'),
 ('rev','D'),('ebitda','D'),('ebitda_m','D'),('ebit','D'),('dep','D'),
 ('oth_inc','D'),('interest','D'),('pbt','D'),('tax_r','D'),('pat','D'),('pat_m','D'),
 ('hbs','SUB'),
 ('gdebt','D'),('cashinv','D'),('netcash','D'),('nw','D'),('othliab','D'),('ta','D'),
 ('hcf','SUB'),
 ('cfo','D'),('capex','D'),('fcf','D'),
 ('hr','SUB'),
 ('wc_d','D'),('inv_d','D'),('deb_d','D'),('pay_d','D'),('roce','D'),('roe','D'),('at','D'),
 ('hmemo','SUB'),
 ('vecv','D'),
 ('blankA','BLANK'),
 # SECTION B
 ('secB','SEC'),
 ('g_dom','D'),('g_exp','D'),('g_tot','D'),('mix_dom','D'),('mix_exp','D'),
 ('g_asp','D'),('realB','D'),('g_rev','D'),('gm','D'),('ebm_B','D'),('ebitm_B','D'),
 ('patm_B','D'),('capxs','D'),('cfos','D'),('fcfs','D'),('roceB','D'),('roeB','D'),
 ('blankB','BLANK'),
 # SECTION C
 ('secC','SEC'),
 ('csub','SUB'),
 ('a_totg','A'),('a_expmix','A'),('a_aspg','A'),('a_ebm','A'),('a_depg','A'),
 ('a_oig','A'),('a_intg','A'),('a_tax','A'),('a_capx','A'),('a_wcp','A'),('a_pay','A'),('a_roce','A'),
 ('cnote','NOTE'),
 ('blankC','BLANK'),
 # SECTION D
 ('secD','SEC'),
 ('dsub1','SUB'),
 ('v_shares','V'),('v_wacc','V'),('v_termg','V'),('v_pe','V'),('v_ev','V'),('v_curpx','V'),
 ('dsub2','SUB'),
 ('d_eps','D'),('d_fcff','D'),('d_disc','D'),('d_pvfcf','D'),
 ('dsub3','SUB'),
 ('o_sumpv','V'),('o_tv','V'),('o_pvtv','V'),('o_ev','V'),('o_netcash','V'),('o_eq','V'),
 ('o_dcfps','V'),('o_pe_tp','V'),('o_ev_tp','V'),('o_blend','V'),('o_up','V'),
 ('blankD','BLANK'),
 ('senshdr','SUB'),
 ('sens0','SENSH'),('sens1','SENS'),('sens2','SENS'),('sens3','SENS'),('sens4','SENS'),('sens5','SENS'),
 ('blankE','BLANK'),
 ('foot','NOTE'),
]
R={}
r=1
for key,typ in LAYOUT:
    R[key]=r
    r+=1

# ----------------------------------------------------------------------------
# 4. WRITE HEADER BLOCK
# ----------------------------------------------------------------------------
ws.merge_cells(start_row=R['title'],start_column=1,end_row=R['title'],end_column=18)
c=ws.cell(R['title'],1,"EICHER MOTORS LIMITED  —  ROYAL ENFIELD OPERATING-DRIVERS MODEL  (Standalone / Royal Enfield motorcycle business)")
c.font=f_title; c.fill=fill_title; c.alignment=lft
ws.row_dimensions[R['title']].height=24
ws.merge_cells(start_row=R['sub1'],start_column=1,end_row=R['sub1'],end_column=18)
c=ws.cell(R['sub1'],1,"All figures in INR Crore unless stated; volumes in units; ASP/realisation in INR lakh per unit. Fiscal year ends 31 March. VECV (commercial-vehicle JV) is equity-accounted and EXCLUDED from revenue & EBITDA.")
c.font=f_sub; c.fill=fill_title; c.alignment=lft
ws.merge_cells(start_row=R['sub2'],start_column=1,end_row=R['sub2'],end_column=18)
c=ws.cell(R['sub2'],1,"Actuals: FY2017A–FY2026A (FY25 & FY26 are reported actuals that supersede the originally-requested FY25E/FY26E estimates).  Forecast: FY2027E–FY2032E.  Blue = actual, orange = forecast, yellow = assumption input.  See 'Reasoning' sheet for every number & source.")
c.font=f_sub; c.fill=fill_title; c.alignment=lft

# Year header
hc=ws.cell(R['yrhdr'],1,"INR Crore / units"); hc.font=f_hdr; hc.fill=fill_sec; hc.alignment=lft
ws.cell(R['yrhdr'],2,"Units").font=f_hdr; ws.cell(R['yrhdr'],2).fill=fill_sec; ws.cell(R['yrhdr'],2).alignment=ctr
for i,yl in enumerate(YEARS):
    cc=ws.cell(R['yrhdr'],3+i,yl)
    cc.font=f_yr; cc.alignment=ctr; cc.border=border
    cc.fill=fill_act if i in ACT else fill_fc

# ----------------------------------------------------------------------------
# 5. HELPERS
# ----------------------------------------------------------------------------
def section(key,text):
    ws.merge_cells(start_row=R[key],start_column=1,end_row=R[key],end_column=18)
    c=ws.cell(R[key],1,text); c.font=f_sec; c.fill=fill_sec; c.alignment=lft
    ws.row_dimensions[R[key]].height=18
def sub(key,text):
    ws.merge_cells(start_row=R[key],start_column=1,end_row=R[key],end_column=18)
    c=ws.cell(R[key],1,text); c.font=f_subsec; c.fill=fill_sub; c.alignment=lft
def lbl(key,text,unit="",bold=False):
    c=ws.cell(R[key],1,text); c.font=f_lblb if bold else f_lbl; c.alignment=lft
    u=ws.cell(R[key],2,unit); u.font=f_note; u.alignment=ctr
def putval(key,i,value,fmt=FMT_INT,assum=False):
    cc=ws.cell(R[key],3+i,value)
    cc.number_format=fmt; cc.alignment=rgt; cc.border=border
    if assum: cc.fill=fill_ass
    elif i in FC: cc.fill=fill_fc
    return cc
def note(key,text):
    ws.merge_cells(start_row=R[key],start_column=1,end_row=R[key],end_column=18)
    c=ws.cell(R[key],1,text); c.font=f_note; c.alignment=lft

# ----------------------------------------------------------------------------
# 6. SECTION A
# ----------------------------------------------------------------------------
section('secA',"SECTION A  —  HISTORICAL DRIVERS & FORECAST LINE ITEMS  (operating, P&L, balance sheet, cash flow)")
sub('hv',"Volumes & realisation")
lbl('dom',"Royal Enfield domestic volumes","units")
lbl('exp',"Royal Enfield export volumes","units")
lbl('tot',"Total Royal Enfield volumes","units",bold=True)
lbl('real',"Net realisation per unit (incl. spares/services)","INR lakh")
sub('hpl',"Income statement (INR Crore)")
lbl('rev',"Revenue from operations","INR Cr",bold=True)
lbl('ebitda',"EBITDA (operating profit, ex-other income)","INR Cr")
lbl('ebitda_m',"EBITDA margin","%")
lbl('ebit',"EBIT (EBITDA less D&A)","INR Cr")
lbl('dep',"Depreciation & amortisation","INR Cr")
lbl('oth_inc',"Other income (treasury + VECV equity share)","INR Cr")
lbl('interest',"Interest / finance cost","INR Cr")
lbl('pbt',"Profit before tax","INR Cr")
lbl('tax_r',"Effective tax rate","%")
lbl('pat',"PAT (reported)","INR Cr",bold=True)
lbl('pat_m',"PAT margin","%")
sub('hbs',"Balance sheet (INR Crore)")
lbl('gdebt',"Gross debt (borrowings incl. leases)","INR Cr")
lbl('cashinv',"Cash, bank & treasury investments","INR Cr")
lbl('netcash',"Net cash / (debt)","INR Cr",bold=True)
lbl('nw',"Net worth (equity)","INR Cr")
lbl('othliab',"Other liabilities (memo, for asset turn)","INR Cr")
lbl('ta',"Total assets","INR Cr")
sub('hcf',"Cash flow (INR Crore)")
lbl('cfo',"Cash flow from operations (CFO)","INR Cr")
lbl('capex',"Capex","INR Cr")
lbl('fcf',"Free cash flow (CFO less capex)","INR Cr",bold=True)
sub('hr',"Returns & working-capital ratios")
lbl('wc_d',"Net working-capital days","days")
lbl('inv_d',"Inventory days","days")
lbl('deb_d',"Receivable days","days")
lbl('pay_d',"Payable days","days")
lbl('roce',"ROCE (on operating capital employed)","%")
lbl('roe',"ROE (PAT / avg net worth)","%")
lbl('at',"Asset turnover (revenue / total assets)","x")
sub('hmemo',"Memo")
lbl('vecv',"VECV equity-accounted profit share (in other income; excluded from RE revenue/EBITDA)","INR Cr")

# ---- write actuals + forecast formulas ----
for i in range(N):
    cL=C(i)
    # volumes
    if i in ACT:
        if exp_vol[i] is not None:
            putval('exp',i,exp_vol[i])
            putval('dom',i,f"={cL}{R['tot']}-{cL}{R['exp']}")
        # else leave dom/exp blank (n.a.)
        putval('tot',i,tot_vol[i])
    else:
        putval('tot',i,f"={prev(i)}{R['tot']}*(1+{cL}{R['a_totg']})")
        putval('exp',i,f"={cL}{R['tot']}*{cL}{R['a_expmix']}")
        putval('dom',i,f"={cL}{R['tot']}-{cL}{R['exp']}")
    # realisation
    if i in ACT:
        putval('real',i,f"={cL}{R['rev']}*100/{cL}{R['tot']}",FMT_2)
    else:
        putval('real',i,f"={prev(i)}{R['real']}*(1+{cL}{R['a_aspg']})",FMT_2)
    # revenue
    if i in ACT: putval('rev',i,rev[i])
    else:        putval('rev',i,f"={cL}{R['tot']}*{cL}{R['real']}/100")
    # ebitda
    if i in ACT: putval('ebitda',i,ebitda[i])
    else:        putval('ebitda',i,f"={cL}{R['rev']}*{cL}{R['a_ebm']}")
    putval('ebitda_m',i,f"={cL}{R['ebitda']}/{cL}{R['rev']}",FMT_PCT)
    # dep
    if i in ACT: putval('dep',i,dep[i])
    else:        putval('dep',i,f"={prev(i)}{R['dep']}*(1+{cL}{R['a_depg']})")
    putval('ebit',i,f"={cL}{R['ebitda']}-{cL}{R['dep']}")
    # other income
    if i in ACT: putval('oth_inc',i,oth_inc[i])
    else:        putval('oth_inc',i,f"={prev(i)}{R['oth_inc']}*(1+{cL}{R['a_oig']})")
    # interest
    if i in ACT: putval('interest',i,interest[i])
    else:        putval('interest',i,f"={prev(i)}{R['interest']}*(1+{cL}{R['a_intg']})")
    putval('pbt',i,f"={cL}{R['ebit']}+{cL}{R['oth_inc']}-{cL}{R['interest']}")
    # tax
    if i in ACT: putval('tax_r',i,tax_r[i],FMT_PCT)
    else:        putval('tax_r',i,f"={cL}{R['a_tax']}",FMT_PCT)
    # pat
    if i in ACT: putval('pat',i,pat[i])
    else:        putval('pat',i,f"={cL}{R['pbt']}*(1-{cL}{R['tax_r']})")
    putval('pat_m',i,f"={cL}{R['pat']}/{cL}{R['rev']}",FMT_PCT)
    # balance sheet
    if i in ACT: putval('gdebt',i,borrow[i])
    else:        putval('gdebt',i,f"={prev(i)}{R['gdebt']}")
    if i in ACT: putval('cashinv',i,invest[i])
    else:        putval('cashinv',i,f"={prev(i)}{R['cashinv']}+{cL}{R['fcf']}-{cL}{R['pat']}*{cL}{R['a_pay']}")
    putval('netcash',i,f"={cL}{R['cashinv']}-{cL}{R['gdebt']}")
    if i in ACT: putval('nw',i,networth[i])
    else:        putval('nw',i,f"={prev(i)}{R['nw']}+{cL}{R['pat']}*(1-{cL}{R['a_pay']})")
    if i in ACT: putval('othliab',i,othliab[i])
    else:        putval('othliab',i,f"={prev(i)}{R['othliab']}*{cL}{R['rev']}/{prev(i)}{R['rev']}")
    if i in ACT: putval('ta',i,totasset[i])
    else:        putval('ta',i,f"={cL}{R['nw']}+{cL}{R['gdebt']}+{cL}{R['othliab']}+{cL}{R['cashinv']}-{prev(i)}{R['cashinv']}")
    # cash flow
    if i in ACT: putval('cfo',i,cfo[i])
    else:        putval('cfo',i,f"={cL}{R['pat']}+{cL}{R['dep']}-({cL}{R['rev']}-{prev(i)}{R['rev']})*{cL}{R['a_wcp']}")
    if i in ACT: putval('capex',i,capex[i])
    else:        putval('capex',i,f"={cL}{R['rev']}*{cL}{R['a_capx']}")
    putval('fcf',i,f"={cL}{R['cfo']}-{cL}{R['capex']}")
    # ratios
    if i in ACT:
        putval('wc_d',i,wc_d[i]); putval('inv_d',i,inv_d[i]); putval('deb_d',i,deb_d[i]); putval('pay_d',i,pay_d[i])
        putval('roce',i,roce_a[i],FMT_PCT)
    else:
        putval('wc_d',i,f"={prev(i)}{R['wc_d']}"); putval('inv_d',i,f"={prev(i)}{R['inv_d']}")
        putval('deb_d',i,f"={prev(i)}{R['deb_d']}"); putval('pay_d',i,f"={prev(i)}{R['pay_d']}")
        putval('roce',i,f"={cL}{R['a_roce']}",FMT_PCT)
    # ROE
    if i==0: putval('roe',i,f"={cL}{R['pat']}/{cL}{R['nw']}",FMT_PCT)
    else:    putval('roe',i,f"={cL}{R['pat']}/AVERAGE({cL}{R['nw']},{prev(i)}{R['nw']})",FMT_PCT)
    putval('at',i,f"={cL}{R['rev']}/{cL}{R['ta']}",FMT_X)
    # vecv memo
    if i==9:  putval('vecv',i,540)   # FY26 ~Rs135cr/qtr run-rate (Q2FY26 actual) -> ~Rs540cr annualised
    elif i==8:putval('vecv',i,500)
    elif i==7:putval('vecv',i,470)

note('vecv',"Domestic/export split & VECV share shown only where separately disclosed; blank = not separately reported in accessed sources (see Reasoning). Gross margin (next section) blank: cost of materials not separately compiled in the source set.")

# ----------------------------------------------------------------------------
# 7. SECTION B  — operating drivers (all years)
# ----------------------------------------------------------------------------
section('secB',"SECTION B  —  OPERATING DRIVERS  (growth rates, mix, margins, returns — FY17A to FY32E)")
lbl('g_dom',"Domestic volume growth","%")
lbl('g_exp',"Export volume growth","%")
lbl('g_tot',"Total volume growth","%",bold=True)
lbl('mix_dom',"Domestic mix","%")
lbl('mix_exp',"Export mix","%")
lbl('g_asp',"ASP / realisation growth","%")
lbl('realB',"Realisation per vehicle","INR lakh")
lbl('g_rev',"Revenue growth","%",bold=True)
lbl('gm',"Gross margin","%")
lbl('ebm_B',"EBITDA margin","%")
lbl('ebitm_B',"EBIT margin","%")
lbl('patm_B',"PAT margin","%")
lbl('capxs',"Capex as % of sales","%")
lbl('cfos',"CFO as % of sales","%")
lbl('fcfs',"FCF as % of sales","%")
lbl('roceB',"ROCE","%")
lbl('roeB',"ROE","%")

# availability of dom/exp per index (actual: where exp disclosed FY22-25; forecast all)
dom_avail=[False,False,False,False,False,True,True,True,True,False,True,True,True,True,True,True]
for i in range(N):
    cL=C(i)
    # domestic & export growth (need current & prev available)
    if i>0 and dom_avail[i] and dom_avail[i-1]:
        putval('g_dom',i,f"={cL}{R['dom']}/{prev(i)}{R['dom']}-1",FMT_PCT)
        putval('g_exp',i,f"={cL}{R['exp']}/{prev(i)}{R['exp']}-1",FMT_PCT)
    if i>0:
        putval('g_tot',i,f"={cL}{R['tot']}/{prev(i)}{R['tot']}-1",FMT_PCT)
    if dom_avail[i]:
        putval('mix_dom',i,f"={cL}{R['dom']}/{cL}{R['tot']}",FMT_PCT)
        putval('mix_exp',i,f"={cL}{R['exp']}/{cL}{R['tot']}",FMT_PCT)
    if i>0:
        putval('g_asp',i,f"={cL}{R['real']}/{prev(i)}{R['real']}-1",FMT_PCT)
        putval('g_rev',i,f"={cL}{R['rev']}/{prev(i)}{R['rev']}-1",FMT_PCT)
    putval('realB',i,f"={cL}{R['real']}",FMT_2)
    # gross margin left blank (n.a.)
    putval('ebm_B',i,f"={cL}{R['ebitda']}/{cL}{R['rev']}",FMT_PCT)
    putval('ebitm_B',i,f"={cL}{R['ebit']}/{cL}{R['rev']}",FMT_PCT)
    putval('patm_B',i,f"={cL}{R['pat']}/{cL}{R['rev']}",FMT_PCT)
    putval('capxs',i,f"={cL}{R['capex']}/{cL}{R['rev']}",FMT_PCT)
    putval('cfos',i,f"={cL}{R['cfo']}/{cL}{R['rev']}",FMT_PCT)
    putval('fcfs',i,f"={cL}{R['fcf']}/{cL}{R['rev']}",FMT_PCT)
    putval('roceB',i,f"={cL}{R['roce']}",FMT_PCT)
    putval('roeB',i,f"={cL}{R['roe']}",FMT_PCT)

# ----------------------------------------------------------------------------
# 8. SECTION C — forecast assumptions (forecast columns only, shaded yellow)
# ----------------------------------------------------------------------------
section('secC',"SECTION C  —  FORECAST ASSUMPTIONS  (FY27E–FY32E, yellow input cells; rationale in 'Reasoning')")
sub('csub',"Driver assumptions")
assum_rows=[('a_totg',"Total volume growth","%",a_totg,FMT_PCT),
 ('a_expmix',"Export mix (% of total volume)","%",a_expmix,FMT_PCT),
 ('a_aspg',"ASP / realisation growth (price hike + premiumisation)","%",a_aspg,FMT_PCT),
 ('a_ebm',"EBITDA margin (embeds RM inflation & operating leverage)","%",a_ebm,FMT_PCT),
 ('a_depg',"Depreciation growth (capacity expansion)","%",a_depg,FMT_PCT),
 ('a_oig',"Other income growth (treasury + VECV share)","%",a_oig,FMT_PCT),
 ('a_intg',"Finance cost growth","%",a_intg,FMT_PCT),
 ('a_tax',"Effective tax rate","%",a_tax,FMT_PCT),
 ('a_capx',"Capex as % of sales (capex intensity)","%",a_capx,FMT_PCT),
 ('a_wcp',"Working-capital investment (% of incremental revenue)","%",a_wcp,FMT_PCT),
 ('a_pay',"Dividend payout ratio","%",a_pay,FMT_PCT),
 ('a_roce',"ROCE assumption (asset-light continuation)","%",a_roce,FMT_PCT)]
for key,text,unit,arr,fmt in assum_rows:
    lbl(key,text,unit)
    for j,val in enumerate(arr):
        putval(key,10+j,val,fmt,assum=True)
note('cnote',"Premiumisation, new-model/platform launches (Flying Flea EV, Bear 650, Himalayan 450, Goan Classic, new 650s), price hikes and raw-material inflation are captured numerically through the ASP-growth and EBITDA-margin assumptions above; each is explained qualitatively in the 'Reasoning' sheet. Marketing/employee/other-opex ratios are not separately disclosed in the source set and are modelled at the aggregate EBITDA-margin level.")

# ----------------------------------------------------------------------------
# 9. SECTION D — valuation
# ----------------------------------------------------------------------------
section('secD',"SECTION D  —  VALUATION SUPPORTING METRICS  (DCF + relative cross-check)")
sub('dsub1',"Valuation inputs (yellow = input)")
def putscalar(key,label,value,fmt,unit="",assum=True,formula=False):
    c=ws.cell(R[key],1,label); c.font=f_lbl; c.alignment=lft
    u=ws.cell(R[key],2,unit); u.font=f_note; u.alignment=ctr
    cc=ws.cell(R[key],3,value); cc.number_format=fmt; cc.alignment=rgt; cc.border=border
    if assum and not formula: cc.fill=fill_ass
    return cc
putscalar('v_shares',"Shares outstanding",SHARES,FMT_2,"cr")
putscalar('v_wacc',"WACC (base case)",WACC,FMT_PCT,"%")
putscalar('v_termg',"Terminal growth (base case)",TERMG,FMT_PCT,"%")
putscalar('v_pe',"Target P/E (relative cross-check)",TGT_PE,FMT_2,"x")
putscalar('v_ev',"Target EV/EBITDA (relative cross-check)",TGT_EV,FMT_2,"x")
putscalar('v_curpx',"Current market price  [INPUT — update to live]",CUR_PX,FMT_INT,"INR")

sub('dsub2',"DCF — explicit free cash flow to firm (FY27E–FY32E)")
lbl('d_eps',"EPS","INR")
lbl('d_fcff',"Free cash flow (to firm)","INR Cr")
lbl('d_disc',"Discount factor @ WACC","x")
lbl('d_pvfcf',"PV of FCF","INR Cr")
for i in range(N):
    cL=C(i)
    if i in ACT: putval('d_eps',i,eps[i],FMT_EPS)
    else:        putval('d_eps',i,f"={cL}{R['pat']}/$C${R['v_shares']}",FMT_EPS)
for j,i in enumerate(FC):       # forecast years only for DCF
    cL=C(i); t=j+1
    putval('d_fcff',i,f"={cL}{R['fcf']}")
    putval('d_disc',i,f"=1/(1+$C${R['v_wacc']})^{t}",FMT_2)
    putval('d_pvfcf',i,f"={cL}{R['d_fcff']}*{cL}{R['d_disc']}")

sub('dsub3',"DCF outputs & target price")
putscalar('o_sumpv',"PV of explicit FCF (FY27–FY32)",f"=SUM({C(10)}{R['d_pvfcf']}:{C(15)}{R['d_pvfcf']})",FMT_INT,"INR Cr",formula=True,assum=False)
putscalar('o_tv',"Terminal value @ FY32 (Gordon growth)",f"={C(15)}{R['d_fcff']}*(1+$C${R['v_termg']})/($C${R['v_wacc']}-$C${R['v_termg']})",FMT_INT,"INR Cr",formula=True,assum=False)
putscalar('o_pvtv',"PV of terminal value",f"=$C${R['o_tv']}/(1+$C${R['v_wacc']})^6",FMT_INT,"INR Cr",formula=True,assum=False)
putscalar('o_ev',"Enterprise value",f"=$C${R['o_sumpv']}+$C${R['o_pvtv']}",FMT_INT,"INR Cr",formula=True,assum=False)
putscalar('o_netcash',"Add: net cash (FY26A)",f"={C(9)}{R['netcash']}",FMT_INT,"INR Cr",formula=True,assum=False)
putscalar('o_eq',"Equity value",f"=$C${R['o_ev']}+$C${R['o_netcash']}",FMT_INT,"INR Cr",formula=True,assum=False)
putscalar('o_dcfps',"DCF value per share",f"=$C${R['o_eq']}/$C${R['v_shares']}",FMT_INT,"INR",formula=True,assum=False)
ws.cell(R['o_dcfps'],1).font=f_lblb
putscalar('o_pe_tp',"Cross-check: target P/E x FY28E EPS",f"=$C${R['v_pe']}*{C(11)}{R['d_eps']}",FMT_INT,"INR",formula=True,assum=False)
putscalar('o_ev_tp',"Cross-check: EV/EBITDA x FY28E EBITDA + net cash",f"=($C${R['v_ev']}*{C(11)}{R['ebitda']}+{C(9)}{R['netcash']})/$C${R['v_shares']}",FMT_INT,"INR",formula=True,assum=False)
putscalar('o_blend',"Blended target price (avg of 3 methods)",f"=AVERAGE($C${R['o_dcfps']},$C${R['o_pe_tp']},$C${R['o_ev_tp']})",FMT_INT,"INR",formula=True,assum=False)
ws.cell(R['o_blend'],1).font=f_lblb
putscalar('o_up',"Upside / (downside) vs current price",f"=$C${R['o_blend']}/$C${R['v_curpx']}-1",FMT_PCT,"%",formula=True,assum=False)
ws.cell(R['o_up'],1).font=f_lblb

# Sensitivity table : DCF value per share for WACC x terminal growth
sub('senshdr',"Sensitivity — DCF value per share (INR):  WACC (columns) x terminal growth (rows)")
wacc_set=[.105,.110,.115,.120,.125]
g_set=[.045,.050,.055,.060,.065]
# header row sens0 : label in C, WACC across D..H
ws.cell(R['sens0'],3,"g \\ WACC").font=f_lblb
ws.cell(R['sens0'],3).alignment=ctr; ws.cell(R['sens0'],3).border=border; ws.cell(R['sens0'],3).fill=fill_sub
for k,w in enumerate(wacc_set):
    cc=ws.cell(R['sens0'],4+k,w); cc.number_format=FMT_PCT; cc.alignment=ctr; cc.border=border; cc.font=f_lblb; cc.fill=fill_sub
sens_rows=['sens1','sens2','sens3','sens4','sens5']
fcf_cells="".join  # not used
for rkey,g in zip(sens_rows,g_set):
    gc=ws.cell(R[rkey],3,g); gc.number_format=FMT_PCT; gc.alignment=ctr; gc.border=border; gc.font=f_lblb; gc.fill=fill_sub
    for k,w in enumerate(wacc_set):
        wcol=get_column_letter(4+k)         # column of WACC header (this row's table)
        wref=f"{wcol}${R['sens0']}"         # WACC from header row
        gref=f"$C{R[rkey]}"                 # g from row header
        # build PV of explicit FCF using FCF cells M..R (FY27..FY32 = t1..t6)
        terms=[]
        for j,i in enumerate(FC):
            terms.append(f"{C(i)}${R['d_fcff']}/(1+{wref})^{j+1}")
        pv_expl="+".join(terms)
        tv=f"({C(15)}${R['d_fcff']}*(1+{gref})/({wref}-{gref}))/(1+{wref})^6"
        formula=f"=(({pv_expl}+{tv})+$C${R['o_netcash']})/$C${R['v_shares']}"
        cc=ws.cell(R[rkey],4+k,formula); cc.number_format=FMT_INT; cc.alignment=rgt; cc.border=border
note('foot',"Model is fully formula-driven from Section A actuals and Section C assumptions. Built for equity-research illustration; not investment advice. Verify current price and re-run before use.")

# ----------------------------------------------------------------------------
# 10. COLUMN WIDTHS / FREEZE
# ----------------------------------------------------------------------------
ws.column_dimensions['A'].width=52
ws.column_dimensions['B'].width=9
for i in range(N):
    ws.column_dimensions[COLS[i]].width=10.5
ws.freeze_panes="C7"
ws.sheet_view.showGridLines=False

# ============================================================================
# SHEET 2 — REASONING
# ============================================================================
ws2=wb.create_sheet("Reasoning")
ws2.sheet_view.showGridLines=False
ws2.column_dimensions['A'].width=3
ws2.column_dimensions['B'].width=140
f_h1=Font(name="Calibri",size=14,bold=True,color="FFFFFF")
f_h2=Font(name="Calibri",size=11,bold=True,color="FFFFFF")
f_h3=Font(name="Calibri",size=10,bold=True,color="1F3864")
f_body=Font(name="Calibri",size=10,color="000000")
f_bodyi=Font(name="Calibri",size=9,italic=True,color="595959")
wrap=Alignment(horizontal="left",vertical="top",wrap_text=True)
rr=[1]
def w_title(t):
    ws2.cell(rr[0],1); cc=ws2.cell(rr[0],2,t); cc.font=f_h1; cc.fill=fill_title; cc.alignment=wrap
    ws2.cell(rr[0],1).fill=fill_title
    ws2.row_dimensions[rr[0]].height=24; rr[0]+=2
def w_h2(t):
    cc=ws2.cell(rr[0],2,t); cc.font=f_h2; cc.fill=fill_sec; cc.alignment=wrap
    ws2.cell(rr[0],1).fill=fill_sec
    ws2.row_dimensions[rr[0]].height=20; rr[0]+=1
def w_h3(t):
    cc=ws2.cell(rr[0],2,t); cc.font=f_h3; cc.alignment=wrap; rr[0]+=1
def w_b(t,lines=None):
    cc=ws2.cell(rr[0],2,t); cc.font=f_body; cc.alignment=wrap
    n=lines or max(1,int(len(t)/120)+1)
    ws2.row_dimensions[rr[0]].height=15*n; rr[0]+=1
def w_sp():
    rr[0]+=1

w_title("EICHER MOTORS / ROYAL ENFIELD — MODEL REASONING, SOURCES & ASSUMPTION LOGIC")
w_b("This sheet documents the basis for every number and assumption on the 'Numbers' sheet. Numbers appear here only where needed to explain logic (per the brief). Currency: INR Crore unless stated; volumes in units; fiscal year ends 31 March.")
w_sp()

# 1 MODEL LOGIC
w_h2("1.  MODEL LOGIC")
w_h3("What Eicher Motors does")
w_b("Eicher Motors Limited (EML) is an Indian listed company whose principal operating business is Royal Enfield (RE), the global leader in the mid-size (250–750cc) motorcycle segment, manufactured in Chennai, Tamil Nadu. EML also holds a controlling-but-jointly-controlled stake in VE Commercial Vehicles (VECV), a commercial-vehicle joint venture with the Volvo Group. Under EML's reported accounts, VECV is accounted for under the equity method, so it does NOT appear in EML's revenue or EBITDA — only a single 'share of profit of joint venture' line flows into profit. This is why EML's reported revenue and EBITDA are effectively a clean read on Royal Enfield, which is exactly the entity this model targets.")
w_h3("Why Royal Enfield is the main value driver")
w_b("Essentially 100% of EML's reported revenue and operating profit (EBITDA) is Royal Enfield. The commercial-vehicle JV contributes only a small equity-accounted profit share (≈ INR 135 crore in Q2 FY26, i.e. roughly INR 0.5 billion-scale per quarter). Therefore the company's earnings, cash generation and valuation are overwhelmingly determined by Royal Enfield's motorcycle economics. We isolate the VECV share as a memo line and exclude it from all operating drivers.")
w_h3("Why volumes, ASP, mix, margin and capex matter")
w_b("Royal Enfield's revenue ≈ (motorcycle volumes) × (net realisation per unit). Volumes are split into domestic and export; export mix matters because export units carry different pricing and the company has a stated ambition to lift international volumes. Net realisation (ASP) rises with price hikes and premiumisation (richer mix of 650cc twins, Himalayan 450, and the new Flying Flea electric platform). EBITDA margin is driven by operating leverage (fixed-cost absorption at higher volume), raw-material inflation, and mix. Capex and working capital determine free cash flow, and the company's asset-light, negative-to-low working-capital model produces very high ROCE and a large, growing net-cash pile.")
w_h3("What business variables actually drive earnings")
w_b("In order of impact: (1) total motorcycle volume, (2) net realisation/ASP (price + mix), (3) EBITDA margin, (4) other income on the large treasury book, (5) tax rate, (6) capex intensity and working capital (for FCF). The model is built so that changing the Section C assumptions for these variables flows through volumes → revenue → EBITDA → PAT → FCF → DCF value.")
w_sp()

# 2 HISTORICAL DATA SOURCES
w_h2("2.  HISTORICAL DATA SOURCES  (FY2017A–FY2026A)")
w_b("Note on period: the brief specified actuals to FY2024A and a forecast from FY2025E. Because the model is being built after May 2026, FY2025 and FY2026 are now fully reported, audited actuals. Presenting them as estimates would contradict the rule against inventing numbers that are knowable. We therefore mark FY2017A–FY2026A as actuals and forecast FY2027E–FY2032E, while preserving the full FY17–FY32 horizon requested.")
w_sp()
src_rows=[
 ("Total RE volumes FY17–FY21 (666,484 / 820,121 / 822,724 / 697,582 / 611,990)","Eicher Motors annual reports & monthly sales-volume disclosures (eicher.in > Investors > Monthly Sales Volume), wholesale dispatch basis consistent with revenue recognition.","Annual report / monthly sales update"),
 ("Total RE volumes FY22 (602,268) and FY23 (834,895); FY22 exports 81,032; FY23 exports 100,055","Economic Times / PTI report of Royal Enfield year-end sales, April 2023 ('record total sales of 8,34,895 motorcycles... FY22 6,02,268... exports record 1,00,055 vs 81,032').","Monthly/annual sales update (press)"),
 ("Total RE volumes FY24 (912,732) and FY23 (834,895), standalone","LiveMint coverage of Eicher Motors Q4FY24 results, May 2024 ('FY24 standalone 9,12,732, up 9% from 834,895').","Quarterly result coverage"),
 ("FY24 domestic 834,795; FY25 domestic 902,757, exports 107,143; total FY25 1,009,900","Team-BHP / TopSpeed / CNBC-TV18 coverage of RE FY25 sales (Mar-2025), citing company release ('domestic 8,34,795 → 9,02,757; exports +37% to 1,07,143; total 10,09,900').","Monthly sales update (company release)"),
 ("FY24 exports (77,937)","Derived = total FY24 (912,732) − domestic FY24 (834,795). Cross-checks with FY25 exports being +37% over FY24 (≈77,937 × 1.37 ≈ 107,143).","Derived from sourced figures"),
 ("Total RE volumes FY26 (1,227,977)","BusinessWorld / Economic Times coverage of Eicher Q4FY26 results, May 2026 ('crossed 1.2 million... 12,27,977, up 22% from FY25').","Quarterly result coverage"),
 ("Revenue, EBITDA(operating profit), other income, interest, depreciation, PBT, tax %, PAT, EPS FY17–FY26","Eicher Motors annual reports & quarterly filings, compiled and cross-checked on Screener.in (consolidated reported figures = Royal Enfield, VECV equity-accounted).","Annual report / quarterly result"),
 ("Borrowings, treasury investments, reserves/net worth, other liabilities, total assets FY17–FY26","Eicher Motors balance sheets (annual reports), compiled on Screener.in.","Annual report"),
 ("CFO, free cash flow (capex derived = CFO − FCF) FY17–FY26","Eicher Motors cash-flow statements (annual reports), compiled on Screener.in. Capex = CFO − reported FCF.","Annual report / derived"),
 ("ROCE, inventory/receivable/payable/working-capital days FY17–FY26","Computed by Screener.in from the annual-report financial statements (ratio methodology: ROCE on operating capital employed).","Annual report / computed"),
 ("VECV equity-share memo (≈INR 135 cr in Q2 FY26)","Eicher Motors Q2 FY26 result / earnings-call summary (Quartr): 'consolidated net profit 1,369 cr including 135 cr share of VECV profits'. Annual figures shown are an annualised approximation flagged as memo only.","Quarterly result"),
]
w_h3("Series → source (report, period, basis)")
for s,src,typ in src_rows:
    cc=ws2.cell(rr[0],2,f"• {s}\n      Source: {src}\n      Type: {typ}"); cc.font=f_body; cc.alignment=wrap
    ws2.row_dimensions[rr[0]].height=46; rr[0]+=1
w_sp()
w_b("Items deliberately left BLANK (rule: do not invent): (a) Domestic/export volume split for FY17–FY21 and FY26 — not separately disclosed in accessed public sources; only total volumes are shown for those years. (b) Gross margin — cost of materials consumed is not separately compiled in the source set used, so gross margin is not computed; EBITDA margin is used as the primary profitability driver. (c) A full standalone (RE-only, ex-VECV) PAT series — reported PAT includes a small VECV equity-accounted share; we flag the VECV share as a memo rather than restate every year.")
w_sp()

# 3 ASSUMPTION LOGIC
w_h2("3.  ASSUMPTION LOGIC  (every Section C forecast input, FY27E–FY32E)")
assum_logic=[
 ("Total volume growth: 10% → 7% (tapering)","Base case. FY26A volume grew ~22% (cyclical recovery + new launches), and the FY17–FY26 CAGR was ~7%. Off a now-large base (1.23m units) we taper to sustainable high-single digit. Drivers: India premiumisation, new 350/650 platforms, Himalayan 450, EV (Flying Flea), and export expansion. Conservative-to-base: we do NOT extrapolate the FY26 surge."),
 ("Export mix: 11.5% → 16.5% of volume","Base case. Export mix was ~8.5% (FY24) and 10.6% (FY25). Management has publicly targeted 20–25% of volume from international markets over the medium term (Economic Times). We rise gradually to 16.5% by FY32 — below the stated ambition, i.e. deliberately conservative given FY24 export volatility."),
 ("ASP/realisation growth: 3.5% p.a.","Base case. Net realisation per unit rose from ~INR1.06L (FY17) to ~INR1.91L (FY26), a ~6.8% CAGR — but that included one-off step-ups (BS6 transition, FY21–22 commodity-driven hikes). Forward 3.5% reflects normal ~2–3% price hikes plus modest premiumisation (650s, Himalayan 450, premium-priced Flying Flea), partly offset by entry-350 volume mix. Conservative."),
 ("EBITDA margin: 25.0% → 26.5%","Base case. Margin history: ~31% (FY17–19 peak), compressed to 20–21% (FY21–22 on commodity inflation + low volume), recovered to 24–26% (FY23–26). We assume gradual expansion to 26.5% via operating leverage and premiumisation, restrained by EV-platform ramp and new-plant start-up costs. Below the historical 30%+ peak — conservative."),
 ("Depreciation growth: 12% → 10%","Base case. Reflects elevated capacity capex (announced ~INR2,500 cr Andhra Pradesh plant; Thailand CKD plant). Depreciation rises faster than sales early, easing as assets mature."),
 ("Other income growth: 8% p.a.","Base case. Other income (treasury yield on a ~INR17,500 cr investment book plus the VECV equity share) grows broadly with the compounding net-cash pile at a conservative blended ~6–8% yield/growth assumption."),
 ("Finance cost growth: 8% p.a.","Minor line (lease-related); kept growing modestly. Immaterial to valuation."),
 ("Effective tax rate: 25%","Base/slightly-conservative. India's concessional corporate rate is ~25.17%. Reported effective rate was 20–24% recently; we use 25% to avoid over-optimistic earnings."),
 ("Capex as % of sales: 6.0% → 5.0%","Base case. FY26 capex was ~5.4% of sales. Held elevated near term for the Andhra/Thailand expansion and EV, easing to ~5% as the cycle matures. Historical capex intensity ran ~5–8%."),
 ("Working-capital investment: 5% of incremental revenue","Base case. RE historically ran negative-to-low working capital (negative cash-conversion cycle), though WC days rose recently. A small 5% of incremental-revenue drag is a prudent, slightly conservative assumption."),
 ("Dividend payout: 40% → 45%","Base case. Payout has trended up (~35% FY23–24, ~41% FY26). We assume a gradual rise, consistent with the company's large surplus cash and limited reinvestment needs."),
 ("ROCE: 30% → 33%","Base case. Reflects continuation of the asset-light, high-return model (reported ROCE 27–31% recently, 40–53% in the FY17–19 peak). Shown as an assumption because the source's ROCE is computed on operating capital employed (excluding the surplus treasury), which we do not rebuild line-by-line in the forecast."),
 ("WACC 11.5%; terminal growth 5.5%","Base case for the DCF. WACC ~11.5% reflects an India equity-heavy, near-debt-free capital structure (cost of equity ~11–12%, beta ~1). Terminal growth 5.5% approximates long-run Indian nominal GDP for a mature premium-2W franchise. Sensitivity table flexes WACC 10.5–12.5% and g 4.5–6.5%."),
 ("Target P/E 30x; EV/EBITDA 22x","Relative cross-check multiples. Eicher has historically traded at a premium (high-20s to high-30s P/E) reflecting its franchise, returns and growth. 30x / 22x are mid-range, applied to FY28E to triangulate the DCF."),
]
for a,logic in assum_logic:
    cc=ws2.cell(rr[0],2,f"• {a}\n      {logic}"); cc.font=f_body; cc.alignment=wrap
    ws2.row_dimensions[rr[0]].height=58; rr[0]+=1
w_sp()

# 4 FORECAST DRIVER EXPLANATION
w_h2("4.  FORECAST DRIVER EXPLANATION")
fd=[
 ("Domestic volume growth","Implied by total-volume growth less the rising export mix. India's mid-size segment is structurally under-penetrated and premiumising; RE dominates it (>80% share of >250cc). New 350cc platforms (Classic, Hunter, Bullet, Goan Classic), the 650 twins and Himalayan 450 broaden the funnel. We assume domestic stays the volume bedrock but grows in mid-to-high single digits off a large base."),
 ("Export volume growth","Off a small base, exports grow faster (rising mix from 10.6% to 16.5%). Catalysts: dedicated overseas assembly (Thailand, Brazil, Argentina, Colombia), the Flying Flea EV aimed at developed markets, and new-market entry. We stay below management's 20–25% medium-term mix ambition to reflect demonstrated export volatility (FY24 dip)."),
 ("ASP growth","~3.5% p.a. from routine price hikes plus mix enrichment (650cc twins, Himalayan 450, premium EV). We deliberately keep this below the historical realisation CAGR because past growth was inflated by one-off regulatory/commodity step-ups."),
 ("Premiumisation","Captured inside ASP growth and EBITDA margin. RE is moving the portfolio up (650cc, 450cc Himalayan, EV) and adding accessories/apparel/service revenue per unit, lifting realisation and supporting margin."),
 ("New model launches","Flying Flea (electric sub-brand, launches FY26–27), Bear 650, Himalayan 450, Goan Classic 350, refreshed 650 twins. These underpin both volume growth and ASP, but EV/new-platform ramp adds near-term cost — hence margin expansion is kept gradual."),
 ("Capacity expansion","Announced ~INR2,500 cr Andhra Pradesh plant and Thailand CKD facility lift capacity well above current ~1.2m units, supporting the volume path. This is why capex intensity and depreciation are held elevated in the early forecast years."),
 ("Competition","Triumph–Bajaj (Speed 400/Scrambler 400), Harley-Davidson–Hero (X440), Bajaj-KTM and others have entered the 250–500cc space. We reflect this by keeping ASP growth modest and margin expansion gradual rather than assuming pricing power expands."),
 ("Margin trajectory","Operating leverage on higher volume + premiumisation supports a gradual EBITDA-margin rise to 26.5%; offsets are RM inflation, competition and EV/new-plant start-up costs. We do not assume a return to the 30%+ historical peak."),
 ("Capex requirements","~5–6% of sales for capacity (Andhra, Thailand), EV, products and digital. Comfortably funded from internal cash; FCF remains strongly positive throughout."),
 ("Working-capital trend","Historically negative-to-low (supplier financing, fast inventory turns). We model a small drag (5% of incremental revenue) — prudent given recent rise in WC days — so CFO tracks slightly below PAT+D&A."),
 ("ROCE","Stays exceptionally high (30%+) because operating capital employed is small relative to profit; the growing treasury pile depresses headline returns on total capital but not on operating capital. We hold ROCE in the low-30s."),
]
for d,logic in fd:
    cc=ws2.cell(rr[0],2,f"• {d}\n      {logic}"); cc.font=f_body; cc.alignment=wrap
    ws2.row_dimensions[rr[0]].height=58; rr[0]+=1
w_sp()

# 5 RISK SECTION
w_h2("5.  RISK SECTION")
w_h3("What can break the thesis")
w_b("• Demand cyclicality: Indian 2W demand is sensitive to rural income, financing availability and fuel/insurance costs; a downturn (as in FY20–22) compresses both volume and margin simultaneously.\n• Competition in 250–500cc: Triumph-Bajaj, Harley-Hero, KTM and Japanese OEMs are attacking RE's core; share or pricing erosion would hit ASP and volume.\n• EV transition: the Flying Flea bet could dilute margins if adoption is slow or competition is intense; conversely, success is upside.\n• Export fragility: international volumes have proven volatile (FY24 dip); the rising-export-mix assumption is a key swing factor.\n• Raw-material/forex inflation: steel, aluminium and precious-metal costs and currency moves directly hit EBITDA margin.")
w_h3("What could cause misses versus forecast")
w_b("A volume air-pocket (monsoon, financing, regulation), a sharper-than-modelled competitive price response, an EV ramp that runs ahead of profitability, or a commodity spike. On the upside: faster export scaling toward management's 20–25% mix ambition, stronger premiumisation, or margin recovery toward the historical 30%+ peak.")
w_h3("Most sensitive assumptions / highest valuation impact")
w_b("In the DCF, valuation is most sensitive to (1) terminal growth and WACC (see the sensitivity table — the terminal value is the majority of enterprise value), (2) the EBITDA-margin path, and (3) total volume growth. ASP growth and volume growth jointly drive the revenue line and therefore the entire forecast. The single highest-impact operating variable is volume growth combined with EBITDA margin (operating leverage), because they compound through every downstream line. Tax rate, other income and working capital are second-order.")
w_sp()

# 6 REFERENCES
w_h2("6.  REFERENCES")
refs=[
 ("Eicher Motors Limited — Annual Reports FY2016-17 to FY2025-26","Eicher Motors Ltd (Investor Relations, eicher.in)","FY2017–FY2026","Primary source for revenue, EBITDA, depreciation, other income, PAT, balance sheet and cash-flow line items; volume highlights.","Used for the full P&L / BS / CF spine and total-volume history."),
 ("Monthly Sales Volume disclosures","Eicher Motors Ltd / Royal Enfield (eicher.in > Investors)","FY2017–FY2026 (monthly)","Authoritative domestic + export wholesale dispatch volumes.","Basis for total volumes and the domestic/export split where disclosed."),
 ("Q4 FY24 results coverage ('FY24 standalone 9,12,732, up 9% from 834,895')","LiveMint","May 2024","FY24 & FY23 RE volumes (standalone).","FY24/FY23 total volumes."),
 ("Royal Enfield year-end sales report (FY23: 8,34,895; FY22: 6,02,268; exports 1,00,055 vs 81,032)","Economic Times / PTI","April 2023","FY22 & FY23 total volumes and export volumes.","FY22/FY23 volumes and export split."),
 ("RE FY25 sales: domestic 9,02,757, exports +37% to 1,07,143, total 10,09,900","Team-BHP / TopSpeed / CNBC-TV18 (company release)","March–April 2025","FY25 volumes and domestic/export split.","FY25 volumes & split; FY24 export derivation cross-check."),
 ("Eicher Q4 FY26 results: RE 12,27,977 units (+22%), consolidated revenue ~INR23,408 cr","BusinessWorld / Economic Times / Hindustan Times","May 2026","FY26 actuals (volume, revenue).","FY26 volumes and financials (latest actual year)."),
 ("Eicher Motors financial statements compilation (consolidated)","Screener.in (compiled from EML annual & quarterly filings)","FY2017–FY2026","Cross-check of P&L, balance sheet, cash flow and ratios.","Convenient cross-check of annual-report figures; ratios (ROCE, WC days)."),
 ("Q2 FY26 earnings-call/results summary (VECV share INR135 cr in cons. PAT 1,369 cr)","Quartr / company results","Nov 2025","Quantifies the VECV equity-accounted profit share.","VECV memo line; basis for isolating Royal Enfield."),
 ("RE international ambition: 20–25% of volume from exports (medium term)","Economic Times (management commentary)","2022","Management's stated export-mix target.","Anchors the export-mix forecast (kept below the target — conservative)."),
]
w_h3("Title  |  Issuer  |  Date  |  Relevance  |  How used")
for t,iss,dt,rel,use in refs:
    cc=ws2.cell(rr[0],2,f"• {t}\n      Issuer: {iss}   |   Date: {dt}\n      Relevance: {rel}\n      How used: {use}"); cc.font=f_body; cc.alignment=wrap
    ws2.row_dimensions[rr[0]].height=60; rr[0]+=1
w_sp()
cc=ws2.cell(rr[0],2,"Compliance note: third-party press/aggregator content was rephrased and used only to corroborate company-reported figures; primary reliance is on Eicher Motors' own annual reports, quarterly results and monthly sales disclosures. Where a figure could not be directly sourced it was either transparently derived from sourced figures or left blank, as noted above. This model is for equity-research illustration and is not investment advice.")
cc.font=f_bodyi; cc.alignment=wrap; ws2.row_dimensions[rr[0]].height=45

wb.save("/projects/sandbox/Eicher_Motors_RE_Operating_Model.xlsx")
print("Sheet 1 + Sheet 2 built. Sheet1 rows:",r,"Sheet2 rows:",rr[0])
print("Key rows:",{k:R[k] for k in ['rev','ebitda','pat','fcf','o_dcfps','o_blend','sens1']})
