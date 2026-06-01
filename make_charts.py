# -*- coding: utf-8 -*-
"""
Project Polaris - chart/infographic generator for the DOCX research report.
Produces high-DPI PNG exhibits in ./report_assets using the validated model outputs.
Theme: investment-banking navy / gold.
"""
import os, numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, Wedge, Rectangle
from matplotlib.lines import Line2D
import matplotlib.ticker as mtick

OUT = "/projects/sandbox/byjus_whitehatjr_ma/report_assets"
os.makedirs(OUT, exist_ok=True)

NAVY="#1F3864"; BLUE="#2E5496"; MIDBLUE="#8EAADB"; LIGHT="#D9E1F2"
GOLD="#BF9000"; GOLD2="#E0B83A"; GREY="#7F7F7F"; LGREY="#E7E9EE"
GREEN="#2E7D32"; RED="#B3261E"; AMBER="#E8A33D"; TEAL="#2A7DE1"

plt.rcParams.update({
    "font.family":"DejaVu Sans","font.size":11,"axes.edgecolor":"#BFBFBF",
    "axes.linewidth":0.8,"axes.grid":True,"grid.color":"#E6E6E6","grid.linewidth":0.8,
    "axes.axisbelow":True,"figure.dpi":150,"savefig.dpi":200,
})
def style(ax, title=None, sub=None):
    for s in ["top","right"]: ax.spines[s].set_visible(False)
    if title: ax.set_title(title, loc="left", fontsize=13, fontweight="bold", color=NAVY, pad=12)
    if sub: ax.text(0,1.02,sub, transform=ax.transAxes, fontsize=9, color=GREY, ha="left")
def save(fig, name):
    fig.tight_layout()
    p=os.path.join(OUT,name); fig.savefig(p, bbox_inches="tight", facecolor="white"); plt.close(fig)
    print("wrote", name)

YEARS=["FY21E","FY22E","FY23E","FY24E","FY25E","FY26E","FY27E","FY28E","FY29E","FY30E"]
students=np.array([180,320,470,620,760,880,980,1060,1120,1170])
arpu=np.array([360,378,397,417,437,459,482,506,531,558])
rev=students*arpu/1000.0
gm=np.array([48,50,52,54,56,58,59,60,61,62])/100
sm=np.array([150,90,55,40,32,28,25,23,22,21])/100
ga=np.array([45,35,28,24,21,19,18,17,16,16])/100
ebitda_m=gm-sm-ga
ebitda=rev*ebitda_m
# UFCF replicate
dna=rev*0.03; ebit=ebitda-dna
nolbf=np.zeros(10); nolcf=np.zeros(10); taxable=np.zeros(10); tax=np.zeros(10)
for i in range(10):
    nolbf[i]=0 if i==0 else nolcf[i-1]
    taxable[i]=max(0,ebit[i]-nolbf[i]); nolcf[i]=max(0,nolbf[i]-ebit[i]); tax[i]=taxable[i]*0.2517
ebiat=ebit-tax; capex=rev*0.025; nwc=rev*-0.10
dnwc=np.zeros(10)
for i in range(10): dnwc[i]=nwc[i]-(0 if i==0 else nwc[i-1])
ufcf=ebiat+dna-capex-dnwc
periods=np.array([0.5+i for i in range(10)])

# ----------------------------------------------------------------- Fig: Timeline
def fig_timeline():
    fig,ax=plt.subplots(figsize=(11,3.1))
    ax.axis("off")
    events=[("Q1 2019","WhiteHat Jr.\nfounded (K. Bajaj)"),
            ("Sep 2019","Series A led by\nOwl Ventures (~$11m total)"),
            ("Jun 2020","700k registered;\nByju's becomes decacorn ~$10.5bn"),
            ("Jul 2020","Run-rate $150m\nat deal close"),
            ("5 Aug 2020","Byju's acquires WHJ\n$300m all-cash"),
            ("Aug 2021","Byju's marks WHJ\nat $590m ($376m infusion)")]
    n=len(events); xs=np.linspace(0.04,0.96,n)
    ax.plot([0.02,0.98],[0.5,0.5],color=NAVY,lw=3,zorder=1)
    for i,(d,t) in enumerate(events):
        up = i%2==0
        y=0.5; ytext=0.78 if up else 0.22
        col = GOLD if "acquires" in t else BLUE
        ax.scatter([xs[i]],[y],s=170,color=col,zorder=3,edgecolor="white",linewidth=1.5)
        ax.plot([xs[i],xs[i]],[y,ytext+ (0.0 if up else 0.08) - (0.08 if up else 0.0)],color="#BBBBBB",lw=1,zorder=2)
        ax.text(xs[i],ytext,t,ha="center",va="center",fontsize=8.7,color="#222222",
                bbox=dict(boxstyle="round,pad=0.4",fc="white",ec=col,lw=1.3))
        ax.text(xs[i],y+(0.10 if up else -0.10),d,ha="center",va="center",fontsize=9,fontweight="bold",color=NAVY)
    ax.set_xlim(0,1); ax.set_ylim(0,1)
    ax.set_title("Exhibit 1 — Transaction timeline", loc="left", fontsize=13, fontweight="bold", color=NAVY)
    save(fig,"fig01_timeline.png")

# ----------------------------------------------------------------- Fig: Market sizing
def fig_market():
    fig,(ax1,ax2)=plt.subplots(1,2,figsize=(11,4.0))
    yrs=["2016","2017","2018","2019","2020","2021E"]
    onl=[0.25,0.4,0.7,1.1,1.5,1.96]
    ax1.bar(yrs,onl,color=[MIDBLUE]*5+[GOLD]); style(ax1,"India online education market (US$bn)","KPMG-Google trajectory to ~$1.96bn by 2021")
    for i,v in enumerate(onl): ax1.text(i,v+0.03,f"${v:.2f}",ha="center",fontsize=8.5,color=NAVY,fontweight="bold")
    ax1.set_ylim(0,2.3)
    fy=["2018","2019","2020"]; fund=[0.7,1.1,2.2]
    ax2.bar(fy,fund,color=[MIDBLUE,MIDBLUE,GOLD]); style(ax2,"Indian EdTech VC funding (US$bn)","2020 a record year (~$2.2bn) on COVID tailwind")
    for i,v in enumerate(fund): ax2.text(i,v+0.03,f"${v:.1f}bn",ha="center",fontsize=9,color=NAVY,fontweight="bold")
    ax2.set_ylim(0,2.6)
    save(fig,"fig02_market_sizing.png")

# ----------------------------------------------------------------- Fig: Competitive matrix
def fig_matrix():
    fig,ax=plt.subplots(figsize=(8.6,6.2))
    # x = scale/capital, y = live 1:1 teaching intensity
    pts=[("WhiteHat Jr.",7.0,9.0,GOLD,360),("BYJU'S",9.5,3.5,NAVY,520),
         ("Vedantu",6.0,7.5,BLUE,240),("Unacademy",6.6,6.8,BLUE,240),
         ("Cuemath",4.5,8.0,TEAL,200),("Camp K12",3.0,8.5,GREY,160),
         ("Tynker (US)",4.0,2.5,GREY,160),("Toppr",5.0,3.0,GREY,160)]
    for name,x,y,c,s in pts:
        ax.scatter([x],[y],s=s,color=c,alpha=0.9,edgecolor="white",linewidth=1.5,zorder=3)
        ax.text(x,y-0.55,name,ha="center",fontsize=9,color="#222",fontweight="bold")
    ax.axhline(5.5,color="#CCC",lw=1); ax.axvline(5.5,color="#CCC",lw=1)
    ax.text(9.7,9.7,"Scaled +\nlive teaching",ha="right",va="top",fontsize=8.5,color=GREEN,style="italic")
    ax.text(0.4,9.7,"Niche +\nlive teaching",ha="left",va="top",fontsize=8.5,color=GREY,style="italic")
    ax.set_xlim(0,10); ax.set_ylim(0,10)
    ax.set_xlabel("Scale / capital strength →",fontsize=10,color=NAVY)
    ax.set_ylabel("Live 1:1 teaching intensity →",fontsize=10,color=NAVY)
    style(ax,"Exhibit — Competitive positioning (2020)","Bubble size ≈ relative scale; WhiteHat owns the kids' live-coding quadrant Byju's lacked")
    save(fig,"fig03_competitive_matrix.png")

# ----------------------------------------------------------------- Fig: Revenue build
def fig_revenue():
    fig,ax=plt.subplots(figsize=(11,4.2))
    ax.bar(YEARS,rev,color=BLUE,label="Revenue (US$m)")
    for i,v in enumerate(rev): ax.text(i,v+6,f"${v:,.0f}",ha="center",fontsize=8,color=NAVY,fontweight="bold")
    ax2=ax.twinx(); ax2.plot(YEARS,students,color=GOLD,marker="o",lw=2.2,label="Avg paid students ('000)")
    ax2.set_ylabel("Avg paid students ('000)",color=GOLD,fontsize=10)
    ax2.tick_params(axis="y",colors=GOLD); ax2.grid(False); ax2.set_ylim(0,1400)
    style(ax,"Exhibit — Revenue build: Students × ARPU","Base case; FY21E ($65m) anchored to FY2021 actual (Rs 484cr)")
    ax.set_ylabel("Revenue (US$m)",color=BLUE); ax.set_ylim(0,760)
    lines=[Line2D([0],[0],color=BLUE,lw=8),Line2D([0],[0],color=GOLD,lw=2.4,marker="o")]
    ax.legend(lines,["Revenue (US$m)","Avg paid students ('000)"],loc="upper left",frameon=False,fontsize=9)
    save(fig,"fig04_revenue_build.png")

# ----------------------------------------------------------------- Fig: Margin path
def fig_margin():
    fig,ax=plt.subplots(figsize=(11,4.0))
    ax.axhline(0,color="#999",lw=1)
    ax.plot(YEARS,gm*100,color=GREEN,marker="o",lw=2,label="Gross margin %")
    ax.plot(YEARS,ebitda_m*100,color=NAVY,marker="s",lw=2.4,label="EBITDA margin %")
    ax.plot(YEARS,-sm*100,color=RED,marker="^",lw=1.8,label="S&M (% rev, shown negative)")
    for i,v in enumerate(ebitda_m*100): ax.text(i,v+(4 if v<0 else 4),f"{v:.0f}%",ha="center",fontsize=7.5,color=NAVY)
    style(ax,"Exhibit — Path to profitability (Base case)","EBITDA margin improves from −147% (FY21, marketing blitz) to +25% (FY30) as S&M normalises")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter()); ax.legend(loc="lower right",frameon=False,fontsize=9)
    ax.set_ylim(-180,90)
    save(fig,"fig05_margin_path.png")

# ----------------------------------------------------------------- Fig: DCF scenarios
def fig_dcf():
    fig,ax=plt.subplots(figsize=(9.5,4.4))
    scen=["Bear","Base","Bull"]
    perp=[-288,130,1377]; exit_=[-277,400,2180]; blend=[-283,265,1779]
    x=np.arange(3); w=0.26
    ax.bar(x-w,perp,w,color=MIDBLUE,label="Perpetuity")
    ax.bar(x,exit_,w,color=BLUE,label="Exit multiple")
    ax.bar(x+w,blend,w,color=GOLD,label="Blended")
    ax.axhline(300,color=RED,lw=1.6,ls="--"); ax.text(2.35,330,"Price $300m",color=RED,fontsize=9,fontweight="bold")
    ax.axhline(0,color="#999",lw=1)
    for xi,vals in zip(x,zip(perp,exit_,blend)):
        for off,v in zip([-w,0,w],vals): ax.text(xi+off,v+(40 if v>=0 else -70),f"{v:,.0f}",ha="center",fontsize=7.6,color=NAVY,fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(scen); style(ax,"Exhibit — Standalone DCF: Enterprise Value by scenario (US$m)","Bear is value-destructive; price sits above Base blended midpoint")
    ax.legend(frameon=False,fontsize=9,ncol=3,loc="upper left"); ax.set_ylim(-450,2400)
    save(fig,"fig06_dcf_scenarios.png")

# ----------------------------------------------------------------- Synergy NPV by component
def synergy_components():
    base=np.array([3500,4500,5500,6500,7500,8500,9500,10500,11500,12500])
    cap=np.array([.002,.005,.009,.013,.016,.018,.020,.021,.022,.022])
    xrev=base*cap*400/1000; xeb=xrev*0.45
    intl=np.array([0,4,9,14,18,22,25,27,29,30],dtype=float)
    capm=np.array([.05,.08,.10,.12,.12,.12,.12,.12,.12,.12])
    msave=capm*(rev*sm)
    tsave=np.array([0,3,6,9,11,12,13,14,15,16],dtype=float)
    gsave=np.array([0,2,4,6,7,8,9,10,11,12],dtype=float)
    integ=np.array([-25,-15,-8,-4,0,0,0,0,0,0],dtype=float)
    df=1/(1+0.18)**periods
    comp={"Cross-sell\nrevenue":np.sum(xeb*df),"Geographic\nacceleration":np.sum(intl*df),
          "Marketing\nefficiency":np.sum(msave*df),"Technology\nsavings":np.sum(tsave*df),
          "Shared\nservices":np.sum(gsave*df),"Integration\ncost":np.sum(integ*df)}
    return comp

def fig_synergy_wheel():
    comp=synergy_components()
    pos={k:v for k,v in comp.items() if v>0}
    fig,ax=plt.subplots(figsize=(7.2,5.6))
    cols=[BLUE,TEAL,GOLD,MIDBLUE,"#A9C0E8"]
    vals=list(pos.values()); labs=list(pos.keys()); tot=sum(comp.values())
    wedges,_=ax.pie(vals,colors=cols,startangle=90,counterclock=False,
                    wedgeprops=dict(width=0.42,edgecolor="white",linewidth=2))
    for wgd,lab,v in zip(wedges,labs,vals):
        ang=np.deg2rad((wgd.theta1+wgd.theta2)/2); r=0.79
        ax.text(r*np.cos(ang),r*np.sin(ang),f"{lab}\n${v:,.0f}m",ha="center",va="center",fontsize=8.5,fontweight="bold",color=NAVY)
    ax.text(0,0.12,f"${tot:,.0f}m",ha="center",fontsize=20,fontweight="bold",color=GOLD)
    ax.text(0,-0.12,"Synergy NPV\n(net of cost)",ha="center",fontsize=9,color=GREY)
    ax.set_title("Exhibit — Synergy NPV by source (US$m, gross of integration)", loc="center", fontsize=12, fontweight="bold", color=NAVY)
    save(fig,"fig07_synergy_wheel.png")

def fig_synergy_waterfall():
    comp=synergy_components()
    order=["Cross-sell\nrevenue","Geographic\nacceleration","Marketing\nefficiency","Technology\nsavings","Shared\nservices","Integration\ncost"]
    vals=[comp[k] for k in order]; total=sum(vals)
    fig,ax=plt.subplots(figsize=(10.5,4.6))
    cum=0; 
    for i,(k,v) in enumerate(zip(order,vals)):
        c=GREEN if v>=0 else RED
        ax.bar(i,v,bottom=cum,color=c,edgecolor="white")
        ax.text(i,cum+v+ (6 if v>=0 else -10),f"{v:+,.0f}",ha="center",fontsize=8.5,color=NAVY,fontweight="bold")
        cum+=v
    ax.bar(len(order),total,color=GOLD,edgecolor="white")
    ax.text(len(order),total+6,f"{total:,.0f}",ha="center",fontsize=9,color=NAVY,fontweight="bold")
    ax.set_xticks(range(len(order)+1)); ax.set_xticklabels(order+["NET\nNPV"],fontsize=8.4)
    style(ax,"Exhibit — Synergy NPV waterfall (US$m, discounted at 18%)","Marketing-efficiency is the single largest, most defensible lever")
    ax.axhline(0,color="#999",lw=1); ax.set_ylim(-40, total*1.28)
    save(fig,"fig08_synergy_waterfall.png")

# ----------------------------------------------------------------- Returns
def fig_returns():
    fig,(ax1,ax2)=plt.subplots(1,2,figsize=(11,4.0))
    scen=["Bear","Base","Bull"]; irr=[-0.4,24.7,40.0]; moic=[0.97,6.5,19.1]
    cols=[RED,BLUE,GREEN]
    ax1.bar(scen,irr,color=cols); ax1.axhline(18,color=GOLD,ls="--",lw=1.5); ax1.text(2.4,19,"WACC 18%",color=GOLD,fontsize=8.5,ha="right")
    for i,v in enumerate(irr): ax1.text(i,v+(1.5 if v>=0 else -3),f"{v:.1f}%",ha="center",fontsize=10,fontweight="bold",color=NAVY)
    style(ax1,"IRR to acquirer","Base IRR (~25%) clears the 18% hurdle"); ax1.set_ylim(-8,46)
    ax2.bar(scen,moic,color=cols)
    for i,v in enumerate(moic): ax2.text(i,v+0.4,f"{v:.1f}x",ha="center",fontsize=10,fontweight="bold",color=NAVY)
    ax2.axhline(1,color="#999",lw=1); style(ax2,"MOIC (value returned ÷ capital invested)","Bear <1.0x = value destruction"); ax2.set_ylim(0,21)
    save(fig,"fig09_returns.png")

# ----------------------------------------------------------------- Football field
def fig_football():
    fig,ax=plt.subplots(figsize=(11,4.8))
    methods=["DCF — standalone\n(Bear→Bull)","DCF — WACC/terminal\nsensitivity (Base)",
             "Trading comparables\n(3.0–6.0x NTM rev)","Precedent transactions\n(4.0–7.0x NTM rev)",
             "Synergy-adjusted\n(Base + synergy NPV)"]
    lows =[0,   8,   279, 372, 375]
    highs=[1779,800, 557, 650, 486]
    mids =[265, 404, 418, 511, 431]
    y=np.arange(len(methods))[::-1]
    for yi,lo,hi,md in zip(y,lows,highs,mids):
        ax.barh(yi,hi-lo,left=lo,height=0.5,color=MIDBLUE,edgecolor=NAVY,linewidth=1)
        ax.plot([md,md],[yi-0.25,yi+0.25],color=NAVY,lw=2.5)
        ax.text(lo-8,yi,f"{lo:,.0f}",ha="right",va="center",fontsize=8,color=GREY)
        ax.text(hi+8,yi,f"{hi:,.0f}",ha="left",va="center",fontsize=8,color=GREY)
        ax.text(md,yi+0.34,f"{md:,.0f}",ha="center",va="bottom",fontsize=8,color=NAVY,fontweight="bold")
    ax.axvline(300,color=RED,lw=2,ls="--")
    ax.text(300,len(methods)-0.3,"  Purchase price $300m",color=RED,fontsize=10,fontweight="bold",va="top")
    ax.set_yticks(y); ax.set_yticklabels(methods,fontsize=9)
    ax.set_xlim(-60,1850); ax.set_xlabel("Enterprise Value (US$m)",color=NAVY)
    style(ax,"Exhibit — Football field: valuation by methodology (US$m EV)","Price is full on standalone DCF, fair on comps/precedents, attractive synergy-adjusted")
    save(fig,"fig10_football_field.png")

# ----------------------------------------------------------------- Risk heatmap
def fig_risk():
    fig,ax=plt.subplots(figsize=(8.8,6.2))
    risks=[("Revenue-quality\n(run-rate vs GAAP)",4.5,4.6),("CAC / cash burn",4.2,4.3),
           ("Post-COVID\nnormalisation",3.6,4.0),("Key-person /\nbrand",3.2,3.6),
           ("Teacher-quality\nscaling",3.4,3.0),("Integration\nexecution",3.0,3.2),
           ("Regulatory\n(advertising)",2.8,3.4),("FX / intl\nexpansion",2.6,2.4)]
    for name,l,im in risks:
        sev=l*im; c=RED if sev>=15 else (AMBER if sev>=9 else GREEN)
        ax.scatter([l],[im],s=420,color=c,alpha=0.85,edgecolor="white",linewidth=1.5,zorder=3)
        ax.text(l,im,name,ha="center",va="center",fontsize=7.2,color="white",fontweight="bold",zorder=4)
    ax.set_xlim(1,5.5); ax.set_ylim(1,5.5)
    ax.set_xlabel("Likelihood →",color=NAVY); ax.set_ylabel("Impact →",color=NAVY)
    ax.axhspan(1,3,xmin=0,xmax=1,color="#F4FAF4",zorder=0)
    style(ax,"Exhibit — Risk heat map (likelihood × impact)","Red = critical (diligence gating); amber = manage; green = monitor")
    leg=[Line2D([0],[0],marker="o",color="w",markerfacecolor=RED,markersize=11,label="Critical"),
         Line2D([0],[0],marker="o",color="w",markerfacecolor=AMBER,markersize=11,label="Material"),
         Line2D([0],[0],marker="o",color="w",markerfacecolor=GREEN,markersize=11,label="Monitor")]
    ax.legend(handles=leg,frameon=False,fontsize=9,loc="lower right")
    save(fig,"fig11_risk_heatmap.png")

# ----------------------------------------------------------------- Data availability heatmap
def fig_dataavail():
    cats=["Purchase price","Deal structure","Registered students","Teachers","Recognised rev (MCA)",
          "Paid students (deal date)","ARPU","S&M ratio","Gross margin","G&A / Tech %",
          "WACC","Terminal growth","Comp multiples","Precedent multiples","Byju's financials"]
    score=[3,3,3,3,3, 2,2,2,1,1, 1,2,3,2,3]  # 3 avail,2 partial,1 unavail
    fig,ax=plt.subplots(figsize=(9.2,5.4))
    cmap={3:GREEN,2:AMBER,1:RED}
    for i,(c,s) in enumerate(zip(cats,score)):
        ax.add_patch(Rectangle((0,len(cats)-1-i),1,0.9,color=cmap[s]))
        ax.text(1.15,len(cats)-1-i+0.45,c,va="center",fontsize=9,color="#222")
        lab={3:"Available",2:"Partial",1:"Estimated"}[s]
        ax.text(0.5,len(cats)-1-i+0.45,lab,va="center",ha="center",fontsize=8,color="white",fontweight="bold")
    ax.set_xlim(0,4.2); ax.set_ylim(0,len(cats)); ax.axis("off")
    ax.set_title("Exhibit — Data availability heat map (15 key inputs)", loc="left", fontsize=12.5, fontweight="bold", color=NAVY)
    save(fig,"fig12_data_availability.png")

# ----------------------------------------------------------------- Sensitivity heatmaps
def ev_perp(wacc,g):
    df=1/(1+wacc)**periods
    tv=ufcf[-1]*(1+g)/(wacc-g)*df[-1]
    return np.sum(ufcf*df)+tv
def ev_exit(wacc,mult):
    df=1/(1+wacc)**periods
    return np.sum(ufcf*df)+ebitda[-1]*mult*df[-1]
def heat(ax,xs,ys,fn,xlab,ylab,xfmt,title,sub):
    M=np.array([[fn(y,x) for x in xs] for y in ys])
    im=ax.imshow(M,cmap="RdYlGn",aspect="auto",origin="lower")
    ax.set_xticks(range(len(xs))); ax.set_xticklabels(xfmt); ax.set_yticks(range(len(ys)))
    ax.set_yticklabels([f"{y*100:.0f}%" for y in ys])
    for i in range(len(ys)):
        for j in range(len(xs)):
            ax.text(j,i,f"{M[i,j]:,.0f}",ha="center",va="center",fontsize=8,
                    color="#111",fontweight="bold")
    ax.set_xlabel(xlab,color=NAVY); ax.set_ylabel(ylab,color=NAVY)
    ax.set_title(title,loc="left",fontsize=12,fontweight="bold",color=NAVY); ax.grid(False)
def fig_sensitivity():
    fig,(ax1,ax2)=plt.subplots(1,2,figsize=(12,4.6))
    waccs=[0.14,0.16,0.18,0.20,0.22]; gs=[0.040,0.050,0.055,0.060,0.065]; exits=[10,12,14,16,18]
    heat(ax1,gs,waccs,ev_perp,"Terminal growth g","WACC",[f"{g*100:.1f}%" for g in gs],
         "Perpetuity EV (US$m)","WACC × terminal growth")
    heat(ax2,exits,waccs,ev_exit,"Exit EV/EBITDA","WACC",[f"{x:.0f}x" for x in exits],
         "Exit-multiple EV (US$m)","WACC × exit multiple")
    save(fig,"fig13_sensitivity.png")

# ----------------------------------------------------------------- Implied multiples
def fig_multiples():
    fig,ax=plt.subplots(figsize=(9,3.8))
    labels=["EV / claimed\nrun-rate ($150m)","EV / FY21A\nrecognised ($65m)","EV / FY20A\nrecognised ($2.2m)"]
    vals=[2.0,4.6,136]; cols=[GREEN,BLUE,RED]
    bars=ax.bar(labels,vals,color=cols)
    ax.set_yscale("log")
    for b,v in zip(bars,vals): ax.text(b.get_x()+b.get_width()/2,v*1.08,f"{v:g}x",ha="center",fontsize=11,fontweight="bold",color=NAVY)
    style(ax,"Exhibit — What does $300m really cost? (implied EV multiple)","The '$150m run-rate' is one month's billings annualised — not GAAP revenue")
    ax.set_ylabel("EV / metric (log scale)",color=NAVY); ax.set_ylim(1,300)
    save(fig,"fig14_implied_multiples.png")

# ----------------------------------------------------------------- Comps EV/Rev
def fig_comps():
    fig,ax=plt.subplots(figsize=(10.5,4.2))
    names=["Stride/K12","2U","New Oriental","Pluralsight","TAL","Chegg","GSX/Gaotu"]
    evrev=[1.3,4.1,6.7,9.0,12.2,16.3,17.1]
    growth=[2.5,35,16,22,28,57,236]
    cols=[BLUE]*len(names)
    bars=ax.bar(names,evrev,color=cols)
    for b,v,g in zip(bars,evrev,growth):
        ax.text(b.get_x()+b.get_width()/2,v+0.3,f"{v:.1f}x",ha="center",fontsize=8.6,fontweight="bold",color=NAVY)
        ax.text(b.get_x()+b.get_width()/2,0.4,f"+{g:.0f}%",ha="center",fontsize=7.4,color="white")
    ax.axhspan(3.0,6.0,color=GOLD,alpha=0.18)
    ax.text(6.4,4.5,"Applied range\n3.0–6.0x",color=GOLD,fontsize=8.5,ha="center",fontweight="bold")
    style(ax,"Exhibit — Public trading comparables: EV/Revenue (CY/FY2020)","Labels in bars = revenue growth; we apply a discounted 3.0–6.0x to WhiteHat forward revenue")
    ax.set_ylabel("EV / Revenue (x)",color=NAVY); ax.set_ylim(0,19)
    save(fig,"fig15_comps.png")

# ----------------------------------------------------------------- KPI dashboard (exec summary strip)
def fig_kpi():
    fig,ax=plt.subplots(figsize=(11,1.7)); ax.axis("off")
    kpis=[("Deal value","$300m","all-cash"),("Target age","~18 mo","at exit"),
          ("Run-rate","$150m","billings, not GAAP"),("FY21A rev","$65m","MCA filing"),
          ("Synergy NPV","$221m","net of cost"),("Base IRR","~25%","> 18% WACC")]
    n=len(kpis); w=1.0/n
    for i,(t,v,s) in enumerate(kpis):
        x=i*w
        ax.add_patch(FancyBboxPatch((x+0.006,0.05),w-0.012,0.9,boxstyle="round,pad=0.01,rounding_size=0.03",
                                    fc=NAVY if i%2==0 else BLUE,ec="none",transform=ax.transAxes))
        ax.text(x+w/2,0.66,v,ha="center",va="center",fontsize=15,fontweight="bold",color="white",transform=ax.transAxes)
        ax.text(x+w/2,0.40,t,ha="center",va="center",fontsize=8.5,color=GOLD2,transform=ax.transAxes,fontweight="bold")
        ax.text(x+w/2,0.22,s,ha="center",va="center",fontsize=7,color="#D9E1F2",transform=ax.transAxes,style="italic")
    save(fig,"fig00_kpi_strip.png")

if __name__=="__main__":
    fig_kpi(); fig_timeline(); fig_market(); fig_matrix(); fig_revenue(); fig_margin()
    fig_dcf(); fig_synergy_wheel(); fig_synergy_waterfall(); fig_returns(); fig_football()
    fig_risk(); fig_dataavail(); fig_sensitivity(); fig_multiples(); fig_comps()
    print("ALL CHARTS DONE ->", OUT)
