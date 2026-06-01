# -*- coding: utf-8 -*-
"""
Project Polaris - Board-level M&A Research & Investment Committee Report (DOCX)
Byju's acquisition of WhiteHat Jr. (August 2020)

Generates a presentation-quality Word document with embedded chart exhibits,
callout boxes, exhibit/figure/table numbering and IB-grade styling.
"""
import os
from docx import Document
from docx.shared import Pt, Inches, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

ASSETS = "/projects/sandbox/byjus_whitehatjr_ma/report_assets"
OUT = "/projects/sandbox/byjus_whitehatjr_ma/Byjus_WhiteHatJr_MA_Research_Report.docx"

# ---- palette ----
NAVY   = RGBColor(0x1F,0x38,0x64)
BLUE   = RGBColor(0x2E,0x54,0x96)
GOLD   = RGBColor(0xBF,0x90,0x00)
GREY   = RGBColor(0x59,0x59,0x59)
LGREY  = RGBColor(0x80,0x80,0x80)
WHITE  = RGBColor(0xFF,0xFF,0xFF)
GREEN  = RGBColor(0x2E,0x7D,0x32)
RED    = RGBColor(0x9C,0x00,0x06)
BLACK  = RGBColor(0x11,0x11,0x11)

NAVY_H="1F3864"; BLUE_H="2E5496"; LIGHT_H="EAF0FA"; GOLD_H="BF9000"
GREEN_H="E2EFDA"; RED_H="FCE4E4"; AMBER_H="FFF2CC"; GREY_H="F2F2F2"; MIDBLUE_H="D9E1F2"

FONT="Calibri"; FONT_H="Calibri"

doc = Document()

# ---- base styles ----
normal = doc.styles["Normal"]
normal.font.name = FONT
normal.font.size = Pt(10.5)
normal.font.color.rgb = BLACK
normal.paragraph_format.space_after = Pt(6)
normal.paragraph_format.line_spacing = 1.12

# page setup
sec = doc.sections[0]
sec.top_margin = Inches(0.85); sec.bottom_margin = Inches(0.85)
sec.left_margin = Inches(0.9); sec.right_margin = Inches(0.9)
CONTENT_W = Inches(6.7)

# counters
_fig = {"n":0}; _tab={"n":0}; _exh={"n":0}

# ---------- low-level helpers ----------
def _shade(el, hexcolor):
    shd = OxmlElement("w:shd"); shd.set(qn("w:val"),"clear")
    shd.set(qn("w:color"),"auto"); shd.set(qn("w:fill"),hexcolor)
    el.append(shd)

def shade_paragraph(p, hexcolor):
    _shade(p._p.get_or_add_pPr(), hexcolor)

def cell_bg(cell, hexcolor):
    _shade(cell._tc.get_or_add_tcPr(), hexcolor)

def set_cell_margins(cell, top=40, bottom=40, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    m = OxmlElement("w:tcMar")
    for tag,val in (("top",top),("bottom",bottom),("start",left),("end",right)):
        e = OxmlElement(f"w:{tag}"); e.set(qn("w:w"),str(val)); e.set(qn("w:type"),"dxa"); m.append(e)
    tcPr.append(m)

def no_table_borders(table):
    tbl = table._tbl; tblPr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top","left","bottom","right","insideH","insideV"):
        e = OxmlElement(f"w:{edge}"); e.set(qn("w:val"),"none"); borders.append(e)
    tblPr.append(borders)

def thin_borders(table, color="BFBFBF", sz=4):
    tbl = table._tbl; tblPr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top","left","bottom","right","insideH","insideV"):
        e = OxmlElement(f"w:{edge}"); e.set(qn("w:val"),"single")
        e.set(qn("w:sz"),str(sz)); e.set(qn("w:color"),color); borders.append(e)
    tblPr.append(borders)

def run(p, text, *, size=10.5, bold=False, italic=False, color=BLACK, font=FONT):
    r = p.add_run(text); r.font.name=font; r.font.size=Pt(size)
    r.bold=bold; r.italic=italic; r.font.color.rgb=color; return r

def para(text="", *, size=10.5, bold=False, italic=False, color=BLACK,
         align=None, space_after=6, space_before=0):
    p = doc.add_paragraph(); p.paragraph_format.space_after=Pt(space_after)
    p.paragraph_format.space_before=Pt(space_before)
    if align is not None: p.alignment = align
    if text: run(p, text, size=size, bold=bold, italic=italic, color=color)
    return p

# ---------- structural helpers ----------
def section_heading(num, title):
    doc.add_page_break()
    p = doc.add_paragraph(); p.paragraph_format.space_after=Pt(2); p.paragraph_format.space_before=Pt(0)
    run(p, f"{num}  ", size=20, bold=True, color=GOLD)
    run(p, title, size=20, bold=True, color=NAVY)
    # gold rule
    rule = doc.add_paragraph(); rule.paragraph_format.space_after=Pt(8)
    pPr = rule._p.get_or_add_pPr(); pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom"); bottom.set(qn("w:val"),"single")
    bottom.set(qn("w:sz"),"18"); bottom.set(qn("w:space"),"1"); bottom.set(qn("w:color"),GOLD_H)
    pbdr.append(bottom); pPr.append(pbdr)

def subheading(title):
    p = doc.add_paragraph(); p.paragraph_format.space_before=Pt(10); p.paragraph_format.space_after=Pt(3)
    run(p, title, size=13, bold=True, color=BLUE)
    return p

def minihead(title):
    p = doc.add_paragraph(); p.paragraph_format.space_before=Pt(7); p.paragraph_format.space_after=Pt(2)
    run(p, title, size=11, bold=True, color=NAVY)
    return p

def bullet(text, *, bold_lead=None, color=BLACK, level=0):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.left_indent = Inches(0.25 + 0.25*level)
    p.paragraph_format.space_after = Pt(3)
    if bold_lead:
        run(p, bold_lead, size=10.5, bold=True, color=NAVY)
        run(p, text, size=10.5, color=color)
    else:
        run(p, text, size=10.5, color=color)
    return p

def figure(img, caption, width=CONTENT_W):
    _fig["n"]+=1
    path=os.path.join(ASSETS,img)
    if os.path.exists(path):
        p = doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before=Pt(6); p.paragraph_format.space_after=Pt(2)
        p.add_run().add_picture(path, width=width)
    cap = doc.add_paragraph(); cap.alignment=WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.space_after=Pt(10)
    run(cap, f"Figure {_fig['n']}. ", size=8.5, bold=True, color=NAVY)
    run(cap, caption, size=8.5, italic=True, color=GREY)
    return _fig["n"]

def callout(title, body_lines, *, fill=LIGHT_H, bar=GOLD_H, title_color=NAVY):
    t = doc.add_table(rows=1, cols=1); t.alignment=WD_TABLE_ALIGNMENT.CENTER
    t.autofit=False
    cell = t.cell(0,0); cell.width=CONTENT_W
    cell_bg(cell, fill); set_cell_margins(cell, 100,100,140,140)
    # left bar via paragraph border
    tp = cell.paragraphs[0]; tp.paragraph_format.space_after=Pt(2)
    run(tp, title, size=11.5, bold=True, color=title_color)
    if isinstance(body_lines, str): body_lines=[body_lines]
    for ln in body_lines:
        bp = cell.add_paragraph(); bp.paragraph_format.space_after=Pt(2)
        if isinstance(ln, tuple):
            run(bp, ln[0], size=10, bold=True, color=NAVY); run(bp, ln[1], size=10, color=BLACK)
        else:
            run(bp, ln, size=10, color=BLACK)
    # outer border + colored left edge
    tbl=t._tbl; tblPr=tbl.tblPr
    borders=OxmlElement("w:tblBorders")
    le=OxmlElement("w:left"); le.set(qn("w:val"),"single"); le.set(qn("w:sz"),"24"); le.set(qn("w:color"),bar); borders.append(le)
    for edge in ("top","bottom","right"):
        e=OxmlElement(f"w:{edge}"); e.set(qn("w:val"),"single"); e.set(qn("w:sz"),"4"); e.set(qn("w:color"),"D0D7E5"); borders.append(e)
    tblPr.append(borders)
    doc.add_paragraph().paragraph_format.space_after=Pt(4)
    return t

def data_table(headers, rows, caption=None, col_widths=None, fontsize=9,
               header_fill=NAVY_H, zebra=True, first_col_bold=True, exhibit=False):
    if caption:
        _tab["n"]+=1
        cp = doc.add_paragraph(); cp.paragraph_format.space_after=Pt(2); cp.paragraph_format.space_before=Pt(4)
        run(cp, f"Table {_tab['n']}. ", size=8.5, bold=True, color=NAVY)
        run(cp, caption, size=8.5, italic=True, color=GREY)
    t = doc.add_table(rows=1, cols=len(headers)); t.alignment=WD_TABLE_ALIGNMENT.CENTER
    t.autofit=False; thin_borders(t)
    hdr = t.rows[0].cells
    for i,h in enumerate(headers):
        cell_bg(hdr[i], header_fill); set_cell_margins(hdr[i])
        p=hdr[i].paragraphs[0]; p.paragraph_format.space_after=Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if i==0 else WD_ALIGN_PARAGRAPH.CENTER
        run(p, h, size=fontsize, bold=True, color=WHITE)
    for ri,rowdata in enumerate(rows):
        cells=t.add_row().cells
        for ci,val in enumerate(rowdata):
            set_cell_margins(cells[ci])
            if zebra and ri%2==1: cell_bg(cells[ci], GREY_H)
            p=cells[ci].paragraphs[0]; p.paragraph_format.space_after=Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci==0 else WD_ALIGN_PARAGRAPH.CENTER
            run(p, str(val), size=fontsize, bold=(first_col_bold and ci==0),
                color=NAVY if (first_col_bold and ci==0) else BLACK)
    if col_widths:
        for ci,wd in enumerate(col_widths):
            for r in t.rows:
                r.cells[ci].width = Inches(wd)
    doc.add_paragraph().paragraph_format.space_after=Pt(2)
    return t

def source_tag(text):
    p = doc.add_paragraph(); p.paragraph_format.space_after=Pt(8)
    run(p, "Source: ", size=8.5, bold=True, color=GREY)
    run(p, text, size=8.5, italic=True, color=GREY)

# ---------- footer ----------
def add_footer():
    for s in doc.sections:
        f = s.footer; fp = f.paragraphs[0]; fp.alignment=WD_ALIGN_PARAGRAPH.CENTER
        run(fp, "Project Polaris  |  Byju's / WhiteHat Jr.  |  Strictly Private & Confidential — Illustrative Banker Work-Product (Not Investment Advice)",
            size=7.5, color=LGREY)

print("helpers loaded")


# =====================================================================
# COVER PAGE
# =====================================================================
def build_cover():
    p = doc.add_paragraph(); p.paragraph_format.space_after=Pt(2)
    run(p, "STRICTLY PRIVATE & CONFIDENTIAL", size=9, bold=True, color=GREY)
    run(p, "      DRAFT FOR DISCUSSION", size=9, color=LGREY)
    for _ in range(2): doc.add_paragraph()
    p = doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.LEFT; p.paragraph_format.space_after=Pt(0)
    run(p, "PROJECT POLARIS", size=40, bold=True, color=NAVY)
    p = doc.add_paragraph(); p.paragraph_format.space_after=Pt(10)
    run(p, "M&A Research & Investment Committee Report", size=18, color=BLUE)
    # gold rule
    rule = doc.add_paragraph(); rule.paragraph_format.space_after=Pt(12)
    pPr=rule._p.get_or_add_pPr(); pbdr=OxmlElement("w:pBdr")
    bottom=OxmlElement("w:bottom"); bottom.set(qn("w:val"),"single"); bottom.set(qn("w:sz"),"24")
    bottom.set(qn("w:space"),"1"); bottom.set(qn("w:color"),GOLD_H); pbdr.append(bottom); pPr.append(pbdr)

    p = doc.add_paragraph(); p.paragraph_format.space_after=Pt(2)
    run(p, "Byju's proposed acquisition of WhiteHat Jr.", size=15, bold=True, color=BLACK)
    p = doc.add_paragraph(); p.paragraph_format.space_after=Pt(14)
    run(p, "Strategic & financial assessment of a US$300 million all-cash transaction", size=11.5, italic=True, color=GREY)

    figure("fig00_kpi_strip.png", "Transaction at a glance — headline metrics (see Section 2).", width=CONTENT_W)

    # detail block
    info = [
        ("Target", "WhiteHat Education Technology Pvt. Ltd. (\u201cWhiteHat Jr.\u201d)"),
        ("Acquirer", "Think & Learn Pvt. Ltd. (\u201cByju\u2019s\u201d)"),
        ("Transaction", "100% acquisition, all-cash, ~US$300m (~Rs 2,246 crore)"),
        ("Transaction date", "Announced 5 August 2020"),
        ("Report date", "Prepared as of the transaction period (August 2020 context)"),
        ("Prepared by", "[Analyst Name] — M&A Advisory / Corporate Development"),
        ("Reviewed by", "[VP] / [MD] — [Sector / Coverage Team]"),
        ("Classification", "Strictly Private & Confidential"),
    ]
    t = doc.add_table(rows=0, cols=2); t.alignment=WD_TABLE_ALIGNMENT.LEFT; thin_borders(t, color="D0D7E5", sz=4)
    for k,v in info:
        cells=t.add_row().cells
        cell_bg(cells[0], NAVY_H); set_cell_margins(cells[0]); set_cell_margins(cells[1])
        cells[0].width=Inches(1.9); cells[1].width=Inches(4.8)
        run(cells[0].paragraphs[0], k, size=9.5, bold=True, color=WHITE)
        run(cells[1].paragraphs[0], v, size=9.5, color=BLACK)
    doc.add_paragraph()
    p = doc.add_paragraph(); p.paragraph_format.space_before=Pt(4)
    run(p, "This document is an illustrative banker work-product prepared for analytical and educational purposes. "
           "WhiteHat Jr. was a private company; figures combine verified facts (sourced) with clearly-labelled, "
           "evidence-based estimates. It is not investment advice, not a fairness opinion, and not a solicitation. "
           "All third-party marks belong to their respective owners.", size=8, italic=True, color=LGREY)

# =====================================================================
# TABLE OF CONTENTS (static)
# =====================================================================
def build_toc():
    doc.add_page_break()
    p=doc.add_paragraph(); run(p,"Contents", size=20, bold=True, color=NAVY)
    rule=doc.add_paragraph(); pPr=rule._p.get_or_add_pPr(); pbdr=OxmlElement("w:pBdr")
    b=OxmlElement("w:bottom"); b.set(qn("w:val"),"single"); b.set(qn("w:sz"),"18"); b.set(qn("w:space"),"1"); b.set(qn("w:color"),GOLD_H)
    pbdr.append(b); pPr.append(pbdr)
    items=[
        "1   Executive Summary","2   Deal Overview","3   Industry Overview","4   Company Analysis",
        "5   Commercial Due Diligence","6   Strategic Rationale","7   Data Availability Matrix",
        "8   Assumption Book","9   Valuation Analysis","10  Synergy Valuation","11  Returns Analysis",
        "12  Football Field Valuation","13  Risks & Mitigants","14  Investment Committee Recommendation",
        "15  Supporting Excel Workbook","16  Source Repository",
    ]
    for it in items:
        p=doc.add_paragraph(); p.paragraph_format.space_after=Pt(3)
        run(p, it, size=11, color=BLACK)
    note=doc.add_paragraph(); note.paragraph_format.space_before=Pt(8)
    run(note,"Exhibits are numbered as Figures (charts/infographics) and Tables throughout. "
             "All quantitative outputs are produced by the supporting Excel workbook "
             "(Byjus_WhiteHatJr_MA_Model.xlsx) and were independently re-calculated cell-by-cell (3,161 formulas, zero errors).",
        size=8.5, italic=True, color=GREY)

# =====================================================================
# 1. EXECUTIVE SUMMARY
# =====================================================================
def s1_exec():
    section_heading("1", "Executive Summary")
    para("This report assesses whether Byju's acquisition of WhiteHat Jr. for approximately US$300 million in cash "
         "was strategically and financially justified, and whether a professional M&A advisory team would recommend "
         "proceeding at the agreed price. The analysis is research-led: because WhiteHat Jr. was private, we separate "
         "verified facts from evidence-based estimates throughout, and underwrite valuation to recognised, normalised "
         "revenue rather than headline \u201crun-rate\u201d claims.", size=10.5)

    callout("Recommendation — PROCEED (with conditions)",
            ["We would SUPPORT the acquisition at ~US$300m for Byju's as a strategic acquirer. The price is full on a "
             "standalone DCF basis, fair versus forward-revenue trading comparables and precedent transactions, and "
             "value-accretive once revenue cross-sell and marketing-efficiency synergies are captured. It would be "
             "difficult to justify for a financial sponsor underwriting standalone cash flows alone.",
             ("Conditions: ", "revenue-recognition diligence (run-rate vs GAAP), founder/teacher retention with earn-out, "
              "and binding marketing-spend (CAC/LTV) governance.")],
            fill=GREEN_H, bar=GREEN_H, title_color=GREEN)

    subheading("1.1  Why this transaction was pursued")
    bullet("entering the fast-growing kids' coding category in a single move at the peak of COVID-driven demand;", bold_lead="Category & timing — ")
    bullet("WhiteHat provided a true live, 1:1 teaching engine — Byju's FY20 income was ~70% device/content sales, not live tuition;", bold_lead="Capability — ")
    bullet("WhiteHat was already live in the US with UK/Canada/ANZ launches planned, accelerating Byju's global push;", bold_lead="Geography — ")
    bullet("an 11,000-strong (and scaling) teacher supply chain, proprietary curriculum and a recognised consumer brand;", bold_lead="Assets — ")
    bullet("Byju's paid using equity currency the market valued at ~33x revenue to buy growth at ~2x claimed run-rate.", bold_lead="Currency arbitrage — ")

    subheading("1.2  The single most important analytical insight")
    para("The headline \u201cUS$150m revenue run-rate\u201d that framed the deal is a one-month billings figure annualised "
         "(management confirmed the trajectory of $75m \u2192 $150m \u2192 $220m across June\u2013August 2020). WhiteHat's "
         "GAAP-recognised revenue was only ~Rs 16\u201319 crore (~$2.2m) in FY20 and ~Rs 484 crore (~$65m) in FY21 "
         "per MCA filings. The deal is therefore NOT \u201c2x revenue.\u201d", size=10.5)
    figure("fig14_implied_multiples.png",
           "At $300m, the implied multiple is 2.0x the claimed run-rate but ~4.6x FY21A recognised revenue (log scale). "
           "Our valuation underwrites to recognised, normalised revenue.")

    subheading("1.3  Valuation summary")
    figure("fig10_football_field.png",
           "Football field — Enterprise Value by methodology (US$m). The $300m price is full on standalone DCF, "
           "fair on comps/precedents, and attractive on a synergy-adjusted basis.")
    data_table(
        ["Methodology","Low","Mid / Base","High"],
        [["DCF — standalone (Bear\u2192Bull)","~$0 (bear floored)","$265m","$1,779m"],
         ["DCF — WACC/terminal sensitivity","$8m","\u2014","$800m"],
         ["Trading comparables (3.0\u20136.0x NTM rev)","$279m","$418m","$557m"],
         ["Precedent transactions (4.0\u20137.0x NTM rev)","$372m","$511m","$650m"],
         ["Synergy-adjusted (Base + synergy NPV)","$375m","$431m","$486m"],
         ["Blended central value (avg of mid-points)","","~$406m",""],
         ["Purchase price","","$300m",""]],
        caption="Valuation summary (US$m EV). The $300m price sits ~26% below the blended central value.",
        col_widths=[2.9,1.25,1.3,1.25])

    subheading("1.4  Key findings")
    bullet("Synergy NPV \u2248 $221m (net of integration cost; no terminal value). Marketing-efficiency is the largest, most defensible lever.", bold_lead="Synergies — ")
    bullet("Base-case value creation (standalone EV + synergy NPV \u2212 price) \u2248 +$186m.", bold_lead="Value creation — ")
    bullet("Base IRR ~25% (>18% WACC), MOIC ~6.5x; Bull ~40% / ~19x; Bear ~\u22120.4% / ~0.97x (value-destructive).", bold_lead="Returns — ")
    bullet("The deal works in Base/Bull and relies materially on synergy capture; the bear case is a genuine, fundable-loss downside.", bold_lead="Risk — ", color=RED)

    callout("Bottom line",
            "On a standalone basis the price is full-to-rich; on a relative basis it is fair (toward the lower end); on a "
            "strategic/synergy-adjusted basis it is attractive to Byju's specifically. PROCEED, protecting the downside with "
            "retention, earn-out and marketing-spend discipline, and validating revenue quality in diligence.",
            fill=AMBER_H, bar=GOLD_H)


# =====================================================================
# 2. DEAL OVERVIEW
# =====================================================================
def s2_deal():
    section_heading("2", "Deal Overview")
    para("Byju's (Think & Learn Pvt. Ltd.) announced the acquisition of 100% of WhiteHat Jr. on 5 August 2020 in an "
         "all-cash transaction of approximately US$300 million (~Rs 2,220\u20132,246 crore). At the time, WhiteHat Jr. was "
         "only ~18 months old, making it the fastest large exit in Indian start-up history. WhiteHat was advised by "
         "DC Advisory; the founder Karan Bajaj and investors Nexus Venture Partners, Omidyar Network India and Owl "
         "Ventures were the selling shareholders.", size=10.5)

    subheading("2.1  Transaction timeline")
    figure("fig01_timeline.png", "Key events from WhiteHat Jr.'s founding to the post-deal valuation mark-up.")

    subheading("2.2  Deal structure & consideration")
    data_table(
        ["Term","Detail","Classification"],
        [["Acquirer","Think & Learn Pvt. Ltd. (Byju's)","Fact"],
         ["Target","WhiteHat Education Technology Pvt. Ltd.","Fact"],
         ["Headline consideration","~US$300m (~Rs 2,246 crore)","Fact"],
         ["Consideration type","100% all-cash","Fact"],
         ["Stake acquired","100% (full buy-out)","Fact"],
         ["Target advisor","DC Advisory (exclusive financial advisor)","Fact"],
         ["Legal advisors","Shardul Amarchand Mangaldas; Nishith Desai; Vertices; Cooley","Fact"],
         ["Sellers","Karan Bajaj (founder); Nexus, Omidyar, Owl Ventures","Fact"],
         ["Capital raised by target (pre-deal)","~US$11m total (first cheque ~$1.3m)","Fact"],
         ["Net cash / debt at target","~$15m net cash (estimated; EV \u2248 equity)","Estimate"]],
        caption="Deal structure and key terms.", col_widths=[2.0,3.6,1.1])
    source_tag("TechCrunch (05-Aug-2020); Economic Times; Times of India; Forbes India; Moneycontrol; Bar & Bench (12-Aug-2020). See Section 16.")

    subheading("2.3  Key events & context")
    bullet("WhiteHat was reportedly raising a ~$50m primary round at a ~$300m valuation when Byju's pre-empted with a full buy-out \u2014 evidence the $300m figure was market-tested, not arbitrary.", bold_lead="Pre-emption — ")
    bullet("In August 2021, Byju's injected $376m into WhiteHat at a $590m valuation \u2014 marking the asset up ~2x within a year (corroborating, if self-interested).", bold_lead="Post-deal mark — ")
    bullet("Byju's was simultaneously raising large primary rounds (decacorn ~$10.5bn in June 2020; $500m Silver Lake-led round at $10.8bn in September 2020), providing the cash and currency for inorganic growth.", bold_lead="Acquirer firepower — ")

    callout("Implied multiples at the $300m price",
            [("EV / claimed run-rate ($150m): ","2.0x  \u2014  looks cheap, but run-rate = one month's billings annualised."),
             ("EV / FY21A recognised revenue (~$65m): ","4.6x  \u2014  full but defensible for hyper-growth."),
             ("EV / FY20A recognised revenue (~$2.2m): ","~136x  \u2014  meaningless pre-scale (illustrates why run-rate is misleading).")],
            fill=LIGHT_H, bar=GOLD_H)

# =====================================================================
# 3. INDUSTRY OVERVIEW
# =====================================================================
def s3_industry():
    section_heading("3", "Industry Overview")
    para("The transaction sits at the intersection of four overlapping markets: global EdTech, Indian EdTech, online "
         "tutoring, and the nascent kids'-coding category. COVID-19 was the decisive accelerant: school closures from "
         "March 2020 drove a step-change in online-learning adoption, and Indian EdTech attracted record venture funding "
         "(~$2.2bn) in 2020.", size=10.5)

    subheading("3.1  Market sizing & growth")
    figure("fig02_market_sizing.png",
           "India online-education market trajectory (KPMG-Google) and record 2020 Indian EdTech funding. "
           "Market figures are third-party estimates; ranges apply.")
    data_table(
        ["Market / metric","Value","Period","Source"],
        [["India online education market","~$1.96bn (by 2021)","2016\u20132021","KPMG-Google"],
         ["India EdTech VC funding","~$2.2bn (record)","2020","Rest of World"],
         ["India K-12 online (sub-segment)","largest segment","2020","KPMG-Google"],
         ["Kids' coding (new category)","nascent / hyper-growth","2019\u201320","Inc42 / press"],
         ["Global EdTech market","$85\u2013100bn+","2020","Industry reports"],
         ["Online tutoring (global)","$5\u20137bn","2020","Industry reports"]],
        caption="Contemporaneous (2020-vintage) market sizing. Estimates vary by source and methodology.",
        col_widths=[2.7,1.6,1.2,1.2])

    subheading("3.2  Demand drivers & the COVID shift")
    bullet("School closures (from March 2020) forced rapid adoption of online learning across India.", bold_lead="COVID — ")
    bullet("Cultural propensity for supplementary 'after-school' tuition and rising middle-class education spend.", bold_lead="Structural demand — ")
    bullet("Cheap data and smartphone penetration (the 'Jio effect') expanded the addressable online audience.", bold_lead="Connectivity — ")
    bullet("NEP 2020 emphasised coding / computational thinking and digital skills in schools.", bold_lead="Policy — ")
    bullet("International markets (US/UK/Canada/ANZ) offer multiples of Indian ARPU on the same product.", bold_lead="Global TAM — ")

    subheading("3.3  Competitive landscape")
    figure("fig03_competitive_matrix.png",
           "Competitive positioning (2020): scale/capital vs live 1:1 teaching intensity. WhiteHat owned the kids' "
           "live-coding quadrant that Byju's lacked. Bubble size \u2248 relative scale (illustrative).")
    data_table(
        ["Player","Focus","Positioning vs WhiteHat Jr."],
        [["WhiteHat Jr.","Kids coding, live 1:1","Target \u2014 category leader by scale & marketing spend"],
         ["BYJU'S (acquirer)","K-12 app + content/devices","Lacked live 1:1 coding pre-deal"],
         ["Camp K12","Kids coding","Earlier mover; smaller scale"],
         ["Codingal / Coding Ninjas Jr","Kids coding","Emerging challengers"],
         ["Vedantu / Unacademy","Live tutoring (K-12 / test prep)","Adjacent live-class infra, not coding-first"],
         ["Cuemath","Math (franchise + online)","Adjacent subject; similar 1:1 model"],
         ["Tynker / Code.org (US)","Kids coding","Self-paced curriculum; not live 1:1 paid"]],
        caption="Selected competitors in kids' coding and online tutoring (2020).", col_widths=[1.9,2.1,2.7])

    subheading("3.4  Implications for the model")
    bullet("A large, fast-growing TAM supports high near-term growth but mandates strong deceleration in the forecast.")
    bullet("A new, marketing-driven category implies elevated CAC and churn risk \u2014 S&M starts very high and fades with brand/scale.")
    bullet("Terminal growth is set at 5.5% (base), well below near-term growth, consistent with a maturing single segment.")

# =====================================================================
# 4. COMPANY ANALYSIS
# =====================================================================
def s4_company():
    section_heading("4", "Company Analysis")

    subheading("4.1  WhiteHat Jr. (Target)")
    para("Founded in 2018/early-2019 in Mumbai by Karan Bajaj (former South Asia head at Discovery), WhiteHat Jr. "
         "delivered live, one-to-one online coding classes for children aged 6\u201318 (later adding math and music). Its "
         "distinctive model combined a proprietary, product-creation curriculum with a women-only teacher workforce in "
         "India, delivered via a purpose-built live-class platform.", size=10.5)
    data_table(
        ["Metric","Value","Classification"],
        [["Founded / founder","2018\u2013early 2019 / Karan Bajaj","Fact"],
         ["Product","Live 1:1 coding for kids 6\u201318","Fact"],
         ["Registered students (Jun-2020)","~700,000","Fact"],
         ["Paid students (Dec-2020)","~150,000","Fact"],
         ["Teachers","~11,000 (adding ~220/day)","Fact"],
         ["Classes/day (Dec-2020)","~40,000","Fact"],
         ["Claimed run-rate (Jun\u2192Aug 2020)","$75m \u2192 $150m \u2192 $220m","Fact"],
         ["Recognised revenue FY20","~Rs 16\u201319 cr (~$2.2m)","Fact"],
         ["Recognised revenue FY21","Rs 484 cr (~$65m), 25x YoY","Fact"],
         ["FY21 geography mix","India 46.7% / US 40.8%","Fact"],
         ["Capital raised","~$11m (Nexus, Omidyar, Owl)","Fact"],
         ["Implied recognised ARPU (FY21)","~$360 / student / yr","Estimate"]],
        caption="WhiteHat Jr. profile and key metrics.", col_widths=[2.7,2.9,1.1])
    source_tag("YourStory; BW People; Entrackr (MCA filings, Mar-2021 & Apr-2022); Siasat; Exchange4media; Scroll.in.")

    subheading("4.2  WhiteHat Jr. business model & revenue drivers")
    bullet("Revenue is driven by Paid Students \u00d7 ARPU. Course packages (tiered beginner\u2192professional) are billed upfront and recognised over delivery \u2014 the source of the run-rate vs recognised-revenue gap.", bold_lead="Driver — ")
    bullet("Growth was overwhelmingly marketing-led: in FY21 the company spent Rs 2,175 crore to earn Rs 484 crore, posting a Rs 1,690 crore loss.", bold_lead="Economics — ", color=RED)
    bullet("Teacher supply (women-only, work-from-home) was a scalable, lower-cost delivery model and an ESG-positive narrative.", bold_lead="Supply — ")

    subheading("4.3  Byju's (Acquirer)")
    para("Founded in 2011 by Byju Raveendran and Divya Gokulnath, Byju's was India's most valuable start-up in 2020. "
         "Its FY20 consolidated revenue was Rs 2,380.7 crore (~$318m, +82% YoY), but ~70% of income came from devices, "
         "tablets/SD cards and reference books rather than live tuition \u2014 precisely the capability gap WhiteHat filled.", size=10.5)
    data_table(
        ["Metric","Value","Classification"],
        [["Founded / founders","2011 / Raveendran & Gokulnath","Fact"],
         ["FY20 revenue","Rs 2,380.7 cr (~$318m, +82%)","Fact"],
         ["FY20 income mix","Devices Rs1,675cr; books Rs561cr; tuition Rs144cr","Fact"],
         ["FY20 result","Consolidated loss Rs 262 cr","Fact"],
         ["Valuation 2020","~$10.5bn (Jun) \u2192 $10.8bn (Sep)","Fact"],
         ["Implied own multiple","~33x revenue","Estimate"],
         ["Key investors","Tencent, Naspers/Prosus, General Atlantic, Tiger Global, Silver Lake, Owl, DST","Fact"],
         ["M&A track record","Osmo ($120m, 2019); later Aakash, Great Learning, Epic, Toppr","Fact"]],
        caption="Byju's profile and strategic posture (2020).", col_widths=[2.3,3.3,1.1])
    source_tag("Financial Express / DazeInfo (FY20 financials); Forbes; LiveMint; GlobalVenturing; Wikipedia.")

    subheading("4.4  Competitive positioning & growth strategy")
    bullet("Byju's = scaled distribution + brand + capital; WhiteHat = live 1:1 teaching engine + coding category + US traction.", bold_lead="Complementarity — ")
    bullet("The combination created a full-stack K-12 offering (self-paced + live), later branded 'BYJU'S FutureSchool'.", bold_lead="Product — ")
    bullet("Inorganic growth was Byju's playbook \u2014 WhiteHat followed Osmo and preceded a string of larger deals.", bold_lead="Strategy — ")


# =====================================================================
# 5. COMMERCIAL DUE DILIGENCE
# =====================================================================
def s5_cdd():
    section_heading("5", "Commercial Due Diligence")
    para("This section assesses market attractiveness, growth potential, customer economics, competitive advantage and "
         "scalability \u2014 the commercial lens a consulting CDD team would apply to validate (or challenge) the investment "
         "thesis.", size=10.5)

    subheading("5.1  Market attractiveness & growth potential")
    bullet("Large, structurally growing TAM (India online education to ~$1.96bn by 2021; record 2020 funding) with a global extension into higher-ARPU markets.", bold_lead="Attractive — ")
    bullet("COVID created a demand spike that may partially normalise; the forecast must decelerate sharply from triple-digit growth.", bold_lead="Caveat — ", color=RED)

    subheading("5.2  Customer economics (unit economics)")
    data_table(
        ["Metric (per paid student, illustrative)","Value","Comment"],
        [["Recognised ARPU (yr 1)","~$360","Rs 484cr / ~180k students / FX"],
         ["Gross profit @ ~50% GM","~$180","After teacher/delivery cost"],
         ["Implied CAC (FY21 blitz)","~$540","S&M ~150% of revenue \u2014 unsustainable"],
         ["CAC at maturity (target)","~$90","S&M normalises to ~25%"],
         ["Illustrative 3-yr LTV","~$450","50% GM, light churn"],
         ["LTV / CAC at maturity",">1.0x","Only works after CAC normalises"]],
        caption="Illustrative unit economics. The model only works once customer-acquisition cost normalises.",
        col_widths=[3.3,1.2,2.2])

    subheading("5.3  Path to profitability")
    figure("fig05_margin_path.png",
           "Base-case margin path. EBITDA margin improves from \u2212147% (FY21, marketing blitz) to +25% (FY30) as S&M "
           "normalises toward mature EdTech norms.")

    subheading("5.4  Competitive advantage & scalability")
    bullet("Brand, proprietary curriculum and a large, trained, low-cost (women-only, WFH) teacher supply chain.", bold_lead="Moats — ")
    bullet("Asset-light platform; upfront package billing funds working capital (deferred revenue is a cash source).", bold_lead="Scalability — ")
    bullet("High dependence on paid marketing; thin near-term gross margins; key-person and brand-reputation risk.", bold_lead="Vulnerabilities — ", color=RED)

    callout("CDD verdict",
            "An attractive, scalable category exposure with a genuine capability (live 1:1 teaching) and brand \u2014 but the "
            "near-term economics are marketing-funded and unproven at scale. The commercial case depends on (a) durability "
            "of demand post-COVID and (b) a credible path to CAC discipline. Both are addressable by a disciplined owner.",
            fill=LIGHT_H, bar=GOLD_H)

# =====================================================================
# 6. STRATEGIC RATIONALE
# =====================================================================
def s6_strategic():
    section_heading("6", "Strategic Rationale")
    para("The strategic logic for Byju's is unusually strong and spans five reinforcing dimensions \u2014 product, customer, "
         "geographic, technology and brand. These are the same dimensions through which synergies are quantified in "
         "Section 10.", size=10.5)
    figure("fig07_synergy_wheel.png",
           "Strategic value 'wheel' \u2014 synergy NPV by source (US$m). Marketing-efficiency and revenue cross-sell dominate.")

    minihead("Product synergies")
    bullet("Adds a live, 1:1 teaching engine to Byju's largely self-paced app \u2014 enabling a full-stack K-12 product (later 'FutureSchool').")
    minihead("Customer synergies")
    bullet("Cross-sell coding to Byju's ~3.5m paid base; upsell multi-subject packages; share retention and lifecycle data across brands.")
    minihead("Geographic synergies")
    bullet("Use Byju's capital and operations to accelerate WhiteHat's US/UK/Canada/ANZ expansion at higher ARPU.")
    minihead("Technology synergies")
    bullet("Consolidate live-class infrastructure, content tooling and data platforms; one engineering stack across products.")
    minihead("Brand synergies")
    bullet("Leverage Byju's brand and the cheapest distribution funnel in Indian EdTech to lower WhiteHat's CAC \u2014 the single largest value lever.")

    callout("Why this is a strategic, not a financial, deal",
            "A financial sponsor would discount standalone cash flows and balk at the price. Byju's, by contrast, captures "
            "cross-sell and CAC synergies unavailable to others and pays in equity the market values at ~33x revenue. The "
            "strategic and currency advantages are precisely what make $300m defensible for this specific acquirer.",
            fill=AMBER_H, bar=GOLD_H)

# =====================================================================
# 7. DATA AVAILABILITY MATRIX
# =====================================================================
def s7_dam():
    section_heading("7", "Data Availability Matrix")
    para("Because WhiteHat Jr. was private, governing the boundary between fact and estimate is essential to credibility. "
         "Every required model input is classified Available / Partial / Unavailable, with source, confidence and the "
         "estimation methodology where applicable. The principle enforced throughout: no unsupported number enters the model.",
         size=10.5)
    figure("fig12_data_availability.png",
           "Data availability heat map for 15 key inputs (green = available/reported; amber = partial; red = estimated).")
    data_table(
        ["Data point","Status","Confidence","Modeling usage / methodology"],
        [["Purchase price; structure; stake","Available","High","Used directly (reported)"],
         ["Registered & paid students; teachers","Available","High","Anchor the operating-driver build"],
         ["Recognised revenue FY20 / FY21 (MCA)","Available","High","FY21A anchors FY2021E base case"],
         ["Claimed run-rate ($150m)","Available","High","NOT used as GAAP revenue (billings)"],
         ["Byju's FY20 financials & valuation","Available","High","Synergy base; 'own multiple' context"],
         ["Paid students at deal date","Partial","Medium","Interpolated (~150\u2013180k) from Jun/Dec data"],
         ["Blended ARPU","Partial","Medium","Rs 484cr / ~180k students; pkg cross-check"],
         ["S&M % of revenue","Partial","Medium","Reverse-engineered from FY21 cost; tapered"],
         ["Gross margin; G&A/Tech %","Unavailable","Low","Tutoring comps; scale-curve benchmarks"],
         ["WACC; terminal growth; exit multiple","Unavailable","Medium","CAPM build; macro; comp trading range"],
         ["D&A %, Capex %, NWC %","Unavailable","Low","Asset-light norms; deferred-rev logic"]],
        caption="Data Availability Matrix (summary). The full 26-row matrix is in the supporting workbook (tab 04).",
        col_widths=[2.5,1.0,1.0,2.2])

    callout("Source discipline",
            [("Reliability ranking: ","regulatory/company filings (MCA, IR releases, SEC) > reputable financial press "
              "(TechCrunch, ET, Forbes, LiveMint, Entrackr) > secondary aggregators."),
             ("Conflicts: ","where sources disagree (e.g., Rs 2,220 vs 2,246 crore; founding 2018 vs early-2019), we show "
              "the range; such differences are immaterial to valuation. MCA filings override press 'run-rate' claims for GAAP analysis.")],
            fill=LIGHT_H, bar=GOLD_H)

# =====================================================================
# 8. ASSUMPTION BOOK
# =====================================================================
def s8_assumptions():
    section_heading("8", "Assumption Book")
    para("Every driver is justified and tagged by type: fact-based, industry-derived, management-style, or model assumption. "
         "Revenue is built from operating drivers (Students \u00d7 ARPU), not a growth-rate plug. The full assumption book with "
         "Bear/Base/Bull scenarios is the control panel of the supporting workbook (tab 10).", size=10.5)

    subheading("8.1  Revenue is built from operating drivers")
    figure("fig04_revenue_build.png",
           "Base-case revenue build: Students \u00d7 ARPU. FY2021E (~$65m) is deliberately anchored to the FY2021 actual "
           "(Rs 484 crore) for credibility.")
    para("Revenue = Average active paid students ('000) \u00d7 Blended recognised ARPU (US$/yr). FY2021E base revenue "
         "= ~180k \u00d7 ~$360 \u2248 $65m, matching the FY2021 actual \u2014 the model's single most important calibration check "
         "(an explicit audit cell returns 'OK').", size=10.5)

    subheading("8.2  Driver assumptions (Base case) and justification")
    data_table(
        ["Driver","FY21 \u2192 FY30 (Base)","Type","Basis / justification"],
        [["Avg paid students ('000)","180 \u2192 1,170","Mgmt/Industry","Deal-date ~150\u2013180k; decelerating to global scale"],
         ["Blended ARPU (US$/yr)","$360 \u2192 $558","Industry","FY21 anchored; +~5%/yr (intl mix + price)"],
         ["Gross margin","48% \u2192 62%","Industry","Tutoring comps 50\u201365%; utilisation gains"],
         ["S&M % of revenue","150% \u2192 21%","Mgmt/Industry","Starts at FY21 blitz; fades to EdTech norms"],
         ["G&A + Tech % of revenue","45% \u2192 16%","Industry","Operating-leverage scale curve"],
         ["EBITDA margin (= GM\u2212S&M\u2212G&A)","\u2212147% \u2192 +25%","Model","Deep early loss; path to profitability"],
         ["WACC","18% (base)","Model","CAPM: Rf 5.9% + \u03b21.3\u00d7ERP 7% + 3% size/stage"],
         ["Terminal growth (g)","5.5% (base)","Model","Below India LT nominal GDP; single segment"],
         ["Exit EV/EBITDA","14x (base)","Industry","Mature profitable EdTech trading range"],
         ["Tax rate","25.17%","Fact","India concessional CIT; NOL-shielded"],
         ["NWC % of revenue","\u221210% (source)","Model","Upfront package billing = deferred-rev cash source"]],
        caption="Base-case driver assumptions with justification. Bear/Bull cases sensitise each driver in the workbook.",
        col_widths=[1.9,1.5,1.1,2.2])

    callout("Reconciliation to actuals",
            "Base FY21 EBITDA margin (\u2212147%) is intentionally less severe than the actual FY21 loss (Rs 1,690 crore) \u2014 "
            "the base case assumes a rational owner moderates the marketing blitz post-acquisition. The Bear case keeps S&M "
            "elevated and profitability distant, approximating the realised burn and producing a (correctly) value-destructive outcome.",
            fill=LIGHT_H, bar=GOLD_H)


# =====================================================================
# 9. VALUATION ANALYSIS
# =====================================================================
def s9_valuation():
    section_heading("9", "Valuation Analysis")
    para("We triangulate value using three methodologies \u2014 discounted cash flow (DCF), public trading comparables and "
         "precedent transactions. Each is presented with its inputs, key drivers, results, strengths and limitations. All "
         "outputs are produced live by the supporting workbook.", size=10.5)

    subheading("9.1  Discounted Cash Flow (DCF)")
    minihead("Methodology & inputs")
    bullet("Unlevered FCF = EBIT \u2212 cash tax (NOL-shielded) + D&A \u2212 Capex \u2212 increase in NWC; 10-year explicit window (FY2021E\u2013FY2030E), mid-year convention.")
    bullet("Two terminal methods are computed and blended: Gordon-growth perpetuity and exit EV/EBITDA.")
    bullet("Base WACC 18% (CAPM), terminal growth 5.5%, exit 14x.")
    minihead("Results")
    figure("fig06_dcf_scenarios.png",
           "Standalone DCF Enterprise Value by scenario (US$m). Bear is value-destructive; the price sits above the Base "
           "blended midpoint of ~$265m.")
    data_table(
        ["Scenario","EV \u2014 perpetuity","EV \u2014 exit multiple","EV \u2014 blended"],
        [["Bear","($288m)","($277m)","($283m) \u2192 floored to $0"],
         ["Base","$130m","$400m","$265m"],
         ["Bull","$1,377m","$2,180m","$1,779m"]],
        caption="DCF results by scenario (US$m EV).", col_widths=[1.5,1.8,1.8,1.6])
    minihead("Sensitivity")
    figure("fig13_sensitivity.png",
           "EV sensitivity (base operating case): WACC \u00d7 terminal growth (perpetuity) and WACC \u00d7 exit multiple. The DCF "
           "range of ~$8m\u2013$800m reflects how much value sits in the terminal year.")
    minihead("Strengths & limitations")
    bullet("intrinsic, driver-based, scenario-flexible; anchored to FY21 actuals.", bold_lead="Strengths — ")
    bullet("highly sensitive to terminal assumptions for a hyper-growth, early-loss asset \u2014 hence triangulation with comps/precedents/synergies.", bold_lead="Limitations — ", color=RED)

    subheading("9.2  Public Trading Comparables")
    figure("fig15_comps.png",
           "Contemporaneous (CY/FY2020) EdTech peers by EV/Revenue. Labels in-bar = revenue growth. We apply a discounted "
           "3.0\u20136.0x to WhiteHat's forward revenue.")
    data_table(
        ["Company","Rev $m","Growth","EBITDA %","EV/Rev","Why included"],
        [["Chegg","644","57%","31%","16.3x","D2C US EdTech; hyper-growth"],
         ["2U","775","35%","~0%","4.1x","OPM + bootcamps (owns Trilogy)"],
         ["New Oriental","3,579","16%","13%","6.7x","Scaled, profitable tutoring"],
         ["TAL Education","3,273","28%","4%","12.2x","K-12 tutoring leader"],
         ["GSX / Gaotu","1,050","236%","5%","17.1x","Online live; hyper-growth"],
         ["Stride / K12","1,041","2.5%","9%","1.3x","Low-growth floor"],
         ["Pluralsight","387","22%","~0%","9.0x","Dec-20 take-private"]],
        caption="Public trading comparables (CY/FY2020). EV figures are contemporaneous estimates; financials from company filings.",
        col_widths=[1.6,0.9,0.9,1.0,0.9,1.4])
    para("NTM revenue basis (average FY21E + FY22E) = $92.9m. Implied EV = $279m / $418m / $557m (low/mid/high at "
         "3.0/4.5/6.0x). The $300m price sits at the lower end of comp-implied fair value.", size=10.5)

    subheading("9.3  Precedent Transactions")
    data_table(
        ["Acquirer","Target","Date","EV $m","Tgt Rev","EV/Rev","Note"],
        [["LinkedIn","Lynda.com","Apr-15","1,500","150","~10x","Skills library"],
         ["2U","Trilogy Education","Apr-19","750","120","~6x","University coding bootcamps"],
         ["Byju's","Osmo","Jan-19","120","25","~5x","US beachhead"],
         ["K12/Stride","Galvanize","Jan-20","165","85","~2x","Adult coding bootcamps"],
         ["Chegg","Thinkful","Sep-19","80","20","~4x","Coding/skills bootcamp"],
         ["Chegg","Mathway","Jun-20","100","15","~7x","Math app"],
         ["Vista","Pluralsight","Dec-20","3,500","387","~9x","Tech-skills take-private"]],
        caption="Precedent EdTech / online-learning transactions (\u2264 2020). Target revenue partly estimated where private.",
        col_widths=[1.2,1.5,0.8,0.8,0.8,0.8,1.4])
    para("Applying a (slightly haircut) 4.0\u20137.0x to NTM revenue ($92.9m) \u2192 implied EV $372m / $511m / $650m. On the "
         "$150m claimed run-rate, the $300m price equals just 2.0x \u2014 far below precedent EV/Rev medians on quality revenue, "
         "quantifying the market's discount for run-rate vs recognised revenue.", size=10.5)

# =====================================================================
# 10. SYNERGY VALUATION
# =====================================================================
def s10_synergy():
    section_heading("10", "Synergy Valuation")
    para("Synergies are quantified on an EBITDA basis with explicit capture rates, ramp schedules and one-time realisation "
         "costs, discounted at the model WACC, with no terminal value (deliberately conservative). They separate into "
         "revenue and cost synergies.", size=10.5)
    figure("fig08_synergy_waterfall.png",
           "Synergy NPV waterfall (US$m, discounted at 18%). Net NPV \u2248 $221m; marketing-efficiency is the largest, "
           "most defensible lever.")

    subheading("10.1  Revenue synergies")
    bullet("Byju's ~3.5m paid base \u00d7 capture ramping 0.2%\u21922.2% \u00d7 ~$400 ARPU \u00d7 45% contribution margin.", bold_lead="Coding cross-sell — ")
    bullet("Faster US/UK/ANZ ramp using Byju's capital and operations; incremental EBITDA $0 \u2192 $30m.", bold_lead="Geographic acceleration — ")

    subheading("10.2  Cost synergies")
    bullet("capture 5%\u219212% of WhiteHat S&M via Byju's funnel/brand \u2014 the largest, most defensible lever (CAC was WhiteHat's core weakness).", bold_lead="Marketing efficiency — ")
    bullet("shared infrastructure / single tech stack: $0 \u2192 $16m.", bold_lead="Technology — ")
    bullet("finance, HR, legal, real-estate consolidation: $0 \u2192 $12m.", bold_lead="Shared services — ")
    bullet("integration, retention and rebranding: \u2212$25m, \u2212$15m, \u2212$8m, \u2212$4m (front-loaded).", bold_lead="Realisation cost — ", color=RED)

    subheading("10.3  Result")
    data_table(
        ["Metric","Value"],
        [["NPV of net synergies (explicit 10y, no TV)","~$221m"],
         ["Peak annual run-rate synergy (FY30)","~$100m+"],
         ["Maximum consideration justified (Base EV + synergy NPV)","~$486m"],
         ["Headroom vs $300m price","~$186m"]],
        caption="Synergy valuation summary (US$m).", col_widths=[4.5,2.0])

# =====================================================================
# 11. RETURNS ANALYSIS
# =====================================================================
def s11_returns():
    section_heading("11", "Returns Analysis")
    para("From Byju's perspective as acquirer: entry at $300m; annual cash flows = standalone UFCF + net synergy; FY30 "
         "includes an exit value (exit EV/EBITDA \u00d7 FY30 EBITDA). MOIC = value returned \u00f7 capital invested (price + funded "
         "interim losses); IRR over the full cash-flow stream.", size=10.5)
    figure("fig09_returns.png",
           "IRR and MOIC by scenario. Base IRR (~25%) clears the 18% WACC; Bear is value-destructive (MOIC < 1.0x).")
    data_table(
        ["Scenario","IRR","MOIC","Value created (EV + synergy \u2212 price)"],
        [["Bear","~\u22120.4%","~0.97x","\u2212$361m (value destruction)"],
         ["Base","~24.7%","~6.5x","+$186m"],
         ["Bull","~40%","~19x","+$1,700m"]],
        caption="Returns by scenario. The deal is robust in Base/Bull and relies materially on synergy capture.",
        col_widths=[1.4,1.2,1.2,2.9])

    subheading("11.1  Purchase-price & exit-multiple sensitivity")
    bullet("Higher purchase prices compress IRR/MOIC roughly linearly; at the agreed $300m the Base IRR comfortably exceeds the hurdle.", bold_lead="Purchase price — ")
    bullet("Exit EV/EBITDA is the dominant terminal lever (see Figure for WACC \u00d7 exit grid in Section 9); a 10x\u201318x range materially widens the outcome band.", bold_lead="Exit multiple — ")
    bullet("Bear / Base / Bull operating scenarios are toggled live in the workbook (tab 10, cell C6).", bold_lead="Scenarios — ")

    callout("Returns verdict",
            "Value-accretive in Base (IRR ~25% > 18% WACC) and Bull, but only because synergies are captured. The Bear case "
            "is a real, fundable-loss downside in which the standalone business destroys value \u2014 underscoring the importance "
            "of the diligence conditions in Section 14.",
            fill=LIGHT_H, bar=GOLD_H)

# =====================================================================
# 12. FOOTBALL FIELD VALUATION
# =====================================================================
def s12_football():
    section_heading("12", "Football Field Valuation")
    para("The football field consolidates all methodologies onto a single Enterprise Value scale and positions the $300m "
         "price against each range.", size=10.5)
    figure("fig10_football_field.png",
           "Football field \u2014 Enterprise Value by methodology (US$m), with the $300m purchase-price line.")
    data_table(
        ["Methodology","Low","Mid","High","Price vs range"],
        [["DCF \u2014 standalone (Bear\u2192Bull)","~$0","$265m","$1,779m","Above Base mid (full)"],
         ["DCF \u2014 WACC/terminal sensitivity","$8m","$404m","$800m","Within range"],
         ["Trading comparables","$279m","$418m","$557m","Lower end (fair)"],
         ["Precedent transactions","$372m","$511m","$650m","Below range (cheap)"],
         ["Synergy-adjusted","$375m","$431m","$486m","Below range (attractive)"]],
        caption="Football-field ranges and where the $300m price falls.", col_widths=[2.6,1.0,1.0,1.0,1.5])
    callout("Verdict — fairly valued, tilting to attractive (for a strategic)",
            [("vs blended central value (~$406m): ","price is ~26% below \u2014 fair-to-undervalued on the cross-method central tendency."),
             ("vs standalone DCF (Base): ","above the blended midpoint \u2014 full/rich intrinsically."),
             ("vs comps & precedents: ","within/below the implied ranges \u2014 fair to cheap."),
             ("vs synergy-adjusted value: ","below \u2014 attractive to a strategic acquirer.")],
            fill=GREEN_H, bar=GREEN_H, title_color=GREEN)

# =====================================================================
# 13. RISKS & MITIGANTS
# =====================================================================
def s13_risks():
    section_heading("13", "Risks & Mitigants")
    para("We map risks by likelihood and impact, then pair each material risk with a concrete mitigant. The colour coding "
         "(red = critical/diligence-gating; amber = material; green = monitor) drives the conditions in Section 14.", size=10.5)
    figure("fig11_risk_heatmap.png",
           "Risk heat map (likelihood \u00d7 impact). Revenue-quality and CAC/cash-burn are the critical, diligence-gating risks.")
    data_table(
        ["Risk","Category","Severity","Mitigant"],
        [["Run-rate vs recognised revenue; deferred-rev / refund exposure","Strategic / Financial","Critical","Revenue-recognition & refund diligence; underwrite to GAAP"],
         ["Unsustainable CAC / cash burn","Operational / Financial","Critical","Binding CAC & LTV/CAC covenants; marketing governance"],
         ["Post-COVID normalisation of new-student adds","Market","Material","Cohort/retention analysis; conservative deceleration"],
         ["Key-person & brand reputation (advertising controversy)","Execution","Material","Founder earn-out & retention; brand/compliance review"],
         ["Teacher-quality scaling","Operational","Material","Training, QA and NPS KPIs tied to earn-out"],
         ["Integration execution","Execution","Material","Clear 100-day plan; synergy owner & tracking"],
         ["Regulatory (advertising / edtech)","Regulatory","Monitor","Compliance function; advertising-standards adherence"],
         ["FX / international expansion","Market","Monitor","Phased rollout; natural hedges via local pricing"]],
        caption="Risk register with mitigants. Critical risks are diligence-gating conditions to closing.",
        col_widths=[2.6,1.3,0.9,2.0])


# =====================================================================
# 14. INVESTMENT COMMITTEE RECOMMENDATION
# =====================================================================
def s14_ic():
    section_heading("14", "Investment Committee Recommendation")
    callout("RECOMMENDATION: PROCEED with the acquisition of 100% of WhiteHat Jr. at ~US$300m, all-cash \u2014 subject to conditions.",
            "The price is defensible for Byju's specifically: full intrinsically, fair relatively, and attractive on a "
            "synergy-adjusted basis. Approval is conditioned on the diligence and structuring items below.",
            fill=GREEN_H, bar=GREEN_H, title_color=GREEN)

    subheading("14.1  Investment thesis")
    para("Byju's acquires, in one move, the kids'-coding category, a true live 1:1 teaching engine it lacked, a US "
         "beachhead, and an 11,000-teacher supply chain \u2014 financed with equity currency the market values at ~33x revenue. "
         "Forward-revenue comparables and precedent transactions bracket the price; synergy capture (especially "
         "marketing-efficiency) makes the deal value-accretive (Base IRR ~25%, value created ~$186m).", size=10.5)

    subheading("14.2  Key positives")
    bullet("Strategic fit is exceptional; the deal is the template for 'BYJU'S FutureSchool'.")
    bullet("Fair-to-cheap on forward-revenue comps and precedents; ~26% below blended central value.")
    bullet("Synergy NPV ~$221m; maximum justified consideration ~$486m \u2014 ~$186m of headroom over price.")
    bullet("Defensive pre-emption of a rival scaling the category; a willing seller raising primary capital.")

    subheading("14.3  Key risks")
    bullet("Revenue quality: $150m 'run-rate' is billings annualised; GAAP FY20 was ~$2m.", bold_lead="", color=RED)
    bullet("Marketing-funded growth and cash burn (FY21 loss Rs 1,690 crore).", color=RED)
    bullet("Post-COVID demand normalisation; key-person/brand risk; teacher-quality scaling.", color=RED)
    bullet("Bear case is genuinely value-destructive (IRR ~\u22120.4%, MOIC ~0.97x).", color=RED)

    subheading("14.4  Conditions / structuring (binding)")
    bullet("bridge the run-rate to GAAP; quantify refund/cancellation exposure.", bold_lead="1) Revenue-recognition & deferred-revenue diligence — ")
    bullet("tie consideration/earn-out to recognised-revenue and retention KPIs (not billings).", bold_lead="2) Founder & key-teacher retention — ")
    bullet("CAC and LTV/CAC covenants to curb the cash burn.", bold_lead="3) Marketing-spend governance — ")
    bullet("validate the ARPU and terminal-value assumptions.", bold_lead="4) Cohort / churn analysis — ")
    bullet("100-day plan with a named synergy owner to realise the marketing-efficiency lever.", bold_lead="5) Integration plan — ")

    subheading("14.5  Valuation conclusion & transaction recommendation")
    para("At ~$300m the transaction is supportable for Byju's as a strategic acquirer \u2014 full intrinsically, fair "
         "relatively, attractive strategically. A financial sponsor underwriting only standalone cash flows would struggle "
         "to justify the price. We recommend the Committee approve the transaction at ~$300m, subject to the conditions in "
         "\u00a714.4, with the principal value-at-risk being the validation of revenue quality and the imposition of "
         "marketing-spend discipline.", size=10.5)

    callout("Post-script (for context, not part of the August-2020 decision)",
            "Byju's subsequently marked WhiteHat to $590m (Aug-2021). WhiteHat's FY21 loss of Rs 1,690 crore later "
            "validated the report's central concern: the economics only work with CAC discipline. The conditions above are "
            "precisely the controls that, if enforced, would have protected the downside.",
            fill=LIGHT_H, bar=GOLD_H)

# =====================================================================
# 15. SUPPORTING EXCEL WORKBOOK
# =====================================================================
def s15_excel():
    section_heading("15", "Supporting Excel Workbook")
    para("All quantitative outputs in this report are produced by the live model Byjus_WhiteHatJr_MA_Model.xlsx "
         "(20 institutional tabs plus a hidden 3-scenario calculation engine). The model was independently re-calculated "
         "cell-by-cell (3,161 formulas, zero errors). Switching the scenario selector (tab 10, cell C6: 1=Bear, 2=Base, "
         "3=Bull) flips the entire workbook.", size=10.5)
    data_table(
        ["Tab","Purpose","Key outputs"],
        [["01 Cover / 02 Snapshot","Deal terms & implied multiples","EV; EV/run-rate; EV/FY21A; EV/FY22E"],
         ["03 Research DB / 04 DAM","Sourced evidence; data availability","Fact/Estimate/Judgement; availability counts"],
         ["05 Industry / 06 Profiles","Market & company context","TAM, landscape, profiles"],
         ["07 Historical financials","WhiteHat MCA actuals","FY20/FY21 recognised revenue (anchor)"],
         ["08 Operating drivers","Students & ARPU derivation","Funnel, conversion, ARPU, unit economics"],
         ["09 Revenue build","Students \u00d7 ARPU by geography","Revenue, growth, India/Intl split"],
         ["10 DCF assumptions","Assumption book + scenario engine","ACTIVE driver set (CHOOSE selector)"],
         ["11 DCF model","Unlevered FCF DCF","EV (perp/exit/blended), equity, multiples"],
         ["12 Public comparables","Trading comps (CY/FY2020)","EV/Rev, EV/EBITDA; implied EV"],
         ["13 Precedent transactions","Deal comps (\u22642020)","EV/Rev; implied EV"],
         ["14 Synergy model","Revenue + cost synergies","Annual/cumulative synergy; NPV ~$221m"],
         ["15 Returns analysis","IRR / MOIC / value creation","Bear/Base/Bull returns"],
         ["16 Sensitivity tables","Live EV grids","WACC \u00d7 g; WACC \u00d7 exit; DCF range"],
         ["17 Football field","Cross-method chart + verdict","Floating-bar chart; auto verdict"],
         ["18 Valuation summary","Consolidation & conclusion","Central value; price vs central"],
         ["19 IC memo / 20 Source log","Memo; sources","Recommendation; 25 sources"]],
        caption="Supporting workbook architecture (20 tabs + hidden engine). Outputs reference live formulas.",
        col_widths=[1.9,2.4,2.4], fontsize=8.5)
    callout("Model integrity",
            [("Live & self-recalculating: ","no pasted values in calculation cells; the hidden _ENGINE computes Bear/Base/Bull "
              "simultaneously so ranges, returns and the football field stay consistent with the headline DCF."),
             ("Validation: ","3,161 formulas evaluated with zero errors; FY2021E revenue audit ties to the FY2021 actual; "
              "WACC > g and EV-positive checks return 'OK'.")],
            fill=LIGHT_H, bar=GOLD_H)

# =====================================================================
# 16. SOURCE REPOSITORY
# =====================================================================
def s16_sources():
    section_heading("16", "Source Repository")
    para("Reliability ranking: regulatory/company filings (MCA, IR releases, SEC) > reputable financial press > secondary "
         "aggregators. Where sources conflict, the discrepancy is noted and is immaterial to valuation. All forward-looking "
         "figures are estimates (see Sections 7\u20138).", size=10.5)
    data_table(
        ["#","Source","Supports"],
        [["1","TechCrunch (05-Aug-2020)","Deal price $300m, all-cash, 18-mo, ~$11m raised, $150m run-rate"],
         ["2","Economic Times / Times of India (Aug-2020)","Deal value; DC Advisory; US-expansion rationale"],
         ["3","Forbes India / Moneycontrol (Aug-2020)","$300m all-cash; fastest large Indian exit"],
         ["4","Bar & Bench (12-Aug-2020)","Sellers and legal advisors"],
         ["5","Exchange4media (Oct-2020) / Scroll.in (2021)","Run-rate trajectory $75m\u2192$150m\u2192$220m; methodology"],
         ["6","YourStory (2020); BW People","700k registered; 150k paid; 11,000 teachers; first cheque $1.3m"],
         ["7","Entrackr (Mar-2021, Apr-2022) \u2014 MCA filings","WhiteHat FY20 (~Rs16\u201319cr) & FY21 (Rs484cr; exp Rs2,175cr; loss Rs1,690cr)"],
         ["8","Siasat / India.com","FY21 India 46.7% / US 40.8% revenue split"],
         ["9","Entrackr (Aug-2021)","Byju's $376m infusion at $590m valuation"],
         ["10","Financial Express / DazeInfo (Sep-2021)","Byju's FY20 revenue Rs2,380.7cr (+82%), income mix, loss Rs262cr"],
         ["11","Forbes / LiveMint / GlobalVenturing (2020)","Byju's valuation path $7.8bn\u2192$10.5bn\u2192$10.8bn"],
         ["12","Chegg IR / 2U PR / Stride IR (2020\u201321)","Contemporaneous CY/FY2020 public-comp financials"],
         ["13","TechCrunch/Cooley (2019); CB Insights (2020)","2U/Trilogy $750m; Vista/Pluralsight $3.5bn"],
         ["14","Rest of World (2021); KPMG-Google (2017)","India EdTech funding ~$2.2bn (2020); online-edu TAM"],
         ["15","RBI","INR/USD reference rate (~74.85, Aug-2020)"]],
        caption="Source repository (abridged). The full source log with URLs is in the supporting workbook (tab 20).",
        col_widths=[0.4,2.7,3.6], fontsize=8.5)

    subheading("Visual index (exhibits used in this report)")
    for line in [
        "Fig 0  KPI strip (cover)  \u2022  Fig 1  Transaction timeline  \u2022  Fig 2  Market sizing & funding",
        "Fig 3  Competitive positioning matrix  \u2022  Fig 4  Revenue build  \u2022  Fig 5  Margin path",
        "Fig 6  DCF scenarios  \u2022  Fig 7  Synergy wheel  \u2022  Fig 8  Synergy waterfall",
        "Fig 9  Returns (IRR/MOIC)  \u2022  Fig 10  Football field  \u2022  Fig 11  Risk heat map",
        "Fig 12  Data-availability heat map  \u2022  Fig 13  Sensitivity grids  \u2022  Fig 14  Implied multiples  \u2022  Fig 15  Public comps",
    ]:
        p=doc.add_paragraph(); p.paragraph_format.space_after=Pt(2)
        run(p, line, size=9, color=GREY)
    p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(10)
    run(p, "\u2014 End of report \u2014", size=10, italic=True, color=LGREY, )
    p.alignment=WD_ALIGN_PARAGRAPH.CENTER

# =====================================================================
# BUILD
# =====================================================================
def build():
    build_cover()
    build_toc()
    s1_exec(); s2_deal(); s3_industry(); s4_company(); s5_cdd(); s6_strategic()
    s7_dam(); s8_assumptions(); s9_valuation(); s10_synergy(); s11_returns()
    s12_football(); s13_risks(); s14_ic(); s15_excel(); s16_sources()
    add_footer()
    doc.save(OUT)
    print("SAVED:", OUT)

if __name__ == "__main__":
    build()
