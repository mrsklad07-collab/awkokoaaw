"""
Social Media KPI Dashboard generator.

Builds an interactive, auto-updating Excel workbook (no VBA) for
Instagram, TikTok, YouTube and LinkedIn with five worksheets:

    1. Dashboard         - executive KPI cards, trend & comparison charts,
                           rankings and KPI-achievement progress bars.
    2. Raw Data          - an Excel Table (tblRawData) with input columns,
                           a Platform dropdown and native calculation columns.
    3. Monthly Summary   - month-by-month aggregation + per-platform summary
                           driven by SUMPRODUCT so it reacts to the filters.
    4. KPI Target        - monthly targets vs actuals with auto Status
                           (Green / Yellow / Red) and conditional formatting.
    5. Data Dictionary   - documentation of every column and formula.

Everything recalculates automatically when rows are added to Raw Data
because the aggregations use whole-table structured references.

The Year / Month / Platform cells on the Dashboard behave like slicers:
all KPI cards, the platform-comparison charts and the achievement section
respond to them through SUMPRODUCT formulas.

Run:  python3 generate_dashboard.py
"""

import datetime
import random

from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule, FormulaRule, DataBarRule, IconSetRule
from openpyxl.chart import LineChart, BarChart, Reference, Series
from openpyxl.chart.marker import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties


# --------------------------------------------------------------------------- #
#  Palette & brand colours
# --------------------------------------------------------------------------- #
NAVY = "1F2A44"        # corporate dark
NAVY2 = "2C3A5A"
STEEL = "33415C"
ACCENT = "2E86DE"      # corporate accent blue
LIGHT = "F4F6F9"       # card / panel background
LIGHT2 = "EAEFF5"      # filter bar background
GRID = "D5DCE6"
WHITE = "FFFFFF"
TEXT_MUTED = "6B7280"
GOOD = "27AE60"
WARN = "F1C40F"
BAD = "E74C3C"

BRAND = {
    "Instagram": "E1306C",
    "TikTok": "25F4EE",
    "YouTube": "FF0000",
    "LinkedIn": "0077B5",
}
PLATFORMS = ["Instagram", "TikTok", "YouTube", "LinkedIn"]
YEAR = 2025
MONTH_ABBR = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
              "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


# --------------------------------------------------------------------------- #
#  Small styling helpers
# --------------------------------------------------------------------------- #
def solid(color):
    return PatternFill(fill_type="solid", fgColor=color)


def thin_side(color=GRID):
    return Side(style="thin", color=color)


def box(color=GRID):
    s = thin_side(color)
    return Border(left=s, right=s, top=s, bottom=s)


def set_cell(ws, coord, value=None, *, font=None, fill=None, align=None,
             border=None, number_format=None):
    c = ws[coord]
    if value is not None:
        c.value = value
    if font:
        c.font = font
    if fill:
        c.fill = fill
    if align:
        c.alignment = align
    if border:
        c.border = border
    if number_format:
        c.number_format = number_format
    return c


def fill_range(ws, rng, fill=None, font=None, border=None, align=None):
    """Apply formatting to every cell in a range (useful for merged blocks)."""
    for row in ws[rng]:
        for cell in row:
            if fill:
                cell.fill = fill
            if font:
                cell.font = font
            if border:
                cell.border = border
            if align:
                cell.alignment = align


CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center")


# --------------------------------------------------------------------------- #
#  Sample data
# --------------------------------------------------------------------------- #
def build_sample_rows():
    """Return a list of row dicts with realistic, trending sample data."""
    random.seed(42)
    cfg = {
        "Instagram": dict(f0=128000, fg=0.028, reach=820000, impr_mult=(1.35, 1.6),
                          eng=0.052, vv0=310000, wt=0.45, ctr=(0.012, 0.018),
                          conv=(0.06, 0.10), content=(18, 26), cpm=6.5),
        "TikTok":    dict(f0=94000, fg=0.041, reach=1450000, impr_mult=(1.2, 1.45),
                          eng=0.071, vv0=2100000, wt=0.22, ctr=(0.008, 0.014),
                          conv=(0.04, 0.08), content=(20, 34), cpm=4.0),
        "YouTube":   dict(f0=61000, fg=0.022, reach=540000, impr_mult=(1.5, 1.9),
                          eng=0.038, vv0=1250000, wt=2.8, ctr=(0.02, 0.03),
                          conv=(0.07, 0.12), content=(6, 12), cpm=9.0),
        "LinkedIn":  dict(f0=38000, fg=0.019, reach=205000, impr_mult=(1.4, 1.7),
                          eng=0.031, vv0=72000, wt=0.6, ctr=(0.018, 0.028),
                          conv=(0.10, 0.16), content=(10, 16), cpm=11.0),
    }
    rows = []
    for m in range(1, 13):
        gidx = m - 1
        for p in PLATFORMS:
            c = cfg[p]
            start = round(c["f0"] * (1 + c["fg"]) ** gidx)
            new = round(start * c["fg"] * random.uniform(0.75, 1.25))
            end = start + new
            reach = round(c["reach"] * (1.02 ** gidx) * random.uniform(0.92, 1.1))
            impressions = round(reach * random.uniform(*c["impr_mult"]))
            profile_visits = round(reach * 0.028 * random.uniform(0.8, 1.2))
            content = random.randint(*c["content"])
            eng_rate = c["eng"] * random.uniform(0.85, 1.15)
            total_eng = round(reach * eng_rate)
            likes = round(total_eng * 0.74)
            comments = round(total_eng * 0.08)
            shares = round(total_eng * 0.1)
            saves = total_eng - likes - comments - shares
            if saves < 0:
                saves = round(total_eng * 0.08)
            video_views = round(c["vv0"] * (1.03 ** gidx) * random.uniform(0.85, 1.18))
            watch_time = round(video_views * c["wt"])
            clicks = round(impressions * random.uniform(*c["ctr"]))
            leads = round(clicks * random.uniform(*c["conv"]))
            cost = round(impressions / 1000 * c["cpm"], 2)
            rows.append({
                "Date": datetime.date(YEAR, m, 1),
                "Platform": p,
                "Followers Start": start,
                "Followers End": end,
                "Impressions": impressions,
                "Reach": reach,
                "Profile Visits": profile_visits,
                "Content Published": content,
                "Likes": likes,
                "Comments": comments,
                "Shares": shares,
                "Saves": saves,
                "Video Views": video_views,
                "Watch Time": watch_time,
                "Clicks": clicks,
                "Leads": leads,
                "Cost": cost,
            })
    return rows


# --------------------------------------------------------------------------- #
#  Raw Data sheet
# --------------------------------------------------------------------------- #
RAW_HEADERS = [
    "Date", "Platform", "Followers Start", "Followers End", "New Followers",
    "Impressions", "Reach", "Profile Visits", "Content Published",
    "Likes", "Comments", "Shares", "Saves", "Video Views", "Watch Time",
    "Clicks", "Leads", "Cost",
    # calculated columns
    "Year", "Month No", "Month", "Period", "Total Engagement",
    "Follower Growth %", "Engagement Rate %", "Engagement per Content",
    "CTR %", "Lead Conversion %", "Avg Views per Content", "Avg Watch Time",
]

# structured-reference formulas for the calculated columns (one per row)
CALC_FORMULAS = {
    "New Followers": "=[@[Followers End]]-[@[Followers Start]]",
    "Year": "=YEAR([@Date])",
    "Month No": "=MONTH([@Date])",
    "Month": '=TEXT([@Date],"mmm")',
    "Period": '=TEXT([@Date],"yyyy-mm")',
    "Total Engagement": "=SUM([@Likes],[@Comments],[@Shares],[@Saves])",
    "Follower Growth %": "=IFERROR(([@[Followers End]]-[@[Followers Start]])/[@[Followers Start]],0)",
    "Engagement Rate %": "=IFERROR([@[Total Engagement]]/[@Reach],0)",
    "Engagement per Content": "=IFERROR([@[Total Engagement]]/[@[Content Published]],0)",
    "CTR %": "=IFERROR([@Clicks]/[@Impressions],0)",
    "Lead Conversion %": "=IFERROR([@Leads]/[@Clicks],0)",
    "Avg Views per Content": "=IFERROR([@[Video Views]]/[@[Content Published]],0)",
    "Avg Watch Time": "=IFERROR([@[Watch Time]]/[@[Video Views]],0)",
}

NUMBER_FORMATS = {
    "Date": "yyyy-mm-dd",
    "Followers Start": "#,##0", "Followers End": "#,##0", "New Followers": "#,##0",
    "Impressions": "#,##0", "Reach": "#,##0", "Profile Visits": "#,##0",
    "Content Published": "#,##0", "Likes": "#,##0", "Comments": "#,##0",
    "Shares": "#,##0", "Saves": "#,##0", "Video Views": "#,##0",
    "Watch Time": "#,##0", "Clicks": "#,##0", "Leads": "#,##0",
    "Cost": '#,##0.00', "Total Engagement": "#,##0",
    "Follower Growth %": "0.0%", "Engagement Rate %": "0.00%",
    "Engagement per Content": "#,##0.0", "CTR %": "0.00%",
    "Lead Conversion %": "0.0%", "Avg Views per Content": "#,##0",
    "Avg Watch Time": "#,##0.0",
}


def col_index(name):
    return RAW_HEADERS.index(name) + 1


def build_raw_data(ws, rows):
    ws.sheet_properties.tabColor = NAVY

    header_font = Font(bold=True, color=WHITE, size=11)
    header_fill = solid(NAVY)
    for ci, name in enumerate(RAW_HEADERS, start=1):
        c = ws.cell(row=1, column=ci, value=name)
        c.font = header_font
        c.fill = header_fill
        c.alignment = CENTER
        c.border = box(NAVY)

    input_cols = [h for h in RAW_HEADERS if h not in CALC_FORMULAS]
    for ri, data in enumerate(rows, start=2):
        for name in RAW_HEADERS:
            ci = col_index(name)
            cell = ws.cell(row=ri, column=ci)
            if name in CALC_FORMULAS:
                cell.value = CALC_FORMULAS[name]
            elif name in data:
                cell.value = data[name]
            if name in NUMBER_FORMATS:
                cell.number_format = NUMBER_FORMATS[name]

    last_row = len(rows) + 1
    last_col_letter = get_column_letter(len(RAW_HEADERS))
    ref = f"A1:{last_col_letter}{last_row}"

    table = Table(displayName="tblRawData", ref=ref)
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False,
        showRowStripes=True, showColumnStripes=False)
    ws.add_table(table)

    # Platform dropdown validation
    dv = DataValidation(
        type="list",
        formula1='"Instagram,TikTok,YouTube,LinkedIn"',
        allow_blank=True,
        showDropDown=False,
    )
    dv.error = "Pilih salah satu: Instagram, TikTok, YouTube, LinkedIn"
    dv.errorTitle = "Platform tidak valid"
    dv.prompt = "Pilih platform dari daftar"
    dv.promptTitle = "Platform"
    ws.add_data_validation(dv)
    pcol = get_column_letter(col_index("Platform"))
    dv.add(f"{pcol}2:{pcol}2000")

    # column widths
    widths = {
        "Date": 12, "Platform": 12, "Period": 10, "Month": 7, "Month No": 9,
        "Year": 8, "Watch Time": 11, "Content Published": 11,
        "Profile Visits": 12, "Total Engagement": 14, "Follower Growth %": 14,
        "Engagement Rate %": 14, "Engagement per Content": 16, "CTR %": 9,
        "Lead Conversion %": 14, "Avg Views per Content": 16, "Avg Watch Time": 13,
    }
    for name in RAW_HEADERS:
        letter = get_column_letter(col_index(name))
        ws.column_dimensions[letter].width = widths.get(name, 12)

    ws.freeze_panes = "C2"
    ws.row_dimensions[1].height = 30
    return last_row


# --------------------------------------------------------------------------- #
#  Filter factor strings (shared)
# --------------------------------------------------------------------------- #
yF = '((selYear="All")+(tblRawData[Year]&""=selYear&""))'
mF = '((selMonth="All")+(tblRawData[Month]=selMonth))'
pF = '((selPlatform="All")+(tblRawData[Platform]=selPlatform))'
pmF = '(tblRawData[Month]=selPrevMonth)'


def sp(col, month_factor=mF, platform_factor=pF):
    return (f'SUMPRODUCT({yF}*{month_factor}*{platform_factor}'
            f'*tblRawData[{col}])')


# --------------------------------------------------------------------------- #
#  Monthly Summary sheet
# --------------------------------------------------------------------------- #
MS_HEADERS = ["Month No", "Month", "Reach", "Impressions", "Total Engagement",
              "Video Views", "Clicks", "Leads", "New Followers",
              "Followers End", "Engagement Rate %", "CTR %",
              "Follower Growth %", "Reach Growth %", "Impression Growth %"]

# Platform summary block headers
PS_HEADERS = ["Platform", "Reach", "Engagement Rate %", "Follower Growth %",
              "Video Views", "Total Engagement", "Rank"]


def build_monthly_summary(ws):
    ws.sheet_properties.tabColor = ACCENT
    title_font = Font(bold=True, color=WHITE, size=12)
    hdr_font = Font(bold=True, color=WHITE, size=10)
    hdr_fill = solid(STEEL)

    set_cell(ws, "A1", "MONTHLY SUMMARY  (reacts to Year & Platform filter)",
             font=title_font, fill=solid(NAVY), align=LEFT)
    ws.merge_cells("A1:O1")
    ws.row_dimensions[1].height = 22

    # header row 2
    for ci, name in enumerate(MS_HEADERS, start=1):
        set_cell(ws, f"{get_column_letter(ci)}2", name,
                 font=hdr_font, fill=hdr_fill, align=CENTER, border=box(STEEL))

    first = 3
    last = first + 11
    # trend filter condition uses Year + Platform + this row's Month No
    for i in range(12):
        r = first + i
        mno = i + 1
        cond = (f'{yF}*(tblRawData[Month No]={mno})*{pF}')
        set_cell(ws, f"A{r}", mno, align=CENTER)
        set_cell(ws, f"B{r}", f'=TEXT(DATE({YEAR},A{r},1),"mmm")', align=CENTER)
        set_cell(ws, f"C{r}", f'=SUMPRODUCT({cond}*tblRawData[Reach])',
                 number_format="#,##0")
        set_cell(ws, f"D{r}", f'=SUMPRODUCT({cond}*tblRawData[Impressions])',
                 number_format="#,##0")
        set_cell(ws, f"E{r}", f'=SUMPRODUCT({cond}*tblRawData[Total Engagement])',
                 number_format="#,##0")
        set_cell(ws, f"F{r}", f'=SUMPRODUCT({cond}*tblRawData[Video Views])',
                 number_format="#,##0")
        set_cell(ws, f"G{r}", f'=SUMPRODUCT({cond}*tblRawData[Clicks])',
                 number_format="#,##0")
        set_cell(ws, f"H{r}", f'=SUMPRODUCT({cond}*tblRawData[Leads])',
                 number_format="#,##0")
        set_cell(ws, f"I{r}", f'=SUMPRODUCT({cond}*tblRawData[New Followers])',
                 number_format="#,##0")
        set_cell(ws, f"J{r}", f'=SUMPRODUCT({cond}*tblRawData[Followers End])',
                 number_format="#,##0")
        set_cell(ws, f"K{r}", f"=IFERROR(E{r}/C{r},0)", number_format="0.00%")
        set_cell(ws, f"L{r}", f"=IFERROR(G{r}/D{r},0)", number_format="0.00%")
        set_cell(ws, f"M{r}", f"=IFERROR(I{r}/(J{r}-I{r}),0)", number_format="0.0%")
        if i == 0:
            set_cell(ws, f"N{r}", 0, number_format="0.0%")
            set_cell(ws, f"O{r}", 0, number_format="0.0%")
        else:
            set_cell(ws, f"N{r}", f"=IFERROR(C{r}/C{r-1}-1,0)", number_format="0.0%")
            set_cell(ws, f"O{r}", f"=IFERROR(D{r}/D{r-1}-1,0)", number_format="0.0%")

    # Monthly table
    tbl = Table(displayName="tblMonthly", ref=f"A2:O{last}")
    tbl.tableStyleInfo = TableStyleInfo(
        name="TableStyleLight9", showRowStripes=True)
    ws.add_table(tbl)

    # ----- Platform summary block -----
    ps_top = last + 3              # blank row gap
    set_cell(ws, f"A{ps_top-1}",
             "PLATFORM SUMMARY  (reacts to Year & Month filter)",
             font=Font(bold=True, color=WHITE, size=12), fill=solid(NAVY),
             align=LEFT)
    ws.merge_cells(f"A{ps_top-1}:G{ps_top-1}")
    for ci, name in enumerate(PS_HEADERS, start=1):
        set_cell(ws, f"{get_column_letter(ci)}{ps_top}", name,
                 font=hdr_font, fill=hdr_fill, align=CENTER, border=box(STEEL))

    ps_first = ps_top + 1
    for i, p in enumerate(PLATFORMS):
        r = ps_first + i
        cond = f'{yF}*{mF}*(tblRawData[Platform]="{p}")'
        set_cell(ws, f"A{r}", p, font=Font(bold=True, color=BRAND[p]),
                 align=LEFT)
        set_cell(ws, f"B{r}", f'=SUMPRODUCT({cond}*tblRawData[Reach])',
                 number_format="#,##0")
        set_cell(ws, f"C{r}",
                 f'=IFERROR(SUMPRODUCT({cond}*tblRawData[Total Engagement])'
                 f'/SUMPRODUCT({cond}*tblRawData[Reach]),0)',
                 number_format="0.00%")
        set_cell(ws, f"D{r}",
                 f'=IFERROR(SUMPRODUCT({cond}*tblRawData[New Followers])'
                 f'/(SUMPRODUCT({cond}*tblRawData[Followers End])'
                 f'-SUMPRODUCT({cond}*tblRawData[New Followers])),0)',
                 number_format="0.0%")
        set_cell(ws, f"E{r}", f'=SUMPRODUCT({cond}*tblRawData[Video Views])',
                 number_format="#,##0")
        set_cell(ws, f"F{r}", f'=SUMPRODUCT({cond}*tblRawData[Total Engagement])',
                 number_format="#,##0")
        ps_last = ps_first + len(PLATFORMS) - 1
        set_cell(ws, f"G{r}",
                 f"=RANK(F{r},$F${ps_first}:$F${ps_last})", align=CENTER)

    tbl2 = Table(displayName="tblPlatform", ref=f"A{ps_top}:G{ps_last}")
    tbl2.tableStyleInfo = TableStyleInfo(
        name="TableStyleLight21", showRowStripes=True)
    ws.add_table(tbl2)

    # widths
    for ci in range(1, len(MS_HEADERS) + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 14
    ws.column_dimensions["A"].width = 9
    ws.column_dimensions["B"].width = 8

    return dict(ms_first=first, ms_last=last,
                ps_first=ps_first, ps_last=ps_last)


# --------------------------------------------------------------------------- #
#  KPI Target sheet
# --------------------------------------------------------------------------- #
# (name, monthly target, actual-formula builder type)
TARGETS = [
    ("Follower Growth", 0.03, "rate_growth"),
    ("Engagement Rate", 0.05, "rate_eng"),
    ("Reach", 900000, "vol_reach"),
    ("Impressions", 1400000, "vol_impr"),
    ("Video Views", 1200000, "vol_vv"),
    ("CTR", 0.018, "rate_ctr"),
    ("Leads", 1500, "vol_leads"),
]


def actual_formula(kind):
    if kind == "rate_growth":
        return (f"=IFERROR({sp('New Followers')}/"
                f"({sp('Followers End')}-{sp('New Followers')}),0)")
    if kind == "rate_eng":
        return f"=IFERROR({sp('Total Engagement')}/{sp('Reach')},0)"
    if kind == "rate_ctr":
        return f"=IFERROR({sp('Clicks')}/{sp('Impressions')},0)"
    if kind == "vol_reach":
        return f"={sp('Reach')}"
    if kind == "vol_impr":
        return f"={sp('Impressions')}"
    if kind == "vol_vv":
        return f"={sp('Video Views')}"
    if kind == "vol_leads":
        return f"={sp('Leads')}"
    return "=0"


def build_kpi_target(ws):
    ws.sheet_properties.tabColor = GOOD
    title_font = Font(bold=True, color=WHITE, size=14)
    set_cell(ws, "A1", "KPI TARGET vs ACTUAL", font=title_font,
             fill=solid(NAVY), align=LEFT)
    ws.merge_cells("A1:E1")
    ws.row_dimensions[1].height = 26
    set_cell(ws, "A2",
             "Actual = nilai untuk filter Year / Month / Platform pada Dashboard.",
             font=Font(italic=True, color=TEXT_MUTED, size=9), align=LEFT)
    ws.merge_cells("A2:E2")

    headers = ["KPI Name", "Monthly Target", "Actual", "Achievement %", "Status"]
    hdr_row = 3
    for ci, name in enumerate(headers, start=1):
        set_cell(ws, f"{get_column_letter(ci)}{hdr_row}", name,
                 font=Font(bold=True, color=WHITE), fill=solid(STEEL),
                 align=CENTER, border=box(STEEL))

    first = hdr_row + 1
    for i, (name, target, kind) in enumerate(TARGETS):
        r = first + i
        is_rate = kind.startswith("rate")
        fmt = "0.00%" if is_rate else "#,##0"
        set_cell(ws, f"A{r}", name, font=Font(bold=True), align=LEFT,
                 border=box())
        set_cell(ws, f"B{r}", target, number_format=fmt, align=CENTER,
                 border=box())
        set_cell(ws, f"C{r}", actual_formula(kind), number_format=fmt,
                 align=CENTER, border=box())
        set_cell(ws, f"D{r}", f"=IFERROR(C{r}/B{r},0)", number_format="0.0%",
                 align=CENTER, border=box())
        set_cell(ws, f"E{r}",
                 f'=IF(D{r}>=1,"Green",IF(D{r}>=0.8,"Yellow","Red"))',
                 align=CENTER, border=box(), font=Font(bold=True, color=WHITE))
    last = first + len(TARGETS) - 1

    tbl = Table(displayName="tblTarget", ref=f"A{hdr_row}:E{last}")
    tbl.tableStyleInfo = TableStyleInfo(name="TableStyleLight1",
                                        showRowStripes=False)
    ws.add_table(tbl)

    # conditional formatting on Status
    rng = f"E{first}:E{last}"
    ws.conditional_formatting.add(rng, CellIsRule(
        operator="equal", formula=['"Green"'], fill=solid(GOOD),
        font=Font(bold=True, color=WHITE)))
    ws.conditional_formatting.add(rng, CellIsRule(
        operator="equal", formula=['"Yellow"'], fill=solid(WARN),
        font=Font(bold=True, color=NAVY)))
    ws.conditional_formatting.add(rng, CellIsRule(
        operator="equal", formula=['"Red"'], fill=solid(BAD),
        font=Font(bold=True, color=WHITE)))

    # data bars + icon set on Achievement %
    ws.conditional_formatting.add(f"D{first}:D{last}", DataBarRule(
        start_type="num", start_value=0, end_type="num", end_value=1.2,
        color=ACCENT, showValue=True))

    ws.column_dimensions["A"].width = 20
    for c in "BCDE":
        ws.column_dimensions[c].width = 16
    return dict(first=first, last=last)


# --------------------------------------------------------------------------- #
#  Data Dictionary sheet
# --------------------------------------------------------------------------- #
DICTIONARY = [
    ("Raw Data", "Date", "Tanggal periode laporan (awal bulan).", "Input"),
    ("Raw Data", "Platform", "Instagram / TikTok / YouTube / LinkedIn (dropdown).", "Input"),
    ("Raw Data", "Followers Start", "Jumlah follower di awal periode.", "Input"),
    ("Raw Data", "Followers End", "Jumlah follower di akhir periode.", "Input"),
    ("Raw Data", "New Followers", "Followers End - Followers Start.", "Formula"),
    ("Raw Data", "Impressions", "Total tayang konten.", "Input"),
    ("Raw Data", "Reach", "Akun unik yang menjangkau konten.", "Input"),
    ("Raw Data", "Profile Visits", "Kunjungan ke profil.", "Input"),
    ("Raw Data", "Content Published", "Jumlah konten dipublikasi.", "Input"),
    ("Raw Data", "Likes / Comments / Shares / Saves", "Komponen engagement.", "Input"),
    ("Raw Data", "Video Views", "Total penonton video.", "Input"),
    ("Raw Data", "Watch Time", "Total waktu tonton (menit).", "Input"),
    ("Raw Data", "Clicks", "Klik link / CTA.", "Input"),
    ("Raw Data", "Leads", "Prospek yang dihasilkan.", "Input"),
    ("Raw Data", "Cost (Optional)", "Biaya iklan / promosi.", "Input"),
    ("Raw Data", "Total Engagement", "Likes + Comments + Shares + Saves.", "Formula"),
    ("Raw Data", "Follower Growth %", "(Followers End - Followers Start) / Followers Start.", "Formula"),
    ("Raw Data", "Engagement Rate %", "Total Engagement / Reach.", "Formula"),
    ("Raw Data", "Engagement per Content", "Total Engagement / Content Published.", "Formula"),
    ("Raw Data", "CTR %", "Clicks / Impressions.", "Formula"),
    ("Raw Data", "Lead Conversion %", "Leads / Clicks.", "Formula"),
    ("Raw Data", "Avg Views per Content", "Video Views / Content Published.", "Formula"),
    ("Raw Data", "Avg Watch Time", "Watch Time / Video Views.", "Formula"),
    ("Monthly Summary", "Reach/Impr/Engagement ...", "SUMPRODUCT yang difilter Year & Platform.", "Formula"),
    ("Monthly Summary", "Reach Growth %", "Reach bulan ini / Reach bulan lalu - 1.", "Formula"),
    ("Monthly Summary", "Impression Growth %", "Impressions bulan ini / bulan lalu - 1.", "Formula"),
    ("Monthly Summary", "Platform Summary", "Agregat per platform (Year & Month filter).", "Formula"),
    ("KPI Target", "Achievement %", "Actual / Monthly Target.", "Formula"),
    ("KPI Target", "Status", "Green >=100%, Yellow 80-99%, Red <80%.", "Formula"),
    ("Dashboard", "Year / Month / Platform", "Filter interaktif (berperan seperti slicer).", "Control"),
    ("Dashboard", "KPI Cards", "Nilai terfilter + indikator naik/turun vs bulan lalu.", "Formula"),
    ("Dashboard", "Charts", "Trend & perbandingan platform yang terhubung ke filter.", "Chart"),
]


def build_data_dictionary(ws):
    ws.sheet_properties.tabColor = TEXT_MUTED
    set_cell(ws, "A1", "DATA DICTIONARY", font=Font(bold=True, color=WHITE, size=14),
             fill=solid(NAVY), align=LEFT)
    ws.merge_cells("A1:D1")
    ws.row_dimensions[1].height = 26

    headers = ["Sheet", "Field / Metric", "Description", "Type"]
    for ci, name in enumerate(headers, start=1):
        set_cell(ws, f"{get_column_letter(ci)}2", name,
                 font=Font(bold=True, color=WHITE), fill=solid(STEEL),
                 align=CENTER, border=box(STEEL))

    for i, (sheet, field, desc, typ) in enumerate(DICTIONARY):
        r = 3 + i
        set_cell(ws, f"A{r}", sheet, align=LEFT, border=box(),
                 font=Font(bold=True))
        set_cell(ws, f"B{r}", field, align=LEFT, border=box())
        set_cell(ws, f"C{r}", desc, align=LEFT, border=box())
        set_cell(ws, f"D{r}", typ, align=CENTER, border=box())
        if i % 2 == 0:
            for c in "ABCD":
                ws[f"{c}{r}"].fill = solid(LIGHT)

    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 60
    ws.column_dimensions["D"].width = 12

    # legend
    lr = 3 + len(DICTIONARY) + 1
    set_cell(ws, f"A{lr}", "STATUS LEGEND", font=Font(bold=True, color=NAVY))
    set_cell(ws, f"A{lr+1}", "Green  >= 100%", fill=solid(GOOD),
             font=Font(bold=True, color=WHITE), align=CENTER)
    set_cell(ws, f"A{lr+2}", "Yellow  80% - 99%", fill=solid(WARN),
             font=Font(bold=True, color=NAVY), align=CENTER)
    set_cell(ws, f"A{lr+3}", "Red  < 80%", fill=solid(BAD),
             font=Font(bold=True, color=WHITE), align=CENTER)


# --------------------------------------------------------------------------- #
#  Dashboard sheet
# --------------------------------------------------------------------------- #
def build_dashboard(ws, layout, target_layout):
    ws.sheet_properties.tabColor = NAVY
    ws.sheet_view.showGridLines = False

    # generous column widths for a clean grid
    for ci in range(1, 22):
        ws.column_dimensions[get_column_letter(ci)].width = 11
    ws.column_dimensions["A"].width = 2.5

    # ---------------- Title bar ----------------
    fill_range(ws, "A1:U2", fill=solid(NAVY))
    set_cell(ws, "B1", "SOCIAL MEDIA PERFORMANCE DASHBOARD",
             font=Font(bold=True, color=WHITE, size=20), align=LEFT)
    ws.merge_cells("B1:N2")
    set_cell(ws, "O1", "Instagram  •  TikTok  •  YouTube  •  LinkedIn",
             font=Font(color="AEB7C7", size=10, italic=True), align=RIGHT)
    ws.merge_cells("O1:U2")
    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 18

    # ---------------- Filter bar (acts like slicers) ----------------
    fill_range(ws, "A3:U4", fill=solid(LIGHT2))
    set_cell(ws, "B3", "FILTERS (slicer):", font=Font(bold=True, color=NAVY, size=10),
             align=LEFT)
    labels = [("Year", "C", "D"), ("Month", "F", "G"), ("Platform", "I", "K")]
    set_cell(ws, "C3", "Year", font=Font(bold=True, color=TEXT_MUTED, size=9), align=CENTER)
    set_cell(ws, "F3", "Month", font=Font(bold=True, color=TEXT_MUTED, size=9), align=CENTER)
    set_cell(ws, "I3", "Platform", font=Font(bold=True, color=TEXT_MUTED, size=9), align=CENTER)

    # filter input cells
    set_cell(ws, "C4", YEAR, font=Font(bold=True, color=WHITE, size=12),
             fill=solid(ACCENT), align=CENTER, border=box(ACCENT))
    ws.merge_cells("C4:D4")
    set_cell(ws, "F4", "Dec", font=Font(bold=True, color=WHITE, size=12),
             fill=solid(ACCENT), align=CENTER, border=box(ACCENT))
    ws.merge_cells("F4:G4")
    set_cell(ws, "I4", "All", font=Font(bold=True, color=WHITE, size=12),
             fill=solid(ACCENT), align=CENTER, border=box(ACCENT))
    ws.merge_cells("I4:K4")
    # helper cell holding previous-month abbreviation (hidden far away)
    set_cell(ws, "AZ1",
             '=IFERROR(TEXT(DATE(2000,MONTH(DATEVALUE(selMonth&" 1"))-1,1),"mmm"),"")')

    # data validations for the filter cells
    dv_year = DataValidation(type="list", formula1=f'"{YEAR-1},{YEAR},{YEAR+1},All"',
                             allow_blank=False)
    dv_month = DataValidation(type="list",
                              formula1='"All,Jan,Feb,Mar,Apr,May,Jun,Jul,Aug,Sep,Oct,Nov,Dec"',
                              allow_blank=False)
    dv_plat = DataValidation(type="list",
                             formula1='"All,Instagram,TikTok,YouTube,LinkedIn"',
                             allow_blank=False)
    for dv in (dv_year, dv_month, dv_plat):
        ws.add_data_validation(dv)
    dv_year.add("C4")
    dv_month.add("F4")
    dv_plat.add("I4")

    # ---------------- Section A : KPI cards ----------------
    set_cell(ws, "B6", "A.  KEY METRICS", font=Font(bold=True, color=NAVY, size=12),
             align=LEFT)

    # card definitions: (title, value_formula, number_format, prev_formula, delta_is_rate)
    cards = [
        ("TOTAL FOLLOWERS", f"={sp('Followers End')}", "#,##0",
         sp('Followers End', month_factor=pmF)),
        ("FOLLOWER GROWTH",
         f"=IFERROR({sp('New Followers')}/({sp('Followers End')}-{sp('New Followers')}),0)",
         "0.0%",
         f"IFERROR({sp('New Followers', month_factor=pmF)}/"
         f"({sp('Followers End', month_factor=pmF)}-{sp('New Followers', month_factor=pmF)}),0)"),
        ("TOTAL REACH", f"={sp('Reach')}", "#,##0",
         sp('Reach', month_factor=pmF)),
        ("TOTAL IMPRESSIONS", f"={sp('Impressions')}", "#,##0",
         sp('Impressions', month_factor=pmF)),
        ("ENGAGEMENT RATE",
         f"=IFERROR({sp('Total Engagement')}/{sp('Reach')},0)", "0.00%",
         f"IFERROR({sp('Total Engagement', month_factor=pmF)}/{sp('Reach', month_factor=pmF)},0)"),
        ("TOTAL VIDEO VIEWS", f"={sp('Video Views')}", "#,##0",
         sp('Video Views', month_factor=pmF)),
        ("CTR",
         f"=IFERROR({sp('Clicks')}/{sp('Impressions')},0)", "0.00%",
         f"IFERROR({sp('Clicks', month_factor=pmF)}/{sp('Impressions', month_factor=pmF)},0)"),
        ("TOTAL LEADS", f"={sp('Leads')}", "#,##0",
         sp('Leads', month_factor=pmF)),
    ]

    # 4 columns x 2 rows grid. card columns B, F, J, N (each 3 wide); rows 7 and 12
    card_cols = ["B", "F", "J", "N"]
    card_span = {"B": "D", "F": "H", "J": "L", "N": "P"}
    accent_cycle = [BRAND["Instagram"], BRAND["TikTok"], BRAND["YouTube"],
                    BRAND["LinkedIn"], ACCENT, GOOD, "8E44AD", "E67E22"]
    helper_row = 1  # prev-value helper cells stored in column BA downward
    for idx, (title, vformula, fmt, prevf) in enumerate(cards):
        grid_row = 7 if idx < 4 else 12
        c0 = card_cols[idx % 4]
        c1 = card_span[c0]
        top_color = accent_cycle[idx]
        # card background
        rng = f"{c0}{grid_row}:{c1}{grid_row+3}"
        fill_range(ws, rng, fill=solid(WHITE), border=box(GRID))
        # colored top strip
        fill_range(ws, f"{c0}{grid_row}:{c1}{grid_row}", fill=solid(top_color))
        set_cell(ws, f"{c0}{grid_row}", title,
                 font=Font(bold=True, color=WHITE, size=9), align=CENTER)
        ws.merge_cells(f"{c0}{grid_row}:{c1}{grid_row}")
        # value
        vcell = f"{c0}{grid_row+1}"
        set_cell(ws, vcell, vformula, font=Font(bold=True, color=NAVY, size=18),
                 align=CENTER, number_format=fmt)
        ws.merge_cells(f"{c0}{grid_row+1}:{c1}{grid_row+2}")
        # prev helper
        prev_cell = f"BA{10+idx}"
        ws[prev_cell] = "=" + prevf if not prevf.startswith("=") else prevf
        # delta text
        dcell = f"{c0}{grid_row+3}"
        delta_formula = (
            f'=IF({prev_cell}=0,"— no prior",'
            f'IF({vcell}>={prev_cell},"▲ ","▼ ")'
            f'&TEXT(ABS(IFERROR({vcell}/{prev_cell}-1,0)),"0.0%")&" vs prev month")'
        )
        set_cell(ws, dcell, delta_formula, font=Font(size=9, bold=True),
                 align=CENTER)
        ws.merge_cells(f"{c0}{grid_row+3}:{c1}{grid_row+3}")
        # conditional colour for delta (green if up arrow, red if down)
        ws.conditional_formatting.add(dcell, FormulaRule(
            formula=[f'ISNUMBER(SEARCH("▲",{dcell}))'],
            font=Font(color=GOOD, bold=True, size=9)))
        ws.conditional_formatting.add(dcell, FormulaRule(
            formula=[f'ISNUMBER(SEARCH("▼",{dcell}))'],
            font=Font(color=BAD, bold=True, size=9)))

    for r in (7, 8, 9, 10, 11, 12, 13, 14, 15):
        ws.row_dimensions[r].height = 18

    # ---------------- Section B : Trend charts ----------------
    set_cell(ws, "B17", "B.  TREND ANALYSIS", font=Font(bold=True, color=NAVY, size=12))
    ms = layout
    ms_min, ms_max = ms["ms_first"], ms["ms_last"]
    cats = Reference(ws.parent["Monthly Summary"], min_col=2, min_row=ms_min, max_row=ms_max)

    def line_chart(title, value_col, color):
        ch = LineChart()
        ch.title = title
        ch.height = 7.2
        ch.width = 13
        ch.style = 2
        data = Reference(ws.parent["Monthly Summary"], min_col=value_col,
                         min_row=ms_min - 1, max_row=ms_max)
        ch.add_data(data, titles_from_data=True)
        ch.set_categories(cats)
        ch.y_axis.majorGridlines = None
        s = ch.series[0]
        s.graphicalProperties.line = LineProperties(solidFill=color, w=28000)
        s.smooth = False
        ch.x_axis.delete = False
        ch.y_axis.delete = False
        return ch

    ws.add_chart(line_chart("Follower Growth Trend", 13, ACCENT), "B19")
    ws.add_chart(line_chart("Reach Trend", 3, BRAND["YouTube"]), "I19")
    ws.add_chart(line_chart("Engagement Rate Trend", 11, BRAND["Instagram"]), "B35")
    ws.add_chart(line_chart("Video Views Trend", 6, BRAND["LinkedIn"]), "I35")

    # ---------------- Section C : Platform comparison ----------------
    set_cell(ws, "B51", "C.  PLATFORM COMPARISON", font=Font(bold=True, color=NAVY, size=12))
    ps_first, ps_last = ms["ps_first"], ms["ps_last"]
    ms_sheet = ws.parent["Monthly Summary"]
    pcats = Reference(ms_sheet, min_col=1, min_row=ps_first, max_row=ps_last)

    def platform_bar(title, value_col):
        ch = BarChart()
        ch.type = "col"
        ch.title = title
        ch.height = 7.2
        ch.width = 13
        ch.style = 10
        data = Reference(ms_sheet, min_col=value_col, min_row=ps_first, max_row=ps_last)
        ch.add_data(data, titles_from_data=False)
        ch.set_categories(pcats)
        ch.legend = None
        # brand colour per platform via individual data points
        series = ch.series[0]
        pts = []
        for i, p in enumerate(PLATFORMS):
            pt = DataPoint(idx=i)
            pt.graphicalProperties = GraphicalProperties(solidFill=BRAND[p])
            pts.append(pt)
        series.data_points = pts
        ch.x_axis.delete = False
        ch.y_axis.delete = False
        return ch

    ws.add_chart(platform_bar("Reach by Platform", 2), "B53")
    ws.add_chart(platform_bar("Engagement Rate by Platform", 3), "I53")
    ws.add_chart(platform_bar("Follower Growth by Platform", 4), "B69")
    ws.add_chart(platform_bar("Video Views by Platform", 5), "I69")

    # ---------------- Section D : Content performance ranking ----------------
    set_cell(ws, "B85", "D.  CONTENT PERFORMANCE", font=Font(bold=True, color=NAVY, size=12))
    ps_rng_plat = f"'Monthly Summary'!$A${ps_first}:$A${ps_last}"
    ps_reach = f"'Monthly Summary'!$B${ps_first}:$B${ps_last}"
    ps_eng = f"'Monthly Summary'!$C${ps_first}:$C${ps_last}"
    ps_grow = f"'Monthly Summary'!$D${ps_first}:$D${ps_last}"
    ps_te = f"'Monthly Summary'!$F${ps_first}:$F${ps_last}"

    perf = [
        ("Top Performing Platform", ps_te),
        ("Highest Engagement Platform", ps_eng),
        ("Highest Reach Platform", ps_reach),
        ("Best Growth Platform", ps_grow),
    ]
    r = 86
    for i, (label, rng) in enumerate(perf):
        cc = "B" if i % 2 == 0 else "I"
        cspan = "F" if i % 2 == 0 else "M"
        rr = r + (i // 2) * 3
        fill_range(ws, f"{cc}{rr}:{cspan}{rr+1}", fill=solid(WHITE), border=box(GRID))
        set_cell(ws, f"{cc}{rr}", label, font=Font(bold=True, color=TEXT_MUTED, size=10),
                 align=LEFT)
        ws.merge_cells(f"{cc}{rr}:{cspan}{rr}")
        formula = f'=INDEX({ps_rng_plat},MATCH(MAX({rng}),{rng},0))'
        set_cell(ws, f"{cc}{rr+1}", formula,
                 font=Font(bold=True, color=ACCENT, size=14), align=LEFT)
        ws.merge_cells(f"{cc}{rr+1}:{cspan}{rr+1}")

    # ---------------- Section E : KPI achievement progress bars ----------------
    set_cell(ws, "B93", "E.  KPI ACHIEVEMENT", font=Font(bold=True, color=NAVY, size=12))
    tgt_first = target_layout["first"]
    # map KPI name -> row on KPI Target sheet
    ach_rows = {
        "Follower Growth": tgt_first + 0,
        "Engagement Rate": tgt_first + 1,
        "Reach": tgt_first + 2,
        "Leads": tgt_first + 6,
    }
    rr = 94
    set_cell(ws, f"B{rr-0}", "KPI", font=Font(bold=True, color=WHITE),
             fill=solid(STEEL), align=CENTER, border=box(STEEL))
    set_cell(ws, f"C{rr-0}", "Achievement", font=Font(bold=True, color=WHITE),
             fill=solid(STEEL), align=CENTER, border=box(STEEL))
    ws.merge_cells(f"C{rr}:F{rr}")
    set_cell(ws, f"G{rr-0}", "Status", font=Font(bold=True, color=WHITE),
             fill=solid(STEEL), align=CENTER, border=box(STEEL))
    bar_first = rr + 1
    for i, (name, trow) in enumerate(ach_rows.items()):
        row = bar_first + i
        set_cell(ws, f"B{row}", name, font=Font(bold=True), align=LEFT, border=box(GRID))
        set_cell(ws, f"C{row}", f"='KPI Target'!D{trow}", number_format="0.0%",
                 align=LEFT, border=box(GRID))
        ws.merge_cells(f"C{row}:F{row}")
        set_cell(ws, f"G{row}", f"='KPI Target'!E{trow}",
                 font=Font(bold=True, color=WHITE), align=CENTER, border=box(GRID))
    bar_last = bar_first + len(ach_rows) - 1
    # data bars on achievement
    ws.conditional_formatting.add(f"C{bar_first}:C{bar_last}", DataBarRule(
        start_type="num", start_value=0, end_type="num", end_value=1.2,
        color=GOOD, showValue=True))
    # status colour
    grng = f"G{bar_first}:G{bar_last}"
    ws.conditional_formatting.add(grng, CellIsRule(
        operator="equal", formula=['"Green"'], fill=solid(GOOD),
        font=Font(bold=True, color=WHITE)))
    ws.conditional_formatting.add(grng, CellIsRule(
        operator="equal", formula=['"Yellow"'], fill=solid(WARN),
        font=Font(bold=True, color=NAVY)))
    ws.conditional_formatting.add(grng, CellIsRule(
        operator="equal", formula=['"Red"'], fill=solid(BAD),
        font=Font(bold=True, color=WHITE)))

    # hide helper column BA
    ws.column_dimensions["BA"].hidden = True
    ws.column_dimensions["AZ"].hidden = True

    ws.sheet_view.zoomScale = 90


# --------------------------------------------------------------------------- #
#  Defined names (incl. dynamic named ranges)
# --------------------------------------------------------------------------- #
def add_defined_names(wb):
    def add(name, ref):
        wb.defined_names[name] = DefinedName(name, attr_text=ref)

    add("selYear", "Dashboard!$C$4")
    add("selMonth", "Dashboard!$F$4")
    add("selPlatform", "Dashboard!$I$4")
    add("selPrevMonth", "Dashboard!$AZ$1")
    # classic OFFSET-based dynamic named range over Raw Data
    add("DataRange",
        "OFFSET('Raw Data'!$A$1,0,0,COUNTA('Raw Data'!$A:$A),"
        f"{len(RAW_HEADERS)})")
    add("DateRange",
        "OFFSET('Raw Data'!$A$2,0,0,COUNTA('Raw Data'!$A:$A)-1,1)")


# --------------------------------------------------------------------------- #
#  Build workbook
# --------------------------------------------------------------------------- #
def main():
    wb = Workbook()

    ws_dash = wb.active
    ws_dash.title = "Dashboard"
    ws_raw = wb.create_sheet("Raw Data")
    ws_month = wb.create_sheet("Monthly Summary")
    ws_target = wb.create_sheet("KPI Target")
    ws_dict = wb.create_sheet("Data Dictionary")

    rows = build_sample_rows()
    build_raw_data(ws_raw, rows)
    ms_layout = build_monthly_summary(ws_month)
    tgt_layout = build_kpi_target(ws_target)
    build_data_dictionary(ws_dict)

    add_defined_names(wb)
    build_dashboard(ws_dash, ms_layout, tgt_layout)

    # make sure Excel recalculates everything on open
    wb.calculation.fullCalcOnLoad = True

    out = "Social_Media_KPI_Dashboard.xlsx"
    wb.save(out)
    print(f"Saved {out} with {len(rows)} sample rows.")


if __name__ == "__main__":
    main()
