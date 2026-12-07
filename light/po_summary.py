"""PO Summary Report (Excel) in the Mofarreh report format, built in one run.

Sheets
  1. Executive Summary : KPI strip, breakdown by year / sector x year / entity x year and
                         four charts. Every number is an Excel formula over the "Cleaned Data"
                         sheet, so the team can edit the data and the report updates.
  2. <ENTITY> <YEAR>   : one tracker sheet per entity and year with the sector banner and logo,
                         KPI band, approval-status cards and the Open POs (with the Open PO
                         Reason / Expected Closure Date / Comment columns and drop-downs).
  3. Cleaned Data      : the full cleaned dataset the formulas read from.
"""
from __future__ import annotations

from io import BytesIO

import pandas as pd

from .branding import SECTOR_THEMES, logo_file, sector_theme

CLEAN = "Cleaned Data"
AMT = "Total Amount (SAR)"
AGE_DAYS, AGE_CAT = "Open PO Age (Days)", "Open PO Age Category"
TRACKER_COLS = ["Open PO Reason", "Expected Closure Date", "Comment"]
STATUSES = ["Approved", "Confirmed", "Draft", "InReview", "Rejected"]
OPEN_REASONS = [
    "Pending Delivery", "Pending Invoice / Payment Processing", "Pending Documentation / Approval",
    "Partial Receipt / Quantity Adjustment", "Pending PO Closure",
    "Open PO Linked to Project Duration", "Under Internal Review", "Other",
]

# Official Mofarreh master palette (Offset & Digital guide)
GREEN, ORANGE, KHAKI, BLACK = "243322", "C57E1F", "889985", "0E160C"
KH30, KH60, GREY, GR30 = "D9DED9", "B3BEB3", "6E706E", "BDC1BC"
MINT, SALMON = "DCEECE", "E68C8C"
FONT = "Calibri"

# sector rows of the sector table: (label in the report, value in the Sector column)
SECTOR_ROWS = [("CORPORATE", "Corporate"), ("E&C SECTOR", "E&C Sector"),
               ("INDUSTRIAL SECTOR", "Industrial Sector"), ("REAL ESTATE SECTOR", "Real Estate Sector"),
               ("SUPPORTING SERVICES SECTOR", "Supporting Services Sector")]


def age_category(days) -> str | None:
    if pd.isna(days):
        return None
    d = float(days)
    return ("≤ 1 Month" if d <= 30 else "1–3 Months" if d <= 90
            else "3–6 Months" if d <= 180 else "> 6 Months")


def prepare(df: pd.DataFrame, report_date) -> pd.DataFrame:
    """Add Open PO Age (Days) / Category for open orders (age = report date - Create Date)."""
    d = df.copy()
    d.columns = d.columns.astype(str).str.strip()
    for c in TRACKER_COLS + [AGE_DAYS, AGE_CAT]:
        if c in d.columns:
            d = d.drop(columns=c)
    is_open = d["PO status"].astype(str).str.strip().eq("Open order") if "PO status" in d.columns \
        else pd.Series(False, index=d.index)
    age = pd.Series(float("nan"), index=d.index)
    if "Create Date" in d.columns:
        created = pd.to_datetime(d["Create Date"], errors="coerce")
        age = (pd.Timestamp(report_date).normalize() - created.dt.normalize()).dt.days.astype("float")
        age = age.where(is_open)
    d[AGE_DAYS] = age
    d[AGE_CAT] = age.map(age_category)
    return d


def _spend(v) -> str:
    v = 0 if v is None or pd.isna(v) else float(v)
    if abs(v) >= 1e6:
        return f"SAR {v / 1e6:.2f}M"
    return f"SAR {v:,.0f}"


def to_po_summary_excel(df: pd.DataFrame, report_date=None, logo_path=None) -> bytes:
    from openpyxl.chart import BarChart, Reference
    from openpyxl.chart.data_source import NumFmt
    from openpyxl.chart.label import DataLabelList
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as L
    from openpyxl.worksheet.datavalidation import DataValidation

    from .reports import closure_month_options

    report_date = pd.Timestamp(report_date or pd.Timestamp.today()).normalize()
    d = prepare(df, report_date)
    amt = AMT if AMT in d.columns else "Total amount"
    cols = list(d.columns)
    colL = {c: L(i + 1) for i, c in enumerate(cols)}          # column letters on Cleaned Data
    need = ["Entity", "Sector", "PO status", "Year", "Approval status", AGE_CAT]
    if any(c not in colL for c in need) or amt not in colL:
        raise ValueError("Cleaned data is missing columns: " +
                         ", ".join(c for c in need + [amt] if c not in colL))

    def rng(c):
        return f"'{CLEAN}'!${colL[c]}:${colL[c]}"
    R_ENT, R_SEC, R_STAT, R_YEAR = rng("Entity"), rng("Sector"), rng("PO status"), rng("Year")
    R_APPR, R_AGE, R_AMT = rng("Approval status"), rng(AGE_CAT), rng(amt)

    years_present = pd.to_numeric(d["Year"], errors="coerce").dropna().astype(int)
    y3 = int(years_present.max()) if len(years_present) else report_date.year
    years = [y3 - 2, y3 - 1, y3]
    entities = sorted(d["Entity"].dropna().astype(str).str.strip().unique().tolist())
    ent_sector = (d.dropna(subset=["Entity"]).assign(_e=lambda x: x["Entity"].astype(str).str.strip())
                  .groupby("_e")["Sector"].agg(lambda s: s.dropna().iloc[0] if s.notna().any() else ""))
    gen_label = f"{report_date.day}-{report_date.month}-{report_date.year}"

    # ── style helpers ────────────────────────────────────────────────────────
    def fill(c):
        return PatternFill(start_color=c, end_color=c, fill_type="solid")

    def font(sz=10, b=False, color=GREEN):
        return Font(name=FONT, size=sz, bold=b, color=color)

    CEN = Alignment(horizontal="center", vertical="center", wrap_text=True)
    LEFT = Alignment(horizontal="left", vertical="center", indent=1)
    thin = Side(style="thin", color=KH30)
    ROWLINE = Border(bottom=thin)
    OPEN_ORDER = '"Open order"'

    def put(ws, ref, value=None, f=None, bg=None, al=None, fmt=None, merge=None, border=None):
        if merge:
            ws.merge_cells(merge)
        c = ws[ref]
        if value is not None:
            c.value = value
        if f:
            c.font = f
        if bg:
            c.fill = fill(bg)
        if al:
            c.alignment = al
        if fmt:
            c.number_format = fmt
        if border:
            c.border = border
        return c

    def paint(ws, r1, r2, c1, c2, color):
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                ws.cell(row=r, column=c).fill = fill(color)

    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        wb = w.book
        ex = wb.create_sheet("Executive Summary")

        # ── Cleaned Data sheet (what the formulas read) ──────────────────────
        d.to_excel(w, index=False, sheet_name=CLEAN)
        wc = w.sheets[CLEAN]
        for cell in wc[1]:
            cell.fill, cell.font = fill(GREEN), Font(name=FONT, size=11, bold=True, color="FFFFFF")
            cell.alignment = Alignment(horizontal="left", vertical="center")
        for i, c in enumerate(cols, start=1):
            wc.column_dimensions[L(i)].width = min(max(len(str(c)) + 4, 14), 40)
        wc.freeze_panes = "A2"
        wc.auto_filter.ref = f"A1:{L(len(cols))}{len(d) + 1}"
        for c in ("Total amount", AMT):
            if c in colL:
                for (cell,) in wc.iter_rows(min_row=2, max_row=len(d) + 1,
                                            min_col=cols.index(c) + 1, max_col=cols.index(c) + 1):
                    cell.number_format = "#,##0.00"

        # ── Executive Summary ────────────────────────────────────────────────
        for col, wd in zip("ABCDEFGHIJKLM", [44.8, 10.5, 21, 27, 26, 13, 21, 13, 18, 19, 13, 33.5, 23.5]):
            ex.column_dimensions[col].width = wd
        ex.sheet_view.showGridLines = False
        ex.sheet_properties.tabColor = GREEN
        corp = sector_theme("corporate")
        paint(ex, 1, 4, 1, 13, GREEN)
        for r, h in {1: 6, 2: 36, 3: 24, 4: 8}.items():
            ex.row_dimensions[r].height = h
        ex.merge_cells("A2:A3")
        lg = logo_file(corp, True) or logo_path
        if lg:
            try:
                img = XLImage(lg)
                img.width, img.height = 215, 82
                img.anchor = "A1"
                ex.add_image(img)
            except Exception:
                pass
        put(ex, "B2", "Open Purchase Order Executive Summary Report", font(20, True, "FFFFFF"),
            GREEN, Alignment(horizontal="center", vertical="center"), merge="B2:K2")
        put(ex, "B3", f"GENERATED DATE: {gen_label}", font(12, True, ORANGE),
            GREEN, Alignment(horizontal="center", vertical="center"), merge="B3:K3")

        def title_bar(r, text, last_col=13):
            put(ex, f"A{r}", text, font(13, True, GREEN), KH30, CEN, merge=f"A{r}:{L(last_col)}{r}")
            ex.row_dimensions[r].height = 26

        put(ex, "A6", f"  OPEN PO OVERVIEW — ALL YEARS ({years[0]} – {years[2]})",
            font(14, True, ORANGE), GREEN, CEN, merge="A6:M6")
        ex.row_dimensions[6].height = 22
        put(ex, "A7", f"AS OF     {gen_label}", font(13, True, GREEN), KH30, CEN)
        ex.row_dimensions[7].height = 26
        paint(ex, 8, 12, 1, 13, GREEN)
        for r in range(8, 13):
            ex.row_dimensions[r].height = 30

        yr_all = f'{R_YEAR},">={years[0]}",{R_YEAR},"<={years[2]}"'
        cnt = lambda crit: f"=COUNTIFS({crit})"
        sm = lambda crit: f"=SUMIFS({R_AMT},{crit})"
        open_c = f"{R_STAT},{OPEN_ORDER}"
        aged = f'{R_AGE},"=> 6 Months"'
        blocks = [  # (anchor col, merge to, label, label2, formula count, formula spend, colors)
            ("A", None, "ALL YEARS", "Total PO", cnt(yr_all), "Total PO Spend", sm(yr_all), "FFFFFF"),
            ("B", "C", "ALL YEARS", "Open PO", cnt(f"{yr_all},{open_c}"), "Total Open PO Spend",
             sm(f"{yr_all},{open_c}"), MINT),
            ("D", "E", "RATES", "Open PO Rate", "=IFERROR(B10/A10,0)", "Open PO Spend Rate",
             "=IFERROR(B12/A12,0)", "FFFFFF"),
            ("F", "G", years[0], "Open PO", cnt(f"{R_YEAR},{years[0]},{open_c}"), "Open PO Spend",
             sm(f"{R_YEAR},{years[0]},{open_c}"), MINT),
            ("H", "I", years[1], "Open PO", cnt(f"{R_YEAR},{years[1]},{open_c}"), "Open PO Spend",
             sm(f"{R_YEAR},{years[1]},{open_c}"), MINT),
            ("J", "K", years[2], "Open PO", cnt(f"{R_YEAR},{years[2]},{open_c}"), "Open PO Spend",
             sm(f"{R_YEAR},{years[2]},{open_c}"), MINT),
            ("L", "M", "AGED > 6 MONTHS", "Open PO > 6 Months", cnt(f"{yr_all},{open_c},{aged}"),
             "Open PO Spend > 6 Months", sm(f"{yr_all},{open_c},{aged}"), SALMON),
        ]
        for a, b, l1, l2, f_cnt, l3, f_sp, vcol in blocks:
            for r in (8, 9, 10, 11, 12):
                if b:
                    ex.merge_cells(f"{a}{r}:{b}{r}")
            rate = a == "D"
            put(ex, f"{a}8", l1, font(12, True, "FFFFFF"), GREEN, Alignment(horizontal="left", vertical="center"))
            put(ex, f"{a}9", l2, font(10, True, GR30), GREEN, Alignment(horizontal="left", vertical="center"))
            put(ex, f"{a}10", f_cnt, font(16, True, vcol), GREEN,
                Alignment(horizontal="left", vertical="center"), "0.0%" if rate else "#,##0")
            put(ex, f"{a}11", l3, font(10, True, GR30), GREEN, Alignment(horizontal="left", vertical="center"))
            put(ex, f"{a}12", f_sp, font(11, True, ORANGE), GREEN,
                Alignment(horizontal="left", vertical="center"), "0.0%" if rate else "[$SAR]\\ #,##0")

        # ① breakdown by year
        r0 = 14
        title_bar(r0, "①  OPEN PO BREAKDOWN BY YEAR")
        hdr = ["Year", "Total PO", "Total PO Spend", "OPEN POs", "Total Open PO Spend (SAR)", "Open PO Rate",
               "% of All Open PO", "Approved", "Confirmed", "Draft", "InReview", "Rejected", "Open > 6 Months"]
        ex.row_dimensions[r0 + 1].height = 30
        for i, h in enumerate(hdr, start=1):
            put(ex, f"{L(i)}{r0 + 1}", h, font(11, True, "FFFFFF"), GREEN, CEN)
        first = r0 + 2
        for k, y in enumerate(years):
            r = first + k
            ex.row_dimensions[r].height = 18
            put(ex, f"A{r}", y, font(10, True), "FFFFFF", LEFT, border=ROWLINE)
            put(ex, f"B{r}", f"=COUNTIFS({R_YEAR},{y})", font(), "FFFFFF", CEN, "#,##0", border=ROWLINE)
            put(ex, f"C{r}", f"=SUMIFS({R_AMT},{R_YEAR},{y})", font(10, True), "FFFFFF", CEN,
                "#,##0\\ [$SAR]", border=ROWLINE)
            put(ex, f"D{r}", f"=COUNTIFS({R_YEAR},{y},{open_c})", font(), "FFFFFF", CEN, "#,##0", border=ROWLINE)
            put(ex, f"E{r}", f"=SUMIFS({R_AMT},{R_YEAR},{y},{open_c})", font(10, True), "FFFFFF", CEN,
                "#,##0\\ [$SAR]", border=ROWLINE)
            put(ex, f"F{r}", f"=IFERROR(D{r}/B{r},0)", font(), "FFFFFF", CEN, "0.00%", border=ROWLINE)
            put(ex, f"G{r}", f"=IFERROR(D{r}/$D${first + 3},0)", font(), "FFFFFF", CEN, "0.00%", border=ROWLINE)
            for j, st in enumerate(["Approved", "Confirmed", "Draft", "InReview", "Rejected"]):
                col = L(8 + j)
                put(ex, f"{col}{r}", f"=COUNTIFS({R_YEAR},{y},{open_c},{R_APPR},{col}${r0 + 1})",
                    font(), "FFFFFF", CEN, "#,##0", border=ROWLINE)
            put(ex, f"M{r}", f"=COUNTIFS({R_YEAR},{y},{open_c},{aged})", font(), "FFFFFF", CEN, "#,##0",
                border=ROWLINE)
        tr = first + 3
        ex.row_dimensions[tr].height = 22
        for i in range(1, 14):
            col = L(i)
            if i == 1:
                put(ex, f"A{tr}", "TOTAL", font(11, True, "FFFFFF"), GREEN, Alignment(horizontal="left", vertical="center", indent=1))
            elif i == 6:
                put(ex, f"F{tr}", f"=IFERROR(D{tr}/B{tr},0)", font(11, True, "FFFFFF"), GREEN, CEN, "0.00%")
            elif i == 7:
                put(ex, f"G{tr}", f"=IFERROR(D{tr}/$D${tr},0)", font(11, True, "FFFFFF"), GREEN, CEN, "0.00%")
            else:
                spend = i in (3, 5)
                put(ex, f"{col}{tr}", f"=SUM({col}{first}:{col}{first + 2})",
                    font(11, True, ORANGE if spend else "FFFFFF"), GREEN, CEN,
                    "#,##0\\ [$SAR]" if spend else "#,##0")

        # ② / ③ matrices: sector x year and entity x year
        def matrix(top, title, label, rows, key_range, swatch_for):
            title_bar(top, title)
            h1, h2 = top + 1, top + 2
            ex.row_dimensions[h1].height, ex.row_dimensions[h2].height = 24, 32
            paint(ex, h1, h2, 1, 13, GREEN)
            ex.merge_cells(f"A{h1}:A{h2}")
            put(ex, f"A{h1}", label, font(11, True, "FFFFFF"), GREEN, CEN)
            for k, y in enumerate(years):
                c1 = 2 + 2 * k
                put(ex, f"{L(c1)}{h1}", y, font(11, True, "FFFFFF"), GREEN, CEN, merge=f"{L(c1)}{h1}:{L(c1 + 1)}{h1}")
                put(ex, f"{L(c1)}{h2}", "Open PO", font(11, True, "FFFFFF"), GREEN, CEN)
                put(ex, f"{L(c1 + 1)}{h2}", "Open PO Spend (SAR)", font(11, True, "FFFFFF"), GREEN, CEN)
            put(ex, f"H{h1}", f"ALL YEARS ({years[0]}–{years[2]})", font(11, True, "FFFFFF"), GREEN, CEN,
                merge=f"H{h1}:I{h1}")
            put(ex, f"H{h2}", "Open PO", font(11, True, "FFFFFF"), GREEN, CEN)
            put(ex, f"I{h2}", "Open PO Spend (SAR)", font(11, True, "FFFFFF"), GREEN, CEN)
            put(ex, f"J{h1}", "Share of Open Spend", font(11, True, "FFFFFF"), GREEN, CEN, merge=f"J{h1}:M{h2}")
            fr = h2 + 1
            lr = fr + len(rows) - 1
            tot = lr + 1
            for k, (shown, keyval) in enumerate(rows):
                r = fr + k
                ex.row_dimensions[r].height = 18
                put(ex, f"A{r}", shown, font(10, True, "FFFFFF"), swatch_for(keyval), Alignment(horizontal="left", vertical="center", indent=1))
                for yk, y in enumerate(years):
                    c1 = 2 + 2 * yk
                    crit = f'{key_range},"{keyval}",{R_YEAR},{y},{open_c}'
                    put(ex, f"{L(c1)}{r}", f"=COUNTIFS({crit})", font(), "FFFFFF", CEN, "#,##0", border=ROWLINE)
                    put(ex, f"{L(c1 + 1)}{r}", f"=SUMIFS({R_AMT},{crit})", font(10, True), "FFFFFF", CEN,
                        "#,##0\\ [$SAR]", border=ROWLINE)
                put(ex, f"H{r}", f"=B{r}+D{r}+F{r}", font(), "FFFFFF", CEN, "#,##0", border=ROWLINE)
                put(ex, f"I{r}", f"=C{r}+E{r}+G{r}", font(10, True), "FFFFFF", CEN, "#,##0\\ [$SAR]", border=ROWLINE)
                put(ex, f"J{r}", f"=IFERROR(I{r}/$I${tot},0)", font(), "FFFFFF", CEN, "0.00%",
                    merge=f"J{r}:M{r}", border=ROWLINE)
            ex.row_dimensions[tot].height = 22
            put(ex, f"A{tot}", "TOTAL", font(11, True, "FFFFFF"), GREEN, Alignment(horizontal="left", vertical="center", indent=1))
            for i in range(2, 10):
                col = L(i)
                spend = i % 2 == 1
                put(ex, f"{col}{tot}", f"=SUM({col}{fr}:{col}{lr})", font(11, True, ORANGE if spend else "FFFFFF"),
                    GREEN, CEN, "#,##0\\ [$SAR]" if spend else "#,##0")
            put(ex, f"J{tot}", f"=IFERROR(I{tot}/$I${tot},0)", font(11, True, "FFFFFF"), GREEN, CEN, "0.00%",
                merge=f"J{tot}:M{tot}")
            return fr, lr, tot

        sw_sector = {v: SECTOR_THEMES[v.lower()]["swatch"] for _, v in SECTOR_ROWS}
        s_top = tr + 2
        s_fr, s_lr, s_tot = matrix(s_top, "②  OPEN PO BY SECTOR × YEAR", "Sector", SECTOR_ROWS, R_SEC,
                                   lambda k: sw_sector.get(k, GREEN))
        e_top = s_tot + 2
        ent_rows = [(e, e) for e in entities]
        e_fr, e_lr, e_tot = matrix(e_top, "③  OPEN PO BY ENTITY × YEAR", "Entity", ent_rows, R_ENT,
                                   lambda k: sector_theme(ent_sector.get(k, ""))["swatch"])

        # ④ charts
        c_top = e_tot + 2
        title_bar(c_top, f"④  OPEN PO CHARTS — {years[0]} TO {years[2]}")

        def style_chart(ch, title, colors, w_cm, h_cm, labels=True, number_format=None):
            ch.type, ch.grouping = "col", "clustered"
            ch.title = title
            ch.width, ch.height = w_cm, h_cm
            ch.legend.position = "b"
            ch.x_axis.delete = False
            ch.y_axis.delete = False
            ch.y_axis.majorGridlines.spPr = None
            if number_format:
                ch.y_axis.number_format = number_format
            for s, col in zip(ch.series, colors):
                s.graphicalProperties.solidFill = col
                s.graphicalProperties.line.solidFill = col
                if labels:
                    s.dLbls = DataLabelList()
                    s.dLbls.showVal = True
                    s.dLbls.showSerName = s.dLbls.showCatName = s.dLbls.showLegendKey = False
                    if number_format:
                        s.dLbls.numFmt = NumFmt(formatCode=number_format, sourceLinked=False)
            return ch

        def series_chart(title, cats, cols_titles, colors, anchor, w, h, labels=True, number_format=None):
            ch = BarChart()
            for col in cols_titles:
                ch.add_data(Reference(ex, min_col=col, min_row=cats[0] - 1, max_row=cats[1]), titles_from_data=True)
            ch.set_categories(Reference(ex, min_col=1, min_row=cats[0], max_row=cats[1]))
            style_chart(ch, title, colors, w, h, labels, number_format)
            ex.add_chart(ch, anchor)

        ch_row = c_top + 1
        ex.row_dimensions[c_top + 1].height = 15
        # charts 1-2 read years from the year table (header row = r0+1), so use Total/Open columns
        series_chart("TOTAL PO vs OPEN PO — BY YEAR", (first, first + 2), [2, 4], [GREEN, ORANGE],
                     f"A{ch_row}", 14.0, 8.2)
        series_chart("TOTAL vs OPEN PO SPEND — BY YEAR (SAR M)", (first, first + 2), [3, 5], [GREEN, ORANGE],
                     f"D{ch_row}", 18.6, 8.2, False, '0.0,,"M"')
        ch3 = BarChart()
        for col in (2, 4, 6):
            ch3.add_data(Reference(ex, min_col=col, min_row=s_fr, max_row=s_lr), titles_from_data=False)
        # series titles must be the years: build from the merged year header cells
        from openpyxl.chart.series import SeriesLabel
        for s, y in zip(ch3.series, years):
            s.tx = SeriesLabel(v=str(y))
        ch3.set_categories(Reference(ex, min_col=1, min_row=s_fr, max_row=s_lr))
        style_chart(ch3, "OPEN PO BY SECTOR & YEAR", [KHAKI, GREEN, ORANGE], 20.0, 8.2)
        ex.add_chart(ch3, f"I{ch_row}")
        ch4 = BarChart()
        for col in (2, 4, 6):
            ch4.add_data(Reference(ex, min_col=col, min_row=e_fr, max_row=e_lr), titles_from_data=False)
        for s, y in zip(ch4.series, years):
            s.tx = SeriesLabel(v=str(y))
        ch4.set_categories(Reference(ex, min_col=1, min_row=e_fr, max_row=e_lr))
        style_chart(ch4, f"OPEN PO BY ENTITY & YEAR ({years[0]} → {years[2]})", [KHAKI, GREEN, ORANGE], 52.5, 10, False)
        ex.add_chart(ch4, f"A{ch_row + 17}")

        # ── Entity x Year tracker sheets ─────────────────────────────────────
        base_cols = [c for c in cols if c not in (AGE_DAYS, AGE_CAT)]
        sheet_cols = base_cols + TRACKER_COLS + [AGE_DAYS, AGE_CAT]
        open_d = d[d["PO status"].astype(str).str.strip().eq("Open order")].copy()
        for c in TRACKER_COLS:
            open_d[c] = ""
        open_d = open_d[sheet_cols]
        ncols = len(sheet_cols)
        last_col = max(ncols, 54)
        month_formula = '"' + ",".join(closure_month_options()) + '"'
        reason_formula = '"' + ",".join(OPEN_REASONS) + '"'

        groups = (open_d.assign(_e=open_d["Entity"].astype(str).str.strip(),
                                _y=pd.to_numeric(open_d["Year"], errors="coerce"))
                  .dropna(subset=["_y"]).groupby(["_e", "_y"]))
        for (ent, yr), g in sorted(groups, key=lambda kv: (kv[0][0], kv[0][1])):
            g = g.drop(columns=["_e", "_y"]).reset_index(drop=True)
            name = f"{ent} {int(yr)}"[:31]
            sec = g["Sector"].dropna().iloc[0] if g["Sector"].notna().any() else ""
            th = sector_theme(sec)
            BANNER, ACCENT = th["banner"], th["accent"]
            g.to_excel(w, index=False, sheet_name=name, startrow=18)
            ws = w.sheets[name]
            ws.sheet_view.showGridLines = False
            ws.sheet_properties.tabColor = th["tab"]
            paint(ws, 1, 4, 1, last_col, BANNER)
            for r, h in {1: 6, 2: 36, 3: 22, 4: 6, 5: 6, 10: 6, 11: 4, 18: 8}.items():
                ws.row_dimensions[r].height = h
            ws.merge_cells(f"A1:{L(last_col)}1")
            ws.merge_cells("A2:B3")
            ws.merge_cells(f"A4:{L(last_col)}4")
            put(ws, "C2", "Open PO Tracker", font(18, True, "FFFFFF"), BANNER,
                Alignment(horizontal="center", vertical="center"), merge=f"C2:{L(last_col)}2")
            put(ws, "C3", str(int(yr)), font(10, True, "FFFFFF"), BANNER,
                Alignment(horizontal="center", vertical="center"), merge=f"C3:{L(last_col)}3")
            lg = logo_file(th, True) or logo_path
            if lg:
                try:
                    img = XLImage(lg)
                    img.width, img.height = 230, 88
                    img.anchor = "A1"
                    ws.add_image(img)
                except Exception:
                    pass

            # KPI band (rows 6-9): entity | total open POs | total spend | unique vendors
            paint(ws, 6, 9, 1, 52, BANNER)
            for r in (6, 7, 8, 9):
                ws.row_dimensions[r].height = 18
            amount = pd.to_numeric(g[amt], errors="coerce").fillna(0)
            vend = g["Vendor name"].nunique() if "Vendor name" in g.columns else 0
            for c1, c2, lab, val, sub, vf in [
                (1, 13, "ENTITY", f"{ent} · {int(yr)}", sec, font(14, True, "FFFFFF")),
                (14, 26, "TOTAL OPEN POs", len(g), "All statuses", font(22, True, "FFFFFF")),
                (27, 39, "TOTAL SPEND", _spend(amount.sum()), "Open PO value", font(18, True, "CFE8E4")),
                (40, 52, "UNIQUE VENDORS", int(vend), "Active suppliers", font(22, True, "FFFFFF")),
            ]:
                a = L(c1)
                for r in (6, 7, 8, 9):
                    ws.merge_cells(f"{a}{r}:{L(c2)}{r}")
                al = Alignment(horizontal="left" if c1 == 1 else "center", vertical="center",
                               indent=1 if c1 == 1 else 0)
                put(ws, f"{a}6", lab, font(8, False, "B6B7B6"), BANNER, al)
                put(ws, f"{a}7", val, vf, BANNER, al)
                put(ws, f"{a}8", sub, font(8, False, "B6B7B6"), BANNER, al)

            # status cards (rows 11-17), 5 cards x 9 columns
            tot_n = max(len(g), 1)
            status = g["Approval status"].astype(str).str.strip()
            for k, st in enumerate(STATUSES):
                c1 = 1 + 9 * k
                a, b = L(c1), L(c1 + 8)
                m = status.str.lower().eq(st.lower())
                n, sp = int(m.sum()), amount[m].sum()
                for r in range(11, 18):
                    ws.merge_cells(f"{a}{r}:{b}{r}")
                al = Alignment(horizontal="left", vertical="center", indent=1)
                for r in range(11, 18):
                    ws.cell(row=r, column=c1).fill = fill(ACCENT if r == 11 else "FFFFFF")
                    for cc in range(c1 + 1, c1 + 9):
                        ws.cell(row=r, column=cc).fill = fill(ACCENT if r == 11 else "FFFFFF")
                put(ws, f"{a}12", st.upper(), font(8, True, GREY), "FFFFFF", al)
                put(ws, f"{a}13", n, font(20, True, ACCENT), "FFFFFF", al)
                put(ws, f"{a}14", "Open POs", font(8, False, "B6B7B6"), "FFFFFF", al)
                put(ws, f"{a}15", _spend(sp), font(11, True, BANNER), "FFFFFF", al)
                put(ws, f"{a}16", f"Total Spend  |  {n / tot_n:.0%} of POs", font(8, False, "B6B7B6"), "FFFFFF", al)
            for r, h in {12: 16, 13: 16, 14: 16, 15: 16, 16: 16, 17: 16}.items():
                ws.row_dimensions[r].height = h
            ws.row_dimensions[13].height = 30

            # table header (row 19) + body
            ws.row_dimensions[19].height = 20
            for cell in ws[19]:
                if cell.value is not None:
                    cell.fill, cell.font = fill(ACCENT), Font(name=FONT, size=11, bold=True, color="FFFFFF")
                    cell.alignment = Alignment(horizontal="left", vertical="center")
            last_row = 19 + len(g)
            body_al = Alignment(horizontal="left", vertical="center")
            for row in ws.iter_rows(min_row=20, max_row=last_row, max_col=ncols):
                for cell in row:
                    cell.alignment = body_al
            for i, c in enumerate(sheet_cols, start=1):
                if c == "Comment":
                    width = 40
                elif c == "Open PO Reason":
                    width = 38
                elif "Date" in c or c == "Month":
                    width = 23
                else:
                    sample = g[c].head(300).astype(str).str.len()
                    width = min(max(len(c) + 4, (sample.max() if len(sample) else 0) + 2, 12), 50)
                ws.column_dimensions[L(i)].width = width
                if c in ("Total amount", amt):
                    for r in range(20, last_row + 1):
                        ws.cell(row=r, column=i).number_format = "#,##0.00"
                if c in ("VAT number", "CR number"):
                    for r in range(20, last_row + 1):
                        cell = ws.cell(row=r, column=i)
                        cell.number_format = "@"
                        if cell.value not in (None, ""):
                            try:
                                cell.value = str(int(float(str(cell.value))))
                            except Exception:
                                cell.value = str(cell.value)
            for a in ("A", "B"):                     # fit the logo: first two columns wide enough
                ws.column_dimensions[a].width = max(ws.column_dimensions[a].width or 0, 22 if a == "A" else 14)
            ws.freeze_panes = "A20"
            ws.auto_filter.ref = f"A19:{L(ncols)}{max(last_row, 20)}"
            ri = sheet_cols.index("Open PO Reason") + 1
            ci = sheet_cols.index("Expected Closure Date") + 1
            dv1 = DataValidation(type="list", formula1=reason_formula, allow_blank=True, showErrorMessage=True,
                                 errorTitle="Invalid", error="Please select a reason from the list.")
            dv2 = DataValidation(type="list", formula1=month_formula, allow_blank=True, showErrorMessage=True,
                                 errorTitle="Invalid", error="Please select a month from the list.")
            ws.add_data_validation(dv1)
            ws.add_data_validation(dv2)
            dv1.sqref = f"{L(ri)}20:{L(ri)}{last_row + 500}"
            dv2.sqref = f"{L(ci)}20:{L(ci)}{last_row + 500}"

        # tab order: Executive Summary first, Cleaned Data last
        if "Sheet" in wb.sheetnames and wb["Sheet"].max_row <= 1 and wb["Sheet"]["A1"].value is None:
            del wb["Sheet"]
        wb.move_sheet(CLEAN, offset=len(wb.sheetnames) - 1 - wb.sheetnames.index(CLEAN))
        wb.move_sheet("Executive Summary", offset=-wb.sheetnames.index("Executive Summary"))
        wb.active = 0
        wb.calculation.fullCalcOnLoad = True
    return out.getvalue()
