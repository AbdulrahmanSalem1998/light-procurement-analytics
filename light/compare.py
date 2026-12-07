"""Before / After comparison of Open POs from two cleaned-data files.

Upload the cleaned data of an earlier run (Before) and a later run (After). POs are matched on
"Purchase id" and the report answers: how many Open POs were closed, how many new ones appeared,
what is still open and how the spend moved.

  closed   = open in Before, not open in After
               - "Closed (Received/Invoiced)" when the PO is in After with another status
               - "Removed from report" when it is not in After at all (cancelled / dropped)
  new      = open in After, not open in Before
               - "New PO" when it is not in Before at all
               - "Re-opened / status change" when it was in Before with a non-open status
  still    = open in both
"""
from __future__ import annotations

from io import BytesIO

import pandas as pd

from .branding import logo_file, sector_theme

KEY = "Purchase id"
AMT = "Total Amount (SAR)"
OPEN = "Open order"


def _amount_col(df):
    return AMT if AMT in df.columns else "Total amount"


def _norm(df: pd.DataFrame) -> pd.DataFrame:
    d = df.copy()
    d.columns = d.columns.astype(str).str.strip()
    if KEY not in d.columns:
        raise ValueError(f'Both files need a "{KEY}" column to match POs.')
    d[KEY] = d[KEY].astype(str).str.strip()
    d = d[~d[KEY].isin(["", "nan", "None"])]
    d["_open"] = d["PO status"].astype(str).str.strip().eq(OPEN) if "PO status" in d.columns else False
    amt = _amount_col(d)
    d["_amt"] = pd.to_numeric(d[amt], errors="coerce").fillna(0.0) if amt in d.columns else 0.0
    # a PO appearing on several rows counts once: open if any row is open, amount = sum
    if d[KEY].duplicated().any():
        agg = d.groupby(KEY, sort=False).agg(_open=("_open", "max"), _amt=("_amt", "sum"))
        d = d.drop_duplicates(KEY).drop(columns=["_open", "_amt"]).merge(agg, left_on=KEY, right_index=True)
    return d


def compare_open_pos(before: pd.DataFrame, after: pd.DataFrame, report_date=None) -> dict:
    """Returns dict with: kpis, by_sector, by_entity, by_year, closed, new, still (DataFrames)."""
    b, a = _norm(before), _norm(after)
    b_open, a_open = b[b["_open"]], a[a["_open"]]
    b_ids, a_ids = set(b[KEY]), set(a[KEY])
    bo_ids, ao_ids = set(b_open[KEY]), set(a_open[KEY])

    closed = b_open[~b_open[KEY].isin(ao_ids)].copy()
    a_status = a.set_index(KEY)["PO status"].astype(str).str.strip() if "PO status" in a.columns else pd.Series(dtype=str)
    closed["Outcome"] = closed[KEY].map(lambda k: f"Closed ({a_status[k]})" if k in a_status.index else "Removed from report")
    new = a_open[~a_open[KEY].isin(bo_ids)].copy()
    new["Outcome"] = new[KEY].map(lambda k: "Re-opened / status change" if k in b_ids else "New PO")
    still = a_open[a_open[KEY].isin(bo_ids)].copy()
    b_amt = b_open.set_index(KEY)["_amt"]
    still["Spend Before"] = still[KEY].map(b_amt)
    still["Spend Change"] = still["_amt"] - still["Spend Before"]
    for col in ("Approval status", "Open PO Age (Days)", "Open PO Age Category"):
        if col in b_open.columns and col in still.columns:
            still[f"{col} (Before)"] = still[KEY].map(b_open.set_index(KEY)[col])

    n_b, n_c, n_n, n_a = len(b_open), len(closed), len(new), len(a_open)
    kpis = {
        "open_before": n_b, "open_after": n_a, "closed": n_c, "new": n_n, "still_open": len(still),
        "spend_before": float(b_open["_amt"].sum()), "spend_after": float(a_open["_amt"].sum()),
        "spend_closed": float(closed["_amt"].sum()), "spend_new": float(new["_amt"].sum()),
        "closure_rate": (n_c / n_b) if n_b else 0.0,
        "net_change": n_a - n_b,
    }
    kpis["spend_change"] = kpis["spend_after"] - kpis["spend_before"]

    for d in (b_open, closed, new, a_open):
        if "Year" not in d.columns and "Create Date" in d.columns:
            d["Year"] = pd.to_datetime(d["Create Date"], errors="coerce").dt.year
        d["Year"] = pd.to_numeric(d["Year"], errors="coerce") if "Year" in d.columns else float("nan")
    if "Open PO Age Category" not in a_open.columns and "Create Date" in a_open.columns:
        age = (pd.Timestamp(report_date or pd.Timestamp.today()).normalize()
               - pd.to_datetime(a_open["Create Date"], errors="coerce").dt.normalize()).dt.days
        a_open["Open PO Age Category"] = age.map(
            lambda d: None if pd.isna(d) else "≤ 1 Month" if d <= 30 else "1–3 Months" if d <= 90
            else "3–6 Months" if d <= 180 else "> 6 Months")
    if "Open PO Age Category" in a_open.columns:
        aged = a_open[a_open["Open PO Age Category"].astype(str).str.strip() == "> 6 Months"]
        kpis["aged_after"], kpis["aged_spend_after"] = len(aged), float(aged["_amt"].sum())
    else:
        kpis["aged_after"], kpis["aged_spend_after"] = 0, 0.0

    def by(col):
        parts = {}
        for name, d in (("Open Before", b_open), ("Closed", closed), ("New", new), ("Open After", a_open)):
            if col not in d.columns:
                return pd.DataFrame()
            parts[name] = d.groupby(col).size()
        for name, d in (("Spend Before", b_open), ("Spend Closed", closed), ("Spend New", new),
                        ("Spend After", a_open)):
            parts[name] = d.groupby(col)["_amt"].sum()
        t = pd.DataFrame(parts).fillna(0)
        for c in ("Open Before", "Closed", "New", "Open After"):
            t[c] = t[c].astype(int)
        t["Net Change"] = t["Open After"] - t["Open Before"]
        t["Spend Change"] = t["Spend After"] - t["Spend Before"]
        t["Closure Rate"] = (t["Closed"] / t["Open Before"]).where(t["Open Before"] > 0, 0.0)
        t = t.reset_index().rename(columns={t.index.name or "index": col})
        if col == "Year":
            t[col] = t[col].astype(int).astype(str)
        return t.sort_values(col).reset_index(drop=True)

    yrs = pd.concat([b_open.get("Year", pd.Series(dtype=float)), a_open.get("Year", pd.Series(dtype=float))]).dropna()
    y3 = int(yrs.max()) if len(yrs) else pd.Timestamp.today().year
    years = [y3 - 2, y3 - 1, y3]

    def matrix(col):
        """Per key: Open Before / Open After for each of the 3 years + all-years totals and spend."""
        if col not in b_open.columns or col not in a_open.columns:
            return pd.DataFrame()
        keys = sorted(set(b_open[col].dropna().astype(str)) | set(a_open[col].dropna().astype(str)) |
                      set(closed[col].dropna().astype(str)))
        rows = []
        for k in keys:
            row = {col: k}
            bk, ak = b_open[b_open[col].astype(str) == k], a_open[a_open[col].astype(str) == k]
            for y in years:
                row[f"B{y}"] = int((bk["Year"] == y).sum())
                row[f"A{y}"] = int((ak["Year"] == y).sum())
            row["B_all"] = int(bk["Year"].isin(years).sum())
            row["A_all"] = int(ak["Year"].isin(years).sum())
            row["Closed"] = int((closed[col].astype(str) == k).sum())
            row["Spend Before"] = float(bk.loc[bk["Year"].isin(years), "_amt"].sum())
            row["Spend After"] = float(ak.loc[ak["Year"].isin(years), "_amt"].sum())
            rows.append(row)
        return pd.DataFrame(rows)

    def clean(d):
        return d.drop(columns=[c for c in ("_open", "_amt") if c in d.columns]).reset_index(drop=True)

    def keep(d):
        d = d.drop(columns=[c for c in ("_open", "_amt") if c in d.columns]).reset_index(drop=True)
        if "Year" not in d.columns and "Create Date" in d.columns:
            d["Year"] = pd.to_datetime(d["Create Date"], errors="coerce").dt.year
        return d

    a_keep = keep(a)
    if "Open PO Age Category" not in a_keep.columns and "Create Date" in a_keep.columns:
        age = (pd.Timestamp(report_date or pd.Timestamp.today()).normalize()
               - pd.to_datetime(a_keep["Create Date"], errors="coerce").dt.normalize()).dt.days
        a_keep["Open PO Age Category"] = age.where(a_keep["PO status"].astype(str).str.strip().eq(OPEN)).map(
            lambda d: None if pd.isna(d) else "≤ 1 Month" if d <= 30 else "1–3 Months" if d <= 90
            else "3–6 Months" if d <= 180 else "> 6 Months")
    return {"before_df": keep(b), "after_df": a_keep, "kpis": kpis, "years": years, "by_sector": by("Sector"), "by_entity": by("Entity"),
            "by_year": by("Year"), "sector_year": matrix("Sector"), "entity_year": matrix("Entity"),
            "closed": clean(closed), "new": clean(new), "still": clean(still)}


# ── Excel report: PO Summary layout, Before vs After, every number a live Excel formula ─────────
GREEN, ORANGE, KH30, GR30 = "243322", "C57E1F", "D9DED9", "BDC1BC"
SECTOR_ROWS = [("CORPORATE", "Corporate"), ("E&C SECTOR", "E&C Sector"),
               ("INDUSTRIAL SECTOR", "Industrial Sector"), ("REAL ESTATE SECTOR", "Real Estate Sector"),
               ("SUPPORTING SERVICES SECTOR", "Supporting Services Sector")]
BEFORE_SHEET, AFTER_SHEET = "Before Data", "After Data"
NCOL = 21


def to_comparison_excel(res: dict, before_label="Before", after_label="After", logo_path=None) -> bytes:
    from openpyxl.chart import BarChart, Reference
    from openpyxl.chart.label import DataLabelList
    from openpyxl.chart.series import SeriesLabel
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as L

    from .branding import SECTOR_THEMES

    k, years = res["kpis"], res["years"]
    y0, y2 = years[0], years[2]
    bdf, adf = res["before_df"].copy(), res["after_df"].copy()
    amt_b, amt_a = _amount_col(bdf), _amount_col(adf)

    # helper columns computed by formulas inside the data sheets
    cols_b, cols_a = list(bdf.columns), list(adf.columns)
    bl = {c: L(i + 1) for i, c in enumerate(cols_b)}
    al_ = {c: L(i + 1) for i, c in enumerate(cols_a)}
    for need, cl in (("Entity", bl), ("Sector", bl), (KEY, bl), ("PO status", bl), ("Year", bl), (amt_b, bl)):
        if need not in cl:
            raise ValueError(f'Before file is missing the "{need}" column.')
    for need, cl in (("Entity", al_), ("Sector", al_), (KEY, al_), ("PO status", al_), ("Year", al_), (amt_a, al_)):
        if need not in cl:
            raise ValueError(f'After file is missing the "{need}" column.')
    aged_col = "Open PO Age Category" if "Open PO Age Category" in al_ else None
    nb, na = len(bdf), len(adf)
    b_stat_col, b_out_col = L(len(cols_b) + 1), L(len(cols_b) + 2)      # After Status, Outcome
    a_stat_col, a_out_col = L(len(cols_a) + 1), L(len(cols_a) + 2)      # Before Status, Outcome

    def B(c):
        return f"'{BEFORE_SHEET}'!${bl[c]}:${bl[c]}"

    def A(c):
        return f"'{AFTER_SHEET}'!${al_[c]}:${al_[c]}"

    B_OUT = f"'{BEFORE_SHEET}'!${b_out_col}:${b_out_col}"
    A_OUT = f"'{AFTER_SHEET}'!${a_out_col}:${a_out_col}"
    B_YEAR, B_STAT, B_AMT, B_ENT, B_SEC = B("Year"), B("PO status"), B(amt_b), B("Entity"), B("Sector")
    A_YEAR, A_STAT, A_AMT, A_ENT, A_SEC = A("Year"), A("PO status"), A(amt_a), A("Entity"), A("Sector")
    OPEN_ORDER = '"Open order"'

    def fill(c):
        return PatternFill(start_color=c, end_color=c, fill_type="solid")

    def f(sz=10, b=False, color=GREEN):
        return Font(name="Calibri", size=sz, bold=b, color=color)

    CEN = Alignment(horizontal="center", vertical="center", wrap_text=True)
    LEFT = Alignment(horizontal="left", vertical="center", indent=1)
    LINE = Border(bottom=Side(style="thin", color=KH30))
    SIGN, PCT, INT, SAR = "+#,##0;-#,##0;0", "0.0%", "#,##0", "#,##0\\ [$SAR]"
    SAR_SIGN = "+#,##0\\ [$SAR];-#,##0\\ [$SAR];0\\ [$SAR]"

    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        ws = w.book.create_sheet("Before vs After")
        if "Sheet" in w.book.sheetnames:
            del w.book["Sheet"]
        ws.sheet_view.showGridLines = False
        ws.sheet_properties.tabColor = GREEN
        ws.column_dimensions["A"].width = 30
        for i in range(2, NCOL + 1):
            ws.column_dimensions[L(i)].width = 17

        def put(ref, value=None, font=None, bg=None, al=None, fmt=None, merge=None, border=None):
            if merge:
                ws.merge_cells(merge)
            c = ws[ref]
            if value is not None:
                c.value = value
            if font:
                c.font = font
            if bg:
                c.fill = fill(bg)
            if al:
                c.alignment = al
            if fmt:
                c.number_format = fmt
            if border:
                c.border = border

        def paint(r1, r2, c1, c2, color):
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    ws.cell(row=r, column=c).fill = fill(color)

        def bar(r, text):
            put(f"A{r}", text, f(13, True), KH30, CEN, merge=f"A{r}:{L(NCOL)}{r}")
            ws.row_dimensions[r].height = 26

        # ── banner ──
        paint(1, 4, 1, NCOL, GREEN)
        for r, h in {1: 6, 2: 36, 3: 24, 4: 8}.items():
            ws.row_dimensions[r].height = h
        ws.merge_cells("A2:A3")
        lg = logo_file(sector_theme("corporate"), True) or logo_path
        if lg:
            try:
                img = XLImage(lg); img.width, img.height = 200, 76; img.anchor = "A1"; ws.add_image(img)
            except Exception:
                pass
        put("B2", "Open Purchase Order — Before vs After Report", f(20, True, "FFFFFF"), GREEN,
            Alignment(horizontal="left", vertical="center", indent=2), merge=f"B2:{L(NCOL)}2")
        put("B3", f"{before_label}  →  {after_label}", f(12, True, ORANGE), GREEN,
            Alignment(horizontal="left", vertical="center", indent=2), merge=f"B3:{L(NCOL)}3")
        put("A6", "  OPEN PO — BEFORE vs AFTER (CLOSED, NEW, STILL OPEN) · all figures are live formulas over the "
                  "Before Data / After Data sheets", f(12, True, ORANGE), GREEN, CEN, merge=f"A6:{L(NCOL)}6")
        ws.row_dimensions[6].height = 24
        put("A7", "Closure % = Closed ÷ Open PO Before   ·   Net % = (After − Before) ÷ Before",
            f(10, True), KH30, CEN, merge=f"A7:{L(NCOL)}7")
        ws.row_dimensions[7].height = 22

        # ── ① table by year (built first; the KPI strip links to its total row) ──
        r0 = 15
        first = r0 + 2
        tr = first + 3
        # KPI strip rows 8-12 linked to the year-table totals
        paint(8, 12, 1, NCOL, GREEN)
        for r in range(8, 13):
            ws.row_dimensions[r].height = 30
        aged_cnt = (f'=COUNTIFS({A("Open PO Age Category")},"=> 6 Months",{A_STAT},{OPEN_ORDER})' if aged_col else 0)
        aged_sp = (f'=SUMIFS({A_AMT},{A("Open PO Age Category")},"=> 6 Months",{A_STAT},{OPEN_ORDER})' if aged_col else 0)
        strip = [
            (1, 2, "OPEN POs", "BEFORE", f"=B{tr}", "Open PO Spend — Before", f"=C{tr}", "FFFFFF", INT, SAR),
            (3, 4, "CLOSED", "Closed POs", f"=D{tr}", "Closed PO Spend", f"=E{tr}", "DCEECE", INT, SAR),
            (5, 6, "CLOSURE RATE", "Closed ÷ Open Before", f"=F{tr}", "Spend closed %", f"=G{tr}", "DCEECE", PCT, PCT),
            (7, 8, "NEW", "New Open POs", f"=H{tr}", "New Open PO Spend", f"=I{tr}", "E68C8C", INT, SAR),
            (9, 10, "OPEN POs", "AFTER", f"=J{tr}", "Open PO Spend — After", f"=K{tr}", "FFFFFF", INT, SAR),
            (11, 13, "NET CHANGE", "After − Before", f"=L{tr}", "Spend Change", f"=N{tr}", ORANGE, SIGN, SAR_SIGN),
            (14, 16, "STILL OPEN", "Open in both files", f"=B{tr}-D{tr}", "Still open %", f"=IFERROR((B{tr}-D{tr})/B{tr},0)", "DCEECE", INT, PCT),
            (17, 21, "AGED > 6 MONTHS", "Open PO > 6 Months (After)", aged_cnt, "Open PO Spend > 6 Months", aged_sp, "E68C8C", INT, SAR),
        ]
        for c1, c2, l1, l2, v1, l3, v2, vc, nf1, nf2 in strip:
            for r in range(8, 13):
                if c2 > c1:
                    ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
            a = L(c1)
            al = Alignment(horizontal="left", vertical="center", indent=1)
            put(f"{a}8", l1, f(12, True, "FFFFFF"), GREEN, al)
            put(f"{a}9", l2, f(10, True, GR30), GREEN, al)
            put(f"{a}10", v1, f(16, True, vc), GREEN, al, nf1)
            put(f"{a}11", l3, f(10, True, GR30), GREEN, al)
            put(f"{a}12", v2, f(11, True, ORANGE if nf2 in (SAR, SAR_SIGN) else "FFFFFF"), GREEN, al, nf2)

        bar(r0, "①  OPEN PO — BEFORE vs AFTER BY YEAR")
        hdr = ["Year", "Open PO Before", "Open PO Spend Before (SAR)", "Closed", "Closed Spend (SAR)",
               "Closure % (count)", "Closure % (spend)", "New", "New Spend (SAR)", "Open PO After",
               "Open PO Spend After (SAR)", "Net Change", "Net Change %", "Spend Change (SAR)", "% of Open After"]
        ws.row_dimensions[r0 + 1].height = 34
        for i, h in enumerate(hdr, 1):
            put(f"{L(i)}{r0 + 1}", h, f(11, True, "FFFFFF"), GREEN, CEN)
        for n, y in enumerate(years):
            r = first + n
            ws.row_dimensions[r].height = 18
            yc = f"$A{r}"
            cells = [
                (y, None),
                (f"=COUNTIFS({B_YEAR},{yc},{B_STAT},{OPEN_ORDER})", INT),
                (f"=SUMIFS({B_AMT},{B_YEAR},{yc},{B_STAT},{OPEN_ORDER})", SAR),
                (f'=COUNTIFS({B_YEAR},{yc},{B_OUT},"Closed")', INT),
                (f'=SUMIFS({B_AMT},{B_YEAR},{yc},{B_OUT},"Closed")', SAR),
                (f"=IFERROR(D{r}/B{r},0)", PCT),
                (f"=IFERROR(E{r}/C{r},0)", PCT),
                (f'=COUNTIFS({A_YEAR},{yc},{A_OUT},"New")', INT),
                (f'=SUMIFS({A_AMT},{A_YEAR},{yc},{A_OUT},"New")', SAR),
                (f"=COUNTIFS({A_YEAR},{yc},{A_STAT},{OPEN_ORDER})", INT),
                (f"=SUMIFS({A_AMT},{A_YEAR},{yc},{A_STAT},{OPEN_ORDER})", SAR),
                (f"=J{r}-B{r}", SIGN),
                (f"=IFERROR(L{r}/B{r},0)", PCT),
                (f"=K{r}-C{r}", SAR_SIGN),
                (f"=IFERROR(J{r}/$J${tr},0)", PCT),
            ]
            for i, (v, nf) in enumerate(cells, 1):
                put(f"{L(i)}{r}", v, f(10, i == 1 or nf in (SAR, SAR_SIGN)), "FFFFFF",
                    LEFT if i == 1 else CEN, nf, border=LINE)
        ws.row_dimensions[tr].height = 22
        put(f"A{tr}", "TOTAL", f(11, True, "FFFFFF"), GREEN, LEFT)
        for i in range(2, 16):
            col = L(i)
            if i == 6:
                v = f"=IFERROR(D{tr}/B{tr},0)"
            elif i == 7:
                v = f"=IFERROR(E{tr}/C{tr},0)"
            elif i == 13:
                v = f"=IFERROR(L{tr}/B{tr},0)"
            elif i == 15:
                v = f"=IFERROR(J{tr}/$J${tr},0)"
            else:
                v = f"=SUM({col}{first}:{col}{first + 2})"
            nf = (PCT if i in (6, 7, 13, 15) else SAR_SIGN if i == 14 else SIGN if i == 12
                  else SAR if i in (3, 5, 9, 11) else INT)
            put(f"{col}{tr}", v, f(11, True, ORANGE if nf in (SAR, SAR_SIGN) else "FFFFFF"), GREEN, CEN, nf)

        # ── ② / ③ sector x year and entity x year ──
        def matrix(top, title, label, rows, ent_rng_b, ent_rng_a, swatch):
            bar(top, title)
            h1, h2 = top + 1, top + 2
            ws.row_dimensions[h1].height, ws.row_dimensions[h2].height = 24, 32
            paint(h1, h2, 1, NCOL, GREEN)
            ws.merge_cells(f"A{h1}:A{h2}")
            put(f"A{h1}", label, f(11, True, "FFFFFF"), GREEN, CEN)
            sub = ["Before", "Closed", "Closed %", "After"]
            for n, y in enumerate(years):
                c1 = 2 + 4 * n
                put(f"{L(c1)}{h1}", y, f(11, True, "FFFFFF"), GREEN, CEN, merge=f"{L(c1)}{h1}:{L(c1 + 3)}{h1}")
                for j, t in enumerate(sub):
                    put(f"{L(c1 + j)}{h2}", t, f(11, True, "FFFFFF"), GREEN, CEN)
            put(f"N{h1}", f"ALL YEARS ({y0}–{y2})", f(11, True, "FFFFFF"), GREEN, CEN, merge=f"N{h1}:R{h1}")
            for j, t in enumerate(["Before", "Closed", "Closed %", "New", "After"]):
                put(f"{L(14 + j)}{h2}", t, f(11, True, "FFFFFF"), GREEN, CEN)
            put(f"S{h1}", "Open PO Spend (SAR)", f(11, True, "FFFFFF"), GREEN, CEN, merge=f"S{h1}:U{h1}")
            for j, t in enumerate(["Before", "After", "Change"]):
                put(f"{L(19 + j)}{h2}", t, f(11, True, "FFFFFF"), GREEN, CEN)
            fr = h2 + 1
            for n, (shown, key) in enumerate(rows):
                r = fr + n
                ws.row_dimensions[r].height = 18
                put(f"A{r}", shown, f(10, True, "FFFFFF"), swatch(key), LEFT)
                kc = f'"{key}"'
                for m, y in enumerate(years):
                    c1 = 2 + 4 * m
                    yc = f"{L(c1)}${h1}"
                    put(f"{L(c1)}{r}", f"=COUNTIFS({ent_rng_b},{kc},{B_YEAR},{yc},{B_STAT},{OPEN_ORDER})", f(), "FFFFFF", CEN, INT, border=LINE)
                    put(f"{L(c1 + 1)}{r}", f'=COUNTIFS({ent_rng_b},{kc},{B_YEAR},{yc},{B_OUT},"Closed")', f(), "FFFFFF", CEN, INT, border=LINE)
                    put(f"{L(c1 + 2)}{r}", f"=IFERROR({L(c1 + 1)}{r}/{L(c1)}{r},0)", f(), "FFFFFF", CEN, PCT, border=LINE)
                    put(f"{L(c1 + 3)}{r}", f"=COUNTIFS({ent_rng_a},{kc},{A_YEAR},{yc},{A_STAT},{OPEN_ORDER})", f(), "FFFFFF", CEN, INT, border=LINE)
                put(f"N{r}", f"=B{r}+F{r}+J{r}", f(10, True), "FFFFFF", CEN, INT, border=LINE)
                put(f"O{r}", f"=C{r}+G{r}+K{r}", f(10, True), "FFFFFF", CEN, INT, border=LINE)
                put(f"P{r}", f"=IFERROR(O{r}/N{r},0)", f(10, True), "FFFFFF", CEN, PCT, border=LINE)
                newf = "+".join(f'COUNTIFS({ent_rng_a},{kc},{A_YEAR},{L(2 + 4 * m)}${h1},{A_OUT},"New")' for m in range(3))
                put(f"Q{r}", "=" + newf, f(10, True), "FFFFFF", CEN, INT, border=LINE)
                put(f"R{r}", f"=E{r}+I{r}+M{r}", f(10, True), "FFFFFF", CEN, INT, border=LINE)
                spb = "+".join(f"SUMIFS({B_AMT},{ent_rng_b},{kc},{B_YEAR},{L(2 + 4 * m)}${h1},{B_STAT},{OPEN_ORDER})" for m in range(3))
                spa = "+".join(f"SUMIFS({A_AMT},{ent_rng_a},{kc},{A_YEAR},{L(2 + 4 * m)}${h1},{A_STAT},{OPEN_ORDER})" for m in range(3))
                put(f"S{r}", "=" + spb, f(), "FFFFFF", CEN, INT, border=LINE)
                put(f"T{r}", "=" + spa, f(), "FFFFFF", CEN, INT, border=LINE)
                put(f"U{r}", f"=T{r}-S{r}", f(10, True), "FFFFFF", CEN, SIGN, border=LINE)
            lr = fr + len(rows) - 1
            tot = lr + 1
            ws.row_dimensions[tot].height = 22
            put(f"A{tot}", "TOTAL", f(11, True, "FFFFFF"), GREEN, LEFT)
            for i in range(2, NCOL + 1):
                col = L(i)
                pct = i in [4 + 4 * m for m in range(3)] or i == 16
                if i in [4 + 4 * m for m in range(3)]:
                    v = f"=IFERROR({L(i - 1)}{tot}/{L(i - 2)}{tot},0)"
                elif i == 16:
                    v = f"=IFERROR(O{tot}/N{tot},0)"
                else:
                    v = f"=SUM({col}{fr}:{col}{lr})"
                put(f"{col}{tot}", v, f(11, True, ORANGE if i >= 19 else "FFFFFF"), GREEN, CEN,
                    PCT if pct else SIGN if i == 21 else INT)
            return fr, lr, tot

        sw = {v: SECTOR_THEMES[v.lower()]["swatch"] for _, v in SECTOR_ROWS}
        s_top = tr + 2
        s_fr, s_lr, s_tot = matrix(s_top, "②  OPEN PO BY SECTOR × YEAR — BEFORE vs AFTER", "Sector", SECTOR_ROWS,
                                   B_SEC, A_SEC, lambda key: sw.get(key, GREEN))
        ent_list = sorted(set(bdf["Entity"].dropna().astype(str)) | set(adf["Entity"].dropna().astype(str)))
        ent_sector = {}
        for src in (bdf, adf):
            for e, sct in src[["Entity", "Sector"]].dropna().drop_duplicates("Entity").itertuples(index=False):
                ent_sector.setdefault(str(e), sct)
        e_top = s_tot + 2
        e_fr, e_lr, e_tot = matrix(e_top, "③  OPEN PO BY ENTITY × YEAR — BEFORE vs AFTER", "Entity",
                                   [(e, e) for e in ent_list], B_ENT, A_ENT,
                                   lambda key: sector_theme(ent_sector.get(key, ""))["swatch"])

        # ── ④ charts: sized from the real column widths so they never overlap ──
        c_top = e_tot + 2
        bar(c_top, f"④  OPEN PO CHARTS — BEFORE vs AFTER ({y0} TO {y2})")

        def span_cm(c1, c2):
            units = [30 if c == 1 else 17 for c in range(c1, c2 + 1)]
            return sum(u * 7 + 5 for u in units) / 37.8 - 0.4

        def chart(title, ser_cols, cat_rows, anchor, wcm, hcm, rows, labels, fmt=None, names=("Before", "After")):
            ch = BarChart()
            ch.type, ch.grouping = "col", "clustered"
            for col in ser_cols:
                ch.add_data(Reference(ws, min_col=col, min_row=rows[0], max_row=rows[1]), titles_from_data=False)
            ch.set_categories(Reference(ws, min_col=1, min_row=cat_rows[0], max_row=cat_rows[1]))
            for s_, nm, colr in zip(ch.series, names, ("889985", ORANGE)):
                s_.tx = SeriesLabel(v=nm)
                s_.graphicalProperties.solidFill = colr
                s_.graphicalProperties.line.solidFill = colr
                if labels:
                    s_.dLbls = DataLabelList()
                    s_.dLbls.showVal = True
                    s_.dLbls.showSerName = s_.dLbls.showCatName = s_.dLbls.showLegendKey = False
            ch.title = title
            ch.width, ch.height = wcm, hcm
            ch.legend.position = "b"
            ch.x_axis.delete = ch.y_axis.delete = False
            if fmt:
                ch.y_axis.number_format = fmt
            ws.add_chart(ch, anchor)

        cr = c_top + 1
        yr = (first, first + 2)
        chart("OPEN PO — BEFORE vs AFTER BY YEAR", [2, 10], yr, f"A{cr}", span_cm(1, 4), 8.2, yr, True)
        chart("OPEN PO SPEND — BEFORE vs AFTER (SAR M)", [3, 11], yr, f"E{cr}", span_cm(5, 10), 8.2, yr, False, '0,,"M"')
        chart("OPEN PO BY SECTOR — BEFORE vs AFTER", [14, 18], (s_fr, s_lr), f"K{cr}", span_cm(11, 21), 8.2, (s_fr, s_lr), True)
        chart("OPEN PO BY ENTITY — BEFORE vs AFTER", [14, 18], (e_fr, e_lr), f"A{cr + 17}", span_cm(1, 21), 10, (e_fr, e_lr), False)

        # ── data sheets with the match formulas ──
        def data_sheet(name, df, cols, stat_col, out_col, other, other_key_col, other_stat_col, stat_hdr, mode):
            df.to_excel(w, index=False, sheet_name=name)
            s = w.sheets[name]
            n = len(df)
            s.freeze_panes = "A2"
            hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            for cell in s[1]:
                cell.fill, cell.font = fill(GREEN), hdr_font
            s[f"{stat_col}1"], s[f"{out_col}1"] = stat_hdr, "Outcome"
            for c in (stat_col, out_col):
                s[f"{c}1"].fill, s[f"{c}1"].font = fill(ORANGE), hdr_font
            key_l = L(cols.index(KEY) + 1)
            pstat_l = L(cols.index("PO status") + 1)
            for r in range(2, n + 2):
                s[f"{stat_col}{r}"] = (f'=IFERROR(INDEX(\'{other}\'!${other_stat_col}:${other_stat_col},'
                                       f'MATCH(${key_l}{r},\'{other}\'!${other_key_col}:${other_key_col},0)),"Not in {other.split()[0]}")')
                if mode == "before":
                    s[f"{out_col}{r}"] = (f'=IF(${pstat_l}{r}="Open order",IF(${stat_col}{r}="Open order","Still open","Closed"),"")')
                else:
                    s[f"{out_col}{r}"] = (f'=IF(${pstat_l}{r}="Open order",IF(${stat_col}{r}="Open order","Still open","New"),"")')
            for i, c in enumerate(cols, 1):
                s.column_dimensions[L(i)].width = min(max(len(str(c)) + 4, 14), 40)
            s.column_dimensions[stat_col].width = s.column_dimensions[out_col].width = 18
            s.auto_filter.ref = f"A1:{out_col}{n + 1}"

        data_sheet(BEFORE_SHEET, bdf, cols_b, b_stat_col, b_out_col, AFTER_SHEET, al_[KEY],
                   al_["PO status"], "After Status", "before")
        data_sheet(AFTER_SHEET, adf, cols_a, a_stat_col, a_out_col, BEFORE_SHEET, bl[KEY],
                   bl["PO status"], "Before Status", "after")

        # static snapshot lists
        for name, key, color in (("Closed POs", "closed", "3B6D11"), ("New POs", "new", "A32D2D"),
                                 ("Still Open", "still", GREEN)):
            df = res[key]
            if df.empty:
                df = pd.DataFrame({"Info": ["No POs in this group"]})
            df.to_excel(w, index=False, sheet_name=name)
            s = w.sheets[name]
            s.sheet_properties.tabColor = color
            s.freeze_panes = "A2"
            s.auto_filter.ref = s.dimensions
            for cell in s[1]:
                cell.fill, cell.font = fill(GREEN), Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            for i, col in enumerate(df.columns, 1):
                n_ = df[col].astype(str).str.len().head(300).max() if len(df) else 12
                s.column_dimensions[L(i)].width = min(max(len(str(col)) + 4, n_ + 2, 12), 50)
        order = ["Before vs After", "Closed POs", "New POs", "Still Open", BEFORE_SHEET, AFTER_SHEET]
        w.book._sheets = [w.book[n] for n in order]
        w.book.active = 0
        w.book.calculation.fullCalcOnLoad = True
    return out.getvalue()
