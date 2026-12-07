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

    return {"kpis": kpis, "years": years, "by_sector": by("Sector"), "by_entity": by("Entity"),
            "by_year": by("Year"), "sector_year": matrix("Sector"), "entity_year": matrix("Entity"),
            "closed": clean(closed), "new": clean(new), "still": clean(still)}


# ── Excel report: same layout as the PO Summary Report's Executive Summary, Before vs After ─────
GREEN, ORANGE, KH30, GREY, GR30 = "243322", "C57E1F", "D9DED9", "6E706E", "BDC1BC"
SECTOR_ROWS = [("CORPORATE", "Corporate"), ("E&C SECTOR", "E&C Sector"),
               ("INDUSTRIAL SECTOR", "Industrial Sector"), ("REAL ESTATE SECTOR", "Real Estate Sector"),
               ("SUPPORTING SERVICES SECTOR", "Supporting Services Sector")]


def to_comparison_excel(res: dict, before_label="Before", after_label="After", logo_path=None) -> bytes:
    from openpyxl.chart import BarChart, Reference
    from openpyxl.chart.series import SeriesLabel
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as L

    from .branding import SECTOR_THEMES

    k, years = res["kpis"], res["years"]
    y0, y2 = years[0], years[2]

    def fill(c):
        return PatternFill(start_color=c, end_color=c, fill_type="solid")

    def f(sz=10, b=False, color=GREEN):
        return Font(name="Calibri", size=sz, bold=b, color=color)

    CEN = Alignment(horizontal="center", vertical="center", wrap_text=True)
    LEFT = Alignment(horizontal="left", vertical="center", indent=1)
    LINE = Border(bottom=Side(style="thin", color=KH30))
    SIGN = "+#,##0;-#,##0;0"

    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        ws = w.book.create_sheet("Before vs After")
        if "Sheet" in w.book.sheetnames:
            del w.book["Sheet"]
        ws.sheet_view.showGridLines = False
        ws.sheet_properties.tabColor = GREEN
        for col, wd in zip("ABCDEFGHIJKLM", [44.8, 13, 21, 13, 21, 13, 21, 13, 21, 14, 21, 21, 21]):
            ws.column_dimensions[col].width = wd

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
            put(f"A{r}", text, f(13, True), KH30, CEN, merge=f"A{r}:M{r}")
            ws.row_dimensions[r].height = 26

        # banner
        paint(1, 4, 1, 13, GREEN)
        for r, h in {1: 6, 2: 36, 3: 24, 4: 8}.items():
            ws.row_dimensions[r].height = h
        ws.merge_cells("A2:A3")
        lg = logo_file(sector_theme("corporate"), True) or logo_path
        if lg:
            try:
                img = XLImage(lg); img.width, img.height = 215, 82; img.anchor = "A1"; ws.add_image(img)
            except Exception:
                pass
        put("B2", "Open Purchase Order — Before vs After Report", f(20, True, "FFFFFF"), GREEN,
            Alignment(horizontal="center", vertical="center"), merge="B2:K2")
        put("B3", f"{before_label}  →  {after_label}", f(12, True, ORANGE), GREEN,
            Alignment(horizontal="center", vertical="center"), merge="B3:K3")

        put("A6", f"  OPEN PO — BEFORE vs AFTER (OPENED, CLOSED, NEW)", f(14, True, ORANGE), GREEN, CEN, merge="A6:M6")
        ws.row_dimensions[6].height = 22
        put("A7", f"BEFORE  {before_label}   →   AFTER  {after_label}", f(11, True), KH30, CEN)
        ws.row_dimensions[7].height = 26
        paint(8, 12, 1, 13, GREEN)
        for r in range(8, 13):
            ws.row_dimensions[r].height = 30
        M = lambda v: f"SAR {v:,.0f}"
        blocks = [
            ("A", None, "OPEN POs", "BEFORE", k["open_before"], "Open PO Spend — Before", k["spend_before"], "FFFFFF"),
            ("B", "C", "CLOSED", "Closed POs", k["closed"], "Closed PO Spend", k["spend_closed"], "DCEECE"),
            ("D", "E", "NEW", "New Open POs", k["new"], "New Open PO Spend", k["spend_new"], "E68C8C"),
            ("F", "G", "OPEN POs", "AFTER", k["open_after"], "Open PO Spend — After", k["spend_after"], "FFFFFF"),
            ("H", "I", "NET CHANGE", "After − Before", k["net_change"], "Spend Change", k["spend_change"], ORANGE),
            ("J", "K", "RATES", "Closure Rate", k["closure_rate"], "Still Open", k["still_open"], "DCEECE"),
            ("L", "M", "AGED > 6 MONTHS", "Open PO > 6 Months (After)", k["aged_after"],
             "Open PO Spend > 6 Months", k["aged_spend_after"], "E68C8C"),
        ]
        for a, b, l1, l2, v1, l3, v2, vc in blocks:
            for r in range(8, 13):
                if b:
                    ws.merge_cells(f"{a}{r}:{b}{r}")
            al = Alignment(horizontal="left", vertical="center")
            rate = a == "J"
            put(f"{a}8", l1, f(12, True, "FFFFFF"), GREEN, al)
            put(f"{a}9", l2, f(10, True, GR30), GREEN, al)
            put(f"{a}10", v1, f(16, True, vc), GREEN, al, "0.0%" if rate else (SIGN if a == "H" else "#,##0"))
            put(f"{a}11", l3, f(10, True, GR30), GREEN, al)
            put(f"{a}12", v2, f(11, True, ORANGE if not rate else "FFFFFF"), GREEN, al,
                "#,##0" if rate else ('[$SAR]\\ +#,##0;[$SAR]\\ -#,##0' if a == "H" else "[$SAR]\\ #,##0"))

        # ① by year
        r0 = 14
        bar(r0, "①  OPEN PO — BEFORE vs AFTER BY YEAR")
        hdr = ["Year", "Open PO Before", "Open PO Spend Before (SAR)", "Closed", "Closed Spend (SAR)", "New",
               "New Spend (SAR)", "Open PO After", "Open PO Spend After (SAR)", "Net Change",
               "Spend Change (SAR)", "Closure Rate", "% of Open After"]
        ws.row_dimensions[r0 + 1].height = 32
        for i, h in enumerate(hdr, 1):
            put(f"{L(i)}{r0 + 1}", h, f(11, True, "FFFFFF"), GREEN, CEN)
        yt = res["by_year"].set_index("Year") if not res["by_year"].empty else pd.DataFrame()
        first = r0 + 2
        for n, y in enumerate(years):
            r = first + n
            ws.row_dimensions[r].height = 18
            row = yt.loc[str(y)] if str(y) in yt.index else None
            g = (lambda c: 0 if row is None else row[c])
            vals = [y, g("Open Before"), g("Spend Before"), g("Closed"), g("Spend Closed"), g("New"), g("Spend New"),
                    g("Open After"), g("Spend After"), g("Net Change"), g("Spend Change"), g("Closure Rate"),
                    f"=IFERROR(H{r}/$H${first + 3},0)"]
            fm = [None, "#,##0", "#,##0\\ [$SAR]", "#,##0", "#,##0\\ [$SAR]", "#,##0", "#,##0\\ [$SAR]", "#,##0",
                  "#,##0\\ [$SAR]", SIGN, SIGN + "\\ [$SAR]", "0.0%", "0.0%"]
            for i, (v, nf) in enumerate(zip(vals, fm), 1):
                put(f"{L(i)}{r}", v, f(10, i == 1 or i in (3, 5, 7, 9, 11)), "FFFFFF",
                    LEFT if i == 1 else CEN, nf, border=LINE)
        tr = first + 3
        ws.row_dimensions[tr].height = 22
        put(f"A{tr}", "TOTAL", f(11, True, "FFFFFF"), GREEN, LEFT)
        for i in range(2, 12):
            col = L(i)
            spend = i in (3, 5, 7, 9, 11)
            put(f"{col}{tr}", f"=SUM({col}{first}:{col}{first + 2})", f(11, True, ORANGE if spend else "FFFFFF"),
                GREEN, CEN, ("#,##0\\ [$SAR]" if spend else "#,##0") if i != 10 else SIGN)
        put(f"L{tr}", f"=IFERROR(D{tr}/B{tr},0)", f(11, True, "FFFFFF"), GREEN, CEN, "0.0%")
        put(f"M{tr}", f"=IFERROR(H{tr}/$H${tr},0)", f(11, True, "FFFFFF"), GREEN, CEN, "0.0%")

        # ② / ③ sector x year, entity x year: Before / After per year
        def matrix(top, title, label, rows, data, swatch):
            bar(top, title)
            h1, h2 = top + 1, top + 2
            ws.row_dimensions[h1].height, ws.row_dimensions[h2].height = 24, 32
            paint(h1, h2, 1, 13, GREEN)
            ws.merge_cells(f"A{h1}:A{h2}")
            put(f"A{h1}", label, f(11, True, "FFFFFF"), GREEN, CEN)
            for n, y in enumerate(years):
                c1 = 2 + 2 * n
                put(f"{L(c1)}{h1}", y, f(11, True, "FFFFFF"), GREEN, CEN, merge=f"{L(c1)}{h1}:{L(c1 + 1)}{h1}")
                put(f"{L(c1)}{h2}", "Before", f(11, True, "FFFFFF"), GREEN, CEN)
                put(f"{L(c1 + 1)}{h2}", "After", f(11, True, "FFFFFF"), GREEN, CEN)
            put(f"H{h1}", f"ALL YEARS ({y0}–{y2})", f(11, True, "FFFFFF"), GREEN, CEN, merge=f"H{h1}:J{h1}")
            for c, t in (("H", "Before"), ("I", "After"), ("J", "Closed")):
                put(f"{c}{h2}", t, f(11, True, "FFFFFF"), GREEN, CEN)
            put(f"K{h1}", "Open PO Spend (SAR)", f(11, True, "FFFFFF"), GREEN, CEN, merge=f"K{h1}:M{h1}")
            for c, t in (("K", "Before"), ("L", "After"), ("M", "Change")):
                put(f"{c}{h2}", t, f(11, True, "FFFFFF"), GREEN, CEN)
            fr = h2 + 1
            d = data.set_index(label) if not data.empty else pd.DataFrame()
            for n, (shown, key) in enumerate(rows):
                r = fr + n
                ws.row_dimensions[r].height = 18
                put(f"A{r}", shown, f(10, True, "FFFFFF"), swatch(key), LEFT)
                x = d.loc[key] if key in d.index else None
                g = (lambda c: 0 if x is None else x[c])
                for m, y in enumerate(years):
                    c1 = 2 + 2 * m
                    put(f"{L(c1)}{r}", g(f"B{y}"), f(), "FFFFFF", CEN, "#,##0", border=LINE)
                    put(f"{L(c1 + 1)}{r}", g(f"A{y}"), f(), "FFFFFF", CEN, "#,##0", border=LINE)
                put(f"H{r}", f"=B{r}+D{r}+F{r}", f(10, True), "FFFFFF", CEN, "#,##0", border=LINE)
                put(f"I{r}", f"=C{r}+E{r}+G{r}", f(10, True), "FFFFFF", CEN, "#,##0", border=LINE)
                put(f"J{r}", g("Closed"), f(), "FFFFFF", CEN, "#,##0", border=LINE)
                put(f"K{r}", g("Spend Before"), f(), "FFFFFF", CEN, "#,##0", border=LINE)
                put(f"L{r}", g("Spend After"), f(), "FFFFFF", CEN, "#,##0", border=LINE)
                put(f"M{r}", f"=L{r}-K{r}", f(10, True), "FFFFFF", CEN, SIGN, border=LINE)
            lr = fr + len(rows) - 1
            tot = lr + 1
            ws.row_dimensions[tot].height = 22
            put(f"A{tot}", "TOTAL", f(11, True, "FFFFFF"), GREEN, LEFT)
            for i in range(2, 14):
                col = L(i)
                put(f"{col}{tot}", f"=SUM({col}{fr}:{col}{lr})", f(11, True, ORANGE if i >= 11 else "FFFFFF"),
                    GREEN, CEN, SIGN if i == 13 else "#,##0")
            return fr, lr, tot

        sw = {v: SECTOR_THEMES[v.lower()]["swatch"] for _, v in SECTOR_ROWS}
        s_top = tr + 2
        s_fr, s_lr, s_tot = matrix(s_top, "②  OPEN PO BY SECTOR × YEAR — BEFORE vs AFTER", "Sector", SECTOR_ROWS,
                                   res["sector_year"], lambda key: sw.get(key, GREEN))
        ent_list = sorted(res["entity_year"]["Entity"].tolist()) if not res["entity_year"].empty else []
        ent_sector = {}
        for src in (res["closed"], res["new"], res["still"]):
            if "Entity" in src.columns and "Sector" in src.columns:
                for e, sct in src[["Entity", "Sector"]].dropna().drop_duplicates("Entity").itertuples(index=False):
                    ent_sector.setdefault(str(e), sct)
        e_top = s_tot + 2
        e_fr, e_lr, e_tot = matrix(e_top, "③  OPEN PO BY ENTITY × YEAR — BEFORE vs AFTER", "Entity",
                                   [(e, e) for e in ent_list], res["entity_year"],
                                   lambda key: sector_theme(ent_sector.get(key, ""))["swatch"])

        # ④ charts (widths match the columns they sit in, so they never overlap)
        c_top = e_tot + 2
        bar(c_top, f"④  OPEN PO CHARTS — BEFORE vs AFTER ({y0} TO {y2})")

        def chart(title, data_cols, cats, anchor, w, h, names, colors, labels=True, min_row=None, max_row=None, fmt=None):
            ch = BarChart()
            ch.type, ch.grouping = "col", "clustered"
            for col in data_cols:
                ch.add_data(Reference(ws, min_col=col, min_row=min_row, max_row=max_row), titles_from_data=False)
            ch.set_categories(Reference(ws, min_col=1, min_row=cats[0], max_row=cats[1]))
            for s_, nm, colr in zip(ch.series, names, colors):
                s_.tx = SeriesLabel(v=nm)
                s_.graphicalProperties.solidFill = colr
                s_.graphicalProperties.line.solidFill = colr
                if labels:
                    from openpyxl.chart.label import DataLabelList
                    s_.dLbls = DataLabelList()
                    s_.dLbls.showVal = True
                    s_.dLbls.showSerName = s_.dLbls.showCatName = s_.dLbls.showLegendKey = False
            ch.title = title
            ch.width, ch.height = w, h
            ch.legend.position = "b"
            ch.x_axis.delete = ch.y_axis.delete = False
            if fmt:
                ch.y_axis.number_format = fmt
            ws.add_chart(ch, anchor)

        cr = c_top + 1
        chart("OPEN PO — BEFORE vs AFTER BY YEAR", [2, 8], (first, first + 2), f"A{cr}", 14.2, 8.2,
              ["Before", "After"], ["889985", ORANGE], True, first, first + 2)
        chart("OPEN PO SPEND — BEFORE vs AFTER (SAR M)", [3, 9], (first, first + 2), f"D{cr}", 15.0, 8.2,
              ["Before", "After"], ["889985", ORANGE], False, first, first + 2, '0,,"M"')
        chart("OPEN PO BY SECTOR — BEFORE vs AFTER", [8, 9], (s_fr, s_lr), f"I{cr}", 18.8, 8.2,
              ["Before", "After"], ["889985", ORANGE], True, s_fr, s_lr)
        chart("OPEN PO BY ENTITY — BEFORE vs AFTER", [8, 9], (e_fr, e_lr), f"A{cr + 17}", 48.5, 10,
              ["Before", "After"], ["889985", ORANGE], False, e_fr, e_lr)

        # detail sheets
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
                n = df[col].astype(str).str.len().head(300).max() if len(df) else 12
                s.column_dimensions[L(i)].width = min(max(len(str(col)) + 4, n + 2, 12), 50)
        w.book.active = 0
    return out.getvalue()
