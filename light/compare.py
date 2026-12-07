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


def compare_open_pos(before: pd.DataFrame, after: pd.DataFrame) -> dict:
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

    def by(col):
        if col == "Year":
            for d in (b_open, closed, new, a_open):
                if "Year" not in d.columns and "Create Date" in d.columns:
                    d["Year"] = pd.to_datetime(d["Create Date"], errors="coerce").dt.year
        parts = {}
        for name, d in (("Open Before", b_open), ("Closed", closed), ("New", new), ("Open After", a_open)):
            if col not in d.columns:
                return pd.DataFrame()
            parts[name] = d.groupby(col).size()
        for name, d in (("Spend Before", b_open), ("Spend After", a_open)):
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

    def clean(d):
        return d.drop(columns=[c for c in ("_open", "_amt") if c in d.columns]).reset_index(drop=True)

    return {"kpis": kpis, "by_sector": by("Sector"), "by_entity": by("Entity"), "by_year": by("Year"),
            "closed": clean(closed), "new": clean(new), "still": clean(still)}


# ── Excel report ──────────────────────────────────────────────────────────────
GREEN, ORANGE, KH30 = "243322", "C57E1F", "D9DED9"


def to_comparison_excel(res: dict, before_label="Before", after_label="After", logo_path=None) -> bytes:
    from openpyxl.chart import BarChart, Reference
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter as L

    def fill(c):
        return PatternFill(start_color=c, end_color=c, fill_type="solid")

    def f(sz=10, b=False, color=GREEN):
        return Font(name="Calibri", size=sz, bold=b, color=color)

    k = res["kpis"]
    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        ws = w.book.create_sheet("Comparison Summary")
        w.book.remove(w.book["Sheet"]) if "Sheet" in w.book.sheetnames else None
        ws.sheet_view.showGridLines = False
        ws.sheet_properties.tabColor = GREEN
        for col, wd in zip("ABCDEFGHIJK", [30, 13, 13, 13, 13, 16, 18, 18, 18, 13, 3]):
            ws.column_dimensions[col].width = wd
        ncol = 10

        def paint(r1, r2, c1, c2, color):
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    ws.cell(row=r, column=c).fill = fill(color)

        paint(1, 4, 1, ncol, GREEN)
        for r, h in {1: 6, 2: 36, 3: 24, 4: 8}.items():
            ws.row_dimensions[r].height = h
        ws.merge_cells("A2:A3")
        lg = logo_file(sector_theme("corporate"), True) or logo_path
        if lg:
            try:
                img = XLImage(lg); img.width, img.height = 200, 76; img.anchor = "A1"; ws.add_image(img)
            except Exception:
                pass
        ws.merge_cells("B2:J2"); ws.merge_cells("B3:J3")
        ws["B2"].value = "Open PO — Before vs After Comparison"
        ws["B2"].font, ws["B2"].alignment = f(20, True, "FFFFFF"), Alignment(horizontal="center", vertical="center")
        ws["B3"].value = f"{before_label}  →  {after_label}"
        ws["B3"].font, ws["B3"].alignment = f(12, True, ORANGE), Alignment(horizontal="center", vertical="center")

        # KPI strip rows 6-9: 5 blocks of 2 columns
        paint(6, 9, 1, ncol, GREEN)
        blocks = [
            ("OPEN POs — BEFORE", k["open_before"], f"SAR {k['spend_before']/1e6:,.2f}M", "FFFFFF"),
            ("CLOSED", k["closed"], f"{k['closure_rate']:.1%} of Before · SAR {k['spend_closed']/1e6:,.2f}M", "DCEECE"),
            ("NEW", k["new"], f"SAR {k['spend_new']/1e6:,.2f}M", "E68C8C"),
            ("OPEN POs — AFTER", k["open_after"], f"SAR {k['spend_after']/1e6:,.2f}M", "FFFFFF"),
            ("NET CHANGE", k["net_change"], f"SAR {k['spend_change']/1e6:+,.2f}M", ORANGE),
        ]
        for i, (lab, val, sub, col) in enumerate(blocks):
            c1 = 1 + 2 * i if i else 1
            c1 = [1, 3, 5, 7, 9][i]
            c2 = [2, 4, 6, 8, 10][i]
            for r in range(6, 10):
                ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
            al = Alignment(horizontal="center", vertical="center")
            ws.cell(row=6, column=c1, value=lab).font = f(8, True, "BDC1BC")
            ws.cell(row=7, column=c1, value=val).font = f(22, True, col)
            ws.cell(row=7, column=c1).number_format = "#,##0;-#,##0;0"
            ws.cell(row=8, column=c1, value=sub).font = f(9, True, "BDC1BC")
            for r in range(6, 10):
                ws.cell(row=r, column=c1).alignment = al
        for r, h in {6: 18, 7: 34, 8: 18, 9: 8}.items():
            ws.row_dimensions[r].height = h

        row = 11
        chart_specs = []
        for title, key, label in (("① BY SECTOR", "by_sector", "Sector"), ("② BY ENTITY", "by_entity", "Entity"),
                                  ("③ BY YEAR", "by_year", "Year")):
            t = res[key]
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
            c = ws.cell(row=row, column=1, value=f"{title} — Open POs {before_label} vs {after_label}")
            c.font, c.fill, c.alignment = f(13, True), fill(KH30), Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[row].height = 24
            row += 1
            if t.empty:
                row += 2
                continue
            hdr = [label, "Open Before", "Closed", "New", "Open After", "Net Change", "Spend Before (SAR)",
                   "Spend After (SAR)", "Spend Change (SAR)", "Closure Rate"]
            for i, h in enumerate(hdr, 1):
                c = ws.cell(row=row, column=i, value=h)
                c.font, c.fill = f(10, True, "FFFFFF"), fill(GREEN)
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.row_dimensions[row].height = 30
            first = row + 1
            for _, r in t.iterrows():
                row += 1
                vals = [r[label], r["Open Before"], r["Closed"], r["New"], r["Open After"], r["Net Change"],
                        r["Spend Before"], r["Spend After"], r["Spend Change"], r["Closure Rate"]]
                fm = [None, "#,##0", "#,##0", "#,##0", "#,##0", "+#,##0;-#,##0;0", "#,##0", "#,##0",
                      "+#,##0;-#,##0;0", "0.0%"]
                for i, (v, nf) in enumerate(zip(vals, fm), 1):
                    c = ws.cell(row=row, column=i, value=v)
                    c.font = f(10, i == 1)
                    c.alignment = Alignment(horizontal="left" if i == 1 else "center", vertical="center", indent=1 if i == 1 else 0)
                    if nf:
                        c.number_format = nf
            last = row
            row += 1
            tot = [("TOTAL", None)] + [(None, i) for i in range(2, 11)]
            ws.cell(row=row, column=1, value="TOTAL")
            for i in range(2, 10):
                ws.cell(row=row, column=i, value=f"=SUM({L(i)}{first}:{L(i)}{last})")
            ws.cell(row=row, column=10, value=f"=IFERROR(C{row}/B{row},0)")
            for i in range(1, 11):
                c = ws.cell(row=row, column=i)
                c.font, c.fill = f(11, True, "FFFFFF"), fill(GREEN)
                c.alignment = Alignment(horizontal="left" if i == 1 else "center", vertical="center", indent=1 if i == 1 else 0)
                c.number_format = ("#,##0" if i in (2, 3, 4, 5, 7, 8) else "+#,##0;-#,##0;0" if i in (6, 9)
                                   else "0.0%" if i == 10 else "General")
            chart_specs.append((label, first, last))
            row += 3

        # charts: Before vs After per sector and per entity (placed under the tables, no overlap)
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
        c = ws.cell(row=row, column=1, value="④ CHARTS — OPEN POs BEFORE vs AFTER")
        c.font, c.fill, c.alignment = f(13, True), fill(KH30), Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[row].height = 24
        top = row + 2
        for n, (label, first, last) in enumerate(chart_specs[:2]):
            ch = BarChart()
            ch.type, ch.grouping = "col", "clustered"
            for col, colr in ((2, "889985"), (5, ORANGE)):
                ch.add_data(Reference(ws, min_col=col, min_row=first - 1, max_row=last), titles_from_data=True)
            ch.set_categories(Reference(ws, min_col=1, min_row=first, max_row=last))
            for s, colr in zip(ch.series, ("889985", ORANGE)):
                s.graphicalProperties.solidFill = colr
                s.graphicalProperties.line.solidFill = colr
            ch.title = f"OPEN POs BEFORE vs AFTER — BY {label.upper()}"
            ch.legend.position = "b"
            ch.x_axis.delete = ch.y_axis.delete = False
            ch.width, ch.height = (17, 8.5) if n == 0 else (28, 8.5)
            ws.add_chart(ch, f"A{top}" if n == 0 else f"A{top + 19}")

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
                s.column_dimensions[L(i)].width = min(max(len(str(col)) + 4, df[col].astype(str).str.len().head(300).max() + 2
                                                         if len(df) else 12, 12), 50)
        w.book.move_sheet("Comparison Summary", offset=-w.book.sheetnames.index("Comparison Summary"))
        w.book.active = 0
    return out.getvalue()
