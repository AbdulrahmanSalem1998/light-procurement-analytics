"""Analysis helpers behind the dashboard: concentration, Pareto, data quality, insights.

Pure pandas, no Streamlit dependency, so every number shown in the UI can be
unit-tested (see tests/test_analytics.py).
"""
from __future__ import annotations

import pandas as pd

from .config import FX_TO_SAR

MONTH_ORDER = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
               "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
AGE_ORDER = ["≤ 1 Month", "1–3 Months", "3–6 Months", "> 6 Months"]

# HHI bands (0–10,000 scale, as used in antitrust / supplier-concentration analysis)
HHI_MODERATE, HHI_HIGH = 1500, 2500


def amount_col(df: pd.DataFrame) -> str | None:
    for c in ("Total Amount (SAR)", "Total amount"):
        if c in df.columns:
            return c
    return None


def fmt_sar(v) -> str:
    if v is None or pd.isna(v):
        return "–"
    a = abs(v)
    if a >= 1e9:
        return f"{v / 1e9:.2f}B"
    if a >= 1e6:
        return f"{v / 1e6:.2f}M"
    if a >= 1e3:
        return f"{v / 1e3:.1f}K"
    return f"{v:,.0f}"


def apply_filters(df: pd.DataFrame, selections: dict) -> pd.DataFrame:
    """selections: column -> list of allowed values. None / empty list = no restriction."""
    def norm(x):
        # 2026.0 and 2026 must compare equal (Year is float when the column has blanks)
        if isinstance(x, float) and x.is_integer():
            return str(int(x))
        return str(x)

    out = df
    for col, vals in selections.items():
        if vals and col in out.columns:
            wanted = {norm(v) for v in vals}
            out = out[out[col].map(norm).isin(wanted)]
    return out


def monthly_trend(df: pd.DataFrame, amt: str) -> pd.DataFrame:
    """Spend, PO count, average PO value and month-over-month change per calendar month."""
    if "Create Date" not in df.columns or not amt or amt not in df.columns:
        return pd.DataFrame(columns=["Period", "POs", "Spend", "Avg PO Value", "MoM Spend %"])
    d = df.dropna(subset=["Create Date"]).copy()
    d["Period"] = pd.to_datetime(d["Create Date"]).dt.to_period("M").dt.to_timestamp()
    t = d.groupby("Period").agg(POs=("Period", "size"), Spend=(amt, "sum")).reset_index()
    t["Avg PO Value"] = t["Spend"] / t["POs"]
    t["MoM Spend %"] = t["Spend"].pct_change() * 100
    return t


def pareto(df: pd.DataFrame, amt: str, by: str = "Vendor name", top: int = 20) -> pd.DataFrame:
    """Top-N groups by spend with share and cumulative share (the 80/20 view)."""
    if by not in df.columns or not amt or amt not in df.columns:
        return pd.DataFrame(columns=[by, "Spend", "Share %", "Cum %"])
    g = df.groupby(by)[amt].sum().sort_values(ascending=False)
    g = g[g > 0]
    if g.empty:
        return pd.DataFrame(columns=[by, "Spend", "Share %", "Cum %"])
    t = g.reset_index()
    t.columns = [by, "Spend"]
    t["Share %"] = t["Spend"] / t["Spend"].sum() * 100      # share of ALL spend, not just top-N
    t["Cum %"] = t["Share %"].cumsum()
    return t.head(top)


def concentration(df: pd.DataFrame, amt: str, by: str = "Vendor name") -> dict | None:
    """Top-1 / top-10 spend share and Herfindahl-Hirschman index of the supplier base."""
    if by not in df.columns or not amt or amt not in df.columns:
        return None
    g = df.groupby(by)[amt].sum()
    g = g[g > 0]
    if g.empty:
        return None
    s = (g / g.sum()).sort_values(ascending=False)
    return {
        "suppliers": int(len(g)),
        "top1": float(s.iloc[0] * 100),
        "top10": float(s.head(10).sum() * 100),
        "hhi": float((s ** 2).sum() * 10_000),
        "top_name": str(s.index[0]),
    }


def hhi_label(hhi: float) -> str:
    return ("highly concentrated" if hhi > HHI_HIGH
            else "moderately concentrated" if hhi > HHI_MODERATE else "diversified")


def single_po_suppliers(df: pd.DataFrame, by: str = "Vendor name") -> tuple[int, int]:
    """(suppliers with exactly one PO, total suppliers) – a tail-spend indicator."""
    if by not in df.columns:
        return 0, 0
    c = df.groupby(by).size()
    return int((c == 1).sum()), int(len(c))


def data_quality(df: pd.DataFrame, amt: str | None, fx_table: dict | None = None) -> pd.DataFrame:
    """One row per detected problem: Check, Rows, % of rows, Why it matters."""
    cols = ["Check", "Rows", "% of rows", "Why it matters"]
    n = len(df)
    if n == 0:
        return pd.DataFrame(columns=cols)
    fx_table = FX_TO_SAR if fx_table is None else fx_table
    issues = []

    def add(check, mask, why):
        k = int(mask.sum())
        if k:
            issues.append({"Check": check, "Rows": k, "% of rows": round(k / n * 100, 1),
                           "Why it matters": why})

    if "Currency" in df.columns and fx_table:
        known = {str(k).strip().upper() for k in fx_table}
        cur = df["Currency"].astype(str).str.strip().str.upper()
        add("Currency has no FX rate", ~cur.isin(known) & df["Currency"].notna(),
            "Spend for these POs is blank or wrong.")
    if amt and amt in df.columns:
        a = pd.to_numeric(df[amt], errors="coerce")
        add("Missing or zero amount", a.isna() | (a == 0), "Understates spend.")
        add("Negative amount", a < 0, "Credit notes or entry errors.")
    if "Main Category" in df.columns:
        add("No category mapped", df["Main Category"].isna(), "Category reporting is incomplete.")
    if "Vendor name" in df.columns:
        add("Missing vendor name", df["Vendor name"].isna(), "Supplier analysis is incomplete.")
    if "PO Number" in df.columns:
        add("Duplicate PO number", df["PO Number"].duplicated(keep=False) & df["PO Number"].notna(),
            "May double count spend (check multi-line POs).")
    if "Create Date" in df.columns:
        add("Missing create date", df["Create Date"].isna(), "Excluded from trends and aging.")
    return pd.DataFrame(issues, columns=cols)


def build_insights(df: pd.DataFrame, amt: str | None, trend: pd.DataFrame | None,
                   conc: dict | None, dq: pd.DataFrame | None) -> list[tuple[str, str, str]]:
    """Plain-language findings as (title, text, level) with level 'warn' or 'ok'."""
    out: list[tuple[str, str, str]] = []
    if len(df) == 0:
        return out

    if amt and amt in df.columns:
        if conc:
            out.append((
                "Supplier concentration",
                f"Top supplier **{conc['top_name']}** holds {conc['top1']:.1f}% of spend; the top 10 hold "
                f"{conc['top10']:.1f}% (HHI {conc['hhi']:,.0f}, {hhi_label(conc['hhi'])}).",
                "warn" if conc["hhi"] > HHI_HIGH or conc["top1"] > 30 else "ok"))
        if trend is not None and len(trend) >= 2:
            last, prev = trend.iloc[-1], trend.iloc[-2]
            if prev["Spend"]:
                ch = (last["Spend"] / prev["Spend"] - 1) * 100
                out.append((
                    "Latest month vs previous",
                    f"Spend {'rose' if ch >= 0 else 'fell'} {abs(ch):.1f}% "
                    f"({last['Period']:%b %Y}: {fmt_sar(last['Spend'])} vs {fmt_sar(prev['Spend'])}). "
                    "A month still in progress will look low.",
                    "warn" if abs(ch) > 30 else "ok"))
        total = pd.to_numeric(df[amt], errors="coerce").sum()
        if "Sector" in df.columns and total:
            s = df.groupby("Sector")[amt].sum().sort_values(ascending=False)
            if len(s):
                out.append(("Largest sector",
                            f"**{s.index[0]}** accounts for {s.iloc[0] / total * 100:.1f}% of spend.", "ok"))

    if "PO Category" in df.columns:
        direct = (df["PO Category"] == "Direct PO").mean() * 100
        out.append(("Direct POs (no PR)",
                    f"{direct:.1f}% of POs were raised without a purchase requisition, a control signal.",
                    "warn" if direct > 25 else "ok"))

    if "Open PO Age Category" in df.columns and df["Open PO Age Category"].notna().any():
        tot_open = int(df["Open PO Age Category"].notna().sum())
        old = int((df["Open PO Age Category"] == "> 6 Months").sum())
        out.append(("Aged open POs",
                    f"{old:,} of {tot_open:,} open POs ({old / tot_open * 100:.1f}%) are older than 6 months: "
                    "candidates for closure or cancellation.",
                    "warn" if old / tot_open > 0.2 else "ok"))

    if "Recall Status" in df.columns:
        rc = (df["Recall Status"] != "Not recalled").mean() * 100
        out.append(("Recall rate",
                    f"{rc:.1f}% of POs were recalled (changed or cancelled) after creation.",
                    "warn" if rc > 10 else "ok"))

    if "PO Cycle Time" in df.columns:
        c = pd.to_numeric(df["PO Cycle Time"], errors="coerce").dropna()
        if len(c):
            out.append(("PO cycle time",
                        f"Median {c.median():.0f} days, 90th percentile {c.quantile(.9):.0f} days.",
                        "warn" if c.quantile(.9) > 30 else "ok"))

    if dq is not None and len(dq):
        worst = dq.sort_values("Rows", ascending=False).iloc[0]
        out.append(("Data quality",
                    f"{len(dq)} check(s) flagged; largest: *{worst['Check']}* ({worst['Rows']:,} rows). "
                    "See the Data quality panel.", "warn"))
    return out
