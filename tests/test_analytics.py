import pandas as pd
import pytest

from light import analytics as a
from light import pipeline as p


# ── Pipeline fixes ────────────────────────────────────────────────
def test_unknown_currency_is_blank_not_one_to_one():
    raw = pd.DataFrame({"Entity": ["bld", "bld", "bld"], "Total amount": [100, 100, 100],
                        "Currency": ["usd", "SAR", "INR"], "PO status": ["Open order"] * 3})
    c = p.clean_dataframe(raw)
    assert c["Total Amount (SAR)"].tolist()[:2] == [375.0, 100.0]       # case-insensitive USD
    assert pd.isna(c["Total Amount (SAR)"].iloc[2])                       # INR: no silent 1:1
    bad = p.find_unmapped_currencies(c)
    assert bad.to_dict("records") == [{"Currency": "INR", "Rows": 1}]


def test_recall_uses_one_complete_row_per_po():
    main = pd.DataFrame({"PO Number": ["PO-1", "PO-2"],
                         "Create Date": pd.to_datetime(["2026-01-04", "2026-01-04"])})
    recall = pd.DataFrame({
        "PO Number": ["PO-1", "PO-1", "PO-1"],
        "Action Type": ["Request change", "Cancel", None],       # latest event has no type
        "Action Date": pd.to_datetime(["2026-01-10", "2026-02-01", "2026-03-01"]),
    })
    r = p.add_recall_status(main, recall).set_index("PO Number")
    assert r.loc["PO-1", "Recall Status"] == "Cancel"
    assert r.loc["PO-1", "Action Date"] == pd.Timestamp("2026-02-01")   # date of the Cancel, not the blank event
    assert r.loc["PO-2", "Recall Status"] == "Not recalled"


def test_category_master_problem_reports_missing_file(tmp_path):
    msg = p.category_master_problem(tmp_path / "nope.xlsx", "Categories")
    assert msg and "not found" in msg
    assert p.category_master_problem() is None            # bundled sample file works


# ── Analytics helpers ─────────────────────────────────────────────
@pytest.fixture
def df():
    return pd.DataFrame({
        "Vendor name": ["A", "A", "B", "C", "D"],
        "Total Amount (SAR)": [600.0, 200.0, 100.0, 50.0, 50.0],
        "Create Date": pd.to_datetime(["2026-01-05", "2026-02-05", "2026-02-10", "2026-02-11", "2026-02-12"]),
        "PO Category": ["Standard PO", "Direct PO", "Direct PO", "Standard PO", "Standard PO"],
        "Currency": ["SAR", "SAR", "XYZ", "SAR", "SAR"],
        "Main Category": ["IT", None, "IT", "IT", "IT"],
        "PO Cycle Time": [5, 10, 40, 3, 60],
    })


def test_concentration_and_hhi(df):
    c = a.concentration(df, "Total Amount (SAR)")
    assert c["top_name"] == "A" and c["suppliers"] == 4
    assert c["top1"] == pytest.approx(80.0)
    # shares 0.8, .1, .05, .05 -> HHI = (.64+.01+.0025+.0025)*10000
    assert c["hhi"] == pytest.approx(6550.0)
    assert a.hhi_label(c["hhi"]) == "highly concentrated"


def test_pareto_shares_use_total_not_top_n(df):
    p2 = a.pareto(df, "Total Amount (SAR)", top=2)
    assert p2["Share %"].tolist() == pytest.approx([80.0, 10.0])
    assert p2["Cum %"].iloc[-1] == pytest.approx(90.0)


def test_monthly_trend_mom(df):
    t = a.monthly_trend(df, "Total Amount (SAR)")
    assert t["Spend"].tolist() == [600.0, 400.0]
    assert t["MoM Spend %"].iloc[-1] == pytest.approx(-33.333, abs=1e-2)


def test_data_quality_flags(df):
    dq = a.data_quality(df, "Total Amount (SAR)").set_index("Check")
    assert dq.loc["Currency has no FX rate", "Rows"] == 1
    assert dq.loc["No category mapped", "Rows"] == 1


def test_filters_empty_means_all(df):
    assert len(a.apply_filters(df, {"Vendor name": []})) == 5
    assert len(a.apply_filters(df, {"Vendor name": ["A"], "PO Category": ["Direct PO"]})) == 1
    assert len(a.apply_filters(df, {"Not a column": ["x"]})) == 5


def test_single_po_suppliers(df):
    assert a.single_po_suppliers(df) == (3, 4)


def test_insights_cover_expected_topics(df):
    amt = "Total Amount (SAR)"
    ins = a.build_insights(df, amt, a.monthly_trend(df, amt), a.concentration(df, amt),
                           a.data_quality(df, amt))
    titles = {t for t, _, _ in ins}
    assert {"Supplier concentration", "Latest month vs previous", "Direct POs (no PR)",
            "PO cycle time", "Data quality"} <= titles
    levels = {t: lvl for t, _, lvl in ins}
    assert levels["Supplier concentration"] == "warn"


def test_empty_frame_is_safe():
    e = pd.DataFrame(columns=["Vendor name", "Total Amount (SAR)"])
    assert a.concentration(e, "Total Amount (SAR)") is None
    assert a.build_insights(e, "Total Amount (SAR)", None, None, None) == []
    assert a.data_quality(e, "Total Amount (SAR)").empty


def test_filter_year_float_vs_int():
    d = pd.DataFrame({"Year": [2025.0, 2026.0, None], "x": [1, 2, 3]})
    assert a.apply_filters(d, {"Year": [2026]})["x"].tolist() == [2]


def test_unmapped_entities_and_category_coverage():
    from light.pipeline import category_coverage, find_unmapped_entities
    df = pd.DataFrame({"Entity": ["MAH", "ZZZ", "ZZZ"], "Year": [2025, 2025, 2026],
                       "Main Category": ["IT", None, None],
                       "Total Amount (SAR)": [100.0, 50.0, 50.0]})
    bad = find_unmapped_entities(df)
    assert bad.iloc[0]["Entity"] == "ZZZ" and bad.iloc[0]["Rows"] == 2
    cov = category_coverage(df).set_index("Year")
    assert cov.loc["2025", "Without category"] == 1 and cov.loc["2026", "% POs"] == 100.0


def test_sector_branding_and_reports_use_sector_logo():
    from light.branding import logo_file, sector_theme, theme_by_dark
    for sec in ["Corporate", "E&C Sector", "Industrial Sector",
                "Real Estate Sector", "Supporting Services Sector"]:
        t = sector_theme(sec)
        assert t["name"] == sec and logo_file(t) is not None
        assert theme_by_dark(t["dark"])["name"] == sec
    assert sector_theme("unknown")["name"] == "Corporate"

    from light import reports
    df = pd.DataFrame({"Entity": ["CNS", "ACR"], "Sector": ["E&C Sector", "Industrial Sector"],
                       "PO status": ["Open order"] * 2, "Purchase id": ["a", "b"],
                       "Total Amount (SAR)": [1.0, 2.0]})
    import openpyxl, io
    wb = openpyxl.load_workbook(io.BytesIO(reports.to_open_po_excel(df)))
    assert wb["CNS"]["A1"].fill.start_color.rgb.endswith("1A4449")      # E&C banner (dark teal)
    assert wb["ACR"]["A1"].fill.start_color.rgb.endswith("0D1F37")      # Industrial banner (navy)
    assert wb["ACR"]["A6"].fill.start_color.rgb.endswith("DC8436")      # Industrial table header (orange)


def test_po_summary_report_structure():
    import io
    import openpyxl
    from light.po_summary import to_po_summary_excel
    df = pd.DataFrame({
        "Entity": ["CNS", "CNS", "ACR"], "Sector": ["E&C Sector", "E&C Sector", "Industrial Sector"],
        "Purchase id": ["a", "b", "c"], "Vendor name": ["v1", "v2", "v1"],
        "Approval status": ["Confirmed", "Draft", "Approved"],
        "PO status": ["Open order", "Invoiced", "Open order"],
        "Create Date": pd.to_datetime(["2026-01-01", "2026-02-01", "2026-06-20"]),
        "Year": [2026, 2026, 2026], "Total Amount (SAR)": [100.0, 50.0, 25.0]})
    wb = openpyxl.load_workbook(io.BytesIO(to_po_summary_excel(df, report_date="2026-07-12")))
    assert wb.sheetnames == ["Executive Summary", "ACR 2026", "CNS 2026", "Cleaned Data"]
    ex = wb["Executive Summary"]
    assert ex["A10"].value.startswith("=COUNTIFS('Cleaned Data'!")
    assert len(ex._charts) == 4
    cns = wb["CNS 2026"]
    assert cns["A1"].fill.start_color.rgb.endswith("1A4449")      # E&C banner
    assert cns["A19"].fill.start_color.rgb.endswith("61A89C")     # E&C table header
    assert cns["N7"].value == 1 and cns["AA7"].value == "SAR 100"
    # age of the open CNS PO on 12 Jul 2026 created 1 Jan 2026 = 192 days -> "> 6 Months"
    assert wb["Cleaned Data"].cell(row=2, column=wb["Cleaned Data"].max_column).value == "> 6 Months"


def test_before_after_comparison():
    from light.compare import compare_open_pos, to_comparison_excel
    b = pd.DataFrame({"Purchase id": ["1", "2", "3", "4"], "Entity": ["A", "A", "B", "B"],
                      "Sector": ["E&C Sector"] * 4, "PO status": ["Open order"] * 3 + ["Invoiced"], "Year": [2026] * 4,
                      "Total Amount (SAR)": [100.0, 200.0, 300.0, 50.0]})
    a = pd.DataFrame({"Purchase id": ["1", "2", "4", "5"], "Entity": ["A", "A", "B", "B"],
                      "Sector": ["E&C Sector"] * 4, "Year": [2026] * 4,
                      "PO status": ["Open order", "Invoiced", "Open order", "Open order"],
                      "Total Amount (SAR)": [100.0, 200.0, 50.0, 70.0]})
    r = compare_open_pos(b, a)
    k = r["kpis"]
    assert (k["open_before"], k["closed"], k["new"], k["open_after"], k["still_open"]) == (3, 2, 2, 3, 1)
    assert dict(zip(r["closed"]["Purchase id"], r["closed"]["Outcome"])) == {
        "2": "Closed (Invoiced)", "3": "Removed from report"}
    assert dict(zip(r["new"]["Purchase id"], r["new"]["Outcome"])) == {
        "4": "Re-opened / status change", "5": "New PO"}
    assert k["spend_closed"] == 500.0 and k["spend_new"] == 120.0 and k["spend_change"] == -380.0
    assert round(k["closure_rate"], 3) == 0.667
    s = r["by_sector"].iloc[0]
    assert (s["Open Before"], s["Closed"], s["New"], s["Open After"]) == (3, 2, 2, 3)
    import io, openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(to_comparison_excel(r, "before", "after")))
    assert wb.sheetnames == ["Before vs After", "Closed POs", "New POs", "Still Open", "Before Data", "After Data"]
    ws = wb["Before vs After"]
    assert str(ws["A10"].value).startswith("=B") and "COUNTIFS('Before Data'!" in str(ws["B17"].value)
    assert wb["Before Data"]["G2"].value.startswith("=IFERROR(INDEX('After Data'!")
    assert len(ws._charts) == 4
