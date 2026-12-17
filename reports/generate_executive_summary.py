"""Generate a 2-page Executive Summary PDF directly from validated KPI & audit CSV outputs."""

from __future__ import annotations

import json
from pathlib import Path

import pandas as pd
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import (
    Image,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)


def _fmt_gbp(val: float) -> str:
    sign = "-" if val < 0 else ""
    return f"{sign}£{abs(val):,.2f}"


def _fmt_millions(val: float) -> str:
    return f"£{val / 1e6:.2f}M"


def _fmt_thousands(val: float) -> str:
    return f"£{val / 1e3:.1f}k"


def build_executive_summary_pdf(project_root: Path | str = ".") -> Path:
    """Build reports/executive_summary.pdf strictly from validated outputs/tables/*.csv and figures."""
    root = Path(project_root).resolve()
    tables_dir = root / "outputs" / "tables"
    fig_dir = root / "outputs" / "figures"
    out_pdf = root / "reports" / "executive_summary.pdf"
    out_pdf.parent.mkdir(parents=True, exist_ok=True)

    # Load validated CSV outputs (single source of truth)
    kpi_df = pd.read_csv(tables_dir / "kpi_summary.csv").set_index("KPI")
    tx_df = pd.read_csv(tables_dir / "transaction_classification_summary.csv").set_index("TransactionCategory")
    monthly_df = pd.read_csv(tables_dir / "monthly_revenue_summary.csv", parse_dates=["YearMonth"]).set_index("YearMonth")
    country_df = pd.read_csv(tables_dir / "country_revenue_summary.csv").set_index("Country")
    rfm_df = pd.read_csv(tables_dir / "rfm_segment_summary.csv").set_index("Segment")
    top_prod_df = pd.read_csv(tables_dir / "top_merchandise_products.csv")
    top_cancel_df = pd.read_csv(tables_dir / "top_cancelled_products.csv")
    adj_df = pd.read_csv(tables_dir / "accounting_adjustments_audit.csv")
    stock_audit_df = pd.read_csv(tables_dir / "stockcode_audit_table.csv")

    clean_rows = int(tx_df["Row_Count"].sum())

    meta_path = tables_dir / "pipeline_run_metadata.json"
    manifest_path = tables_dir / "raw_audit_manifest.json"
    has_raw_audit = False
    if meta_path.exists():
        has_raw_audit = bool(json.loads(meta_path.read_text(encoding="utf-8")).get("has_raw_audit", False))
    elif manifest_path.exists():
        has_raw_audit = int(json.loads(manifest_path.read_text(encoding="utf-8")).get("clean_rows", -1)) == clean_rows

    if has_raw_audit and manifest_path.exists():
        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        raw_rows = int(manifest["raw_rows"])
        within_dups = int(manifest["within_sheet_duplicates_removed"])
        cross_dups = int(manifest["cross_sheet_overlap_removed"])
        desc_missing = int(manifest["description_missing_raw"])
        missing_id_rows = int(manifest["missing_customer_id_clean"])
    else:
        raw_rows = 0
        within_dups = 0
        cross_dups = 0
        desc_missing = 0
        missing_id_rows = int(round(clean_rows * float(kpi_df.loc["Cleaned Rows with Missing Customer ID (%)", "Numeric_Value"]) / 100.0)) if "Cleaned Rows with Missing Customer ID (%)" in kpi_df.index else 0

    gross_merch = float(kpi_df.loc["Gross Merchandise Sales (£)", "Numeric_Value"])
    non_merch = float(kpi_df.loc["Non-Merchandise Charges (£)", "Numeric_Value"])
    cancel_merch = float(kpi_df.loc["Cancelled Merchandise Value (£)", "Numeric_Value"])
    net_merch = float(kpi_df.loc["Net Merchandise Sales Proxy (£)", "Numeric_Value"])
    merch_orders = int(kpi_df.loc["Merchandise Orders (Unique Invoices)", "Numeric_Value"])
    aov_merch = float(kpi_df.loc["Average Order Value - Merchandise (£)", "Numeric_Value"])
    known_cust = int(kpi_df.loc["Identifiable Purchasing Customers", "Numeric_Value"])
    missing_id_row_share = float(kpi_df.loc["Cleaned Rows with Missing Customer ID (%)", "Numeric_Value"])
    missing_id_rev_share = float(kpi_df.loc["Merchandise Revenue Share with Missing Customer ID (%)", "Numeric_Value"])
    repeat_share = float(kpi_df.loc["Multi-Order Customer Share (%)", "Numeric_Value"])
    top20_cust_share = float(kpi_df.loc["Top 20% Customer Revenue Share (%)", "Numeric_Value"])
    sku_pct_80 = float(kpi_df.loc["SKUs Driving 80% Merchandise Revenue (%)", "Numeric_Value"])
    peak_weekday = str(kpi_df.loc["Peak Weekday (Merchandise Orders)", "Formatted_Value"])
    peak_weekday_orders = int(kpi_df.loc["Peak Weekday Full-Day Orders", "Numeric_Value"])
    weekday_daytime_share = float(kpi_df.loc["Weekday 10:00-15:59 Order Share (%)", "Numeric_Value"])
    all_daytime_share = float(kpi_df.loc["All-Days 10:00-15:59 Order Share (%)", "Numeric_Value"])
    cancel_proxy_pct = abs(cancel_merch) / gross_merch * 100 if gross_merch > 0 else 0.0

    nov10_ts = pd.Timestamp("2010-11-01")
    nov11_ts = pd.Timestamp("2011-11-01")
    dec11_ts = pd.Timestamp("2011-12-01")
    nov10_rev = float(monthly_df.loc[nov10_ts, "GrossRevenue"]) if nov10_ts in monthly_df.index else 0.0
    nov11_rev = float(monthly_df.loc[nov11_ts, "GrossRevenue"]) if nov11_ts in monthly_df.index else 0.0
    dec11_rev = float(monthly_df.loc[dec11_ts, "GrossRevenue"]) if dec11_ts in monthly_df.index else 0.0

    uk_rev = float(country_df.loc["United Kingdom", "Revenue"]) if "United Kingdom" in country_df.index else 0.0
    uk_share = float(country_df.loc["United Kingdom", "RevenueSharePct"]) if "United Kingdom" in country_df.index else 0.0
    uk_cust_share = float(country_df.loc["United Kingdom", "PrimaryCustomerSharePct"]) if "United Kingdom" in country_df.index else 0.0
    intl_top = []
    for c_name in ["EIRE", "Netherlands", "Germany", "France"]:
        if c_name in country_df.index:
            c_rev = float(country_df.loc[c_name, "Revenue"])
            c_pct = float(country_df.loc[c_name, "RevenueSharePct"])
            intl_top.append(f"{c_name} ({_fmt_thousands(c_rev)}, {c_pct:.2f}%)")
    intl_text = ", ".join(intl_top) if intl_top else "international markets"

    top1_prod_desc = str(top_prod_df.iloc[0]["CanonicalDescription"]).title() if len(top_prod_df) > 0 else "N/A"
    top1_prod_rev = float(top_prod_df.iloc[0]["Revenue"]) if len(top_prod_df) > 0 else 0.0
    top2_prod_desc = str(top_prod_df.iloc[1]["CanonicalDescription"]).title() if len(top_prod_df) > 1 else "N/A"
    top2_prod_rev = float(top_prod_df.iloc[1]["Revenue"]) if len(top_prod_df) > 1 else 0.0

    top1_cancel_code = str(top_cancel_df.iloc[0]["StockCode"]) if len(top_cancel_df) > 0 else "N/A"
    top1_cancel_val = float(top_cancel_df.iloc[0]["CancelledValueGBP"]) if len(top_cancel_df) > 0 else 0.0
    top2_cancel_code = str(top_cancel_df.iloc[1]["StockCode"]) if len(top_cancel_df) > 1 else "N/A"
    top2_cancel_val = float(top_cancel_df.iloc[1]["CancelledValueGBP"]) if len(top_cancel_df) > 1 else 0.0

    champ_cnt = int(rfm_df.loc["Champions", "Customers"]) if "Champions" in rfm_df.index else 0
    champ_cust_pct = float(rfm_df.loc["Champions", "CustomerSharePct"]) if "Champions" in rfm_df.index else 0.0
    champ_rev_pct = float(rfm_df.loc["Champions", "RevenueSharePct"]) if "Champions" in rfm_df.index else 0.0
    champ_rev = float(rfm_df.loc["Champions", "TotalRevenue"]) if "Champions" in rfm_df.index else 0.0

    at_risk_cnt = int(rfm_df.loc["At-Risk (Previously Valuable)", "Customers"]) if "At-Risk (Previously Valuable)" in rfm_df.index else 0
    at_risk_rev = float(rfm_df.loc["At-Risk (Previously Valuable)", "TotalRevenue"]) if "At-Risk (Previously Valuable)" in rfm_df.index else 0.0

    adj_count = len(adj_df)
    adj_net = float(adj_df["LineValue"].sum()) if not adj_df.empty else 0.0
    pending_codes = int((stock_audit_df["ReviewStatus"] == "Pending Review").sum()) if not stock_audit_df.empty else 0
    missing_id_rev_abs = gross_merch * (missing_id_rev_share / 100.0)

    cancel_row_cnt = int(tx_df.loc["Cancellation / Return", "Row_Count"]) if "Cancellation / Return" in tx_df.index else 0
    neg_qty_cnt = int(tx_df.loc["Negative-Qty Adjustment", "Row_Count"]) if "Negative-Qty Adjustment" in tx_df.index else 0
    desc_pct = (desc_missing / raw_rows * 100) if raw_rows > 0 else 0.0

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "ExecTitle",
        parent=styles["Title"],
        fontSize=17,
        leading=20.5,
        textColor=colors.HexColor("#1b365d"),
        spaceAfter=3,
    )
    subtitle_style = ParagraphStyle(
        "ExecSubtitle",
        parent=styles["Normal"],
        fontSize=9.3,
        leading=12,
        textColor=colors.HexColor("#4a5568"),
        spaceAfter=7,
    )
    h1_style = ParagraphStyle(
        "ExecH1",
        parent=styles["Heading1"],
        fontSize=11.5,
        leading=14.5,
        textColor=colors.HexColor("#1b365d"),
        spaceBefore=7,
        spaceAfter=3.5,
    )
    body_style = ParagraphStyle(
        "ExecBody",
        parent=styles["Normal"],
        fontSize=8.7,
        leading=11.6,
        textColor=colors.HexColor("#1a202c"),
        spaceAfter=3.5,
    )
    bullet_style = ParagraphStyle(
        "ExecBullet",
        parent=body_style,
        leftIndent=12,
        bulletIndent=3,
        spaceAfter=2.6,
    )
    cell_header_style = ParagraphStyle(
        "CellHeader",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=8.0,
        leading=9.8,
        textColor=colors.white,
    )
    cell_body_style = ParagraphStyle(
        "CellBody",
        parent=styles["Normal"],
        fontSize=7.9,
        leading=9.9,
        textColor=colors.HexColor("#1a202c"),
    )

    def styled_table(rows: list[list[str]], col_widths: list[float]) -> Table:
        wrapped = []
        for r_idx, row in enumerate(rows):
            style = cell_header_style if r_idx == 0 else cell_body_style
            wrapped.append([Paragraph(str(val), style) for val in row])
        tbl = Table(wrapped, colWidths=col_widths, repeatRows=1)
        tbl.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1b365d")),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f4f7fa")]),
                    ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#cbd5e0")),
                    ("TOPPADDING", (0, 0), (-1, -1), 3.3),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 3.3),
                    ("LEFTPADDING", (0, 0), (-1, -1), 5),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                ]
            )
        )
        return tbl

    story = []

    # PAGE 1
    story.append(Paragraph("Executive Summary: Online Retail II Data Audit & Sales Analysis", title_style))
    scope_tag = "Validated Raw-to-Report Run" if has_raw_audit else "Processed-Only Run (No Raw Audit History)"
    story.append(
        Paragraph(
            f"Client Deliverable | {scope_tag} | Period: Dec 1, 2009 – Dec 9, 2011 (GBP)",
            subtitle_style,
        )
    )

    story.append(Paragraph("1. Project Objective & Dataset Overview", h1_style))
    if has_raw_audit:
        overview_text = (
            f"This assessment audited the full two-year UK online giftware workbook (UCI Online Retail II, CC BY 4.0) "
            f"across both worksheets, totaling <b>{raw_rows:,} raw transaction lines</b> and yielding "
            f"<b>{clean_rows:,} validated records</b> after two-stage deduplication. The objective was to verify data "
            f"reliability, separate verified merchandise from fees, cancellations, and A-prefixed accounting adjustments, "
            f"and extract defensible revenue, product, geographic, and customer insights."
        )
    else:
        overview_text = (
            f"This report was regenerated in <b>processed-only mode</b> from <b>{clean_rows:,} validated records</b> "
            f"(raw workbook audit history was not supplied with this run, so pre-cleaning raw row and duplicate counts "
            f"are marked as unavailable). It separates verified merchandise from fees, cancellations, and A-prefixed "
            f"accounting adjustments to summarize revenue, product, geographic, and customer insights."
        )
    story.append(Paragraph(overview_text, body_style))

    kpi_rows = [
        ["Metric", "Value", "Metric", "Value"],
        ["Gross Merchandise Sales", _fmt_gbp(gross_merch), "Merchandise Orders", f"{merch_orders:,}"],
        ["Non-Merchandise Charges", _fmt_gbp(non_merch), "Average Order Value (AOV)", _fmt_gbp(aov_merch)],
        [
            "Cancelled Merchandise Value",
            f"{_fmt_gbp(cancel_merch)} ({cancel_proxy_pct:.2f}% proxy)",
            "Identifiable Customers",
            f"{known_cust:,} ({repeat_share:.2f}% multi-order)",
        ],
        [
            "Net Merchandise Sales Proxy",
            _fmt_gbp(net_merch),
            "Missing Customer ID Share",
            f"{missing_id_row_share:.2f}% rows | {missing_id_rev_share:.2f}% rev ({_fmt_millions(missing_id_rev_abs)})",
        ],
    ]
    story.append(Spacer(1, 2))
    story.append(styled_table(kpi_rows, [1.7 * inch, 1.75 * inch, 1.7 * inch, 1.85 * inch]))
    story.append(Spacer(1, 3))

    story.append(Paragraph("2. Data Quality Audit & Cleaning Resolutions", h1_style))
    dup_scope = (
        f"Within-sheet: {within_dups:,} | Cross-sheet: {cross_dups:,}"
        if has_raw_audit
        else "Unavailable (processed-only run)"
    )
    dup_res = (
        "Removed within-sheet exact duplicates first, then cross-sheet Dec 1–9, 2010 overlap; remaining duplicates reduced to 0."
        if has_raw_audit
        else "Verified 0 remaining business-column duplicates in the cleaned file; original raw duplicate counts not supplied."
    )
    desc_scope = (
        f"{desc_missing:,} raw rows ({desc_pct:.2f}%)"
        if has_raw_audit
        else "Unavailable (processed-only run)"
    )
    audit_rows = [
        ["Quality Issue", "Observed Scope", "Resolution & Denominator Details"],
        ["Two-stage duplicate audit", dup_scope, dup_res],
        [
            "Missing Descriptions",
            desc_scope,
            "Preserved genuine pd.NA via nullable 'string' dtype, flagged DescriptionMissing, and eliminated literal 'nan' text (0 unhandled).",
        ],
        [
            "Missing Customer IDs",
            f"{missing_id_rows:,} of {clean_rows:,} cleaned rows ({missing_id_row_share:.2f}% of rows) | {_fmt_millions(missing_id_rev_abs)} ({missing_id_rev_share:.2f}% of merch rev)",
            "Both denominators reported separately without assuming guest checkouts; retained for aggregate revenue and excluded from customer-level RFM.",
        ],
        [
            "A-prefixed accounting adjustments",
            f"{adj_count} 'A'-invoices (net {_fmt_gbp(adj_net)})",
            "Flagged via IsAccountingAdjustment and isolated into 'Accounting Adjustment' (capturing both bad-debt write-downs and positive reversals).",
        ],
        [
            "3-state StockCode audit",
            f"Cancellations: {cancel_row_cnt:,} | Write-offs: {neg_qty_cnt:,}",
            f"Separated Verified Merchandise, Verified Non-Merchandise, and Pending Review states (unreviewed rows: {pending_codes:,}).",
        ],
    ]
    story.append(styled_table(audit_rows, [1.45 * inch, 1.95 * inch, 3.6 * inch]))

    story.append(Paragraph("3. Key Business Insights", h1_style))
    insights = [
        f"<b>Potential Seasonal Purchasing Pattern & Partial-Month Cutoff:</b> November represented the highest observed monthly merchandise revenue in both available annual periods ({_fmt_millions(nov10_rev)} in Nov 2010; {_fmt_millions(nov11_rev)} in Nov 2011), suggesting a potential seasonal purchasing pattern. The lower December 2011 figure ({_fmt_thousands(dec11_rev)}) reflects a 9-day cutoff (Dec 1–9) rather than a downturn.",
        f"<b>SKU Concentration After Isolating Non-Merchandise Fees:</b> Excluding postage and manual codes, top merchandise SKUs are <i>{top1_prod_desc}</i> ({_fmt_thousands(top1_prod_rev)}) and <i>{top2_prod_desc}</i> ({_fmt_thousands(top2_prod_rev)}); <b>{sku_pct_80:.1f}% of SKUs drive 80% of merchandise revenue</b>.",
        f"<b>UK Concentration & Mutually Exclusive Customer Split:</b> The United Kingdom contributes <b>{uk_share:.2f}% ({_fmt_millions(uk_rev)})</b> of merchandise revenue and <b>{uk_cust_share:.2f}%</b> of primary-assigned customers, followed by {intl_text}.",
        f"<b>Customer Pareto & Project-Specific Historical RFM:</b> Across {known_cust:,} identifiable customers, {repeat_share:.2f}% placed multiple orders and the top 20% generated <b>{top20_cust_share:.2f}%</b> of identifiable revenue. Using project-specific quartile rules (documented in <i>src/config.py</i>) anchored to 2011-12-10, historical <i>Champions</i> ({champ_cust_pct:.1f}% of customers) account for <b>{champ_rev_pct:.1f}% ({_fmt_millions(champ_rev)})</b>—reflecting historical 2009–2011 standing rather than current active status.",
        f"<b>Weekday & Daytime Order Concentration:</b> Order volume peaks on <b>{peak_weekday} ({peak_weekday_orders:,} full-day merchandise orders)</b>, while the weekday-hour heatmap shows heavy daytime concentration (<b>{weekday_daytime_share:.2f}%</b> of all orders occur Mon–Fri 10:00–15:59; <b>{all_daytime_share:.2f}%</b> across all days). Further customer-type data would be needed to establish the B2B share.",
        f"<b>Cancellations Concentrated in Bulk Reversals:</b> Merchandise cancellations totaled {_fmt_thousands(abs(cancel_merch))} ({cancel_proxy_pct:.2f}% exploratory proxy). Two reversed bulk SKUs—{top1_cancel_code} ({_fmt_thousands(top1_cancel_val)}) and {top2_cancel_code} ({_fmt_thousands(top2_cancel_val)})—drove the largest monthly cancellation spikes.",
    ]
    for item in insights:
        story.append(Paragraph(item, bullet_style, bulletText="•"))

    story.append(PageBreak())

    # PAGE 2
    story.append(Paragraph("4. Visual Summary", h1_style))
    chart3 = Image(str(fig_dir / "03_monthly_revenue_trend.png"), width=6.9 * inch, height=2.9 * inch)
    chart6 = Image(str(fig_dir / "06_geographic_revenue_analysis.png"), width=6.9 * inch, height=2.55 * inch)
    story.append(chart3)
    story.append(Spacer(1, 5))
    story.append(chart6)
    story.append(Spacer(1, 3))

    story.append(Paragraph("5. Prioritized Business Recommendations (Investigative & Operational)", h1_style))
    recs = [
        f"<b>1. Audit Customer ID Capture Gaps:</b> Missing Customer IDs affect <b>{missing_id_row_share:.2f}%</b> of cleaned rows and <b>{missing_id_rev_share:.2f}% ({_fmt_millions(missing_id_rev_abs)})</b> of merchandise revenue. Audit checkout, POS, and ERP workflows to determine why Customer ID is unpopulated rather than assuming guest checkouts.",
        f"<b>2. Evaluate Historical Re-Engagement & Champion Benchmarks:</b> Under this project's custom quartile rules anchored to 2011-12-10, <b>{at_risk_cnt:,}</b> accounts fell into historical <i>At-Risk (Previously Valuable)</i> ({_fmt_millions(at_risk_rev)} historical spend) and <b>{champ_cnt:,}</b> into <i>Champions</i>. Treat this as a historical customer re-engagement opportunity—not an assessment of currently active accounts—until validated against live CRM records.",
        "<b>3. Investigate Drivers Behind High-Value & Ceramic/Glassware Cancellations:</b> Because transactional logs lack return reason codes, inspect fulfillment, customer-service, and pre-dispatch confirmation records for ultra-large orders and top-cancelled fragile SKUs before implementing workflow safeguards.",
        "<b>4. Assess International Wholesale & Freight Economics:</b> Benchmark shipping cost recovery (POST/DOT/C2) and distributor demand in EIRE, Netherlands, Germany, and France to evaluate diversification beyond UK concentration.",
        "<b>5. Govern Product Master Data & Line Identifiers:</b> Enforce unique SKU master records, review any StockCodes flagged as <i>Pending Review</i> before reporting, and export unique line-item primary keys to eliminate duplicate ambiguity.",
    ]
    for r in recs:
        story.append(Paragraph(r, bullet_style, bulletText="•"))

    story.append(Paragraph("6. Scope & Analytical Limitations", h1_style))
    story.append(
        Paragraph(
            "• <b>Project-Specific Historical RFM:</b> Covers Dec 1, 2009 – Dec 9, 2011; RFM segments follow custom quartile rules documented in <i>src/config.py</i> and <i>rfm_segment_definitions.csv</i> anchored to 2011-12-10—they are neither a universal RFM standard nor an indicator of current live customer activity.<br/>"
            "• <b>Revenue ≠ Profit & Unproven Missing-ID Cause:</b> No unit cost (COGS) or fulfillment expense fields exist, and missing Customer IDs do not establish whether orders were guest checkouts, POS sales, or unlinked ERP entries.<br/>"
            f"• <b>Exploratory Return Proxy & Unexplained Causes:</b> C-prefixed credit notes lack foreign-key links to original orders and exclude return reason codes; the {cancel_proxy_pct:.2f}% ratio is an exploratory proxy.<br/>"
            "• <b>Primary Country Rule:</b> The 12 customers who ordered across two countries are assigned one mutually exclusive primary country by highest merchandise spend.",
            body_style,
        )
    )

    doc = SimpleDocTemplate(
        str(out_pdf),
        pagesize=A4,
        rightMargin=0.55 * inch,
        leftMargin=0.55 * inch,
        topMargin=0.45 * inch,
        bottomMargin=0.45 * inch,
        title="Online Retail II Executive Summary",
    )
    doc.build(story)
    return out_pdf


if __name__ == "__main__":
    pdf_path = build_executive_summary_pdf(".")
    print(f"Generated {pdf_path} ({pdf_path.stat().st_size:,} bytes)")
