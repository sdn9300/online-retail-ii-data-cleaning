"""Reproducible end-to-end data cleaning, validation, KPI, figure, and executive report pipeline."""

from __future__ import annotations

import argparse
from datetime import datetime, timezone
import importlib.util
import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np
import pandas as pd
import seaborn as sns

from reports.generate_executive_summary import build_executive_summary_pdf
from src.cleaning import (
    BUSINESS_COLUMNS,
    build_data_quality_comparison,
    build_rfm_table,
    build_stockcode_audit_table,
    canonical_product_descriptions,
    classify_transactions,
    deduplicate_with_audit,
    flag_iqr_outliers,
    get_rfm_segment_definitions,
    load_online_retail_ii,
    load_processed_dataset,
    missing_value_report,
    resolve_excel_source,
    setup_logging,
    standardize_and_clean_text,
    summarize_accounting_adjustments,
    summarize_country_performance,
    validate_cleaned_dataset,
)


def _has_parquet_engine() -> bool:
    return (
        importlib.util.find_spec("pyarrow") is not None
        or importlib.util.find_spec("fastparquet") is not None
    )


def _write_raw_audit_tables(
    output_tables: Path,
    manifest: dict[str, object],
    dq_comparison: pd.DataFrame | None = None,
) -> None:
    """Persist verified raw-to-cleaned audit logs and manifest."""
    raw_rows = int(manifest["raw_rows"])
    clean_rows = int(manifest["clean_rows"])
    within_dups = int(manifest["within_sheet_duplicates_removed"])
    cross_dups = int(manifest["cross_sheet_overlap_removed"])
    desc_missing = int(manifest["description_missing_raw"])
    missing_id_clean = int(manifest["missing_customer_id_clean"])

    (output_tables / "raw_audit_manifest.json").write_text(
        json.dumps(manifest, indent=2),
        encoding="utf-8",
    )

    if dq_comparison is not None:
        dq_comparison.to_csv(output_tables / "data_quality_before_after.csv", index=False)

    cleaning_log = pd.DataFrame(
        [
            {
                "Operation": "Combine worksheets (2009-2010 + 2010-2011)",
                "Rows_Before": raw_rows,
                "Rows_After": raw_rows,
                "Records_Affected": raw_rows,
                "Policy_And_Justification": "Loaded both Excel sheets and tagged SourceSheet provenance.",
            },
            {
                "Operation": "Standardize text & clean missing Description",
                "Rows_Before": raw_rows,
                "Rows_After": raw_rows,
                "Records_Affected": desc_missing,
                "Policy_And_Justification": "Used nullable 'string' dtype, stripped whitespace, flagged DescriptionMissing, filled placeholder (0 'nan' literals).",
            },
            {
                "Operation": "Remove within-sheet exact duplicates",
                "Rows_Before": raw_rows,
                "Rows_After": raw_rows - within_dups,
                "Records_Affected": within_dups,
                "Policy_And_Justification": "Removed exact 8-column duplicates independently inside each worksheet before cross-sheet comparison.",
            },
            {
                "Operation": "Remove cross-sheet overlap duplicates (Dec 1-9, 2010)",
                "Rows_Before": raw_rows - within_dups,
                "Rows_After": clean_rows,
                "Records_Affected": cross_dups,
                "Policy_And_Justification": "Removed overlapping Dec 1-9, 2010 business records appearing across both sheets.",
            },
            {
                "Operation": "Preserve missing Customer ID rows",
                "Rows_Before": clean_rows,
                "Rows_After": clean_rows,
                "Records_Affected": missing_id_clean,
                "Policy_And_Justification": f"Preserved {missing_id_clean:,} rows with missing Customer ID for aggregate revenue; excluded from customer-level RFM.",
            },
        ]
    )
    cleaning_log.to_csv(output_tables / "cleaning_audit_log.csv", index=False)


def run_pipeline(
    project_root: Path | str = ".",
    input_path: Path | str | None = None,
    from_cleaned: Path | str | None = None,
    auto_download: bool = False,
) -> dict[str, Path | None]:
    """Execute the full Online Retail II pipeline from raw workbook or processed CSV/Parquet."""
    root = Path(project_root).resolve()
    logger = setup_logging(root / "outputs" / "logs" / "pipeline.log")
    logger.info("Starting Online Retail II pipeline in %s", root)

    output_tables = root / "outputs" / "tables"
    output_figures = root / "outputs" / "figures"
    processed_dir = root / "data" / "processed"
    for directory in (output_tables, output_figures, processed_dir):
        directory.mkdir(parents=True, exist_ok=True)

    sns.set_theme(style="whitegrid", context="notebook")
    plt.rcParams["figure.dpi"] = 120
    plt.rcParams["axes.titlesize"] = 14
    plt.rcParams["axes.titleweight"] = "bold"

    manifest_path = output_tables / "raw_audit_manifest.json"
    metadata_path = output_tables / "pipeline_run_metadata.json"

    if from_cleaned is not None:
        cleaned_source = Path(from_cleaned)
        logger.info("Running downstream analytical & PDF pipeline from processed dataset '%s'", cleaned_source)
        cleaned_df = load_processed_dataset(cleaned_source)
        validate_cleaned_dataset(
            cleaned_df,
            raw_count=len(cleaned_df),
            duplicates_removed=0,
        )
        raw_missing_report = missing_value_report(cleaned_df)
        raw_missing_report.to_csv(output_tables / "data_quality_report.csv")
        cust_missing_after = int(cleaned_df["Customer ID"].isna().sum())

        verified_manifest: dict[str, object] | None = None
        if manifest_path.exists():
            candidate = json.loads(manifest_path.read_text(encoding="utf-8"))
            if int(candidate.get("clean_rows", -1)) == len(cleaned_df):
                verified_manifest = candidate

        if verified_manifest is not None:
            logger.info("Retaining verified raw audit history from %s", manifest_path)
            if not (output_tables / "cleaning_audit_log.csv").exists():
                _write_raw_audit_tables(output_tables, verified_manifest, dq_comparison=None)
            if not (output_tables / "data_quality_before_after.csv").exists():
                pd.DataFrame(
                    [
                        {
                            "Quality_Dimension": "Total Transaction Rows",
                            "Before_Cleaning": f"{int(verified_manifest['raw_rows']):,}",
                            "After_Cleaning": f"{int(verified_manifest['clean_rows']):,}",
                            "Delta_Or_Status": f"-{int(verified_manifest['total_exact_duplicates_removed']):,} exact duplicates",
                        },
                        {
                            "Quality_Dimension": "Exact Business-Row Duplicates",
                            "Before_Cleaning": f"{int(verified_manifest['total_exact_duplicates_removed']):,}",
                            "After_Cleaning": "0",
                            "Delta_Or_Status": (
                                f"Within-sheet: {int(verified_manifest['within_sheet_duplicates_removed']):,} | "
                                f"Cross-sheet: {int(verified_manifest['cross_sheet_overlap_removed']):,}"
                            ),
                        },
                    ]
                ).to_csv(output_tables / "data_quality_before_after.csv", index=False)
            run_meta = {"has_raw_audit": True, "mode": "from_cleaned_with_manifest"}
        else:
            logger.warning(
                "No matching raw_audit_manifest.json found; marking report explicitly as processed-only without raw audit history."
            )
            pd.DataFrame(
                [
                    {
                        "Quality_Dimension": "Processed Dataset Rows Validated",
                        "Before_Cleaning": "Not available (raw workbook not supplied)",
                        "After_Cleaning": f"{len(cleaned_df):,}",
                        "Delta_Or_Status": "Processed-only run; raw duplicate audit history unavailable",
                    },
                    {
                        "Quality_Dimension": "Missing Customer ID Rows",
                        "Before_Cleaning": "Not available (raw workbook not supplied)",
                        "After_Cleaning": f"{cust_missing_after:,} ({cust_missing_after / len(cleaned_df) * 100:.2f}%)" if len(cleaned_df) else "0",
                        "Delta_Or_Status": "Retained for aggregate revenue; excluded from customer-level RFM",
                    },
                ]
            ).to_csv(output_tables / "data_quality_before_after.csv", index=False)

            pd.DataFrame(
                [
                    {
                        "Operation": "Processed-only pipeline run (no raw workbook supplied)",
                        "Rows_Before": pd.NA,
                        "Rows_After": len(cleaned_df),
                        "Records_Affected": cust_missing_after,
                        "Policy_And_Justification": (
                            "Executed from pre-cleaned dataset without raw_audit_manifest.json; "
                            "original raw row count and removed duplicate counts cannot be reconstructed from cleaned data alone."
                        ),
                    }
                ]
            ).to_csv(output_tables / "cleaning_audit_log.csv", index=False)
            run_meta = {"has_raw_audit": False, "mode": "from_cleaned_only"}

        metadata_path.write_text(json.dumps(run_meta, indent=2), encoding="utf-8")
    else:
        # 1. Locate (or download) and load Excel workbook / ZIP archive
        source = Path(input_path) if input_path is not None else resolve_excel_source(root, auto_download=auto_download)
        raw_df, sheet_summary = load_online_retail_ii(source)
        sheet_summary.to_csv(output_tables / "worksheet_summary.csv", index=False)

        raw_missing_report = missing_value_report(raw_df)
        raw_missing_report.to_csv(output_tables / "data_quality_report.csv")

        # 2. Clean, deduplicate (two-stage), and classify
        step1_df = standardize_and_clean_text(raw_df)
        desc_missing_count = int(step1_df["DescriptionMissing"].sum())

        deduped_df, dedup_audit = deduplicate_with_audit(step1_df, subset_cols=BUSINESS_COLUMNS)
        cleaned_df = classify_transactions(deduped_df)
        cust_missing_after = int(cleaned_df["Customer ID"].isna().sum())

        # 3. Validate cleaned dataset with explicit production exceptions
        validate_cleaned_dataset(
            cleaned_df,
            raw_count=dedup_audit["rows_before"],
            duplicates_removed=dedup_audit["total_exact_duplicates_removed"],
        )
        logger.info("All strict validation checks passed.")

        # 4. Data-quality before/after metrics, manifest, and formal audit logs
        dq_comparison = build_data_quality_comparison(raw_df, cleaned_df, dedup_audit)
        manifest = {
            "audit_scope": "raw_workbook",
            "raw_rows": int(dedup_audit["rows_before"]),
            "clean_rows": int(dedup_audit["rows_after"]),
            "within_sheet_duplicates_removed": int(dedup_audit["within_sheet_duplicates_removed"]),
            "cross_sheet_overlap_removed": int(dedup_audit["cross_sheet_overlap_removed"]),
            "total_exact_duplicates_removed": int(dedup_audit["total_exact_duplicates_removed"]),
            "description_missing_raw": desc_missing_count,
            "missing_customer_id_clean": cust_missing_after,
            "source_sheets": sheet_summary["SourceSheet"].tolist(),
            "generated_at_utc": datetime.now(timezone.utc).isoformat(),
        }
        _write_raw_audit_tables(output_tables, manifest, dq_comparison=dq_comparison)
        metadata_path.write_text(
            json.dumps({"has_raw_audit": True, "mode": "raw_workbook"}, indent=2),
            encoding="utf-8",
        )

    # StockCode 3-state audit & A-prefixed accounting adjustment audit
    stockcode_audit = build_stockcode_audit_table(cleaned_df)
    stockcode_audit.to_csv(output_tables / "stockcode_audit_table.csv", index=False)

    accounting_adj_audit = summarize_accounting_adjustments(cleaned_df)
    accounting_adj_audit.to_csv(output_tables / "accounting_adjustments_audit.csv", index=False)

    tx_summary = (
        cleaned_df.groupby("TransactionCategory", as_index=False)
        .agg(
            Row_Count=("Invoice", "size"),
            Unique_Invoices=("Invoice", "nunique"),
            Total_Quantity=("Quantity", "sum"),
            Total_LineValue_GBP=("LineValue", "sum"),
        )
        .sort_values("Row_Count", ascending=False)
    )
    tx_summary["Row_Share_Pct"] = (tx_summary["Row_Count"] / len(cleaned_df) * 100).round(2) if len(cleaned_df) else 0.0
    tx_summary.to_csv(output_tables / "transaction_classification_summary.csv", index=False)

    # 5. Partition analytical slices & feature engineering
    sales_all = cleaned_df[cleaned_df["IsPositiveSalesLine"]].copy()
    sales = cleaned_df[cleaned_df["IsPositiveSalesLine"] & cleaned_df["IsMerchandise"]].copy()
    non_merch_sales = cleaned_df[cleaned_df["IsPositiveSalesLine"] & (~cleaned_df["IsMerchandise"])].copy()
    cancellations = cleaned_df[cleaned_df["TransactionCategory"] == "Cancellation / Return"].copy()

    weekday_order = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
    sales["Revenue"] = sales["LineValue"]
    sales["Year"] = sales["InvoiceDate"].dt.year
    sales["Month"] = sales["InvoiceDate"].dt.month
    sales["YearMonth"] = sales["InvoiceDate"].dt.to_period("M").dt.to_timestamp()
    sales["DayOfWeek"] = pd.Categorical(sales["InvoiceDate"].dt.day_name(), categories=weekday_order, ordered=True)
    sales["Hour"] = sales["InvoiceDate"].dt.hour
    sales["LogQuantity"] = np.log1p(sales["Quantity"])
    sales["LogPrice"] = np.log10(sales["Price"])

    qty_bounds, sales["PotentialQuantityOutlier"] = flag_iqr_outliers(sales["Quantity"])
    price_bounds, sales["PotentialPriceOutlier"] = flag_iqr_outliers(sales["Price"])

    # Export compressed CSV and optional schema-preserving Parquet datasets
    cleaned_csv_out = processed_dir / "online_retail_ii_cleaned.csv.gz"
    cleaned_pq_out: Path | None = processed_dir / "online_retail_ii_cleaned.parquet"
    sales_csv_out = processed_dir / "online_retail_ii_merchandise_sales.csv.gz"
    sales_pq_out: Path | None = processed_dir / "online_retail_ii_merchandise_sales.parquet"

    parquet_ready = _has_parquet_engine()
    if from_cleaned is None:
        cleaned_df.to_csv(cleaned_csv_out, index=False, compression="gzip")
        if parquet_ready:
            cleaned_df.to_parquet(cleaned_pq_out, index=False)
        else:
            cleaned_pq_out = None
    elif not cleaned_pq_out.exists():
        cleaned_pq_out = None

    sales.to_csv(sales_csv_out, index=False, compression="gzip")
    if parquet_ready:
        sales.to_parquet(sales_pq_out, index=False)
    else:
        sales_pq_out = None
        logger.warning("Skipping optional Parquet export because neither pyarrow nor fastparquet is installed.")

    logger.info("Exported processed datasets to %s (parquet_exported=%s)", processed_dir, parquet_ready)

    # 6. Analytical KPIs & tables
    canon_desc = canonical_product_descriptions(sales)
    sales["CanonicalDescription"] = sales["StockCode"].map(canon_desc).fillna(sales["Description"])

    product_perf = (
        sales.groupby(["StockCode", "CanonicalDescription"], as_index=False)
        .agg(
            Revenue=("Revenue", "sum"),
            UnitsSold=("Quantity", "sum"),
            OrderCount=("Invoice", "nunique"),
            AvgUnitPrice=("Price", "mean"),
        )
        .sort_values("Revenue", ascending=False)
        .reset_index(drop=True)
    )
    if not product_perf.empty and product_perf["Revenue"].sum() > 0:
        product_perf["RevenueSharePct"] = product_perf["Revenue"] / product_perf["Revenue"].sum() * 100
        product_perf["CumulativeRevenuePct"] = product_perf["Revenue"].cumsum() / product_perf["Revenue"].sum() * 100
        product_perf["ProductRankPct"] = (np.arange(1, len(product_perf) + 1) / len(product_perf)) * 100
        sku_pct_for_80 = float(product_perf.loc[product_perf["CumulativeRevenuePct"] >= 80, "ProductRankPct"].iloc[0])
        rev_at_top20_skus = float(product_perf.loc[product_perf["ProductRankPct"] <= 20, "RevenueSharePct"].sum())
    else:
        product_perf["RevenueSharePct"] = 0.0
        product_perf["CumulativeRevenuePct"] = 0.0
        product_perf["ProductRankPct"] = 0.0
        sku_pct_for_80 = 0.0
        rev_at_top20_skus = 0.0

    top10_rev = product_perf.head(10).copy()
    top10_units = product_perf.sort_values("UnitsSold", ascending=False).head(10).copy()
    top10_rev.to_csv(output_tables / "top_merchandise_products.csv", index=False)

    # Monthly summary
    cancellations_merch = cancellations[cancellations["IsMerchandise"]].copy()
    cancellations_merch["YearMonth"] = cancellations_merch["InvoiceDate"].dt.to_period("M").dt.to_timestamp()

    monthly_gross = sales.groupby("YearMonth").agg(
        GrossRevenue=("Revenue", "sum"),
        Orders=("Invoice", "nunique"),
        Units=("Quantity", "sum"),
        MaxDate=("InvoiceDate", "max"),
    )
    monthly_cancel = cancellations_merch.groupby("YearMonth")["LineValue"].sum().rename("CancelledMerchValue")
    monthly_summary = monthly_gross.join(monthly_cancel, how="left").fillna({"CancelledMerchValue": 0.0})
    monthly_summary["NetMerchProxy"] = monthly_summary["GrossRevenue"] + monthly_summary["CancelledMerchValue"]
    monthly_summary["IsCompleteMonth"] = monthly_summary.index < pd.Timestamp("2011-12-01")
    monthly_summary["MoM_Growth_Pct"] = monthly_summary["GrossRevenue"].pct_change() * 100
    monthly_summary.loc[~monthly_summary["IsCompleteMonth"], "MoM_Growth_Pct"] = np.nan
    monthly_summary.to_csv(output_tables / "monthly_revenue_summary.csv")

    # Country summary (mutually exclusive primary-country assignment)
    country_summary = summarize_country_performance(sales)
    country_summary.to_csv(output_tables / "country_revenue_summary.csv", index=False)

    # Temporal summary (invoice-level day & hour so full-day vs daytime window are exact)
    weekday_orders = sales.groupby("DayOfWeek", observed=False)["Invoice"].nunique()
    weekday_hour_pivot = sales.pivot_table(
        index="DayOfWeek", columns="Hour", values="Invoice", aggfunc="nunique", fill_value=0, observed=False
    )
    peak_weekday = str(weekday_orders.idxmax()) if not weekday_orders.empty else "N/A"
    peak_weekday_orders = int(weekday_orders.max()) if not weekday_orders.empty else 0

    if not sales.empty:
        inv_time = sales.groupby("Invoice").agg(Day=("DayOfWeek", "first"), Hour=("Hour", "min"))
        total_inv = len(inv_time)
        is_weekday = ~inv_time["Day"].isin(["Saturday", "Sunday"])
        is_daytime = inv_time["Hour"].between(10, 15)
        weekday_daytime_share_pct = float((is_weekday & is_daytime).sum() / total_inv * 100) if total_inv else 0.0
        all_daytime_share_pct = float(is_daytime.sum() / total_inv * 100) if total_inv else 0.0
    else:
        weekday_daytime_share_pct = 0.0
        all_daytime_share_pct = 0.0

    # RFM segmentation (tie-preserving + documented project-specific historical rules)
    rfm_defs = get_rfm_segment_definitions()
    rfm_defs.to_csv(output_tables / "rfm_segment_definitions.csv", index=False)

    rfm = build_rfm_table(sales)
    repeat_customers = int((rfm["Frequency"] > 1).sum()) if not rfm.empty else 0
    total_identifiable_customers = len(rfm)
    repeat_share_pct = (
        repeat_customers / total_identifiable_customers * 100 if total_identifiable_customers else 0.0
    )

    if not rfm.empty:
        rfm_sorted = rfm.sort_values("Monetary", ascending=False)
        top_20_count = max(1, int(round(0.20 * len(rfm_sorted))))
        top_20_cust_rev_share = (
            float(rfm_sorted.head(top_20_count)["Monetary"].sum() / rfm_sorted["Monetary"].sum() * 100)
            if rfm_sorted["Monetary"].sum() > 0
            else 0.0
        )
        rfm_seg_summary = (
            rfm.groupby("Segment", as_index=False)
            .agg(
                Customers=("Monetary", "size"),
                TotalRevenue=("Monetary", "sum"),
                AvgRecencyDays=("Recency", "mean"),
                AvgFrequency=("Frequency", "mean"),
                AvgMonetary=("Monetary", "mean"),
            )
            .sort_values("TotalRevenue", ascending=False)
        )
        rfm_seg_summary["CustomerSharePct"] = (rfm_seg_summary["Customers"] / len(rfm) * 100).round(2)
        rfm_seg_summary["RevenueSharePct"] = (
            rfm_seg_summary["TotalRevenue"] / rfm_seg_summary["TotalRevenue"].sum() * 100
        ).round(2)
    else:
        top_20_cust_rev_share = 0.0
        rfm_seg_summary = pd.DataFrame(
            columns=[
                "Segment",
                "Customers",
                "TotalRevenue",
                "AvgRecencyDays",
                "AvgFrequency",
                "AvgMonetary",
                "CustomerSharePct",
                "RevenueSharePct",
            ]
        )
    rfm_seg_summary.to_csv(output_tables / "rfm_segment_summary.csv", index=False)

    # Cancellations summary
    cancel_merch = cancellations[cancellations["IsMerchandise"]].copy()
    cancel_merch["AbsLineValue"] = cancel_merch["LineValue"].abs()
    cancel_merch["AbsQty"] = cancel_merch["Quantity"].abs()
    cancel_merch["CanonicalDescription"] = cancel_merch["StockCode"].map(canon_desc).fillna(cancel_merch["Description"])
    top_cancelled = (
        cancel_merch.groupby(["StockCode", "CanonicalDescription"], as_index=False)
        .agg(CancelledValueGBP=("AbsLineValue", "sum"), CancelledUnits=("AbsQty", "sum"), CancelLines=("Invoice", "size"))
        .sort_values("CancelledValueGBP", ascending=False)
        .head(10)
    )
    top_cancelled.to_csv(output_tables / "top_cancelled_products.csv", index=False)

    # Master KPI table (both Missing-ID denominators explicitly recorded!)
    gross_merch_rev = float(sales["Revenue"].sum())
    non_merch_rev = float(non_merch_sales["LineValue"].sum())
    gross_all_rev = float(sales_all["LineValue"].sum())
    cancel_merch_val = float(cancel_merch["LineValue"].sum())
    net_merch_proxy = gross_merch_rev + cancel_merch_val
    merch_orders = int(sales["Invoice"].nunique())
    aov_merch = gross_merch_rev / merch_orders if merch_orders else 0.0
    total_units = int(sales["Quantity"].sum())
    unique_skus = int(sales["StockCode"].nunique())
    known_customers = int(sales["Customer ID"].nunique())
    missing_id_clean_row_share = (
        float(cleaned_df["Customer ID"].isna().mean() * 100) if len(cleaned_df) else 0.0
    )
    missing_id_rev_share = (
        float(sales.loc[sales["Customer ID"].isna(), "Revenue"].sum() / gross_merch_rev * 100)
        if gross_merch_rev > 0
        else 0.0
    )
    cancel_ratio_proxy = abs(cancel_merch_val) / gross_merch_rev * 100 if gross_merch_rev > 0 else 0.0

    kpi_summary = pd.DataFrame(
        [
            ("Gross Merchandise Sales (£)", f"£{gross_merch_rev:,.2f}", gross_merch_rev),
            ("Non-Merchandise Charges (£)", f"£{non_merch_rev:,.2f}", non_merch_rev),
            ("Gross All Positive Sales (£)", f"£{gross_all_rev:,.2f}", gross_all_rev),
            ("Cancelled Merchandise Value (£)", f"£{cancel_merch_val:,.2f}", cancel_merch_val),
            ("Net Merchandise Sales Proxy (£)", f"£{net_merch_proxy:,.2f}", net_merch_proxy),
            ("Merchandise Orders (Unique Invoices)", f"{merch_orders:,}", merch_orders),
            ("Average Order Value - Merchandise (£)", f"£{aov_merch:,.2f}", aov_merch),
            ("Merchandise Units Sold", f"{total_units:,}", total_units),
            ("Unique Merchandise StockCodes", f"{unique_skus:,}", unique_skus),
            ("Identifiable Purchasing Customers", f"{known_customers:,}", known_customers),
            ("Cleaned Rows with Missing Customer ID (%)", f"{missing_id_clean_row_share:.2f}%", missing_id_clean_row_share),
            ("Merchandise Revenue Share with Missing Customer ID (%)", f"{missing_id_rev_share:.2f}%", missing_id_rev_share),
            ("Multi-Order Customer Share (%)", f"{repeat_share_pct:.2f}%", repeat_share_pct),
            ("Top 20% Customer Revenue Share (%)", f"{top_20_cust_rev_share:.2f}%", top_20_cust_rev_share),
            ("SKUs Driving 80% Merchandise Revenue (%)", f"{sku_pct_for_80:.1f}%", sku_pct_for_80),
            ("Peak Weekday (Merchandise Orders)", peak_weekday, float(peak_weekday_orders)),
            ("Peak Weekday Full-Day Orders", f"{peak_weekday_orders:,}", float(peak_weekday_orders)),
            ("Weekday 10:00-15:59 Order Share (%)", f"{weekday_daytime_share_pct:.2f}%", weekday_daytime_share_pct),
            ("All-Days 10:00-15:59 Order Share (%)", f"{all_daytime_share_pct:.2f}%", all_daytime_share_pct),
        ],
        columns=["KPI", "Formatted_Value", "Numeric_Value"],
    )
    kpi_summary.to_csv(output_tables / "kpi_summary.csv", index=False)

    # 7. Generate all 9 charts
    # Chart 1
    plot_missing = raw_missing_report.drop(index=["SourceSheet"], errors="ignore").sort_values("Missing_Percentage")
    fig, ax = plt.subplots(figsize=(10, 5))
    colors = ["#d95f02" if pct > 0 else "#4c72b0" for pct in plot_missing["Missing_Percentage"]]
    bars = ax.barh(plot_missing.index, plot_missing["Missing_Percentage"], color=colors)
    for bar, (_, row) in zip(bars, plot_missing.iterrows()):
        ax.text(
            bar.get_width() + 0.4,
            bar.get_y() + bar.get_height() / 2,
            f"{int(row['Missing_Count']):,} ({row['Missing_Percentage']:.2f}%)",
            va="center",
            fontsize=10,
        )
    ax.set_title("Chart 1: Missing Values Overview")
    ax.set_xlabel("Missing Percentage (%)")
    ax.set_ylabel("Column")
    ax.set_xlim(0, max(float(plot_missing["Missing_Percentage"].max()) * 1.25, 5.0))
    ax.grid(axis="x", alpha=0.3)
    ax.grid(axis="y", visible=False)
    plt.tight_layout()
    fig.savefig(output_figures / "01_missing_values_overview.png", dpi=300, bbox_inches="tight")
    plt.close(fig)

    # Chart 2
    fig, axes = plt.subplots(1, 2, figsize=(14, 5.5))
    if not sales.empty:
        sns.histplot(data=sales, x="LogQuantity", bins=min(45, max(5, len(sales))), kde=len(sales) > 2, color="#2b5c8f", ax=axes[0])
        axes[0].axvline(
            np.log1p(qty_bounds["upper_bound"]),
            color="#d95f02",
            linestyle="--",
            linewidth=2,
            label=f"IQR Upper Fence: {qty_bounds['upper_bound']:.1f} units",
        )
        axes[0].legend()
    axes[0].set_title("Log-Transformed Sales Quantity Distribution")
    axes[0].set_xlabel("log(1 + Quantity)")
    axes[0].set_ylabel("Line Items")

    if not sales.empty:
        sns.histplot(data=sales, x="LogPrice", bins=min(45, max(5, len(sales))), kde=len(sales) > 2, color="#1b9e77", ax=axes[1])
        axes[1].axvline(
            np.log10(price_bounds["upper_bound"]),
            color="#d95f02",
            linestyle="--",
            linewidth=2,
            label=f"IQR Upper Fence: £{price_bounds['upper_bound']:.2f}",
        )
        axes[1].legend()
    axes[1].set_title("Log10-Transformed Unit Price Distribution")
    axes[1].set_xlabel("log10(Unit Price in £)")
    axes[1].set_ylabel("Line Items")
    fig.suptitle("Chart 2: Merchandise Sales Quantity & Price Distributions (Positive Sales Only)", fontsize=15, fontweight="bold")
    plt.tight_layout()
    fig.savefig(output_figures / "02_quantity_price_distributions.png", dpi=300, bbox_inches="tight")
    plt.close(fig)

    # Chart 3: Partial-month strictly >= 2011-12-01
    fig, ax = plt.subplots(figsize=(13, 6))
    complete = monthly_summary[monthly_summary["IsCompleteMonth"]]
    partial = monthly_summary[monthly_summary.index >= pd.Timestamp("2011-12-01")]
    if not complete.empty:
        ax.plot(complete.index, complete["GrossRevenue"], marker="o", linewidth=2.4, color="#1f77b4", label="Gross Merchandise Sales (Complete Months)")
        ax.plot(complete.index, complete["NetMerchProxy"], marker="s", linewidth=2.0, linestyle="--", color="#2ca02c", label="Net Merchandise Sales Proxy (Complete Months)")
        peak_dt = complete["GrossRevenue"].idxmax()
        peak_val = complete.loc[peak_dt, "GrossRevenue"]
        ax.annotate(
            f"Peak: {peak_dt.strftime('%b %Y')}\n£{peak_val:,.0f}",
            xy=(peak_dt, peak_val),
            xytext=(peak_dt - pd.Timedelta(days=110), peak_val * 0.92),
            arrowprops={"arrowstyle": "->", "color": "#333333"},
            fontsize=10,
            fontweight="bold",
        )
    if not partial.empty and not complete.empty:
        ax.plot(
            [complete.index[-1], partial.index[0]],
            [complete["GrossRevenue"].iloc[-1], partial["GrossRevenue"].iloc[0]],
            linestyle=":",
            linewidth=1.8,
            color="#d62728",
            alpha=0.65,
        )
    if not partial.empty:
        ax.plot(
            partial.index,
            partial["GrossRevenue"],
            marker="o",
            markersize=8,
            linewidth=2.0,
            linestyle=":",
            color="#d62728",
            label="Partial Month Cutoff (Dec 1–9, 2011)",
        )
        dec11_dt = partial.index[0]
        dec11_val = float(partial.loc[dec11_dt, "GrossRevenue"])
        ax.annotate(
            f"Partial Month\n(Dec 1–9, 2011 only)\n£{dec11_val:,.0f}",
            xy=(dec11_dt, dec11_val),
            xytext=(dec11_dt - pd.Timedelta(days=115), max(dec11_val * 0.78, 1.0)),
            arrowprops={"arrowstyle": "->", "color": "#d62728"},
            fontsize=9.5,
            color="#b22222",
        )
    ax.set_title("Chart 3: Monthly Gross vs. Net Merchandise Revenue (Dec 2009 – Dec 2011)")
    ax.set_xlabel("Month")
    ax.set_ylabel("Revenue (£)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("£{x:,.0f}"))
    if not complete.empty or not partial.empty:
        ax.legend(loc="upper left")
    ax.grid(alpha=0.3)
    plt.tight_layout()
    fig.savefig(output_figures / "03_monthly_revenue_trend.png", dpi=300, bbox_inches="tight")
    plt.close(fig)

    # Chart 4
    fig, axes = plt.subplots(1, 2, figsize=(15, 6))
    rev_plot = top10_rev.sort_values("Revenue")
    axes[0].barh([f"{sc} | {d[:26]}" for sc, d in zip(rev_plot["StockCode"], rev_plot["CanonicalDescription"])], rev_plot["Revenue"], color="#2b5c8f")
    axes[0].set_title("Top 10 Merchandise SKUs by Revenue")
    axes[0].set_xlabel("Gross Revenue (£)")
    axes[0].xaxis.set_major_locator(mtick.MaxNLocator(5))
    axes[0].xaxis.set_major_formatter(mtick.FuncFormatter(lambda x, _: f"£{x/1e3:.0f}k"))

    unit_plot = top10_units.sort_values("UnitsSold")
    axes[1].barh([f"{sc} | {d[:26]}" for sc, d in zip(unit_plot["StockCode"], unit_plot["CanonicalDescription"])], unit_plot["UnitsSold"], color="#1b9e77")
    axes[1].set_title("Top 10 Merchandise SKUs by Units Sold")
    axes[1].set_xlabel("Total Units Sold")
    axes[1].xaxis.set_major_locator(mtick.MaxNLocator(5))
    axes[1].xaxis.set_major_formatter(mtick.FuncFormatter(lambda x, _: f"{x/1e3:.0f}k"))
    fig.suptitle("Chart 4: Top 10 Merchandise Products (Excluding Postage & Manual Adjustments)", fontsize=15, fontweight="bold")
    plt.tight_layout()
    fig.savefig(output_figures / "04_top_merchandise_products.png", dpi=300, bbox_inches="tight")
    plt.close(fig)

    # Chart 5
    fig, ax = plt.subplots(figsize=(11, 5.5))
    if not product_perf.empty:
        ax.plot(product_perf["ProductRankPct"], product_perf["CumulativeRevenuePct"], linewidth=2.5, color="#2b5c8f", label="Cumulative Revenue Curve")
        ax.plot([0, 100], [0, 100], linestyle=":", color="#888888", label="Uniform Equality Line")
        ax.axhline(80, color="#d95f02", linestyle="--", linewidth=1.5)
        ax.axvline(sku_pct_for_80, color="#d95f02", linestyle="--", linewidth=1.5)
        ax.scatter([sku_pct_for_80], [80], color="#d95f02", zorder=5, s=60)
        ax.annotate(
            f"{sku_pct_for_80:.1f}% of SKUs drive 80% of revenue\n(Top 20% of SKUs drive {rev_at_top20_skus:.1f}%)",
            xy=(sku_pct_for_80, 80),
            xytext=(min(sku_pct_for_80 + 10, 65), 62),
            arrowprops={"arrowstyle": "->", "color": "#d95f02"},
            fontsize=10.5,
            fontweight="bold",
        )
        ax.legend(loc="lower right")
    ax.set_title("Chart 5: Product Revenue Concentration (Pareto Analysis)")
    ax.set_xlabel("Percentage of Unique Merchandise SKUs (Ranked by Revenue)")
    ax.set_ylabel("Cumulative Share of Merchandise Revenue (%)")
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 102)
    ax.grid(alpha=0.3)
    plt.tight_layout()
    fig.savefig(output_figures / "05_product_pareto_concentration.png", dpi=300, bbox_inches="tight")
    plt.close(fig)

    # Chart 6
    uk_rev = float(country_summary.loc[country_summary["Country"] == "United Kingdom", "Revenue"].sum()) if not country_summary.empty else 0.0
    intl_rev = float(country_summary.loc[country_summary["Country"] != "United Kingdom", "Revenue"].sum()) if not country_summary.empty else 0.0
    top10_intl = country_summary[country_summary["Country"] != "United Kingdom"].head(10).sort_values("Revenue") if not country_summary.empty else country_summary
    fig, axes = plt.subplots(1, 2, figsize=(15, 6), gridspec_kw={"width_ratios": [1, 1.7]})
    total_geo = uk_rev + intl_rev
    uk_share = uk_rev / total_geo * 100 if total_geo > 0 else 0.0
    intl_share = 100 - uk_share if total_geo > 0 else 0.0
    intl_count = int((country_summary["Country"] != "United Kingdom").sum())
    bars_a = axes[0].bar(["United Kingdom", f"International ({intl_count} Markets)"], [uk_rev, intl_rev], color=["#2b5c8f", "#1b9e77"], width=0.55)
    for bar, share in zip(bars_a, [uk_share, intl_share]):
        axes[0].text(
            bar.get_x() + bar.get_width() / 2,
            bar.get_height() * 1.02,
            f"£{bar.get_height()/1e6:.2f}M\n({share:.1f}%)",
            ha="center",
            va="bottom",
            fontsize=10.5,
            fontweight="bold",
        )
    axes[0].set_title("UK vs. International Merchandise Revenue")
    axes[0].set_ylabel("Gross Revenue (£)")
    axes[0].set_ylim(0, max(uk_rev, intl_rev, 1.0) * 1.18)
    axes[0].yaxis.set_major_formatter(mtick.StrMethodFormatter("£{x:,.0f}"))

    if not top10_intl.empty:
        bars_b = axes[1].barh(top10_intl["Country"], top10_intl["Revenue"], color="#1b9e77")
        max_intl = float(top10_intl["Revenue"].max())
        for bar, share in zip(bars_b, top10_intl["RevenueSharePct"]):
            axes[1].text(
                bar.get_width() + max_intl * 0.015,
                bar.get_y() + bar.get_height() / 2,
                f"£{bar.get_width():,.0f} ({share:.2f}%)",
                va="center",
                fontsize=9.5,
            )
        axes[1].set_xlim(0, max_intl * 1.32)
    axes[1].set_title("Top 10 International Markets (Excluding UK)")
    axes[1].set_xlabel("Gross Revenue (£)")
    axes[1].xaxis.set_major_formatter(mtick.StrMethodFormatter("£{x:,.0f}"))
    fig.suptitle("Chart 6: Geographic Revenue Concentration (Full 2009–2011 Period)", fontsize=15, fontweight="bold")
    plt.tight_layout()
    fig.savefig(output_figures / "06_geographic_revenue_analysis.png", dpi=300, bbox_inches="tight")
    plt.close(fig)

    # Chart 7
    fig, axes = plt.subplots(1, 2, figsize=(15, 5.5), gridspec_kw={"width_ratios": [1, 1.5]})
    bars_w = axes[0].bar(weekday_orders.index, weekday_orders.values, color="#4c72b0")
    max_wd = max(float(weekday_orders.max()), 1.0)
    for bar in bars_w:
        axes[0].text(
            bar.get_x() + bar.get_width() / 2,
            bar.get_height() + max_wd * 0.015,
            f"{int(bar.get_height()):,}",
            ha="center",
            fontsize=9.5,
        )
    axes[0].set_title("Unique Merchandise Orders by Day of Week")
    axes[0].set_ylabel("Unique Invoices")
    axes[0].tick_params(axis="x", rotation=30)
    axes[0].set_ylim(0, max_wd * 1.15)

    if not weekday_hour_pivot.empty:
        sns.heatmap(weekday_hour_pivot, cmap="YlGnBu", ax=axes[1], cbar_kws={"label": "Unique Orders"})
    axes[1].set_title("Order Volume Heatmap (Weekday x Hour of Day)")
    axes[1].set_xlabel("Hour of Day (24h)")
    axes[1].set_ylabel("")
    fig.suptitle("Chart 7: Temporal Shopping Patterns Across the Week", fontsize=15, fontweight="bold")
    plt.tight_layout()
    fig.savefig(output_figures / "07_shopping_patterns_weekday_hour.png", dpi=300, bbox_inches="tight")
    plt.close(fig)

    # Chart 8
    fig, axes = plt.subplots(1, 2, figsize=(15, 5.5))
    if not rfm.empty:
        capped_freq = rfm["Frequency"].clip(upper=15)
        freq_counts = capped_freq.value_counts().sort_index()
        freq_labels = [str(x) if x < 15 else "15+" for x in freq_counts.index]
        axes[0].bar(freq_labels, freq_counts.values, color="#4c72b0")
    axes[0].set_title(f"Customer Order Frequency (Multi-Order Share: {repeat_share_pct:.1f}%)")
    axes[0].set_xlabel("Unique Merchandise Orders per Customer (Capped at 15+)")
    axes[0].set_ylabel("Number of Identifiable Customers")

    if not rfm_seg_summary.empty:
        seg_plot = rfm_seg_summary.sort_values("TotalRevenue")
        bars_s = axes[1].barh(seg_plot["Segment"], seg_plot["TotalRevenue"], color="#2b5c8f")
        max_seg_rev = max(float(seg_plot["TotalRevenue"].max()), 1.0)
        for bar, rev_pct, cust_cnt in zip(bars_s, seg_plot["RevenueSharePct"], seg_plot["Customers"]):
            axes[1].text(
                bar.get_width() + max_seg_rev * 0.015,
                bar.get_y() + bar.get_height() / 2,
                f"£{bar.get_width()/1e6:.2f}M ({rev_pct:.1f}% rev, {cust_cnt:,} cust)",
                va="center",
                fontsize=8.8,
            )
        axes[1].set_xlim(0, max_seg_rev * 1.62)
    axes[1].set_title("Historical RFM Segments (Project Rules, Ref: 2011-12-10)")
    axes[1].set_xlabel("Total Revenue (£)")
    axes[1].xaxis.set_major_locator(mtick.MaxNLocator(5))
    axes[1].xaxis.set_major_formatter(mtick.FuncFormatter(lambda x, _: f"£{x/1e6:.1f}M"))
    fig.suptitle("Chart 8: Customer Purchase Frequency & Project-Specific RFM Segmentation", fontsize=15, fontweight="bold")
    plt.tight_layout()
    fig.savefig(output_figures / "08_customer_rfm_and_frequency.png", dpi=300, bbox_inches="tight")
    plt.close(fig)

    # Chart 9
    monthly_cancel_rate = (monthly_summary["CancelledMerchValue"].abs() / monthly_summary["GrossRevenue"] * 100).dropna()
    fig, axes = plt.subplots(1, 2, figsize=(15, 5.5))
    if not monthly_cancel_rate.empty:
        axes[0].plot(monthly_cancel_rate.index, monthly_cancel_rate.values, marker="o", color="#d62728", linewidth=2)
        axes[0].axhline(cancel_ratio_proxy, color="#555555", linestyle="--", label=f"Overall Proxy: {cancel_ratio_proxy:.2f}%")
        axes[0].legend()
    axes[0].set_title("Monthly Cancellation-to-Sales Proxy (%)")
    axes[0].set_xlabel("Month")
    axes[0].set_ylabel("Exploratory Cancellation Proxy (%)")
    axes[0].grid(alpha=0.3)

    if not top_cancelled.empty:
        tc_plot = top_cancelled.sort_values("CancelledValueGBP")
        axes[1].barh([f"{sc} | {d[:26]}" for sc, d in zip(tc_plot["StockCode"], tc_plot["CanonicalDescription"])], tc_plot["CancelledValueGBP"], color="#d95f02")
    axes[1].set_title("Top 10 Cancelled Merchandise SKUs by Value")
    axes[1].set_xlabel("Absolute Cancelled Value (£)")
    axes[1].xaxis.set_major_locator(mtick.MaxNLocator(5))
    axes[1].xaxis.set_major_formatter(mtick.FuncFormatter(lambda x, _: f"£{x/1e3:.0f}k"))
    fig.suptitle("Chart 9: Merchandise Cancellations & Return-Candidate Analysis", fontsize=15, fontweight="bold")
    plt.tight_layout()
    fig.savefig(output_figures / "09_cancellations_and_adjustments.png", dpi=300, bbox_inches="tight")
    plt.close(fig)

    # 8. Generate Executive Summary PDF directly from validated CSVs
    pdf_path = build_executive_summary_pdf(root)
    logger.info("Generated executive summary PDF at %s", pdf_path)

    return {
        "cleaned_csv_gz": cleaned_csv_out,
        "cleaned_parquet": cleaned_pq_out,
        "sales_csv_gz": sales_csv_out,
        "sales_parquet": sales_pq_out,
        "kpi_summary": output_tables / "kpi_summary.csv",
        "executive_pdf": pdf_path,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Run the reproducible Online Retail II data cleaning & EDA pipeline.")
    parser.add_argument("--project-root", default=".", help="Path to the repository root directory.")
    parser.add_argument("--input", default=None, help="Optional explicit path to raw .xlsx or .zip dataset.")
    parser.add_argument(
        "--from-cleaned",
        default=None,
        help="Reproduce downstream tables, charts, and executive PDF directly from a processed .csv.gz or .parquet file.",
    )
    parser.add_argument(
        "--download",
        action="store_true",
        help="Automatically download the UCI Online Retail II ZIP archive if not present locally.",
    )
    args = parser.parse_args()
    results = run_pipeline(
        project_root=args.project_root,
        input_path=args.input,
        from_cleaned=args.from_cleaned,
        auto_download=args.download,
    )
    for name, path in results.items():
        if path is not None:
            print(f"{name}: {path}")


if __name__ == "__main__":
    main()
