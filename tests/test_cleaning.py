"""Unit tests for Online Retail II loading, cleaning, classification, RFM, pipeline, and validation."""

from __future__ import annotations

import importlib.util
import json
from pathlib import Path
import zipfile

import openpyxl
import pandas as pd
import pytest

from run_pipeline import run_pipeline
from src.cleaning import (
    build_rfm_table,
    build_stockcode_audit_table,
    canonical_product_descriptions,
    classify_stock_code_with_status,
    classify_transactions,
    deduplicate_with_audit,
    flag_iqr_outliers,
    load_online_retail_ii,
    load_processed_dataset,
    missing_value_report,
    quartile_score,
    standardize_and_clean_text,
    summarize_accounting_adjustments,
    summarize_country_performance,
    validate_cleaned_dataset,
)


def _sample_raw_df() -> pd.DataFrame:
    return pd.DataFrame(
        {
            "Invoice": pd.Series(
                ["489434", "489434", "489434", "C489449", "489464", "A506401", "A563185", "489525", "489600"],
                dtype="string",
            ),
            "StockCode": pd.Series(
                ["85048", "85048", "POST", "22087", "21733", "B", "B", "85226C", "SERVICE_FEE"],
                dtype="string",
            ),
            "Description": [
                " 15CM GLASS BALL ",
                " 15CM GLASS BALL ",
                "POSTAGE",
                "PAPER BUNTING",
                None,
                "Adjust bad debt",
                "Adjust bad debt",
                "  ",
                "Custom handling fee",
            ],
            "Quantity": [12, 12, 1, -6, -96, 1, 1, 2, 1],
            "InvoiceDate": pd.to_datetime(
                [
                    "2010-12-01 07:45:00",
                    "2010-12-01 07:45:00",
                    "2010-12-01 07:45:00",
                    "2010-12-02 10:33:00",
                    "2010-12-03 10:52:00",
                    "2010-12-04 13:36:00",
                    "2011-08-12 14:50:00",
                    "2010-12-05 11:49:00",
                    "2010-12-06 09:00:00",
                ]
            ),
            "Price": [6.95, 6.95, 18.0, 2.95, 0.0, -53594.36, 11062.06, 0.0, 25.0],
            "Customer ID": pd.Series(
                ["13085", "13085", "13085", "16321", pd.NA, pd.NA, pd.NA, "14000", "14000"],
                dtype="string",
            ),
            "Country": [
                " United Kingdom ",
                " United Kingdom ",
                "France",
                "Australia",
                "United Kingdom",
                "United Kingdom",
                "United Kingdom",
                "United Kingdom",
                "United Kingdom",
            ],
            "SourceSheet": [
                "Year 2009-2010",
                "Year 2010-2011",
                "Year 2009-2010",
                "Year 2009-2010",
                "Year 2009-2010",
                "Year 2009-2010",
                "Year 2010-2011",
                "Year 2009-2010",
                "Year 2010-2011",
            ],
        }
    )


def _create_multi_sheet_xlsx(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "Year 2009-2010"
    headers = ["Invoice", "StockCode", "Description", "Quantity", "InvoiceDate", "Price", "Customer ID", "Country"]
    ws1.append(headers)
    ws1.append(["489434", "85048", "15CM GLASS BALL", 12, "2010-12-01 07:45:00", 6.95, "13085", "United Kingdom"])

    ws2 = wb.create_sheet("Year 2010-2011")
    ws2.append(headers)
    ws2.append(["489434", "85048", "15CM GLASS BALL", 12, "2010-12-01 07:45:00", 6.95, "13085", "United Kingdom"])
    ws2.append(["536365", "85123A", "WHITE HANGING HEART", 6, "2010-12-01 08:26:00", 2.55, "17850", "United Kingdom"])
    wb.save(path)
    return path


def test_excel_and_explicit_zip_loading(tmp_path: Path) -> None:
    xlsx_path = _create_multi_sheet_xlsx(tmp_path / "sample_retail.xlsx")
    raw_xlsx, summary_xlsx = load_online_retail_ii(xlsx_path)
    assert len(raw_xlsx) == 3
    assert list(summary_xlsx["SourceSheet"]) == ["Year 2009-2010", "Year 2010-2011"]
    assert set(raw_xlsx["SourceSheet"]) == {"Year 2009-2010", "Year 2010-2011"}

    zip_path = tmp_path / "custom_archive.zip"
    with zipfile.ZipFile(zip_path, "w") as zf:
        zf.write(xlsx_path, arcname="nested_retail.xlsx")

    raw_zip, summary_zip = load_online_retail_ii(zip_path)
    assert len(raw_zip) == 3
    assert list(summary_zip["SourceSheet"]) == ["Year 2009-2010", "Year 2010-2011"]


def test_standardize_preserves_missing_and_avoids_nan_literal() -> None:
    cleaned = standardize_and_clean_text(_sample_raw_df())
    assert cleaned["DescriptionMissing"].sum() == 2
    assert (cleaned["Description"] == "Unknown product description").sum() == 2
    assert not (cleaned["Description"].str.lower() == "nan").any()
    assert cleaned.loc[0, "Country"] == "United Kingdom"
    assert pd.api.types.is_string_dtype(cleaned["Customer ID"])


def test_deduplicate_two_stage_three_row_multiplicity() -> None:
    """Verify A (Sheet 1), B (Sheet 2), C (Sheet 2) yields 1 within-sheet + 1 cross-sheet removal."""
    df = pd.DataFrame(
        {
            "Invoice": pd.Series(["100", "100", "100"], dtype="string"),
            "StockCode": pd.Series(["85048", "85048", "85048"], dtype="string"),
            "Description": pd.Series(["PRODUCT X", "PRODUCT X", "PRODUCT X"], dtype="string"),
            "Quantity": [2, 2, 2],
            "InvoiceDate": pd.to_datetime(["2010-12-01 09:00:00"] * 3),
            "Price": [5.0, 5.0, 5.0],
            "Customer ID": pd.Series(["13085", "13085", "13085"], dtype="string"),
            "Country": pd.Series(["United Kingdom"] * 3, dtype="string"),
            "SourceSheet": ["Year 2009-2010", "Year 2010-2011", "Year 2010-2011"],
        }
    )
    deduped, audit = deduplicate_with_audit(df)
    assert audit["rows_before"] == 3
    assert audit["rows_after"] == 1
    assert audit["within_sheet_duplicates_removed"] == 1
    assert audit["cross_sheet_overlap_removed"] == 1
    assert audit["total_exact_duplicates_removed"] == 2
    assert len(deduped) == 1
    assert audit["rows_after"] + audit["total_exact_duplicates_removed"] == audit["rows_before"]


def test_accounting_adjustments_classified_separately() -> None:
    cleaned = standardize_and_clean_text(_sample_raw_df())
    deduped, audit = deduplicate_with_audit(cleaned)
    classified = classify_transactions(deduped)

    adj = classified[classified["IsAccountingAdjustment"]]
    assert len(adj) == 2
    assert set(adj["Invoice"]) == {"A506401", "A563185"}
    assert (adj["TransactionCategory"] == "Accounting Adjustment").all()
    assert (~adj["IsPositiveSalesLine"]).all()

    adj_summary = summarize_accounting_adjustments(classified)
    assert len(adj_summary) == 2
    assert set(adj_summary["AdjustmentDirection"]) == {
        "Debit / Write-Down (Price < 0)",
        "Credit / Reversal (Price > 0)",
    }

    validate_cleaned_dataset(
        classified,
        raw_count=audit["rows_before"],
        duplicates_removed=audit["total_exact_duplicates_removed"],
    )


def test_stockcode_three_state_audit_unreviewed_not_merchandise() -> None:
    assert classify_stock_code_with_status("85048") == ("Merchandise", "Verified Merchandise")
    assert classify_stock_code_with_status("DCGS0003") == ("Merchandise", "Verified Merchandise")
    assert classify_stock_code_with_status("POST") == ("Shipping / Postage", "Verified Non-Merchandise")
    assert classify_stock_code_with_status("SERVICE_FEE") == ("Unreviewed / Unknown", "Pending Review")

    cleaned = standardize_and_clean_text(_sample_raw_df())
    deduped, _ = deduplicate_with_audit(cleaned)
    classified = classify_transactions(deduped)

    service_row = classified.loc[classified["StockCode"] == "SERVICE_FEE"].iloc[0]
    assert service_row["StockCodeCategory"] == "Unreviewed / Unknown"
    assert service_row["StockCodeReviewStatus"] == "Pending Review"
    assert bool(service_row["IsMerchandise"]) is False

    audit_tbl = build_stockcode_audit_table(classified)
    assert audit_tbl.iloc[0]["StockCode"] == "SERVICE_FEE"
    assert audit_tbl.iloc[0]["ReviewStatus"] == "Pending Review"


def test_rfm_ties_preserve_identical_scores() -> None:
    sales = pd.DataFrame(
        {
            "Customer ID": pd.Series(["C1", "C2", "C3", "C4"], dtype="string"),
            "Invoice": pd.Series(["1", "2", "3", "4"], dtype="string"),
            "InvoiceDate": pd.to_datetime(
                ["2011-12-05", "2011-12-05", "2011-11-01", "2011-06-01"]
            ),
            "Revenue": [500.0, 500.0, 200.0, 50.0],
            "Quantity": [10, 10, 5, 2],
        }
    )
    rfm = build_rfm_table(sales, reference_date=pd.Timestamp("2011-12-10"))
    assert rfm.loc["C1", "R_Score"] == rfm.loc["C2", "R_Score"]
    assert rfm.loc["C1", "F_Score"] == rfm.loc["C2", "F_Score"]
    assert rfm.loc["C1", "M_Score"] == rfm.loc["C2", "M_Score"]
    assert rfm.loc["C1", "Segment"] == rfm.loc["C2", "Segment"]
    assert rfm.loc["C1", "R_Score"] > rfm.loc["C4", "R_Score"]


def test_rfm_small_and_empty_datasets() -> None:
    for n in (1, 2, 3):
        small_sales = pd.DataFrame(
            {
                "Customer ID": pd.Series([f"C{i}" for i in range(n)], dtype="string"),
                "Invoice": pd.Series([f"INV{i}" for i in range(n)], dtype="string"),
                "InvoiceDate": pd.to_datetime(["2011-12-01"] * n) + pd.to_timedelta(range(n), unit="D"),
                "Revenue": [100.0 * (i + 1) for i in range(n)],
                "Quantity": [i + 1 for i in range(n)],
            }
        )
        rfm = build_rfm_table(small_sales)
        assert len(rfm) == n
        assert rfm[["R_Score", "F_Score", "M_Score"]].min().min() >= 1
        assert rfm[["R_Score", "F_Score", "M_Score"]].max().max() <= 4

    empty_sales = pd.DataFrame(
        {
            "Customer ID": pd.Series([], dtype="string"),
            "Invoice": pd.Series([], dtype="string"),
            "InvoiceDate": pd.to_datetime([]),
            "Revenue": pd.Series([], dtype="float64"),
            "Quantity": pd.Series([], dtype="int64"),
        }
    )
    empty_rfm = build_rfm_table(empty_sales)
    assert empty_rfm.empty
    assert "Segment" in empty_rfm.columns
    assert quartile_score(pd.Series([], dtype="float64")).empty


def test_country_primary_assignment_mutually_exclusive() -> None:
    sales = pd.DataFrame(
        {
            "Customer ID": pd.Series(["C1", "C1", "C2"], dtype="string"),
            "Country": pd.Series(["United Kingdom", "France", "Germany"], dtype="string"),
            "Invoice": pd.Series(["1", "2", "3"], dtype="string"),
            "Revenue": [1000.0, 200.0, 500.0],
            "Quantity": [10, 2, 5],
        }
    )
    summary = summarize_country_performance(sales)
    assert summary["PrimaryCustomers"].sum() == 2
    assert summary["DistinctCountryCustomers"].sum() == 3
    assert summary["PrimaryCustomerSharePct"].sum() == pytest.approx(100.0)
    uk_row = summary.loc[summary["Country"] == "United Kingdom"].iloc[0]
    fr_row = summary.loc[summary["Country"] == "France"].iloc[0]
    assert uk_row["PrimaryCustomers"] == 1
    assert fr_row["PrimaryCustomers"] == 0


def test_empty_dataframe_handling() -> None:
    empty_raw = pd.DataFrame(
        {
            "Invoice": pd.Series([], dtype="string"),
            "StockCode": pd.Series([], dtype="string"),
            "Description": pd.Series([], dtype="string"),
            "Quantity": pd.Series([], dtype="int64"),
            "InvoiceDate": pd.to_datetime([]),
            "Price": pd.Series([], dtype="float64"),
            "Customer ID": pd.Series([], dtype="string"),
            "Country": pd.Series([], dtype="string"),
            "SourceSheet": pd.Series([], dtype="string"),
        }
    )
    std = standardize_and_clean_text(empty_raw)
    deduped, audit = deduplicate_with_audit(std)
    classified = classify_transactions(deduped)
    assert audit["rows_before"] == 0
    assert audit["rows_after"] == 0
    assert classified.empty
    assert missing_value_report(std).loc["Invoice", "Missing_Count"] == 0
    assert canonical_product_descriptions(classified).empty

    bounds, mask = flag_iqr_outliers(pd.Series([], dtype="float64"))
    assert pd.isna(bounds["upper_bound"])
    assert mask.empty


def test_validation_catches_types_linevalue_and_category_mismatches() -> None:
    cleaned = standardize_and_clean_text(_sample_raw_df())
    deduped, audit = deduplicate_with_audit(cleaned)
    classified = classify_transactions(deduped)

    bad_nan = classified.copy()
    bad_nan.loc[0, "Description"] = "nan"
    with pytest.raises(ValueError, match="Literal 'nan'"):
        validate_cleaned_dataset(bad_nan, audit["rows_before"], audit["total_exact_duplicates_removed"])

    bad_type = classified.copy()
    bad_type["Price"] = bad_type["Price"].astype("string")
    with pytest.raises(TypeError, match="must be numeric"):
        validate_cleaned_dataset(bad_type, audit["rows_before"], audit["total_exact_duplicates_removed"])

    bad_line = classified.copy()
    bad_line.loc[0, "LineValue"] = 999999.0
    with pytest.raises(ValueError, match="LineValue does not equal Quantity \\* Price"):
        validate_cleaned_dataset(bad_line, audit["rows_before"], audit["total_exact_duplicates_removed"])

    bad_cat = classified.copy()
    bad_cat.loc[0, "TransactionCategory"] = "Cancellation / Return"
    with pytest.raises(ValueError, match="Cancellation / Return category disagrees"):
        validate_cleaned_dataset(bad_cat, audit["rows_before"], audit["total_exact_duplicates_removed"])


def test_load_processed_dataset_preserves_string_and_datetime_dtypes(tmp_path: Path) -> None:
    cleaned = standardize_and_clean_text(_sample_raw_df())
    deduped, _ = deduplicate_with_audit(cleaned)
    classified = classify_transactions(deduped)

    paths: list[Path] = []
    csv_gz_path = tmp_path / "cleaned.csv.gz"
    classified.to_csv(csv_gz_path, index=False, compression="gzip")
    paths.append(csv_gz_path)

    if importlib.util.find_spec("pyarrow") or importlib.util.find_spec("fastparquet"):
        pq_path = tmp_path / "cleaned.parquet"
        classified.to_parquet(pq_path, index=False)
        paths.append(pq_path)

    for path in paths:
        reloaded = load_processed_dataset(path)
        assert pd.api.types.is_string_dtype(reloaded["Invoice"])
        assert pd.api.types.is_string_dtype(reloaded["StockCode"])
        assert pd.api.types.is_string_dtype(reloaded["Customer ID"])
        assert pd.api.types.is_datetime64_any_dtype(reloaded["InvoiceDate"])
        assert reloaded["Customer ID"].isna().sum() == classified["Customer ID"].isna().sum()
        assert reloaded.loc[0, "Customer ID"] == "13085"


def test_run_pipeline_from_cleaned_respects_audit_manifest(tmp_path: Path) -> None:
    cleaned = standardize_and_clean_text(_sample_raw_df())
    deduped, audit = deduplicate_with_audit(cleaned)
    classified = classify_transactions(deduped)

    csv_gz_path = tmp_path / "online_retail_ii_cleaned.csv.gz"
    classified.to_csv(csv_gz_path, index=False, compression="gzip")

    # Case 1: Without raw_audit_manifest.json -> must NOT claim 0 duplicates or raw=cleaned
    outputs = run_pipeline(project_root=tmp_path, from_cleaned=csv_gz_path)
    assert outputs["kpi_summary"].exists()
    assert outputs["executive_pdf"].exists()
    assert (tmp_path / "outputs" / "figures" / "03_monthly_revenue_trend.png").exists()

    meta = json.loads((tmp_path / "outputs" / "tables" / "pipeline_run_metadata.json").read_text(encoding="utf-8"))
    assert meta["has_raw_audit"] is False
    audit_log = pd.read_csv(tmp_path / "outputs" / "tables" / "cleaning_audit_log.csv")
    assert "no raw workbook supplied" in audit_log.iloc[0]["Operation"].lower()

    # Case 2: With matching raw_audit_manifest.json -> preserves true raw history
    manifest = {
        "audit_scope": "raw_workbook",
        "raw_rows": audit["rows_before"],
        "clean_rows": audit["rows_after"],
        "within_sheet_duplicates_removed": audit["within_sheet_duplicates_removed"],
        "cross_sheet_overlap_removed": audit["cross_sheet_overlap_removed"],
        "total_exact_duplicates_removed": audit["total_exact_duplicates_removed"],
        "description_missing_raw": 2,
        "missing_customer_id_clean": int(classified["Customer ID"].isna().sum()),
    }
    (tmp_path / "outputs" / "tables" / "raw_audit_manifest.json").write_text(json.dumps(manifest), encoding="utf-8")
    (tmp_path / "outputs" / "tables" / "cleaning_audit_log.csv").unlink()
    run_pipeline(project_root=tmp_path, from_cleaned=csv_gz_path)

    meta2 = json.loads((tmp_path / "outputs" / "tables" / "pipeline_run_metadata.json").read_text(encoding="utf-8"))
    assert meta2["has_raw_audit"] is True
    audit_log2 = pd.read_csv(tmp_path / "outputs" / "tables" / "cleaning_audit_log.csv")
    assert int(audit_log2.iloc[0]["Rows_Before"]) == audit["rows_before"]
