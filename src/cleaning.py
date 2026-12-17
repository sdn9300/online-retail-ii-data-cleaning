"""Core data loading, cleaning, classification, and validation pipeline for UCI Online Retail II."""

from __future__ import annotations

import io
import logging
from pathlib import Path
from typing import Any
import urllib.request
import zipfile

import numpy as np
import pandas as pd

from .config import (
    BUSINESS_COLUMNS,
    DEFAULT_UNKNOWN_DESCRIPTION,
    EXACT_STOCKCODE_CATEGORIES,
    NON_MERCHANDISE_PREFIXES,
    PROCESSED_STRING_COLUMNS,
    RFM_SEGMENT_RULES,
    STANDARD_MERCHANDISE_SKU_PATTERN,
    STOCKCODE_REVIEW_STATES,
    TEXT_COLUMNS,
    TRANSACTION_CATEGORIES,
    UCI_DATASET_URL,
    VERIFIED_NON_STANDARD_MERCHANDISE_CODES,
    VERIFIED_NON_STANDARD_MERCHANDISE_PREFIXES,
)

LOGGER = logging.getLogger("online_retail_ii")


def setup_logging(
    log_file: Path | str | None = None,
    level: int = logging.INFO,
) -> logging.Logger:
    """Configure structured logging for console and optional file output."""
    logger = logging.getLogger("online_retail_ii")
    logger.setLevel(level)
    logger.handlers.clear()

    formatter = logging.Formatter(
        fmt="%(asctime)s | %(levelname)-7s | %(name)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    stream_handler = logging.StreamHandler()
    stream_handler.setFormatter(formatter)
    logger.addHandler(stream_handler)

    if log_file is not None:
        log_path = Path(log_file)
        log_path.parent.mkdir(parents=True, exist_ok=True)
        file_handler = logging.FileHandler(log_path, encoding="utf-8")
        file_handler.setFormatter(formatter)
        logger.addHandler(file_handler)

    return logger


def download_uci_dataset(
    project_root: Path | str = ".",
    url: str = UCI_DATASET_URL,
) -> Path:
    """Download the UCI Online Retail II ZIP archive into data/raw/ if not present."""
    root = Path(project_root)
    raw_dir = root / "data" / "raw"
    raw_dir.mkdir(parents=True, exist_ok=True)
    zip_dest = raw_dir / "online+retail+ii.zip"
    if not zip_dest.exists():
        LOGGER.info("Downloading UCI Online Retail II dataset from %s -> %s", url, zip_dest)
        urllib.request.urlretrieve(url, zip_dest)
    return zip_dest


def resolve_excel_source(project_root: Path | str = ".", auto_download: bool = False) -> Path:
    """Locate the Online Retail II Excel workbook, extracting from ZIP (or downloading if requested)."""
    root = Path(project_root)
    xlsx_candidates = [
        root / "data" / "raw" / "online_retail_II.xlsx",
        root / "online_retail_II.xlsx",
    ]
    for candidate in xlsx_candidates:
        if candidate.exists():
            return candidate

    zip_candidates = [
        root / "data" / "raw" / "online+retail+ii.zip",
        root / "online+retail+ii.zip",
    ]
    for zip_path in zip_candidates:
        if zip_path.exists():
            extract_dir = root / "data" / "raw"
            extract_dir.mkdir(parents=True, exist_ok=True)
            with zipfile.ZipFile(zip_path, "r") as zf:
                excel_members = [
                    name for name in zf.namelist() if name.lower().endswith((".xlsx", ".xls"))
                ]
                if not excel_members:
                    raise FileNotFoundError(f"No Excel file found inside {zip_path}")
                zf.extract(excel_members[0], path=extract_dir)
                return extract_dir / excel_members[0]

    if auto_download:
        downloaded_zip = download_uci_dataset(root)
        extract_dir = root / "data" / "raw"
        with zipfile.ZipFile(downloaded_zip, "r") as zf:
            excel_members = [
                name for name in zf.namelist() if name.lower().endswith((".xlsx", ".xls"))
            ]
            if not excel_members:
                raise FileNotFoundError(f"No Excel file found inside {downloaded_zip}")
            zf.extract(excel_members[0], path=extract_dir)
            return extract_dir / excel_members[0]

    raise FileNotFoundError(
        "Could not find online_retail_II.xlsx or online+retail+ii.zip in project root or data/raw/. "
        "Download from UCI or pass --download to fetch it automatically."
    )


def _read_all_sheets_from_excel(source: Path | io.BytesIO) -> dict[str, pd.DataFrame]:
    """Read every worksheet from an Excel file path or in-memory buffer."""
    return pd.read_excel(
        source,
        sheet_name=None,
        dtype={
            "Invoice": "string",
            "StockCode": "string",
            "Customer ID": "string",
        },
        engine="openpyxl",
    )


def load_online_retail_ii(
    source_path: Path | str | None = None,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Load all worksheets from an Excel workbook or ZIP archive and return (raw_df, sheet_summary)."""
    resolved = Path(source_path) if source_path is not None else resolve_excel_source()
    if not resolved.exists():
        raise FileNotFoundError(f"Input dataset path does not exist: {resolved}")

    if resolved.suffix.lower() == ".zip":
        with zipfile.ZipFile(resolved, "r") as zf:
            excel_members = [
                name for name in zf.namelist() if name.lower().endswith((".xlsx", ".xls"))
            ]
            if not excel_members:
                raise FileNotFoundError(f"No Excel workbook found inside ZIP archive: {resolved}")
            LOGGER.info("Loading workbook '%s' directly from ZIP '%s'", excel_members[0], resolved.name)
            excel_bytes = io.BytesIO(zf.read(excel_members[0]))
            sheets = _read_all_sheets_from_excel(excel_bytes)
    else:
        LOGGER.info("Loading workbook '%s'", resolved)
        sheets = _read_all_sheets_from_excel(resolved)

    if not sheets:
        raise ValueError(f"Workbook contains no worksheets: {resolved}")

    frames: list[pd.DataFrame] = []
    sheet_rows: list[dict[str, Any]] = []
    for sheet_name, sheet_df in sheets.items():
        frame = sheet_df.copy()
        frame.columns = frame.columns.str.strip()
        frame["SourceSheet"] = sheet_name
        frames.append(frame)

        min_dt = frame["InvoiceDate"].min() if "InvoiceDate" in frame.columns and not frame.empty else pd.NaT
        max_dt = frame["InvoiceDate"].max() if "InvoiceDate" in frame.columns and not frame.empty else pd.NaT
        within_dups = (
            int(frame.drop(columns=["SourceSheet"]).duplicated().sum()) if not frame.empty else 0
        )
        sheet_rows.append(
            {
                "SourceSheet": sheet_name,
                "Rows": len(frame),
                "Columns": frame.shape[1] - 1,
                "MinInvoiceDate": min_dt,
                "MaxInvoiceDate": max_dt,
                "WithinSheetExactDuplicates": within_dups,
            }
        )

    raw_df = pd.concat(frames, ignore_index=True)
    sheet_summary = pd.DataFrame(sheet_rows)
    LOGGER.info("Loaded %s raw rows across %s worksheet(s)", f"{len(raw_df):,}", len(sheets))
    return raw_df, sheet_summary


def load_processed_dataset(path: Path | str) -> pd.DataFrame:
    """Reload a processed .csv.gz, .csv, or .parquet export while preserving string IDs and datetimes."""
    file_path = Path(path)
    if not file_path.exists():
        raise FileNotFoundError(f"Processed dataset not found: {file_path}")

    lower_name = file_path.name.lower()
    if lower_name.endswith(".parquet"):
        df = pd.read_parquet(file_path)
    else:
        compression = "gzip" if lower_name.endswith(".gz") else None
        header_cols = pd.read_csv(file_path, compression=compression, nrows=0).columns.tolist()
        dtype_map = {col: "string" for col in PROCESSED_STRING_COLUMNS if col in header_cols}
        date_cols = [col for col in ("InvoiceDate", "YearMonth") if col in header_cols]
        df = pd.read_csv(
            file_path,
            compression=compression,
            dtype=dtype_map,
            parse_dates=date_cols,
        )

    # Guarantee nullable string dtypes even if an upstream writer serialized string columns as object
    for col in PROCESSED_STRING_COLUMNS:
        if col in df.columns:
            df[col] = df[col].astype("string")
    if "InvoiceDate" in df.columns:
        df["InvoiceDate"] = pd.to_datetime(df["InvoiceDate"], errors="coerce")
    return df


def missing_value_report(df: pd.DataFrame) -> pd.DataFrame:
    """Return missing value counts and percentages sorted descending."""
    if df.empty:
        return pd.DataFrame(
            {
                "Missing_Count": pd.Series(0, index=df.columns, dtype="int64"),
                "Missing_Percentage": pd.Series(0.0, index=df.columns, dtype="float64"),
            }
        )
    report = pd.DataFrame(
        {
            "Missing_Count": df.isna().sum(),
            "Missing_Percentage": (df.isna().mean() * 100).round(2),
        }
    )
    return report.sort_values(by="Missing_Percentage", ascending=False)


def standardize_and_clean_text(raw_df: pd.DataFrame) -> pd.DataFrame:
    """Standardize column names, preserve nullable string identifiers, and clean missing descriptions."""
    df = raw_df.copy()
    df.columns = df.columns.str.strip()

    for col in TEXT_COLUMNS:
        if col in df.columns:
            # Use Pandas nullable 'string' dtype so missing values stay pd.NA rather than becoming 'nan'.
            df[col] = df[col].astype("string").str.strip()

    if "Customer ID" in df.columns:
        df["Customer ID"] = df["Customer ID"].astype("string").str.strip().replace("", pd.NA)

    if "Description" in df.columns:
        df["Description"] = df["Description"].replace("", pd.NA)
        df["DescriptionMissing"] = df["Description"].isna()
        df["Description"] = df["Description"].fillna(DEFAULT_UNKNOWN_DESCRIPTION)

    if "Quantity" in df.columns:
        df["Quantity"] = pd.to_numeric(df["Quantity"], errors="coerce")
    if "Price" in df.columns:
        df["Price"] = pd.to_numeric(df["Price"], errors="coerce")
    if "InvoiceDate" in df.columns:
        df["InvoiceDate"] = pd.to_datetime(df["InvoiceDate"], errors="coerce")

    return df


def deduplicate_with_audit(
    df: pd.DataFrame,
    subset_cols: list[str] | None = None,
) -> tuple[pd.DataFrame, dict[str, int]]:
    """Remove within-sheet duplicates first, then cross-sheet overlap duplicates, returning audit counts."""
    cols = subset_cols or [col for col in BUSINESS_COLUMNS if col in df.columns]
    rows_before = len(df)
    if rows_before == 0:
        return df.copy().reset_index(drop=True), {
            "rows_before": 0,
            "rows_after": 0,
            "within_sheet_duplicates_removed": 0,
            "cross_sheet_overlap_removed": 0,
            "total_exact_duplicates_removed": 0,
        }

    if "SourceSheet" in df.columns:
        # Stage 1: Remove exact duplicates within each worksheet independently
        within_sheet_mask = df.duplicated(subset=cols + ["SourceSheet"], keep="first")
        within_sheet_removed = int(within_sheet_mask.sum())
        within_clean = df.loc[~within_sheet_mask].copy()

        # Stage 2: Identify overlapping business records across worksheets
        cross_sheet_mask = within_clean.duplicated(subset=cols, keep="first")
        cross_sheet_removed = int(cross_sheet_mask.sum())
        deduped = within_clean.loc[~cross_sheet_mask].copy().reset_index(drop=True)
    else:
        within_sheet_mask = df.duplicated(subset=cols, keep="first")
        within_sheet_removed = int(within_sheet_mask.sum())
        cross_sheet_removed = 0
        deduped = df.loc[~within_sheet_mask].copy().reset_index(drop=True)

    rows_after = len(deduped)
    total_removed = within_sheet_removed + cross_sheet_removed
    if rows_after + total_removed != rows_before:
        raise RuntimeError(
            f"Deduplication reconciliation failed: {rows_after} + {total_removed} != {rows_before}"
        )

    audit = {
        "rows_before": rows_before,
        "rows_after": rows_after,
        "within_sheet_duplicates_removed": within_sheet_removed,
        "cross_sheet_overlap_removed": cross_sheet_removed,
        "total_exact_duplicates_removed": total_removed,
    }
    LOGGER.info(
        "Deduplicated %s -> %s rows (within-sheet=%s, cross-sheet=%s, total=%s)",
        f"{rows_before:,}",
        f"{rows_after:,}",
        f"{within_sheet_removed:,}",
        f"{cross_sheet_removed:,}",
        f"{total_removed:,}",
    )
    return deduped, audit


def classify_stock_code_with_status(code: Any) -> tuple[str, str]:
    """Return (StockCodeCategory, ReviewStatus) with explicit Pending Review for unrecognised codes."""
    if pd.isna(code):
        return ("Unreviewed / Unknown", "Pending Review")

    normalized = str(code).strip().upper()
    if not normalized:
        return ("Unreviewed / Unknown", "Pending Review")

    if normalized in EXACT_STOCKCODE_CATEGORIES:
        return (EXACT_STOCKCODE_CATEGORIES[normalized], "Verified Non-Merchandise")

    for prefix, category in NON_MERCHANDISE_PREFIXES.items():
        if normalized.startswith(prefix):
            return (category, "Verified Non-Merchandise")

    if (
        STANDARD_MERCHANDISE_SKU_PATTERN.fullmatch(normalized)
        or normalized in VERIFIED_NON_STANDARD_MERCHANDISE_CODES
        or normalized.startswith(VERIFIED_NON_STANDARD_MERCHANDISE_PREFIXES)
    ):
        return ("Merchandise", "Verified Merchandise")

    return ("Unreviewed / Unknown", "Pending Review")


def classify_stock_code(code: Any) -> str:
    """Categorize a StockCode into Merchandise, a verified non-merchandise group, or Unreviewed / Unknown."""
    category, _ = classify_stock_code_with_status(code)
    return category


def build_stockcode_audit_table(df: pd.DataFrame) -> pd.DataFrame:
    """Build a product master-data audit table across all distinct StockCodes."""
    if df.empty:
        return pd.DataFrame(
            columns=[
                "StockCode",
                "SampleDescription",
                "StockCodeCategory",
                "ReviewStatus",
                "RowCount",
                "TotalLineValueGBP",
            ]
        )

    working = df.copy()
    if "StockCodeCategory" not in working.columns or "StockCodeReviewStatus" not in working.columns:
        classified = working["StockCode"].map(classify_stock_code_with_status)
        working["StockCodeCategory"] = classified.map(lambda x: x[0])
        working["StockCodeReviewStatus"] = classified.map(lambda x: x[1])
    if "LineValue" not in working.columns:
        working["LineValue"] = working["Quantity"] * working["Price"]

    non_placeholder = working[working["Description"] != DEFAULT_UNKNOWN_DESCRIPTION]
    sample_desc = (
        non_placeholder.groupby("StockCode")["Description"]
        .agg(lambda s: s.mode().iloc[0] if not s.mode().empty else s.iloc[0])
        if not non_placeholder.empty
        else pd.Series(dtype="string")
    )

    audit = (
        working.groupby("StockCode", as_index=False)
        .agg(
            StockCodeCategory=("StockCodeCategory", "first"),
            ReviewStatus=("StockCodeReviewStatus", "first"),
            RowCount=("Invoice", "size"),
            TotalLineValueGBP=("LineValue", "sum"),
        )
    )
    audit["SampleDescription"] = audit["StockCode"].map(sample_desc).fillna("Unknown")
    audit = audit[
        [
            "StockCode",
            "SampleDescription",
            "StockCodeCategory",
            "ReviewStatus",
            "RowCount",
            "TotalLineValueGBP",
        ]
    ]
    status_order = {
        "Pending Review": 0,
        "Verified Non-Merchandise": 1,
        "Verified Merchandise": 2,
    }
    audit["_order"] = audit["ReviewStatus"].map(status_order).fillna(9)
    audit = (
        audit.sort_values(["_order", "RowCount"], ascending=[True, False])
        .drop(columns=["_order"])
        .reset_index(drop=True)
    )
    return audit


def classify_transactions(df: pd.DataFrame) -> pd.DataFrame:
    """Add explicit transaction flags, TransactionCategory, StockCode audit states, and LineValue."""
    out = df.copy()
    if out.empty:
        for col in (
            "IsCancellation",
            "IsAccountingAdjustment",
            "IsNegativeQuantity",
            "IsNegativePrice",
            "IsZeroPrice",
            "IsPositiveSalesLine",
            "IsMerchandise",
        ):
            out[col] = pd.Series(dtype="bool")
        out["TransactionCategory"] = pd.Series(dtype="string")
        out["StockCodeCategory"] = pd.Series(dtype="string")
        out["StockCodeReviewStatus"] = pd.Series(dtype="string")
        out["LineValue"] = pd.Series(dtype="float64")
        return out

    inv_upper = out["Invoice"].astype("string").str.upper()
    out["IsCancellation"] = inv_upper.str.startswith("C", na=False)
    out["IsAccountingAdjustment"] = inv_upper.str.startswith("A", na=False)
    out["IsNegativeQuantity"] = out["Quantity"] < 0
    out["IsNegativePrice"] = out["Price"] < 0
    out["IsZeroPrice"] = out["Price"] == 0
    out["IsPositiveSalesLine"] = (
        (~out["IsCancellation"])
        & (~out["IsAccountingAdjustment"])
        & (out["Quantity"] > 0)
        & (out["Price"] > 0)
    )

    conditions = [
        out["IsAccountingAdjustment"],
        out["IsPositiveSalesLine"],
        out["IsCancellation"],
        (~out["IsCancellation"]) & (~out["IsAccountingAdjustment"]) & out["IsNegativeQuantity"] & (~out["IsNegativePrice"]),
        (~out["IsCancellation"]) & (~out["IsAccountingAdjustment"]) & out["IsNegativePrice"],
        (~out["IsCancellation"]) & (~out["IsAccountingAdjustment"]) & (out["Quantity"] >= 0) & out["IsZeroPrice"],
    ]
    choices = [
        "Accounting Adjustment",
        "Positive Sales",
        "Cancellation / Return",
        "Negative-Qty Adjustment",
        "Negative-Price Adjustment",
        "Zero-Price Transaction",
    ]
    out["TransactionCategory"] = pd.Series(
        np.select(conditions, choices, default="Other / Review"),
        index=out.index,
        dtype="string",
    )

    code_classifications = out["StockCode"].map(classify_stock_code_with_status)
    out["StockCodeCategory"] = code_classifications.map(lambda item: item[0]).astype("string")
    out["StockCodeReviewStatus"] = code_classifications.map(lambda item: item[1]).astype("string")
    out["IsMerchandise"] = out["StockCodeReviewStatus"] == "Verified Merchandise"
    out["LineValue"] = out["Quantity"] * out["Price"]
    return out


def summarize_accounting_adjustments(df: pd.DataFrame) -> pd.DataFrame:
    """Return a clean audit view of all A-prefixed accounting-adjustment invoices."""
    if df.empty or "IsAccountingAdjustment" not in df.columns:
        return pd.DataFrame()
    adj = df.loc[df["IsAccountingAdjustment"]].copy()
    if adj.empty:
        return adj
    adj["AdjustmentDirection"] = np.where(
        adj["Price"] < 0,
        "Debit / Write-Down (Price < 0)",
        np.where(adj["Price"] > 0, "Credit / Reversal (Price > 0)", "Zero-Price Entry"),
    )
    cols = [
        col
        for col in [
            "Invoice",
            "StockCode",
            "Description",
            "Quantity",
            "InvoiceDate",
            "Price",
            "LineValue",
            "AdjustmentDirection",
            "Customer ID",
            "Country",
            "SourceSheet",
        ]
        if col in adj.columns
    ]
    return adj[cols].sort_values("InvoiceDate").reset_index(drop=True)


def flag_iqr_outliers(series: pd.Series) -> tuple[dict[str, float], pd.Series]:
    """Compute IQR fences and return (bounds_dict, boolean_outlier_mask) for a numeric series."""
    clean = pd.to_numeric(series, errors="coerce").dropna()
    if clean.empty:
        bounds = {
            "q1": float("nan"),
            "q3": float("nan"),
            "iqr": float("nan"),
            "lower_bound": float("nan"),
            "upper_bound": float("nan"),
        }
        return bounds, pd.Series(False, index=series.index, dtype="bool")

    q1 = float(clean.quantile(0.25))
    q3 = float(clean.quantile(0.75))
    iqr = q3 - q1
    lower_bound = q1 - 1.5 * iqr
    upper_bound = q3 + 1.5 * iqr
    bounds = {
        "q1": q1,
        "q3": q3,
        "iqr": iqr,
        "lower_bound": lower_bound,
        "upper_bound": upper_bound,
    }
    mask = ((series < lower_bound) | (series > upper_bound)).fillna(False)
    return bounds, mask


def canonical_product_descriptions(sales_df: pd.DataFrame) -> pd.Series:
    """Return a StockCode -> canonical Description mapping (most frequent non-placeholder description)."""
    if sales_df.empty:
        return pd.Series(dtype="string")

    known = sales_df[sales_df["Description"] != DEFAULT_UNKNOWN_DESCRIPTION]
    if known.empty:
        return sales_df.groupby("StockCode")["Description"].agg(lambda s: s.mode().iloc[0])

    counts = (
        known.groupby(["StockCode", "Description"])
        .size()
        .reset_index(name="n")
        .sort_values(["StockCode", "n", "Description"], ascending=[True, False, True])
    )
    canonical = counts.drop_duplicates("StockCode").set_index("StockCode")["Description"]
    return canonical


def quartile_score(series: pd.Series, higher_is_better: bool = True) -> pd.Series:
    """Calculate tie-preserving quartile scores from 1 to 4 via average percentile ranks."""
    if series.empty:
        return pd.Series(dtype="int64", index=series.index)
    percentile = series.rank(method="average", pct=True, ascending=higher_is_better)
    scores = np.ceil(percentile * 4).clip(1, 4)
    return scores.astype(int)


def get_rfm_segment_definitions() -> pd.DataFrame:
    """Return the documented RFM business-rule definition table."""
    return pd.DataFrame(RFM_SEGMENT_RULES)


def build_rfm_table(
    sales_df: pd.DataFrame,
    reference_date: pd.Timestamp | None = None,
) -> pd.DataFrame:
    """Compute customer-level RFM metrics with tie-preserving quartile scores and documented segments."""
    empty_cols = [
        "LastPurchaseDate",
        "Frequency",
        "Monetary",
        "TotalUnits",
        "Recency",
        "R_Score",
        "F_Score",
        "M_Score",
        "RFM_Score",
        "Segment",
    ]
    if sales_df.empty:
        return pd.DataFrame(columns=empty_cols)

    known = sales_df.dropna(subset=["Customer ID"]).copy()
    if known.empty:
        return pd.DataFrame(columns=empty_cols)

    if reference_date is None:
        reference_date = known["InvoiceDate"].max().normalize() + pd.Timedelta(days=1)

    revenue_col = "Revenue" if "Revenue" in known.columns else "LineValue"
    rfm = (
        known.groupby("Customer ID")
        .agg(
            LastPurchaseDate=("InvoiceDate", "max"),
            Frequency=("Invoice", "nunique"),
            Monetary=(revenue_col, "sum"),
            TotalUnits=("Quantity", "sum"),
        )
    )
    rfm["Recency"] = (reference_date - rfm["LastPurchaseDate"].dt.normalize()).dt.days

    # Preserve ties cleanly via average percentile ranks rather than rank(method="first")
    rfm["R_Score"] = quartile_score(rfm["Recency"], higher_is_better=False)
    rfm["F_Score"] = quartile_score(rfm["Frequency"], higher_is_better=True)
    rfm["M_Score"] = quartile_score(rfm["Monetary"], higher_is_better=True)
    rfm["RFM_Score"] = rfm["R_Score"] + rfm["F_Score"] + rfm["M_Score"]

    def _segment(row: pd.Series) -> str:
        r, f, m = int(row["R_Score"]), int(row["F_Score"]), int(row["M_Score"])
        if r >= 3 and f >= 3 and m >= 3:
            return "Champions"
        if r >= 3 and f >= 2:
            return "Loyal Customers"
        if r >= 3 and f == 1:
            return "New / Promising"
        if r <= 2 and (f >= 3 or m >= 3):
            return "At-Risk (Previously Valuable)"
        return "Hibernating / Low-Engagement"

    rfm["Segment"] = rfm.apply(_segment, axis=1)
    return rfm


def summarize_country_performance(sales_df: pd.DataFrame) -> pd.DataFrame:
    """Summarize country revenue alongside mutually exclusive primary-country customer counts."""
    cols = [
        "Country",
        "Revenue",
        "Orders",
        "Units",
        "PrimaryCustomers",
        "DistinctCountryCustomers",
        "RevenueSharePct",
        "PrimaryCustomerSharePct",
    ]
    if sales_df.empty:
        return pd.DataFrame(columns=cols)

    revenue_col = "Revenue" if "Revenue" in sales_df.columns else "LineValue"

    country_base = (
        sales_df.groupby("Country", as_index=False)
        .agg(
            Revenue=(revenue_col, "sum"),
            Orders=("Invoice", "nunique"),
            Units=("Quantity", "sum"),
            DistinctCountryCustomers=("Customer ID", "nunique"),
        )
    )

    known = sales_df.dropna(subset=["Customer ID"])
    if known.empty:
        country_base["PrimaryCustomers"] = 0
    else:
        cust_country = (
            known.groupby(["Customer ID", "Country"], as_index=False)
            .agg(CustRevenue=(revenue_col, "sum"), CustOrders=("Invoice", "nunique"))
            .sort_values(
                ["Customer ID", "CustRevenue", "CustOrders", "Country"],
                ascending=[True, False, False, True],
            )
            .drop_duplicates("Customer ID")
        )
        primary_counts = (
            cust_country.groupby("Country", as_index=False)["Customer ID"]
            .count()
            .rename(columns={"Customer ID": "PrimaryCustomers"})
        )
        country_base = country_base.merge(primary_counts, on="Country", how="left")
        country_base["PrimaryCustomers"] = country_base["PrimaryCustomers"].fillna(0).astype(int)

    country_base = country_base.sort_values("Revenue", ascending=False).reset_index(drop=True)
    total_rev = float(country_base["Revenue"].sum())
    total_primary_cust = int(country_base["PrimaryCustomers"].sum())

    country_base["RevenueSharePct"] = (
        (country_base["Revenue"] / total_rev * 100).round(2) if total_rev > 0 else 0.0
    )
    country_base["PrimaryCustomerSharePct"] = (
        (country_base["PrimaryCustomers"] / total_primary_cust * 100).round(2)
        if total_primary_cust > 0
        else 0.0
    )
    return country_base[cols]


def build_data_quality_comparison(
    raw_df: pd.DataFrame,
    cleaned_df: pd.DataFrame,
    dedup_audit: dict[str, int],
) -> pd.DataFrame:
    """Quantify data reliability metrics before and after cleaning."""
    raw_rows = len(raw_df)
    clean_rows = len(cleaned_df)
    raw_desc_missing = int(
        raw_df["Description"].astype("string").str.strip().replace("", pd.NA).isna().sum()
    ) if "Description" in raw_df.columns and raw_rows else 0
    clean_desc_missing_unhandled = int(
        cleaned_df["Description"].astype("string").str.lower().isin(["nan", "<na>", ""]).sum()
    ) if "Description" in cleaned_df.columns and clean_rows else 0

    raw_dup_rows = int(raw_df.duplicated(subset=[c for c in BUSINESS_COLUMNS if c in raw_df.columns]).sum()) if raw_rows else 0
    clean_dup_rows = int(cleaned_df.duplicated(subset=[c for c in BUSINESS_COLUMNS if c in cleaned_df.columns]).sum()) if clean_rows else 0

    raw_customer_id_str = int(pd.api.types.is_string_dtype(raw_df["Customer ID"])) if "Customer ID" in raw_df.columns else 0
    clean_customer_id_str = int(pd.api.types.is_string_dtype(cleaned_df["Customer ID"])) if "Customer ID" in cleaned_df.columns else 0

    unreviewed_codes = (
        int((cleaned_df["StockCodeReviewStatus"] == "Pending Review").sum())
        if "StockCodeReviewStatus" in cleaned_df.columns
        else 0
    )

    return pd.DataFrame(
        [
            {
                "Quality_Dimension": "Total Transaction Rows",
                "Before_Cleaning": f"{raw_rows:,}",
                "After_Cleaning": f"{clean_rows:,}",
                "Delta_Or_Status": f"-{dedup_audit.get('total_exact_duplicates_removed', 0):,} exact duplicates",
            },
            {
                "Quality_Dimension": "Exact Business-Row Duplicates",
                "Before_Cleaning": f"{raw_dup_rows:,}",
                "After_Cleaning": f"{clean_dup_rows:,}",
                "Delta_Or_Status": (
                    f"Within-sheet: {dedup_audit.get('within_sheet_duplicates_removed', 0):,} | "
                    f"Cross-sheet: {dedup_audit.get('cross_sheet_overlap_removed', 0):,}"
                ),
            },
            {
                "Quality_Dimension": "Unhandled Missing / Literal 'nan' Descriptions",
                "Before_Cleaning": f"{raw_desc_missing:,}",
                "After_Cleaning": f"{clean_desc_missing_unhandled:,}",
                "Delta_Or_Status": "Flagged DescriptionMissing & filled cleanly",
            },
            {
                "Quality_Dimension": "Customer ID Preserved as String Identifier",
                "Before_Cleaning": "Yes" if raw_customer_id_str else "No",
                "After_Cleaning": "Yes" if clean_customer_id_str else "No",
                "Delta_Or_Status": f"{int(cleaned_df['Customer ID'].isna().sum()):,} rows with missing Customer ID retained safely",
            },
            {
                "Quality_Dimension": "Rows with Explicit Transaction & StockCode Audit",
                "Before_Cleaning": "0 (unclassified)",
                "After_Cleaning": f"{clean_rows:,} (100%)",
                "Delta_Or_Status": f"Pending StockCode review rows: {unreviewed_codes:,}",
            },
        ]
    )


def validate_cleaned_dataset(
    cleaned_df: pd.DataFrame,
    raw_count: int,
    duplicates_removed: int,
) -> None:
    """Validate structural, dtype, nullability, arithmetic, and classification invariants with explicit exceptions."""
    if not cleaned_df.columns.is_unique:
        raise ValueError("Duplicate column names detected in cleaned dataset.")

    required_columns = set(BUSINESS_COLUMNS) | {
        "TransactionCategory",
        "StockCodeCategory",
        "StockCodeReviewStatus",
        "IsCancellation",
        "IsAccountingAdjustment",
        "IsPositiveSalesLine",
        "IsMerchandise",
        "LineValue",
    }
    missing_cols = sorted(required_columns - set(cleaned_df.columns))
    if missing_cols:
        raise ValueError(f"Missing required columns in cleaned dataset: {missing_cols}")

    if len(cleaned_df) + duplicates_removed != raw_count:
        raise ValueError(
            f"Row count mismatch: {len(cleaned_df)} + {duplicates_removed} != {raw_count}"
        )

    # Dtype checks (never silently pass wrong types)
    for str_col in ("Invoice", "StockCode", "Description", "Country", "Customer ID"):
        if str_col in cleaned_df.columns and not pd.api.types.is_string_dtype(cleaned_df[str_col]):
            raise TypeError(f"Column '{str_col}' must have a string dtype, got {cleaned_df[str_col].dtype}.")

    for num_col in ("Quantity", "Price", "LineValue"):
        if not pd.api.types.is_numeric_dtype(cleaned_df[num_col]):
            raise TypeError(f"Column '{num_col}' must be numeric, got {cleaned_df[num_col].dtype}.")

    if not pd.api.types.is_datetime64_any_dtype(cleaned_df["InvoiceDate"]):
        raise TypeError(
            f"Column 'InvoiceDate' must be datetime, got {cleaned_df['InvoiceDate'].dtype}."
        )

    # Nullability checks
    for non_null_col in ("Invoice", "StockCode", "Quantity", "Price", "InvoiceDate"):
        if cleaned_df[non_null_col].isna().any():
            raise ValueError(f"Missing {non_null_col} values detected.")

    if not cleaned_df.empty:
        biz_cols = [c for c in BUSINESS_COLUMNS if c in cleaned_df.columns]
        remaining_dups = int(cleaned_df.duplicated(subset=biz_cols).sum())
        if remaining_dups > 0:
            raise ValueError(f"Remaining business-column duplicates found: {remaining_dups}")

        desc_lower = cleaned_df["Description"].astype("string").str.lower()
        if (desc_lower == "nan").any():
            raise ValueError("Literal 'nan' strings found in Description.")
        if (desc_lower == "<na>").any():
            raise ValueError("Literal '<NA>' strings found in Description.")

        # Arithmetic invariant: LineValue == Quantity * Price
        expected_line_val = cleaned_df["Quantity"] * cleaned_df["Price"]
        if not np.allclose(cleaned_df["LineValue"].to_numpy(), expected_line_val.to_numpy(), atol=1e-8):
            raise ValueError("LineValue does not equal Quantity * Price on one or more rows.")

    # Classification consistency checks
    if cleaned_df["TransactionCategory"].isna().any():
        raise ValueError("Unclassified TransactionCategory rows found.")
    unexpected_cats = set(cleaned_df["TransactionCategory"].unique()) - TRANSACTION_CATEGORIES
    if unexpected_cats:
        raise ValueError(f"Unexpected TransactionCategory values found: {sorted(unexpected_cats)}")

    unexpected_statuses = set(cleaned_df["StockCodeReviewStatus"].unique()) - STOCKCODE_REVIEW_STATES
    if unexpected_statuses:
        raise ValueError(f"Unexpected StockCodeReviewStatus values found: {sorted(unexpected_statuses)}")

    if not cleaned_df.empty:
        if not (cleaned_df["IsMerchandise"] == (cleaned_df["StockCodeReviewStatus"] == "Verified Merchandise")).all():
            raise ValueError("IsMerchandise disagrees with StockCodeReviewStatus.")

        adj_rows = cleaned_df["TransactionCategory"] == "Accounting Adjustment"
        if not (cleaned_df.loc[adj_rows, "IsAccountingAdjustment"]).all():
            raise ValueError("Accounting Adjustment category disagrees with IsAccountingAdjustment.")
        if (cleaned_df["IsAccountingAdjustment"] & (~adj_rows)).any():
            raise ValueError("Rows with IsAccountingAdjustment=True were not categorized as Accounting Adjustment.")

        pos_rows = cleaned_df["TransactionCategory"] == "Positive Sales"
        if not (
            (~cleaned_df.loc[pos_rows, "IsCancellation"])
            & (~cleaned_df.loc[pos_rows, "IsAccountingAdjustment"])
            & (cleaned_df.loc[pos_rows, "Quantity"] > 0)
            & (cleaned_df.loc[pos_rows, "Price"] > 0)
        ).all():
            raise ValueError("Positive Sales category disagrees with Quantity > 0 and Price > 0.")

        cancel_rows = cleaned_df["TransactionCategory"] == "Cancellation / Return"
        if not (
            cleaned_df.loc[cancel_rows, "IsCancellation"]
            & (~cleaned_df.loc[cancel_rows, "IsAccountingAdjustment"])
        ).all():
            raise ValueError("Cancellation / Return category disagrees with IsCancellation.")

        neg_qty_rows = cleaned_df["TransactionCategory"] == "Negative-Qty Adjustment"
        if not (
            (~cleaned_df.loc[neg_qty_rows, "IsCancellation"])
            & (~cleaned_df.loc[neg_qty_rows, "IsAccountingAdjustment"])
            & (cleaned_df.loc[neg_qty_rows, "Quantity"] < 0)
            & (cleaned_df.loc[neg_qty_rows, "Price"] >= 0)
        ).all():
            raise ValueError("Negative-Qty Adjustment category disagrees with underlying conditions.")

        neg_price_rows = cleaned_df["TransactionCategory"] == "Negative-Price Adjustment"
        if not (
            (~cleaned_df.loc[neg_price_rows, "IsCancellation"])
            & (~cleaned_df.loc[neg_price_rows, "IsAccountingAdjustment"])
            & (cleaned_df.loc[neg_price_rows, "Price"] < 0)
        ).all():
            raise ValueError("Negative-Price Adjustment category disagrees with Price < 0.")

        zero_price_rows = cleaned_df["TransactionCategory"] == "Zero-Price Transaction"
        if not (
            (~cleaned_df.loc[zero_price_rows, "IsCancellation"])
            & (~cleaned_df.loc[zero_price_rows, "IsAccountingAdjustment"])
            & (cleaned_df.loc[zero_price_rows, "Quantity"] >= 0)
            & (cleaned_df.loc[zero_price_rows, "Price"] == 0)
        ).all():
            raise ValueError("Zero-Price Transaction category disagrees with Price == 0.")
