# Online Retail II — Data Cleaning, Validation & Exploratory Data Analysis

An end-to-end Python analytics case study auditing, cleaning, validating, and extracting commercial insights from **1.07 million real-world UK e-commerce transactions** (UCI *Online Retail II*, Dec 2009 – Dec 2011).

> **Client Prompt:** *"I have a spreadsheet containing hundreds of thousands of sales transactions. I don't know whether the data is reliable. I want you to clean it, identify sales patterns, find unusual transactions, and give me a report explaining what is happening in my business."*

---

## Primary Deliverables vs. Reference Files

* **Primary Analysis Notebook:** [notebooks/01_data_cleaning_eda.ipynb](notebooks/01_data_cleaning_eda.ipynb) *(canonical, fully executed notebook)*
* **Canonical Executive Report:** [reports/executive_summary.pdf](reports/executive_summary.pdf) *(2-page client report generated directly from validated CSV outputs)*
* **Repeatable Pipeline Runner:** [run_pipeline.py](run_pipeline.py) *(end-to-end CLI runner for raw, auto-download, or processed-only reproduction)*
* **Historical / Reference Root Files:** `Online_Retail_II_UCI_Py_Cleaning.ipynb` (initial Colab exploratory draft preserved for historical comparison) and `Python_Data_Cleaning.pdf` (37-page original project specification/guide). Use the canonical deliverables above for portfolio review and production reproduction.

---

## Key Business Findings

* **Two-Stage Duplicate Audit Prevented Misclassification & Double-Counting:** Loading both Excel worksheets (`1,067,371` raw rows) and deduplicating **within each sheet first** (`12,133` rows) before **cross-sheet overlap** (`22,202` rows in Dec 1–9, 2010) removed **`34,335`** exact duplicates cleanly—yielding **`1,033,036` validated records**.
* **Merchandise vs. Fees & `A`-Prefixed Accounting Adjustments:** Positive sales total **£20,465,198.39**, comprising **£19,643,861.64** in verified merchandise across **`39,516` orders** (Average Order Value: **£497.11**) and **£821,336.75** in verified non-merchandise charges (`POST`, `DOT`, `M`, `C2`, etc.). Flagging `A`-prefixed invoices isolated all 6 *Adjust bad debt* entries (`-£158,676.14` write-downs plus `+£11,062.06` reversal `A563185`, net `-£147,614.08`).
* **Potential Seasonal Pattern & Partial-Month Cutoff:** November represented the highest observed monthly merchandise revenue in both available annual periods (**£1,429,701** in Nov 2010; **£1,452,116** in Nov 2011), suggesting a potential seasonal purchasing pattern. The lower Dec 2011 figure (**£614,491**) reflects a **9-day data cutoff (Dec 1–9)** rather than a decline.
* **UK Concentration & Mutually Exclusive Primary-Country Customers:** The **United Kingdom** generated **85.53% (£16.80M)** of merchandise revenue and **91.15%** (`5,334` of `5,852`) of primary-assigned customers, followed by **EIRE (£623.4k, 3.17%)**, **Netherlands (£549.8k, 2.80%)**, **Germany (£383.3k, 1.95%)**, and **France (£311.1k, 1.58%)**. **21.2% of SKUs drive 80% of merchandise revenue.**
* **Customer Concentration, Missing IDs & Project-Specific Historical RFM:** Across **`5,852` identifiable customers**, **72.35%** placed multiple orders during the 2009–2011 window, and the top 20% generated **77.15%** of identifiable revenue. Missing `Customer ID`s affect **22.76% of cleaned transaction rows** (`235,151 / 1,033,036`) and account for **13.11% (£2.58M) of merchandise revenue** (cause unconfirmed from transactional logs alone). Using project-specific quartile rules documented in [src/config.py](src/config.py) anchored to `2011-12-10`, historical `Champions` (`29.77%` of customers) contributed **75.24% (£12.84M)**, while **1,084** accounts fell into historical `At-Risk (Previously Valuable)` (`£2.65M` historical spend)—reflecting historical standing rather than live customer activity.
* **Weekday & Daytime Ordering Pattern & Bulk Cancellations:** Merchandise order volume peaks on **Thursday (`8,167` full-day orders)**, while the weekday-hour heatmap shows heavy daytime concentration (**66.46%** of all orders occur Mon–Fri `10:00–15:59`; **78.11%** across all days in that window; customer-type metadata is needed to establish B2B share). Cancelled merchandise lines totaled **£716,462.57** (`3.65%` exploratory proxy), driven largely by two reversed bulk orders (`23843` for `£168.5k` and `23166` for `£77.5k`).

### Visual Highlights
![Monthly Gross vs Net Merchandise Revenue](outputs/figures/03_monthly_revenue_trend.png)
![Top 10 Merchandise Products](outputs/figures/04_top_merchandise_products.png)
![Geographic Revenue Concentration](outputs/figures/06_geographic_revenue_analysis.png)
![Customer Purchase Frequency and Tie-Preserving RFM](outputs/figures/08_customer_rfm_and_frequency.png)

---

## Repository Structure

```text
├── README.md
├── pyproject.toml
├── requirements.txt                         # Pinned dependencies (incl. optional pyarrow for Parquet)
├── run_pipeline.py                          # Repeatable CLI runner (raw, --download, or --from-cleaned)
├── .gitignore                               # Excludes large raw/processed data, caches, logs & .idea/
├── data/
│   ├── raw/README.md                        # UCI download link & CC BY 4.0 attribution
│   └── processed/README.md                  # Schema, Parquet & typed CSV reload instructions
├── src/
│   ├── __init__.py
│   ├── config.py                            # Separated StockCode & project-specific RFM rules
│   └── cleaning.py                          # Loading, 2-stage dedup, 3-state StockCode audit, RFM & validation
├── tests/
│   └── test_cleaning.py                     # 12 pytest tests (works with or without pyarrow installed)
├── notebooks/
│   └── 01_data_cleaning_eda.ipynb           # Primary narrative cleaning audit & exploratory data analysis
├── outputs/
│   ├── figures/                             # 9 publication-ready 300-DPI PNG charts
│   └── tables/                              # Validated KPI, raw audit manifest, StockCode & RFM CSVs
└── reports/
    ├── generate_executive_summary.py        # Builds executive PDF directly from outputs/tables/*.csv
    └── executive_summary.pdf                # Canonical 2-page client-ready executive report
```

---

## Data Quality Before vs. After Cleaning

| Quality Dimension | Before Cleaning | After Cleaning | Delta / Outcome |
|---|---:|---:|---|
| Total Transaction Rows | 1,067,371 | 1,033,036 | `-34,335` exact duplicates |
| Exact Business-Row Duplicates | 34,335 | 0 | Within-sheet: `12,133` \| Cross-sheet: `22,202` |
| Unhandled Missing / Literal `"nan"` Descriptions | 4,382 | 0 | Nullable `"string"` dtype + `DescriptionMissing` flag |
| `Customer ID` Preserved as String Identifier | Yes | Yes | `235,151` rows (`22.76%`) retained with missing ID |
| Rows with Transaction & 3-State StockCode Audit | 0 (unclassified) | 1,033,036 (100%) | `Pending Review` codes: `0` |

---

## How to Reproduce Locally

1. **Install Pinned Dependencies:**
   ```bash
   pip install -r requirements.txt
   ```
   *(Parquet export/round-trip uses `pyarrow`; if running in a minimal environment without `pyarrow`, `.csv.gz` export and all `pytest` tests still succeed cleanly.)*
2. **Run Automated Unit Tests (`12` tests):**
   ```bash
   pytest -v
   ```
3. **Run the Full End-to-End Pipeline (Raw -> Cleaned CSV/Parquet -> Tables -> Charts -> Executive PDF):**
   - With local raw dataset (`online+retail+ii.zip` or `online_retail_II.xlsx` in root or `data/raw/`):
     ```bash
     python run_pipeline.py
     ```
   - Or automatically download the UCI CC BY 4.0 workbook if missing:
     ```bash
     python run_pipeline.py --download
     ```
   - Or reproduce downstream tables, charts, and `reports/executive_summary.pdf` from a processed `.csv.gz` or `.parquet` export (retaining `outputs/tables/raw_audit_manifest.json` preserves verified raw audit counts; without it, the report explicitly discloses processed-only scope):
     ```bash
     python run_pipeline.py --from-cleaned data/processed/online_retail_ii_cleaned.csv.gz
     ```
4. **Reload Processed CSV Safely in Python (Preserving String IDs & Datetimes):**
   ```python
   from src.cleaning import load_processed_dataset
   cleaned_df = load_processed_dataset("data/processed/online_retail_ii_cleaned.csv.gz")
   ```
5. **Or Execute the Primary Notebook End-to-End:**
   ```bash
   python -m jupyter nbconvert --to notebook --execute --inplace --ExecutePreprocessor.timeout=600 notebooks/01_data_cleaning_eda.ipynb
   ```

---

## Limitations & Attribution

* **Historical Window & Custom RFM Rules:** Covers Dec 1, 2009 – Dec 9, 2011; RFM segments follow project-specific quartile rules documented in [src/config.py](src/config.py) anchored to `2011-12-10`—they are neither a universal RFM standard nor an assessment of current live customer activity.
* **Missing Customer ID Interpretation:** `22.76%` of cleaned rows (`13.11%` of merchandise revenue) lack a `Customer ID`; source records do not distinguish guest checkouts from POS sales or unlinked ERP entries.
* **Revenue ≠ Profit:** No COGS, supplier costs, or fulfillment expenses are included in the source data.
* **Exploratory Cancellation Proxy:** `C`-prefixed credit notes are not foreign-key linked to original invoices and omit return reason codes.
* **Dataset License:** UCI Machine Learning Repository *Online Retail II* dataset is licensed under **CC BY 4.0** (Dr. Daqing Chen).
