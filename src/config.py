"""Configuration constants and business rules for the Online Retail II pipeline."""

from __future__ import annotations

import re

UCI_DATASET_URL: str = "https://archive.ics.uci.edu/static/public/502/online+retail+ii.zip"

BUSINESS_COLUMNS: list[str] = [
    "Invoice",
    "StockCode",
    "Description",
    "Quantity",
    "InvoiceDate",
    "Price",
    "Customer ID",
    "Country",
]

TEXT_COLUMNS: list[str] = ["Invoice", "StockCode", "Description", "Country"]

PROCESSED_STRING_COLUMNS: list[str] = [
    "Invoice",
    "StockCode",
    "Description",
    "Customer ID",
    "Country",
    "SourceSheet",
    "TransactionCategory",
    "StockCodeCategory",
    "StockCodeReviewStatus",
]

DEFAULT_UNKNOWN_DESCRIPTION: str = "Unknown product description"

# Standard Online Retail II SKU format: 5 digits with optional trailing variant letter(s)
STANDARD_MERCHANDISE_SKU_PATTERN: re.Pattern[str] = re.compile(r"^\d{5}[A-Z]*$")

# Verified legacy / special merchandise StockCodes observed in the workbook audit
VERIFIED_NON_STANDARD_MERCHANDISE_CODES: set[str] = {"PADS", "SP1002"}
VERIFIED_NON_STANDARD_MERCHANDISE_PREFIXES: tuple[str, ...] = ("DCGS",)

# Verified non-merchandise StockCodes identified during workbook audit
EXACT_STOCKCODE_CATEGORIES: dict[str, str] = {
    "POST": "Shipping / Postage",
    "DOT": "Shipping / Postage",
    "C2": "Shipping / Postage",
    "C3": "Shipping / Postage",
    "M": "Manual / Fee / Adjustment",
    "BANK CHARGES": "Manual / Fee / Adjustment",
    "ADJUST": "Manual / Fee / Adjustment",
    "ADJUST2": "Manual / Fee / Adjustment",
    "AMAZONFEE": "Manual / Fee / Adjustment",
    "B": "Manual / Fee / Adjustment",
    "D": "Discount / Commission",
    "CRUK": "Discount / Commission",
    "S": "Sample / Test",
    "GIFT": "Gift Voucher",
}

NON_MERCHANDISE_PREFIXES: dict[str, str] = {
    "GIFT_": "Gift Voucher",
    "TEST": "Sample / Test",
}

STOCKCODE_REVIEW_STATES: set[str] = {
    "Verified Merchandise",
    "Verified Non-Merchandise",
    "Pending Review",
}

TRANSACTION_CATEGORIES: set[str] = {
    "Positive Sales",
    "Cancellation / Return",
    "Accounting Adjustment",
    "Negative-Qty Adjustment",
    "Negative-Price Adjustment",
    "Zero-Price Transaction",
    "Other / Review",
}

# Documented, project-specific historical RFM segment rules (anchored to Dec 10, 2011; not a universal standard)
RFM_SEGMENT_RULES: list[dict[str, str]] = [
    {
        "Segment": "Champions",
        "Rule": "R >= 3 and F >= 3 and M >= 3",
        "Definition": "Project-specific historical rule: accounts in the upper half across Recency (as of 2011-12-10), Frequency, and Monetary spend.",
        "Action_Focus": "Benchmark wholesale volume tiers and VIP account management (pending current CRM status).",
    },
    {
        "Segment": "Loyal Customers",
        "Rule": "R >= 3 and F >= 2 (not Champions)",
        "Definition": "Project-specific historical rule: recent repeat buyers (2011-12-10 cutoff) with moderate-to-high order frequency.",
        "Action_Focus": "Increase basket size and cross-sell complementary giftware lines.",
    },
    {
        "Segment": "New / Promising",
        "Rule": "R >= 3 and F == 1",
        "Definition": "Project-specific historical rule: single-order accounts with recent transactions relative to 2011-12-10.",
        "Action_Focus": "Evaluate second-order onboarding incentives and starter catalogs.",
    },
    {
        "Segment": "At-Risk (Previously Valuable)",
        "Rule": "R <= 2 and (F >= 3 or M >= 3)",
        "Definition": "Project-specific historical rule: formerly frequent or high-spend accounts whose latest order fell in the older half of the 2009-2011 window.",
        "Action_Focus": "Historical re-engagement opportunity—verify current account activity before launching outreach.",
    },
    {
        "Segment": "Hibernating / Low-Engagement",
        "Rule": "R <= 2 and F <= 2 and M <= 2",
        "Definition": "Project-specific historical rule: older, lower-frequency, lower-spend accounts as of 2011-12-10.",
        "Action_Focus": "Include only in low-cost seasonal catalog broadcasts.",
    },
]
