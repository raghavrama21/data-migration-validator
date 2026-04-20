"""
generate_demo.py — Creates crm_export.csv (Software A) and erp_import.csv (Software B)
with deliberately seeded errors to demonstrate the validator's detection capabilities.

No external API calls are made. All data is synthetic.
"""

import csv
from pathlib import Path

# ─────────────────────────────────────────────────────────────
# MASTER DATA
# 15 orders representing a CRM export (Software A).
# Column names follow CRM conventions.
# ─────────────────────────────────────────────────────────────

CRM_COLUMNS = [
    "order_id", "customer_name", "email", "amount", "currency",
    "status", "product_code", "quantity", "discount_pct",
    "region", "sales_rep", "created_at",
]

CRM_ROWS = [
    # order_id, customer_name, email, amount, currency, status,
    # product_code, quantity, discount_pct, region, sales_rep, created_at
    ["ORD-001", "Alice Nguyen",    "alice@acme.com",      "1250.00", "USD", "completed", "SKU-A1", "10", "5.0",  "West",     "Bob Smith",    "2024-01-05"],
    ["ORD-002", "Brian Tanner",    "brian@foocorp.com",   "3400.75", "USD", "completed", "SKU-B2", "5",  "0.0",  "East",     "Carol White",  "2024-01-07"],
    ["ORD-003", "Carmen Lopez",    "carmen@bar.io",       "780.50",  "EUR", "pending",   "SKU-C3", "2",  "10.0", "South",    "Dave Jones",   "2024-01-09"],
    ["ORD-004", "David Kim",       "dkim@startup.co",     "5000.00", "USD", "completed", "SKU-D4", "20", "15.0", "North",    "Eve Martin",   "2024-01-12"],
    ["ORD-005", "Eleanor Grant",   "egrant@bigco.com",    "920.00",  "GBP", "cancelled", "SKU-A1", "4",  "0.0",  "West",     "Bob Smith",    "2024-01-14"],
    ["ORD-006", "Frank Olson",     "folson@techllc.com",  "2100.00", "USD", "completed", "SKU-E5", "8",  "7.5",  "Central",  "Frank Olson",  "2024-01-15"],
    ["ORD-007", "Grace Patel",     "grace@mfgco.com",     "450.25",  "USD", "pending",   "SKU-F6", "3",  "0.0",  "East",     "Carol White",  "2024-01-18"],
    ["ORD-008", "Henry Wu",        "hwu@globalinc.com",   "6750.00", "USD", "completed", "SKU-G7", "15", "10.0", "West",     "Bob Smith",    "2024-01-20"],
    ["ORD-009", "Ingrid Svensson", "isven@nordic.se",     "1100.00", "EUR", "completed", "SKU-H8", "6",  "5.0",  "Europe",   "Dave Jones",   "2024-01-22"],
    ["ORD-010", "James Ford",      "jford@media.com",     "300.00",  "USD", "refunded",  "SKU-I9", "1",  "0.0",  "South",    "Eve Martin",   "2024-01-24"],
    ["ORD-011", "Karen Black",     "kblack@retail.com",   "2800.00", "USD", "completed", "SKU-J0", "12", "3.0",  "North",    "Frank Olson",  "2024-01-26"],
    ["ORD-012", "Leo Rivera",      "lrivera@dist.com",    "1560.40", "USD", "pending",   "SKU-A1", "7",  "0.0",  "Central",  "Carol White",  "2024-01-28"],
    ["ORD-013", "Mia Thornton",    "mia@fashion.com",     "4200.00", "GBP", "completed", "SKU-K1", "9",  "12.0", "Europe",   "Bob Smith",    "2024-01-30"],
    ["ORD-014", "Nathan Price",    "nprice@agri.com",     "875.00",  "USD", "completed", "SKU-L2", "11", "0.0",  "South",    "Eve Martin",   "2024-02-01"],
    ["ORD-015", "Olivia Chang",    "ochang@fin.com",      "3300.00", "USD", "completed", "SKU-M3", "5",  "5.0",  "East",     "Dave Jones",   "2024-02-03"],
]

# ─────────────────────────────────────────────────────────────
# ERP COLUMN NAMES (renamed equivalents for Software B)
# ─────────────────────────────────────────────────────────────

ERP_COLUMNS = [
    "order_ref", "client_name", "client_email", "total_amount", "currency_code",
    "order_status", "sku", "qty", "discount", "territory", "rep_name", "order_date",
]

# ─────────────────────────────────────────────────────────────
# ERROR SEEDS
# Each seed is documented with its order_id and expected detection.
# ─────────────────────────────────────────────────────────────

# Error 1 — ORD-002: amount changed (ETL rounding bug simulation)
# Validator should catch: numeric precision mismatch on total_amount
ERR_AMOUNT_ORDER = "ORD-002"
ERR_AMOUNT_CORRECT = "3400.75"
ERR_AMOUNT_WRONG   = "3400.8"    # rounded incorrectly to 1 decimal

# Error 2 — ORD-007: quantity off by 1 (inventory sync issue)
# Validator should catch: numeric mismatch on qty
ERR_QTY_ORDER = "ORD-007"
ERR_QTY_CORRECT = "3"
ERR_QTY_WRONG   = "4"

# Error 3 — ORD-010: status in UPPERCASE (case normalisation missed)
# Validator should catch: case mismatch on order_status
ERR_STATUS_ORDER = "ORD-010"
ERR_STATUS_CORRECT = "refunded"
ERR_STATUS_WRONG   = "REFUNDED"

# Error 4 — ORD-013: row entirely missing from B (dropped record)
# Validator should catch: missing_in_b
ERR_MISSING_ORDER = "ORD-013"

# Error 5 — ORD-999: extra row in B with no match in A (ghost record)
# Validator should catch: extra_in_b
ERR_EXTRA_ROW = ["ORD-999", "Ghost Record", "ghost@test.com", "0.00", "USD",
                 "completed", "SKU-Z9", "1", "0.0", "West", "Bob Smith", "2024-03-01"]

# Error 6 — ORD-011: customer_name with trailing whitespace in B (padding issue)
# Validator should catch: whitespace mismatch on client_name
ERR_WHITESPACE_ORDER = "ORD-011"
ERR_WHITESPACE_CORRECT = "Karen Black"
ERR_WHITESPACE_WRONG   = "Karen Black   "  # trailing spaces


def build_erp_row(crm_row: list) -> list:
    """
    Transform a CRM row into ERP format, applying column renames only.
    Columns are reordered to match ERP_COLUMNS from CRM_COLUMNS.
    CRM:  order_id, customer_name, email, amount, currency, status,
          product_code, quantity, discount_pct, region, sales_rep, created_at
    ERP:  order_ref, client_name,  client_email, total_amount, currency_code,
          order_status, sku, qty, discount, territory, rep_name, order_date
    Position mapping is 1-to-1; only names differ.
    """
    return list(crm_row)  # same values, just written under ERP column headers


def write_crm(path: str) -> None:
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(CRM_COLUMNS)
        for row in CRM_ROWS:
            writer.writerow(row)
    print(f"  Written: {path}  ({len(CRM_ROWS)} rows)")


def write_erp(path: str) -> None:
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(ERP_COLUMNS)
        for crm_row in CRM_ROWS:
            order_id = crm_row[0]

            # Skip ORD-013 entirely (Error 4: missing in B)
            if order_id == ERR_MISSING_ORDER:
                continue

            erp_row = build_erp_row(crm_row)

            # Error 1: amount rounding
            if order_id == ERR_AMOUNT_ORDER:
                erp_row[3] = ERR_AMOUNT_WRONG

            # Error 2: quantity off by 1
            if order_id == ERR_QTY_ORDER:
                erp_row[7] = ERR_QTY_WRONG

            # Error 3: uppercase status
            if order_id == ERR_STATUS_ORDER:
                erp_row[5] = ERR_STATUS_WRONG

            # Error 6: trailing whitespace on customer name
            if order_id == ERR_WHITESPACE_ORDER:
                erp_row[1] = ERR_WHITESPACE_WRONG

            writer.writerow(erp_row)

        # Error 5: ghost record (extra in B)
        writer.writerow(ERR_EXTRA_ROW)

    row_count = len(CRM_ROWS) - 1 + 1  # minus missing, plus ghost
    print(f"  Written: {path}  ({row_count} rows)")


def main() -> None:
    print("\n  Generating demo migration files...")
    print("  Seeded errors:")
    print(f"    1. {ERR_AMOUNT_ORDER}: amount {ERR_AMOUNT_CORRECT} → {ERR_AMOUNT_WRONG} (rounding bug)")
    print(f"    2. {ERR_QTY_ORDER}:    quantity {ERR_QTY_CORRECT} → {ERR_QTY_WRONG} (inventory sync issue)")
    print(f"    3. {ERR_STATUS_ORDER}: status '{ERR_STATUS_CORRECT}' → '{ERR_STATUS_WRONG}' (case normalisation)")
    print(f"    4. {ERR_MISSING_ORDER}: row dropped from B (missing record)")
    print(f"    5. ORD-999: ghost row in B (no match in A)")
    print(f"    6. {ERR_WHITESPACE_ORDER}: trailing spaces on customer_name in B")
    print()

    write_crm("crm_export.csv")
    write_erp("erp_import.csv")

    print("\n  Done. Run the validator with:")
    print("    python data_validator.py --a crm_export.csv --b erp_import.csv")
    print("    python data_validator.py --a crm_export.csv --b erp_import.csv --mode ci")
    print("    python data_validator.py --a crm_export.csv --b erp_import.csv --report report.html --csv diff.csv")


if __name__ == "__main__":
    main()
