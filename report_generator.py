import csv
import os
from openpyxl import Workbook
from decimal import Decimal, ROUND_HALF_UP
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

import sys
import argparse
from datetime import date, datetime

REQUIRED_COLUMNS = ["Date", "Product", "Quantity", "Price"]

def to_money(value):
    """Round a Decimal to 2 places using ROUND_HALF_UP and return a Decimal."""
    if not isinstance(value, Decimal):
        value = Decimal(str(value))
    return value.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(bold=True, color="FFFFFF")
TITLE_FONT = Font(bold=True, size=14)
NEG_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
MONEY_FORMAT = '"$"#,##0.00;[Red]-"$"#,##0.00'
DATE_FORMAT = "dd-mmm-yyyy"
QUANTITY_FORMAT = '#,##0;[Red]-#,##0'

def style_header_row(ws, row_number, num_cols):
    for col in range(1, num_cols + 1):
        cell = ws.cell(row=row_number, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")

def set_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

def apply_money_format(ws, column_index, start_row, end_row):
    if start_row > end_row:
        return

    for r in range(start_row, end_row + 1):
        ws.cell(row=r, column=column_index).number_format = MONEY_FORMAT

def to_excel_date(value):
    """Convert valid ISO dates to Excel dates; preserve other values."""
    try:
        return datetime.strptime(value, "%Y-%m-%d").date()
    except (ValueError, TypeError):
        return value

def preflight_checks(path, encoding="utf-8-sig", delimiter=","):
    """Check the file before processing. Returns True if safe to proceed."""
    if not os.path.exists(path):
        print("ERROR: File not found: " + path)
        print("Please check the filename and try again.")
        return False

    if os.path.getsize(path) == 0:
        print("ERROR: File is empty: " + path)
        return False

    # Read just the header row using the selected CSV settings.
    try:
        with open(path, "r", newline="", encoding=encoding) as f:
            reader = csv.reader(f, delimiter=delimiter)
            header = next(reader, None)

    except (OSError, UnicodeError, csv.Error, LookupError) as e:
        print("ERROR: Could not read file: " + str(e))
        return False

    if not header:
        print("ERROR: File has no header row.")
        return False

    missing = [c for c in REQUIRED_COLUMNS if c not in header]

    if missing:
        print("ERROR: Missing required column(s): " + ", ".join(missing))
        print("Found columns: " + ", ".join(header))
        return False

    return True

def flag_suspicious(cleaned):
    """Return a list of flagged rows for client review. Rows stay in 'cleaned'."""
    flags = []
    seen = set()

    for i, row in enumerate(cleaned, start=1):
        if row["Quantity"] < 0:
            flags.append({"cleaned_row": i, "flag": "negative_quantity", "detail": row})
        if row["Price"] < 0:
            flags.append({"cleaned_row": i, "flag": "negative_price", "detail": row})
        if row["Quantity"] == 0:
            flags.append({"cleaned_row": i, "flag": "zero_quantity", "detail": row})
        if row["Price"] == 0:
            flags.append({"cleaned_row": i, "flag": "zero_price", "detail": row})

        key = (row["Date"], row["Product"], row["Quantity"], row["Price"])
        if key in seen:
            flags.append({"cleaned_row": i, "flag": "possible_duplicate", "detail": row})
        else:
            seen.add(key)

    return flags

def inspect_data(file_path, encoding="utf-8-sig", delimiter=","):
    """Inspect CSV structure and display sample records."""
    if not os.path.exists(file_path):
        print("ERROR: File not found: " + file_path)
        return False

    try:
        with open(file_path, "r", newline="", encoding=encoding) as f:
            reader = csv.DictReader(f, delimiter=delimiter)
            rows = list(reader)

        print("Columns: " + str(reader.fieldnames))
        print("Row count: " + str(len(rows)))
        print("--- First 3 rows ---")

        for r in rows[:3]:
            print(r)

        print("--- Last 2 rows ---")

        for r in rows[-2:]:
            print(r)

        return True

    except (OSError, UnicodeError, csv.Error, LookupError) as e:
        print("ERROR: Could not inspect file: " + str(e))
        return False

def clean_data(file_path, encoding="utf-8-sig", delimiter=","):
    """Clean CSV records and preserve rejected rows for review."""
    if not os.path.exists(file_path):
        print("ERROR: File not found: " + file_path)
        return [], {}, []

    cleaned = []
    rejected_rows = []

    dropped_reasons = {
        "missing_date": 0,
        "invalid_date": 0,
        "missing_product": 0,
        "missing_quantity": 0,
        "missing_price": 0,
        "invalid_number": 0,
    }

    try:
        with open(file_path, "r", newline="", encoding=encoding) as f:
            reader = csv.DictReader(f, delimiter=delimiter)

            for i, row in enumerate(reader, start=2):
                original_row = row.copy()

                row = {
                    k: (v.strip() if isinstance(v, str) else v)
                    for k, v in row.items()
                }

                reason = None

                if not row["Date"]:
                    reason = "missing_date"

                elif not row["Product"]:
                    reason = "missing_product"

                elif not row["Quantity"]:
                    reason = "missing_quantity"

                elif not row["Price"]:
                    reason = "missing_price"

                if reason is None:
                    try:
                        parsed_date = datetime.strptime(
                            row["Date"], "%Y-%m-%d"
                        )
                        if parsed_date.strftime("%Y-%m-%d") != row["Date"]:
                            reason = "invalid_date"
                    except ValueError:
                        reason = "invalid_date"

                if reason is None:
                    row["Product"] = row["Product"].title()

                    try:
                        row["Quantity"] = int(row["Quantity"])
                        row["Price"] = Decimal(row["Price"])

                    except (ValueError, ArithmeticError):
                        reason = "invalid_number"

                if reason:
                    dropped_reasons[reason] += 1

                    rejected_rows.append({
                        "row_number": i,
                        "reason": reason,
                        "raw": original_row,
                    })

                    continue

                cleaned.append(row)

    except (OSError, UnicodeError, csv.Error, LookupError) as e:
        print("ERROR: Could not clean file: " + str(e))
        return None

    total_dropped = sum(dropped_reasons.values())

    print("Cleaned rows: " + str(len(cleaned)))
    print("Dropped rows: " + str(total_dropped))

    for r, count in dropped_reasons.items():
        if count > 0:
            print("  - " + r + ": " + str(count))

    return cleaned, dropped_reasons, rejected_rows

def compute_summary(cleaned):
    if not cleaned:
        print("No clean data to summarize.")
        return {
            "total_revenue": Decimal("0.00"),
            "by_product": {},
            "by_month": {},
            "top_product": "",
        }

    total_revenue = Decimal("0.00")
    by_product = {}
    by_month = {}

    for row in cleaned:
        line_total = to_money(row["Price"] * row["Quantity"])
        total_revenue += line_total

        product = row["Product"]
        by_product[product] = by_product.get(product, Decimal("0.00")) + line_total

        month = row["Date"][:7]
        by_month[month] = by_month.get(month, Decimal("0.00")) + line_total

    top_product = max(by_product, key=by_product.get) if by_product else ""

    print("Total revenue: $" + str(to_money(total_revenue)))
    print("--- By product ---")
    for product, revenue in sorted(by_product.items(), key=lambda x: -x[1]):
        print("  " + product + ": $" + str(to_money(revenue)))
    print("--- By month ---")
    for month, revenue in sorted(by_month.items()):
        print("  " + month + ": $" + str(to_money(revenue)))
    print("Top product: " + top_product + " ($" + str(to_money(by_product.get(top_product, Decimal("0.00")))) + ")")

    return {
        "total_revenue": to_money(total_revenue),
        "by_product": by_product,
        "by_month": by_month,
        "top_product": top_product,
    }

def safe_output_path(input_path, output_dir=None):
    stem = os.path.splitext(os.path.basename(input_path))[0]
    if output_dir:
        os.makedirs(output_dir, exist_ok=True)
        base = os.path.join(output_dir, stem + "_report.xlsx")
    else:
        base = os.path.join(os.path.dirname(input_path), stem + "_report.xlsx")
        
    if not os.path.exists(base):
        return base

    n = 2
    while True:
        if output_dir:
            candidate = os.path.join(output_dir, stem + "_report_" + str(n) + ".xlsx")
        else:
            candidate = os.path.join(os.path.dirname(input_path), stem + "_report_" + str(n) + ".xlsx")
        if not os.path.exists(candidate):
            return candidate
        n += 1

def write_excel(cleaned, summary, reasons, rejected, flags, input_file, output_dir=None):
    output = safe_output_path(input_file, output_dir)
    wb = Workbook()

    # --- Sheet 1: Summary ---
    ws = wb.active
    ws.title = "Summary"

    ws["A1"] = "Sales Report — Summary"
    ws["A1"].font = TITLE_FONT
    ws.append([])

    ws.append(["Metric", "Value"])
    style_header_row(ws, ws.max_row, 2)
    ws.append(["Total revenue", to_money(summary["total_revenue"])])
    ws["B4"].number_format = MONEY_FORMAT
    ws.append(["Top product", summary["top_product"]])
    ws.append([])

    ws.append(["Product", "Revenue"])
    style_header_row(ws, ws.max_row, 2)
    product_start = ws.max_row + 1
    for product, revenue in sorted(summary["by_product"].items(), key=lambda x: -x[1]):
        ws.append([product, to_money(revenue)])
    apply_money_format(ws, 2, product_start, ws.max_row)
    ws.append([])

    ws.append(["Month", "Revenue"])
    style_header_row(ws, ws.max_row, 2)
    month_start = ws.max_row + 1
    for month, revenue in sorted(summary["by_month"].items()):
        ws.append([month, to_money(revenue)])
    apply_money_format(ws, 2, month_start, ws.max_row)

    set_widths(ws, [22, 18])

    # --- Sheet 2: Details ---
    ws2 = wb.create_sheet("Details")
    ws2.append(["Date", "Product", "Quantity", "Price", "Line Total"])
    style_header_row(ws2, 1, 5)
    for row in cleaned:
        ws2.append([
            to_excel_date(row["Date"]),
            row["Product"],
            row["Quantity"],
            to_money(row["Price"]),
            to_money(row["Price"] * row["Quantity"]),
        ])
    for r in range(2, ws2.max_row + 1):
        cell = ws2.cell(row=r, column=1)
        if isinstance(cell.value, date):
            cell.number_format = DATE_FORMAT
    apply_money_format(ws2, 4, 2, ws2.max_row)
    apply_money_format(ws2, 5, 2, ws2.max_row)
    set_widths(ws2, [12, 18, 10, 12, 14])
    ws2.freeze_panes = "A2"
    ws2.auto_filter.ref = "A1:E" + str(ws2.max_row)
    for r in range(2, ws2.max_row + 1):
        ws2.cell(row=r, column=3).number_format = QUANTITY_FORMAT
    # --- Sheet 3: Audit ---
    ws3 = wb.create_sheet("Audit")
    ws3.append(["Audit summary", "Count"])
    ws3["A1"].font = TITLE_FONT
    ws3.append(["Total input records", len(cleaned) + sum(reasons.values())])
    ws3.append(["Cleaned rows", len(cleaned)])
    ws3.append(["Dropped rows", sum(reasons.values())])
    ws3.append([])
    ws3.append(["Rejection reason", "Count"])
    style_header_row(ws3, ws3.max_row, 2)
    for reason, count in reasons.items():
        if count > 0:
            ws3.append([reason, count])
    set_widths(ws3, [22, 12])

    # --- Sheet 4: Rejected Records ---
    ws4 = wb.create_sheet("Rejected Records")
    ws4.append(["Row #", "Reason", "Date", "Product", "Quantity", "Price", "Possible Revenue"])
    style_header_row(ws4, 1, 7)
    for r in rejected:
        raw = r["raw"]
        try:
            qty = int(raw["Quantity"])
            price = Decimal(raw["Price"])
            possible = to_money(price * qty)
        except (ValueError, ArithmeticError, TypeError):
            possible = "cannot calculate"
        ws4.append([
            r["row_number"],
            r["reason"],
            raw.get("Date", ""),
            raw.get("Product", ""),
            raw.get("Quantity", ""),
            raw.get("Price", ""),
            possible,
        ])
    apply_money_format(ws4, 7, 2, ws4.max_row)
    set_widths(ws4, [8, 18, 12, 18, 10, 12, 18])
    ws4.freeze_panes = "A2"
    ws4.auto_filter.ref = "A1:G" + str(ws4.max_row)

    # --- Sheet 5: Flags ---
    ws5 = wb.create_sheet("Flags")
    ws5["A1"] = "Flags for Client Review"
    ws5["A1"].font = TITLE_FONT
    ws5.append([])
    ws5.append(["Total flags", len(flags)])
    if flags:
        note = (
            "These rows are INCLUDED in the totals. "
            "Review each one and decide if it is legitimate."
        )
    else:
        note = (
            "No transactions were flagged for review "
            "by the current checks."
        )

    ws5.append(["Note", note])
    ws5.append([])
    ws5.append(["Cleaned Row", "Flag", "Date", "Product", "Quantity", "Price", "Line Total"])
    style_header_row(ws5, ws5.max_row, 7)
    flag_start = ws5.max_row + 1
    for f in flags:
        d = f["detail"]
        line_total = to_money(d["Price"] * d["Quantity"])
        ws5.append([
            f["cleaned_row"],
            f["flag"],
            to_excel_date(d["Date"]),
            d["Product"],
            d["Quantity"],
            to_money(d["Price"]),
            line_total,
        ])
    for r in range(flag_start, ws5.max_row + 1):
        cell = ws5.cell(row=r, column=3)
        if isinstance(cell.value, date):
            cell.number_format = DATE_FORMAT

    for r in range(flag_start, ws5.max_row + 1):
        ws5.cell(row=r, column=5).number_format = QUANTITY_FORMAT
    apply_money_format(ws5, 6, flag_start, ws5.max_row)
    apply_money_format(ws5, 7, flag_start, ws5.max_row)
    for r in range(flag_start, ws5.max_row + 1):
        lt = ws5.cell(row=r, column=7).value
        if isinstance(lt, Decimal) and lt < 0:
            ws5.cell(row=r, column=7).fill = NEG_FILL
    set_widths(ws5, [12, 20, 12, 18, 10, 12, 14])
    ws5.freeze_panes = "A7"
    ws5.auto_filter.ref = "A6:G" + str(ws5.max_row)
    wb.save(output)
    print("Saved: " + output)

def main():
    parser = argparse.ArgumentParser(
        description="Clean a sales CSV and generate a formatted Excel report.",
        epilog='Example: python report_generator.py sales.csv --delimiter ";"'
    )

    parser.add_argument(
        "input_file",
        help="Path to the input CSV file"
    )

    parser.add_argument(
        "--output-dir",
        default=None,
        help="Directory to save the Excel report (default: same as input)"
    )

    parser.add_argument(
        "--verbose",
        action="store_true",
        help="Print detailed processing steps"
    )

    parser.add_argument(
        "--encoding",
        default="utf-8-sig",
        help="CSV character encoding (default: utf-8-sig)"
    )

    parser.add_argument(
        "--delimiter",
        default=",",
        help="CSV delimiter character (default: comma)"
    )

    args = parser.parse_args()

    INPUT_FILE = args.input_file
    OUTPUT_DIR = args.output_dir
    ENCODING = args.encoding
    DELIMITER = args.delimiter

    if len(DELIMITER) != 1:
        parser.error("--delimiter must be exactly one character.")

    if args.verbose:
        print("--- VERBOSE MODE ---")
        print("Input file: " + INPUT_FILE)
        print("Output directory: " + str(OUTPUT_DIR))
        print("Encoding: " + ENCODING)
        print("Delimiter: " + repr(DELIMITER))

    print("--- PRE-FLIGHT ---")

    if not preflight_checks(INPUT_FILE, ENCODING, DELIMITER):
        print("Aborted.")
        sys.exit(1)

    print("--- INSPECTION ---")

    if not inspect_data(INPUT_FILE, ENCODING, DELIMITER):
        print("Aborted.")
        sys.exit(1)

    print("--- CLEANING ---")

    result = clean_data(INPUT_FILE, ENCODING, DELIMITER)

    if result is None:
        print("Aborted.")
        sys.exit(1)

    cleaned, reasons, rejected = result

    print("--- FLAGS ---")

    flags = flag_suspicious(cleaned)

    if flags:
        print("Flagged for review: " + str(len(flags)))

        for f in flags:
            print("  cleaned row " + str(f["cleaned_row"]) + ": " + f["flag"])
    else:
        print("No flags.")

    print("--- SUMMARY ---")

    summary = compute_summary(cleaned)

    print("--- EXCEL ---")

    write_excel(
        cleaned,
        summary,
        reasons,
        rejected,
        flags,
        INPUT_FILE,
        OUTPUT_DIR
    )


if __name__ == "__main__":
    main()
