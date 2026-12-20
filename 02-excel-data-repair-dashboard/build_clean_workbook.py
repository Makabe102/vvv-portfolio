"""
Zero-dependency CSV Cleaner & Multi-Sheet Excel (.xlsx) KPI Workbook Builder.
Demonstrates:
  - Deduplicating messy rows & trimming whitespace
  - Normalizing mixed date formats (YYYY/MM/DD, DD-MM-YYYY, MM/DD/YYYY)
  - Converting text-formatted currency strings ("$1,420.50") to real numeric values
  - Generating a valid multi-sheet Excel .xlsx workbook with live formulas
    (SUM, IFERROR, Net Profit, Margin %) that recalculate automatically.
"""
import csv
import re
import zipfile
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from xml.sax.saxutils import escape


def parse_date(raw: str) -> str:
    raw = raw.strip()
    for fmt in ("%Y/%m/%d", "%Y-%m-%d", "%d-%m-%Y", "%m/%d/%Y"):
        try:
            return datetime.strptime(raw, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return raw


def parse_money(raw: str) -> float:
    cleaned = re.sub(r"[^0-9.\-]", "", raw.strip())
    return float(cleaned) if cleaned else 0.0


def clean_records(input_csv: Path):
    seen_ids = set()
    clean_rows = []
    raw_rows = []
    duplicates_removed = 0

    with input_csv.open(newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        for r in reader:
            raw_rows.append(list(r.values()))
            oid = r["order_id"].strip().upper()
            if oid in seen_ids:
                duplicates_removed += 1
                continue
            seen_ids.add(oid)
            date_iso = parse_date(r["date"])
            status = r["status"].strip().title()
            rev = parse_money(r["revenue"])
            exp = parse_money(r["expenses"])
            clean_rows.append({
                "order_id": oid,
                "date": date_iso,
                "month": date_iso[:7],
                "client": " ".join(r["client"].split()),
                "channel": r["channel"].strip().title(),
                "status": status,
                "revenue": rev if status == "Paid" else 0.0,
                "expenses": exp if status == "Paid" else 0.0,
            })

    return raw_rows, clean_rows, duplicates_removed


def col_letter(idx: int) -> str:
    s = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        s = chr(65 + rem) + s
    return s


def build_sheet_xml(rows) -> str:
    lines = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
        '<sheetData>',
    ]
    for r_idx, row in enumerate(rows, start=1):
        lines.append(f'<row r="{r_idx}">')
        for c_idx, val in enumerate(row, start=1):
            ref = f"{col_letter(c_idx)}{r_idx}"
            if isinstance(val, tuple) and val[0] == "f":
                lines.append(f'<c r="{ref}"><f>{escape(val[1])}</f></c>')
            elif isinstance(val, (int, float)):
                lines.append(f'<c r="{ref}"><v>{val}</v></c>')
            else:
                lines.append(f'<c r="{ref}" t="inlineStr"><is><t>{escape(str(val))}</t></is></c>')
        lines.append('</row>')
    lines.append('</sheetData></worksheet>')
    return "\n".join(lines)


def write_xlsx(path: Path, sheets: list[tuple[str, list]]):
    content_types = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
    ]
    wb_sheets = []
    wb_rels = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
    ]
    for idx, (name, _) in enumerate(sheets, start=1):
        content_types.append(
            f'<Override PartName="/xl/worksheets/sheet{idx}.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        )
        wb_sheets.append(f'<sheet name="{escape(name)}" sheetId="{idx}" r:id="rId{idx}"/>')
        wb_rels.append(
            f'<Relationship Id="rId{idx}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
            f'Target="worksheets/sheet{idx}.xml"/>'
        )
    content_types.append('</Types>')
    wb_rels.append('</Relationships>')

    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets>{"".join(wb_sheets)}</sheets></workbook>'
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>'
    )

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", "\n".join(content_types))
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", "\n".join(wb_rels))
        for idx, (_, rows) in enumerate(sheets, start=1):
            zf.writestr(f"xl/worksheets/sheet{idx}.xml", build_sheet_xml(rows))


def main():
    base = Path(__file__).parent
    raw_rows, clean_rows, dupes = clean_records(base / "raw_messy_export.csv")

    # Save clean CSV
    with (base / "Clean_Transactions.csv").open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Order_ID", "Date", "Month", "Client", "Channel", "Status", "Revenue", "Expenses", "Net_Profit", "Margin"])
        for r in clean_rows:
            profit = r["revenue"] - r["expenses"]
            margin = (profit / r["revenue"]) if r["revenue"] else 0.0
            w.writerow([r["order_id"], r["date"], r["month"], r["client"], r["channel"], r["status"],
                        f"{r['revenue']:.2f}", f"{r['expenses']:.2f}", f"{profit:.2f}", f"{margin:.4f}"])

    # Sheet 2: Clean_Transactions with real Excel formulas
    tx_sheet = [["Order_ID", "Date", "Month", "Client", "Channel", "Status", "Revenue", "Expenses", "Net_Profit", "Margin"]]
    for i, r in enumerate(clean_rows, start=2):
        tx_sheet.append([
            r["order_id"], r["date"], r["month"], r["client"], r["channel"], r["status"],
            r["revenue"], r["expenses"],
            ("f", f"G{i}-H{i}"),
            ("f", f"IFERROR(I{i}/G{i},0)"),
        ])
    last_tx = len(clean_rows) + 1

    # Sheet 1: Executive_Dashboard with dynamic SUM / SUMIF / IFERROR formulas
    months = sorted({r["month"] for r in clean_rows})
    dash_sheet = [
        ["EXECUTIVE KPI SUMMARY (LIVE EXCEL FORMULAS)", "", "", "", ""],
        ["Duplicates Removed", dupes, "", "Audit Rows Kept", len(raw_rows)],
        ["Total Net Revenue", ("f", f"SUM(Clean_Transactions!G2:G{last_tx})"), "", "Total Net Profit", ("f", f"SUM(Clean_Transactions!I2:I{last_tx})")],
        ["Total Expenses", ("f", f"SUM(Clean_Transactions!H2:H{last_tx})"), "", "Overall Margin", ("f", "IFERROR(E3/B3,0)")],
        ["", "", "", "", ""],
        ["Month", "Revenue", "Expenses", "Net Profit", "Margin"],
    ]
    for idx, m in enumerate(months, start=7):
        dash_sheet.append([
            m,
            ("f", f'SUMIF(Clean_Transactions!C2:C{last_tx},A{idx},Clean_Transactions!G2:G{last_tx})'),
            ("f", f'SUMIF(Clean_Transactions!C2:C{last_tx},A{idx},Clean_Transactions!H2:H{last_tx})'),
            ("f", f"B{idx}-C{idx}"),
            ("f", f"IFERROR(D{idx}/B{idx},0)"),
        ])

    # Sheet 3: Raw_Before_Cleanup
    raw_sheet = [["order_id", "date", "client", "channel", "revenue", "expenses", "status"]] + raw_rows

    xlsx_path = base / "Executive_KPI_Dashboard_Fixed.xlsx"
    write_xlsx(xlsx_path, [
        ("Executive_Dashboard", dash_sheet),
        ("Clean_Transactions", tx_sheet),
        ("Raw_Before_Cleanup", raw_sheet),
    ])
    print(f"Created {xlsx_path.name} ({xlsx_path.stat().st_size} bytes) | Clean rows: {len(clean_rows)} | Duplicates removed: {dupes}")


if __name__ == "__main__":
    main()
