#!/usr/bin/env python3
"""Generate a personalized Total Rewards Statement PPTX from a template + Excel row.

Usage:
    python3 generate_statement.py --employee "Employee 1"
    python3 generate_statement.py --employee "Employee 1" --template "413 HD Template.pptx" --data "Sample.xlsx"
    python3 generate_statement.py --all                       # one PPTX per row in the sheet
    python3 generate_statement.py --list                      # list employee names found in the sheet

Placeholders in the PPTX template look like {{PlaceholderName}} and are matched
against the PLACEHOLDER_MAP below, which points each placeholder at an Excel
column name (and a formatting rule: "money" or "text"). Edit PLACEHOLDER_MAP if
future sheets rename columns or the template introduces new placeholders -
everything else in this script is generic and does not need to change.
"""
import argparse
import glob
import os
import re
import sys

import openpyxl
from pptx import Presentation

# Placeholder name (without the {{ }}) -> (Excel column name, format)
# format: "money" -> "AED 1,234.56" ; "text" -> raw text, trimmed ; "raw" -> str(value) untouched
PLACEHOLDER_MAP = {
    "FirstName": ("First Name", "text"),
    "EOSPENSName": ("EOSPENS", "text"),
    "EOSPENS": ("EOSPENS Value", "money"),
    "TotalComp": ("Total Comp", "money"),
    "BasicSalary": ("Basic Salary", "money"),
    "HouseRent": ("House Rent Allowance", "money"),
    "Transport": ("Transport Allowance", "money"),
    "Utility": ("Utility Allowance", "money"),
    "Bonus": ("Bonus", "money"),
    "Leave": ("Leave", "money"),
    "Education": ("Education Reimbursements", "money"),
    "OtherR": ("Other R", "money"),
    "Medical": ("Medical", "text"),
    "Dental": ("Dental", "text"),
    "Vision": ("Vision", "text"),
    "PensionGratuity": ("Pension/Gratuity", "text"),
    "SecondLine": ("Second Line", "text"),
    "ThirdLine": ("Third Line", "text"),
    "FourthLine": ("Fourth Line", "text"),
    "FifthLine": ("Fifth Line", "text"),
    "AllowancesSection1Line1": ("Allowances Section 1 Line 1", "text"),
    "AllowancesSection1Line2": ("Allowances Section 1 Line 2", "text"),
    "AllowancesSection1Line3": ("Allowances Section 1 Line 3", "text"),
    "AllowancesSection2Line1": ("Allowances Section 2 Line 1", "text"),
    "AllowancesSection2Line2": ("Allowances Section 2 Line 2", "text"),
}

# Columns checked (in order) to match --employee against, and to derive the
# output file name / {{FirstName}} value.
NAME_COLUMNS = ["Full Name", "First Name"]


def find_default_file(pattern):
    matches = [
        f
        for f in glob.glob(pattern)
        if not os.path.basename(f).startswith("~$")
        and not os.path.basename(f).startswith("Total Rewards Statement - ")
    ]
    if len(matches) == 1:
        return matches[0]
    return None


def load_rows(xlsx_path, sheet_name=None):
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb[sheet_name] if sheet_name else wb[wb.sheetnames[0]]
    rows = list(ws.iter_rows(values_only=True))
    header = [str(h).strip() if h is not None else "" for h in rows[0]]
    col = {name: i for i, name in enumerate(header)}
    data_rows = [r for r in rows[1:] if any(v is not None and str(v).strip() != "" for v in r)]
    return col, data_rows


def row_name(row, col):
    for name_col in NAME_COLUMNS:
        if name_col in col:
            val = row[col[name_col]]
            if val is not None and str(val).strip():
                return str(val).strip()
    return None


def money(v):
    if v is None or v == "":
        return ""
    try:
        return f"AED {float(v):,.2f}"
    except (TypeError, ValueError):
        return str(v)


def text(v):
    if v is None:
        return ""
    return str(v).strip()


def build_mapping(row, col):
    mapping = {}
    missing_columns = []
    for placeholder, (column_name, fmt) in PLACEHOLDER_MAP.items():
        if column_name not in col:
            missing_columns.append(column_name)
            continue
        raw = row[col[column_name]]
        mapping[placeholder] = money(raw) if fmt == "money" else text(raw)
    if missing_columns:
        print(
            f"Warning: {len(missing_columns)} column(s) not found in sheet, "
            f"leaving those placeholders untouched: {sorted(set(missing_columns))}",
            file=sys.stderr,
        )
    return mapping


def replace_in_textframe(tf, mapping):
    changed = False
    for p in tf.paragraphs:
        if not p.runs:
            continue
        full_text = "".join(r.text for r in p.runs)
        if "{{" not in full_text:
            continue
        new_text = full_text
        for key, val in mapping.items():
            new_text = new_text.replace("{{" + key + "}}", val)
        if new_text != full_text:
            p.runs[0].text = new_text
            for r in p.runs[1:]:
                r.text = ""
            changed = True
    return changed


def apply_mapping_to_deck(template_path, mapping, output_path):
    prs = Presentation(template_path)
    updated = 0
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame and replace_in_textframe(shape.text_frame, mapping):
                updated += 1
            if shape.has_table:
                for r in shape.table.rows:
                    for c in r.cells:
                        if replace_in_textframe(c.text_frame, mapping):
                            updated += 1
    prs.save(output_path)
    return updated


def generate_for_row(template_path, row, col, output_dir):
    name = row_name(row, col) or "Employee"
    mapping = build_mapping(row, col)
    safe_name = re.sub(r'[\\/:*?"<>|]', "_", name)
    output_path = os.path.join(output_dir, f"Total Rewards Statement - {safe_name}.pptx")
    updated = apply_mapping_to_deck(template_path, mapping, output_path)
    print(f"[{name}] updated {updated} text frame(s) -> {output_path}")
    return output_path


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--template", help="Path to the PPTX template. Auto-detected if there is exactly one *.pptx in the current directory.")
    parser.add_argument("--data", help="Path to the Excel workbook. Auto-detected if there is exactly one *.xlsx in the current directory.")
    parser.add_argument("--sheet", help="Sheet name to read (defaults to the first sheet).")
    parser.add_argument("--employee", help="Full Name or First Name value to match a single row.")
    parser.add_argument("--all", action="store_true", help="Generate one PPTX per row in the sheet.")
    parser.add_argument("--list", action="store_true", help="List employee names found in the sheet and exit.")
    parser.add_argument("--output-dir", default=".", help="Directory to write generated PPTX file(s) into (default: current directory).")
    args = parser.parse_args()

    template_path = args.template or find_default_file("*.pptx")
    data_path = args.data or find_default_file("*.xlsx")

    if not args.list:
        if not template_path or not os.path.isfile(template_path):
            parser.error("Could not determine the PPTX template. Pass --template explicitly.")
    if not data_path or not os.path.isfile(data_path):
        parser.error("Could not determine the Excel data file. Pass --data explicitly.")

    col, rows = load_rows(data_path, args.sheet)

    if args.list:
        for r in rows:
            print(row_name(r, col))
        return

    if args.all:
        for r in rows:
            generate_for_row(template_path, r, col, args.output_dir)
        return

    if not args.employee:
        parser.error("Pass --employee \"Name\", or use --all / --list.")

    target = args.employee.strip().lower()
    match = None
    for r in rows:
        name = row_name(r, col)
        if name and name.strip().lower() == target:
            match = r
            break
    if match is None:
        available = [row_name(r, col) for r in rows]
        parser.error(f"Employee '{args.employee}' not found. Available: {available}")

    generate_for_row(template_path, match, col, args.output_dir)


if __name__ == "__main__":
    main()
