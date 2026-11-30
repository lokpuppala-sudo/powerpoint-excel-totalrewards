#!/usr/bin/env python3
"""Fill a Master Template deck chosen by the sheet's "Code" column.

Usage:
    python3 generate_from_master.py --employee "Employee 4"
    python3 generate_from_master.py --all --code 400

Only the text of specific runs is replaced (matched by slide + shape id, see
SLIDE_FIELDS_400). Every other zip entry is copied byte-for-byte, so layout,
fonts, media and formatting stay exactly as in the master.
"""
import argparse
import copy
import re
import sys
import zipfile

import openpyxl
from lxml import etree

NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "p": "http://schemas.openxmlformats.org/presentationml/2006/main"}


def whole(v):
    return f"{float(v):,.2f}"  # exact value, two decimals, no rounding to whole numbers


def txt(v):
    return "" if v is None else str(v).strip()


# Master 400: slide part -> list of (shape id, paragraph index, run index, getter(row)).
# "\x00" in a getter result is never produced; empty string blanks the run's text.
FIELDS_400 = {
    "ppt/slides/slide2.xml": [
        (9, 0, 0, lambda r: f"Dear {txt(r['First Name'])},"),
    ],
    "ppt/slides/slide3.xml": [
        (21, 0, 0, lambda r: txt(r["EOSPENS"])), (21, 0, 1, lambda r: ""), (21, 0, 2, lambda r: ""),
        (28, 0, 0, lambda r: whole(r["EOSPENS Value"])),
        (83, 0, 0, lambda r: whole(r["Total Comp"])),
        (11, 1, 0, lambda r: "House Rent"), (11, 2, 0, lambda r: "Transport"), (11, 3, 0, lambda r: "Utility"),
        (22, 0, 0, lambda r: whole(r["Basic Salary"])),
        (22, 1, 0, lambda r: whole(r["House Rent Allowance"])),
        (22, 2, 0, lambda r: whole(r["Transport Allowance"])),
        (22, 3, 0, lambda r: whole(r["Utility Allowance"])),
    ],
    "ppt/slides/slide4.xml": [
        (53, 0, 0, lambda r: txt(r["Medical"])),
        (60, 0, 0, lambda r: txt(r["Dental"])),
        (14, 0, 0, lambda r: txt(r["Vision"])),
        (93, 0, 0, lambda r: txt(r["Pension/Gratuity"])),
        (94, 0, 0, lambda r: txt(r["Second Line"])),
        (95, 0, 0, lambda r: txt(r["Third Line"])),
        (95, 0, 1, lambda r: txt(r["Fourth Line"])),
        (7, 0, 0, lambda r: txt(r["Allowances Section 1 Line 1"])),
        (6, 0, 0, lambda r: txt(r["Allowances Section 1 Line 2"])),
        (2, 0, 0, lambda r: txt(r["Allowances Section 1 Line 3"])),
        (10, 0, 0, lambda r: txt(r["Allowances Section 2 Line 1"])),
        (9, 0, 0, lambda r: txt(r["Allowances Section 2 Line 2"])),
    ],
}
def extend(extra):
    """Master = the 400 field set plus extra slide-3 fields (slides 2 and 4 are identical across masters)."""
    fields = {k: list(v) for k, v in FIELDS_400.items()}
    fields["ppt/slides/slide3.xml"] += extra
    return fields


OTHER_LANE = "Second Other Lane Name 411 First Lane,413 third"

# 401: + "Other cash" row (label/value from the sheet's Second Other Lane columns).
FIELDS_401 = extend([
    (32, 0, 0, lambda r: txt(r[OTHER_LANE])),
    (33, 0, 0, lambda r: whole(r["Second Other Lane Value"])),
])

# 410: + "Incentive" row (Bonus).
FIELDS_410 = extend([
    (32, 0, 0, lambda r: "Bonus"),
    (33, 0, 0, lambda r: whole(r["Bonus"])),
])

# 413: + "Incentive" row (Bonus) and a three-row "Other cash" block (Leave, Education, Other R).
FIELDS_413 = extend([
    (30, 0, 0, lambda r: "Bonus"),
    (51, 0, 0, lambda r: whole(r["Bonus"])),
    (9, 0, 0, lambda r: "Leave passage payment"),
    (9, 1, 0, lambda r: "Education assistance"),
    (9, 2, 0, lambda r: "Other reimbursements"),
    (19, 0, 0, lambda r: whole(r["Leave"])),
    (19, 1, 0, lambda r: whole(r["Education Reimbursements"])),
    (19, 2, 0, lambda r: whole(r["Other R"])),
])

# Masters 402, 411, 412 and 5xx exist but are not mapped: the sheet has no rows or column
# meaning for them yet. fill() skips those codes with a message.
FIELDS = {"400": FIELDS_400, "401": FIELDS_401, "410": FIELDS_410, "413": FIELDS_413}

def load(path):
    ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    head = [str(h).strip() if h else "" for h in rows[0]]
    return [dict(zip(head, r)) for r in rows[1:] if any(v not in (None, "") for v in r)]


def fill(master, row, out):
    fields = FIELDS[txt(row["Code"])]
    with zipfile.ZipFile(master) as zin, zipfile.ZipFile(out, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename in fields:
                root = etree.fromstring(data)
                for sid, pi, ri, get in fields[info.filename]:
                    sp = root.xpath(f".//p:sp[p:nvSpPr/p:cNvPr/@id='{sid}']", namespaces=NS)[0]
                    para = sp.xpath("./p:txBody/a:p", namespaces=NS)[pi]
                    run = para.xpath("./a:r", namespaces=NS)[ri]
                    run.find("a:t", NS).text = get(row)
                fifth = txt(row["Fifth Line"])
                if info.filename.endswith("slide4.xml") and fifth:
                    # Third gratuity line: clone the last run (and its line break) so the font,
                    # size and colour match, and append it inside the same text box.
                    para = root.xpath(".//p:sp[p:nvSpPr/p:cNvPr/@id='95']/p:txBody/a:p", namespaces=NS)[0]
                    last = para.xpath("./a:r", namespaces=NS)[-1]
                    br = copy.deepcopy(para.xpath("./a:br", namespaces=NS)[-1])
                    new = copy.deepcopy(last)
                    new.find("a:t", NS).text = fifth
                    last.addnext(br)
                    br.addnext(new)
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(info, data, compress_type=info.compress_type)
    print("wrote", out)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--data", default="Sample.xlsx")
    ap.add_argument("--master-dir", default="Master Templates")
    ap.add_argument("--employee")
    ap.add_argument("--all", action="store_true")
    ap.add_argument("--code")
    ap.add_argument("--output-dir", default=".")
    a = ap.parse_args()
    rows = load(a.data)
    if a.employee:
        rows = [r for r in rows if txt(r["Full Name"]).lower() == a.employee.lower()]
    elif not a.all:
        ap.error("pass --employee or --all")
    for r in rows:
        code = txt(r["Code"])
        if a.code and code != a.code:
            continue
        if code not in FIELDS:
            print(f"skip {r['Full Name']}: no field map for code {code}")
            continue
        fill(f"{a.master_dir}/Total Rewards Statement {code}.pptx", r,
             f"{a.output_dir}/Total Rewards Statement - {txt(r['Full Name'])}.pptx")


main()
