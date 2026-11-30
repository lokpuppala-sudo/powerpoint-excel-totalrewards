---
name: total-rewards-statement
description: Generate a personalized Total Rewards Statement PPTX for one or all employees by merging an Excel compensation/benefits sheet into the {{Placeholder}} tags of a PPTX template. Use when the user asks to clone/personalize the Total Rewards template, fill placeholders from Excel for an employee, or bulk-generate statements for everyone in the sheet.
---

Generate personalized Total Rewards Statement decks by merging Excel data into
a PPTX template's `{{Placeholder}}` text tags. The logic is implemented once in
`scripts/generate_statement.py` — always run that script rather than
reimplementing the merge by hand, so behavior stays consistent across runs and
across future sheets/templates.

## When to use this

- "Generate the Total Rewards statement for <employee>"
- "Create personalized decks for everyone in the sheet"
- "Clone the template and fill in <employee>'s numbers from Excel"

## How to run it

From the repo root (or pass explicit paths if the files live elsewhere):

```bash
# Single employee — template/data auto-detected if there's exactly one .pptx / .xlsx in cwd
python3 .claude/skills/total-rewards-statement/scripts/generate_statement.py --employee "Employee 1"

# Every employee in the sheet, one PPTX each
python3 .claude/skills/total-rewards-statement/scripts/generate_statement.py --all

# See what names are available to match against
python3 .claude/skills/total-rewards-statement/scripts/generate_statement.py --list

# Explicit paths (use when there's more than one .pptx/.xlsx in the directory,
# or the files live in a different folder / have a new name for a future cycle)
python3 .claude/skills/total-rewards-statement/scripts/generate_statement.py \
  --template "413 HD Template.pptx" --data "Sample.xlsx" --employee "Employee 1" \
  --output-dir .
```

Output files are named `Total Rewards Statement - <Name>.pptx` and written to
`--output-dir` (default: current directory).

## What it does

1. Loads the Excel workbook (first sheet, or `--sheet` if given) with `openpyxl`.
2. Matches a row by `Full Name` or `First Name` (case-insensitive) against `--employee`.
3. Builds a placeholder→value map from `PLACEHOLDER_MAP` in the script, formatting
   numeric fields as `AED 1,234.56` and text fields as trimmed strings.
4. Scans **every slide, every shape (including tables)** in the template for
   `{{PlaceholderName}}` tags split across one or more runs, and replaces them
   in place — this is robust to PowerPoint splitting a tag across runs (e.g.
   spellcheck), and to the template adding/removing/reordering slides.
5. Saves a new PPTX; the original template is never modified.

## Adapting to a new sheet or template

The script is generic — only `PLACEHOLDER_MAP` (top of
`scripts/generate_statement.py`) encodes the domain-specific mapping of
`{{Tag}}` → Excel column name → format (`"money"` or `"text"`). If a future
sheet renames a column, or the template introduces a new `{{Tag}}`:

- Add/edit one entry in `PLACEHOLDER_MAP` — everything else (row matching,
  run-splitting handling, multi-slide scan, bulk generation) keeps working
  unchanged.
- If a column referenced in `PLACEHOLDER_MAP` is missing from a given sheet,
  the script prints a warning listing the missing column(s) and leaves the
  corresponding `{{Tag}}` untouched in the output rather than failing outright.
- `--list` is the fastest way to confirm which name column and values the new
  sheet actually has before running `--all`.

## Current mapping (Total Rewards template)

| Placeholder | Excel column | Format |
|---|---|---|
| FirstName | First Name | text |
| EOSPENSName | EOSPENS | text |
| EOSPENS | EOSPENS Value | money |
| TotalComp | Total Comp | money |
| BasicSalary | Basic Salary | money |
| HouseRent | House Rent Allowance | money |
| Transport | Transport Allowance | money |
| Utility | Utility Allowance | money |
| Bonus | Bonus | money |
| Leave | Leave | money |
| Education | Education Reimbursements | money |
| OtherR | Other R | money |
| Medical | Medical | text |
| Dental | Dental | text |
| Vision | Vision | text |
| PensionGratuity | Pension/Gratuity | text |
| SecondLine..FifthLine | Second Line..Fifth Line | text |
| AllowancesSection1Line1..3 | Allowances Section 1 Line 1..3 | text |
| AllowancesSection2Line1..2 | Allowances Section 2 Line 1..2 | text |
