"""Extra review lists for the team: merged duplicates, values left empty, store transfer pairs, non-active stores.
Usage: python3 review_lists.py <data folder>  ->  <data folder>/lists_v1.xlsx
"""
import os, sys, collections, re
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import audit
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

cap = {}
audit.write_xlsx = lambda rows, *a, **k: cap.update(rows=rows)
S = sys.argv[1].rstrip("/") + "/"  # folder with sheet_values.json, sheet_format.json, hubspot_snapshot.json, ai_suggestions.json
audit.main(S+"sheet_values.json", S+"sheet_format.json", S+"hubspot_snapshot.json", S+"ai_suggestions.json", "/dev/null")
rows = cap["rows"]
by_num = {r.num: r for r in rows}
HF, HFont = PatternFill("solid", fgColor="434343"), Font(bold=True, color="FFFFFF")
wb = Workbook(); wb.remove(wb.active)

def sheet(title, note, header, data, widths):
    ws = wb.create_sheet(title)
    ws.append([note]); ws.cell(1, 1).font = Font(bold=True)
    ws.append(header)
    for c in ws[2]:
        c.fill, c.font = HF, HFont
    for d in data:
        ws.append([audit.safe(x) if isinstance(x, str) else x for x in d])
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for row in ws.iter_rows(min_row=3):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:{get_column_letter(len(header))}{ws.max_row}"
    print(title, len(data))

# 1. merged duplicates
data = []
for r in rows:
    if "DUPLICATE_ROW_SKIPPED" in r.flags:
        keep = by_num[int(re.search(r"row (\d+)", r.flags["DUPLICATE_ROW_SKIPPED"][0]).group(1))]
        kept_info = " | ".join(x for x in keep.flags.get("DUPLICATE_ROW_KEPT", []) if f"row {r.num} " in x)
        data.append([r.g("C"), r.num, r.g("T"), r.g("AN"), keep.num, keep.g("T"), keep.g("AN"), r.g("CF"), keep.g("CF"), kept_info])
sheet("List - Merged Duplicates",
      "Rows with the same Berry Acronym. We keep the row with the latest Sales Order Date (the 'kept' row). Empty cells in the kept row are filled from the dropped row. Sales Order Date = the INITIAL (earliest) one. The dropped row is not imported.",
      ["Berry Acronym", "Dropped row", "Dropped: Sales Order Date", "Dropped: Branch ID", "Kept row", "Sales Order Date imported (initial)", "Kept: Branch ID",
       "Dropped: Location Status", "Kept: Location Status", "Details (columns filled from the dropped row; values that were different)"],
      data, [14, 10, 14, 26, 10, 14, 26, 14, 14, 110])

# 2. left empty
TYPES = {"VALUE_INVALID": "Value does not fit the HubSpot field", "DATE_OUT_OF_RANGE": "Date outside 2019-2027",
         "EMAIL_INVALID": "Not a valid email (no contact created)", "VALUE_DROPPED": "Status word in a date/typed field (e.g. 'Self', 'Pending')",
         "STRUCK_VALUE": "Struck-through value"}
data = []
for r in rows:
    if r.action == "SKIP" or r.g("B") == "TW":
        continue
    for code, t in TYPES.items():
        for reason in r.flags.get(code, []):
            for part in reason.split(" | "):
                m = re.match(r"([A-Z]{1,2}) (.+?)\s*: '(.*?)'", part) or re.match(r"([A-Z]{1,2}) (.+?)\s*: (negative value .*)", part)
                if m:
                    col, field, val = m.group(1), m.group(2), m.group(3)
                else:
                    m = re.match(r"(POC|Escalation) email '(.*)'", part)
                    col, field, val = ("O" if m and m.group(1) == "POC" else "Q", f"{m.group(1)} email", m.group(2)) if m else ("", "", "")
                tt = "Non-US timezone (not a HubSpot option)" if "non-US timezone" in part else t
                data.append([r.num, r.g("C"), r.g("E"), r.g("I"), col, field.strip(), val, tt, part])
sheet("List - Left Empty",
      "Values we leave EMPTY in HubSpot, because they do not fit the HubSpot field. Fix the value in BerryBoard Config if it is important. Filter column 'Type'.",
      ["Sheet row", "Berry Acronym", "Brand", "Store Name", "Column", "Field", "Value in the sheet", "Type", "Details"],
      data, [9, 14, 14, 18, 8, 34, 34, 40, 70])

# 3. store transfer pairs
groups = collections.defaultdict(list)
for r in rows:
    if "STORE_TRANSFER_PAIR" in r.flags and r.g("B") != "TW":
        groups[(r.g("E"), r.g("H").lstrip("0") or "0")].append(r)
data = []
for i, (k, grs) in enumerate(sorted(groups.items(), key=lambda x: min(r.num for r in x[1])), 1):
    for r in sorted(grs, key=lambda x: x.num):
        data.append([i, r.num, r.g("C"), r.g("E"), r.g("H"), r.g("I"), r.g("F"), r.g("G"), r.g("CF"),
                     r.g("DB"), r.g("DA"), r.g("T"), r.action.split()[0]])
sheet("List - Store Transfer Pairs",
      "Stores with the same Brand + store number, where one row has the status Store Transfer. Each acronym is imported as its own Store. Rows with the same Pair # belong together.",
      ["Pair #", "Sheet row", "Berry Acronym", "Brand", "National Store Number", "Store Name", "Corporation Name", "Parent Company Name",
       "Location Status", "New Store Berry Acronym", "Transferred Store End Date", "Sales Order Date", "Import action"],
      data, [7, 9, 14, 14, 20, 16, 30, 28, 16, 16, 16, 14, 12])

# 4. non-active stores (for the team)
data = [[r.num, r.g("C"), r.g("B"), r.g("E"), r.g("I"), r.g("F"), r.g("G"), r.g("CF") or "(empty)", r.g("CK"), r.g("CL"), r.g("DA"), r.g("DB")]
        for r in rows if r.action != "SKIP" and r.g("CF") != "Active" and r.g("B") != "TW"]
sheet("List - Non-Active Stores",
      "All stores that will be imported with a Location Status other than Active (TW stores not included). For the team: update the license status in HubSpot after the import.",
      ["Sheet row", "Berry Acronym", "Region", "Brand", "Store Name", "Corporation Name", "Parent Company Name", "Location Status",
       "DT Timer Churn Date", "DT Timer Service Shutdown Date", "Transferred Store End Date", "New Store Berry Acronym"],
      data, [9, 14, 9, 14, 18, 30, 28, 16, 14, 14, 16, 16])
wb.save(S + "lists_v1.xlsx")
