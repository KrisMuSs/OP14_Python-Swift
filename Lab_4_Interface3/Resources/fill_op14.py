import sys
import json
import mimetypes

mimetypes.knownfiles = []
mimetypes.init(files=[])

from openpyxl import load_workbook
from openpyxl.utils import range_boundaries

template_path = sys.argv[1]
json_path = sys.argv[2]
output_path = sys.argv[3]

with open(json_path, "r", encoding="utf-8") as f:
    data = json.load(f)

wb = load_workbook(template_path)
ws = wb[wb.sheetnames[0]]

def resolve_real_cell_address(sheet, cell_address):
    for merged_range in sheet.merged_cells.ranges:
        if cell_address in merged_range:
            min_col, min_row, max_col, max_row = range_boundaries(str(merged_range))
            return sheet.cell(row=min_row, column=min_col).coordinate
    return cell_address

def setv(cell, value):
    real_cell = resolve_real_cell_address(ws, cell)
    ws[real_cell] = "" if value is None else value

def to_number_or_text(value):
    if value is None:
        return ""
    if isinstance(value, (int, float)):
        return value

    s = str(value).strip()
    if s == "":
        return ""

    s2 = s.replace(" ", "").replace(",", ".")
    try:
        if "." in s2:
            return float(s2)
        return int(s2)
    except ValueError:
        return s

def write_financial_row(row_num, row_data, include_sale_amount=True, include_doc=True):
    if row_data is None:
        return

    setv(f"A{row_num}", row_data.get("operation", ""))

    if include_sale_amount:
        setv(f"K{row_num}", to_number_or_text(row_data.get("saleAmount", "")))

    if include_doc:
        setv(f"O{row_num}", row_data.get("docDate", ""))
        setv(f"S{row_num}", row_data.get("docNumber", ""))

    setv(f"W{row_num}", to_number_or_text(row_data.get("accountingCost", "")))
    setv(f"AC{row_num}", to_number_or_text(row_data.get("productsCost", "")))
    setv(f"AG{row_num}", to_number_or_text(row_data.get("spicesCost", "")))
    setv(f"AK{row_num}", to_number_or_text(row_data.get("tareCost", "")))
    setv(f"AN{row_num}", to_number_or_text(row_data.get("glassTareCost", "")))
    setv(f"AQ{row_num}", row_data.get("accountingNote", ""))

setv("A7", data.get("organization", ""))
setv("A9", data.get("department", ""))

setv("AO10", data.get("activityCode", ""))
setv("AO11", data.get("operationType", ""))

setv("AO6", data.get("okudCode", "0330514"))
setv("AO7", data.get("okpoCode", ""))

setv("AF14", data.get("documentNumber", ""))
setv("AO14", data.get("documentDate", ""))

setv("Q18", data.get("responsiblePosition", ""))
setv("Z18", data.get("responsibleName", ""))
setv("AT18", data.get("personnelNumber", ""))
write_financial_row(26, data.get("openingBalance", {}), include_sale_amount=False, include_doc=False)
incoming_rows = data.get("incomingRows", [])
for i in range(min(len(incoming_rows), 19)):
    write_financial_row(29 + i, incoming_rows[i], include_sale_amount=False, include_doc=True)

write_financial_row(48, data.get("incomingTotal", {}), include_sale_amount=False, include_doc=False)
write_financial_row(49, data.get("balanceAfterIncoming", {}), include_sale_amount=False, include_doc=False)
write_financial_row(58, data.get("carriedForward", {}), include_sale_amount=False, include_doc=False)
expense_rows = data.get("expenseRows", [])
for i in range(min(len(expense_rows), 14)):
    write_financial_row(60 + i, expense_rows[i], include_sale_amount=True, include_doc=True)

write_financial_row(74, data.get("expenseTotal", {}), include_sale_amount=True, include_doc=False)
write_financial_row(75, data.get("closingBalance", {}), include_sale_amount=False, include_doc=False)
write_financial_row(77, data.get("actualBalance", {}), include_sale_amount=False, include_doc=False)
write_financial_row(79, data.get("surplus", {}), include_sale_amount=False, include_doc=False)
write_financial_row(80, data.get("shortage", {}), include_sale_amount=False, include_doc=False)
setv("H82", data.get("attachmentsCountText", ""))
setv("Q84", data.get("materiallyResponsibleSignatureName", ""))
setv("G87", data.get("worker1Name", ""))
setv("G89", data.get("worker2Name", ""))
setv("G91", data.get("worker3Name", ""))
setv("W94", data.get("checkedByPosition", ""))
setv("AL95", data.get("checkedByName", ""))

setv("A98", data.get("managerDecision", ""))
setv("H101", data.get("managerPosition", ""))
setv("AF101", data.get("managerName", ""))

wb.save(output_path)
print(output_path)
