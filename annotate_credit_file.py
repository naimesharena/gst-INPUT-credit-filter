"""Add a reviewable book category in the final column of the credit workbook."""
from pathlib import Path
import runpy
import re
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

root = Path(__file__).resolve().parent
# Reuse exactly the reconciliation's one-to-one matching and duplicate checks.
data = runpy.run_path(str(root / 'reconcile.py'))
books, twos, reverse = data['books'], data['twos'], data['reverse']
matched = {b['j']: b for b in books if b['j'] is not None}
workbook = openpyxl.load_workbook(root / 'CREDIT Taken in gstr-3b.xlsx')
config = [('B2B', 1, 0), ('B2B-CDNR', 5, 0), ('B2BA', 6, 2)]
for sheet_name, header_row, gst_col in config:
    sheet = workbook[sheet_name]
    col = sheet.max_column + 1
    cell = sheet.cell(header_row, col, 'Books category / review')
    cell.font = Font(bold=True, color='FFFFFF')
    cell.fill = PatternFill('solid', fgColor='174A68')
    sheet.column_dimensions[get_column_letter(col)].width = 42
    if sheet_name == 'B2B':
        for j, t in enumerate(twos):
            if j in matched:
                b = matched[j]
                category = b['category']
                text = category if b['status'] == 'Candidate match - verify supplier' else f"{category} - review: {b['status']}"
            else:
                text = 'Review - multiple/duplicate book candidates' if reverse[j] else 'Review - no book match'
            sheet.cell(t['row'], col, text)
    else:
        for row in range(header_row + 1, sheet.max_row + 1):
            gstin = str(sheet.cell(row, gst_col + 1).value or '').strip().upper()
            if re.fullmatch(r'[0-9A-Z]{15}', gstin):
                sheet.cell(row, col, 'Review - note/amendment not matched')
workbook.save(root / 'output/CREDIT_taken_with_book_category.xlsx')
