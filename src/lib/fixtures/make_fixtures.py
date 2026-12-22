"""Regenerates the real-file fixtures used by real-files.test.ts.

Requires python-docx and openpyxl:  python make_fixtures.py
"""
from pathlib import Path

import docx
import openpyxl

out = Path(__file__).parent

d = docx.Document()
d.add_heading('Quarterly Review', 0)
d.add_heading('Summary', 1)
d.add_paragraph('Revenue grew in every region this quarter.')
d.add_heading('Details', 3)  # skips level 2 on purpose
d.add_paragraph('Lorem ipsum dolor sit amet.')
d.add_paragraph('First point', style='List Bullet')
d.add_table(rows=2, cols=2)  # empty cells must not count as blank paragraphs
d.save(out / 'python-docx-report.docx')

wb = openpyxl.Workbook()
ws = wb.active
ws.title = 'Data'
ws.append(['Item', 'Qty', 'Price', 'Total'])
for i in range(2, 6):
    ws.append([f'x{i}', i, 10, f'=B{i}*C{i}'])
ws['D4'] = '=B4*C3'  # breaks the column's formula pattern on purpose
ws.append(['Sum', '=SUM(B2:B5)', None, '=SUM(D2:D5)'])
wb.create_sheet('Empty')
wb.save(out / 'openpyxl-model.xlsx')
