"""Regenerate the external XLSX sample using openpyxl 3.1.5."""
from pathlib import Path
from openpyxl import Workbook
from openpyxl.worksheet.hyperlink import Hyperlink

book = Workbook()
sheet = book.active
sheet.title = '预算汇总'
sheet.append(['科目', '金额', '跳转'])
sheet.append(['明细说明', '采购记录', '采购记录'])
sheet.append(['单价', 21])
sheet.append(['预算', '=B3*2'])
for ref, suffix, tip in [
    ('B2', '采购', '采购清单'),
    ('B3', '单价', '原始单价'),
    ('B4', '总额', '预算 <含税> & "本季"'),
]:
    sheet[ref].hyperlink = Hyperlink(ref=ref, target=f'https://example.org/预算?q={suffix}&year=2026#本季', tooltip=tip)
detail = book.create_sheet("O'Brien 明细")
detail['A1'] = '备注'
detail['A2'] = '二季度'
sheet['C3'] = '查看明细'
sheet['C3'].hyperlink = Hyperlink(ref='C3', location="'O''Brien 明细'!$A$2", tooltip='二季度明细')
book.save(Path(__file__).with_suffix('.xlsx'))
