"""
検証用: 太字ヘッダー・通貨書式・実際のExcelネイティブ棒グラフを持つテンプレートを生成する。
Node側(excelWriter.service.ts)がこれらを壊さずに値だけを更新できるかを検証するための素材。
"""
import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, numbers

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "月次実績"

ws["A1"] = "2026年8月度 部門別売上実績"
ws.merge_cells("A1:C1")
ws["A1"].font = Font(bold=True, size=14)

ws["A3"] = "部門"
ws["B3"] = "売上金額"
ws["A3"].font = Font(bold=True)
ws["B3"].font = Font(bold=True)

data = [
    ("営業第一部", 4200000),
    ("営業第二部", 3100000),
    ("マーケティング部", 1800000),
]
for i, (dept, sales) in enumerate(data):
    row = 4 + i
    ws[f"A{row}"] = dept
    cell = ws[f"B{row}"]
    cell.value = sales
    cell.number_format = '#,##0"円"'  # 通貨書式（検証対象）

chart = BarChart()
chart.title = "部門別売上"
chart.type = "col"
data_ref = Reference(ws, min_col=2, min_row=3, max_row=6)  # ヘッダー含む B3:B6
cats_ref = Reference(ws, min_col=1, min_row=4, max_row=6)  # A4:A6
chart.add_data(data_ref, titles_from_data=True)
chart.set_categories(cats_ref)
ws.add_chart(chart, "D3")

wb.save("test/sample-template-with-chart.xlsx")
print("生成完了: test/sample-template-with-chart.xlsx")
