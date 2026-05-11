from openpyxl import Workbook, load_workbook
import os

FILE_PATH = "worklog.xlsx"


def write_to_excel(rows):

    if os.path.exists(FILE_PATH):
        wb = load_workbook(FILE_PATH)
    else:
        wb = Workbook()

    ws = wb.active
    ws.title = "Sheet1"

    # 表头
    if ws.max_row == 1 and ws.cell(1, 1).value is None:
        ws.append(["时间", "客户", "主题", "总结"])

    # 写入数据（每个主题一行）
    for r in rows:
        ws.append([
            str(r.get("date", "")),
            r.get("customer", ""),
            r.get("subject", ""),
            r.get("summary", "")
        ])

    wb.save(FILE_PATH)

    print("Excel已写入:", FILE_PATH)