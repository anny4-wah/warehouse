"""仓储 / 库存登记 - 按销量表生成库存表
用法: python3 warehouse.py
输入: sales-registration.xlsx (销量登记表, 日期单独成行, 33 个 SKU)
输出: inventory-registration.xlsx (库存登记表)
备货量公式与销量表一致: 近7天/7*天数 - 可用 - 暂不可用 - 已发货
  浴帽 3 款用 *14, 其他用 *10
可卖天数 = 仓内可用库存 / 日均销量 (日均 = 近7天/7)
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import CellIsRule

SALES_FILE = "sales-registration.xlsx"
OUT_FILE = "inventory-registration.xlsx"

def latest_rows():
    wb = openpyxl.load_workbook(SALES_FILE, data_only=True)
    ws = wb["销量登记"]
    # 找到最后一个日期行 (A 列为 12.10 这样的日期)
    date_rows = [r for r in range(1, ws.max_row + 1) if ws.cell(r, 2).value and isinstance(ws.cell(r, 2).value, (int, float))]
    # 实际上日期写在 B 列, 如 12.9 / 12.10
    last_date_row = max(date_rows)
    rows = []
    for r in range(last_date_row + 1, ws.max_row + 1):
        sku = ws.cell(r, 10).value
        if not sku:
            break
        rows.append({
            "sku": sku,
            "today": ws.cell(r, 2).value,
            "d7": ws.cell(r, 3).value,
            "d30": ws.cell(r, 4).value,
            "avail": ws.cell(r, 5).value,
            "reserved": ws.cell(r, 6).value,
            "unavail": ws.cell(r, 7).value,
            "shipped": ws.cell(r, 8).value,
        })
    return rows

def build():
    rows = latest_rows()
    wb = openpyxl.Workbook()
    sh = wb.active
    sh.title = "库存登记"
    sh.merge_cells("A1:N1")
    t = sh["A1"]
    t.value = "库存登记表（按销量登记表最新一天数据）—— 入库/出库数量留空，由你登记；备货量公式与销量表一致"
    t.font = Font(bold=True, size=12)
    headers = ["SKU名称", "仓内可用库存", "仓内预占用库存", "仓内暂不可用库存", "已发货库存",
               "库存总计", "近7天销量", "日均销量", "可卖天数", "备货量", "是否备货",
               "入库数量", "出库数量", "备注"]
    sh.append(headers)
    hdr_fill = PatternFill("solid", fgColor="4472C4")
    for c in sh[2]:
        c.fill = hdr_fill
        c.font = Font(bold=True, color="FFFFFF", size=11)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, r in enumerate(rows):
        row = i + 3
        sh.cell(row, 1, r["sku"])
        sh.cell(row, 2, r["avail"])
        sh.cell(row, 3, r["reserved"])
        sh.cell(row, 4, r["unavail"])
        sh.cell(row, 5, r["shipped"])
        sh.cell(row, 6, f"=B{row}+C{row}+D{row}+E{row}")
        sh.cell(row, 7, r["d7"])
        sh.cell(row, 8, f"=IF(G{row}=0,0,G{row}/7)")
        sh.cell(row, 9, f"=IF(H{row}=0,\"-\",ROUND(B{row}/H{row},1))")
        mult = 14 if "浴帽" in r["sku"] else 10
        sh.cell(row, 10, f"=G{row}/7*{mult}-B{row}-D{row}-E{row}")
        sh.cell(row, 11, f"=IF(J{row}>0,\"需要备货\",\"无需备货\")")
        for col in range(1, 15):
            sh.cell(row, col).alignment = Alignment(horizontal="center", vertical="center")
        sh.cell(row, 1).alignment = Alignment(horizontal="left", vertical="center")
        sh.cell(row, 8).number_format = "0.00"
        sh.cell(row, 10).number_format = "0.00"
    widths = [38, 14, 16, 16, 12, 12, 12, 10, 10, 12, 12, 10, 10, 20]
    for i, w in enumerate(widths, 1):
        sh.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    sh.freeze_panes = "B3"
    sh.auto_filter.ref = f"A2:N{2 + len(rows)}"
    sh.conditional_formatting.add(
        f"J3:J{2 + len(rows)}",
        CellIsRule(operator="greaterThan", formula=["10"],
                   fill=PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")))
    sh.conditional_formatting.add(
        f"J3:J{2 + len(rows)}",
        CellIsRule(operator="between", formula=["0", "10"],
                   fill=PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")))
    wb.save(OUT_FILE)
    print(f"已生成 {OUT_FILE}，共 {len(rows)} 个 SKU")

if __name__ == "__main__":
    build()
