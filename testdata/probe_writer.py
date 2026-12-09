# 生成 BIFF8 测试文件，覆盖 General / 自定义格式 / 百分比 / 日期 / 文本等场景
import sys

import xlwt

wb = xlwt.Workbook()
ws = wb.add_sheet("明细")
bold = xlwt.easyxf("font: bold on")
num = xlwt.easyxf(num_format_str="0.0000")
pct = xlwt.easyxf(num_format_str="0.00%")
date = xlwt.easyxf(num_format_str="yyyy-mm-dd")

headers = ["普通数值", "四位小数", "百分比", "日期", "整数", "文本"]
for c, h in enumerate(headers):
    ws.write(0, c, h)

ws.write(1, 0, 3.5, bold)
ws.write(1, 1, 0.48, num)
ws.write(1, 2, 0.1234, pct)
ws.write(1, 3, 45000.0, date)
ws.write(1, 4, 5)
ws.write(1, 5, "物料A")

wb.save(sys.argv[1])
