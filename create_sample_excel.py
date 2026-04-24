"""
Create sample Excel file for demonstration.
Simulates a pumped storage hydroelectric project financial model structure.
"""
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from pathlib import Path


def create_sample_excel(output_path: str = "sample_pumped_storage_model.xlsx"):
    """
    Create a sample financial model Excel file.
    Simulates structure similar to the 抽水蓄能 v15 model.
    """
    wb = openpyxl.Workbook()

    # Sheet 1: 参数输入表 (Parameter Input)
    ws1 = wb.active
    ws1.title = "参数输入表"

    # Header
    ws1['A1'] = "抽水蓄能项目财务模型 - 参数输入表"
    ws1['A1'].font = Font(bold=True, size=14)
    ws1.merge_cells('A1:E1')

    # Table header
    headers = ["类别", "序号", "参数", "值", "单位"]
    for col, header in enumerate(headers, 1):
        cell = ws1.cell(row=3, column=col, value=header)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="B8CCE4", end_color="B8CCE4", fill_type="solid")

    # Data rows - 工程计划
    data_rows = [
        ("工程计划", 1, "建设期", 5, "年"),
        ("工程计划", 2, "投产年份", 2028, "年"),
        ("工程计划", 3, "运营期", 40, "年"),
        ("工程计划", 4, "首台机组投产", 2028, "年"),
        ("工程计划", 5, "全部机组投产", 2030, "年"),
        ("", "", "", "", ""),  # Empty row
        ("投资估算", 1, "静态总投资", 850000, "万元"),
        ("投资估算", 2, "建设期利息", 123381.77, "万元"),
        ("投资估算", 3, "动态总投资", "=C9+C10", "万元"),
        ("", "", "", "", ""),  # Empty row
        ("资金筹措", 1, "资本金比例", 0.25, ""),
        ("资金筹措", 2, "资本金金额", "=C12*C11", "万元"),
        ("资金筹措", 3, "银行贷款", "=C12*(1-C13)", "万元"),
        ("", "", "", "", ""),  # Empty row
        ("运营成本", 1, "单位运营成本", 120, "元/kW"),
        ("运营成本", 2, "年运营成本", "=C16*装机容量!C2/10000", "万元"),
    ]

    for idx, row_data in enumerate(data_rows, 4):
        for col, value in enumerate(row_data, 1):
            cell = ws1.cell(row=idx, column=col, value=value)

    # Sheet 2: 装机容量 (Installed Capacity)
    ws2 = wb.create_sheet("装机容量")
    ws2['A1'] = "装机容量参数"
    ws2['A1'].font = Font(bold=True, size=12)

    ws2['A2'] = "装机容量"
    ws2['B2'] = 1200  # MW
    ws2['C2'] = "MW"

    ws2['A3'] = "机组台数"
    ws2['B3'] = 4
    ws2['C3'] = "台"

    ws2['A4'] = "单机容量"
    ws2['B4'] = "=B2/B3"
    ws2['C4'] = "MW"

    # Sheet 3: 表1-资金筹措及还本付息表 (Funding and Repayment)
    ws3 = wb.create_sheet("表1-资金筹措及还本付息表")
    ws3['A1'] = "资金筹措及还本付息表"
    ws3['A1'].font = Font(bold=True, size=14)

    # Headers with years
    headers = ["项目名称", "合计", "单位", 2023, 2024, 2025, 2026, 2027, 2028, 2029, 2030]
    for col, header in enumerate(headers, 1):
        cell = ws3.cell(row=3, column=col, value=header)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="B8CCE4", end_color="B8CCE4", fill_type="solid")

    # Data rows
    data = [
        ("动态总投资（自主投资）", 973381.77, "万元", 100, 150, 200, 250, 180, 120, 80, 50),
        ("资本金", "=B4*0.25", "万元", 25, 37.5, 50, 62.5, 45, 30, 20, 12.5),
        ("银行贷款", "=B4-B5", "万元", 75, 112.5, 150, 187.5, 135, 90, 60, 37.5),
        ("", "", "", "", "", "", "", "", "", "", ""),
        ("还本付息", "", "", "", "", "", "", "", "", "", ""),
        ("年初借款余额", "", "万元", 0, 75, 180, 315, 480, 615, 705, 765),
        ("本年借款", "", "万元", 75, 112.5, 150, 187.5, 135, 90, 60, 37.5),
        ("本年还款", "", "万元", 0, 0, 0, 0, 0, 0, 100, 150),
        ("年末借款余额", "", "万元", "=D8+D9-D10", "=E8+E9-E10", "=F8+F9-F10", "=G8+G9-G10",
         "=H8+H9-H10", "=I8+I9-I10", "=J8+J9-J10", "=K8+K9-K10"),
    ]

    for idx, row_data in enumerate(data, 4):
        for col, value in enumerate(row_data, 1):
            cell = ws3.cell(row=idx, column=col, value=value)

    # Sheet 4: 成本费用表 (Cost and Expense)
    ws4 = wb.create_sheet("成本费用表")
    ws4['A1'] = "成本费用表"
    ws4['A1'].font = Font(bold=True, size=14)

    headers = ["成本项目", 2030, 2031, 2032, 2033, 2034, 2035]
    for col, header in enumerate(headers, 1):
        cell = ws4.cell(row=3, column=col, value=header)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="B8CCE4", end_color="B8CCE4", fill_type="solid")

    cost_data = [
        ("运营成本", 14400, 14688, 14982, 15282, 15587, 15900),
        ("折旧费", 28000, 28000, 28000, 28000, 28000, 28000),
        ("摊销费", 2500, 2500, 2500, 2500, 2500, 2500),
        ("利息支出", 35000, 32000, 28000, 24000, 20000, 16000),
        ("总成本费用", "=SUM(B4:B7)", "=SUM(C4:C7)", "=SUM(D4:D7)",
         "=SUM(E4:E7)", "=SUM(F4:F7)", "=SUM(G4:G7)"),
        ("经营成本", "=B4", "=C4", "=D4", "=E4", "=F4", "=G4"),
    ]

    for idx, row_data in enumerate(cost_data, 4):
        for col, value in enumerate(row_data, 1):
            cell = ws4.cell(row=idx, column=col, value=value)

    # Sheet 5: 利润表 (Income Statement)
    ws5 = wb.create_sheet("利润表")
    ws5['A1'] = "利润表"
    ws5['A1'].font = Font(bold=True, size=14)

    headers = ["项目", 2030, 2031, 2032, 2033, 2034, 2035]
    for col, header in enumerate(headers, 1):
        cell = ws5.cell(row=3, column=col, value=header)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="B8CCE4", end_color="B8CCE4", fill_type="solid")

    profit_data = [
        ("营业收入", 85000, 86700, 88434, 90202, 92006, 93846),
        ("营业税金及附加", 1105, 1127, 1150, 1173, 1196, 1220),
        ("总成本费用", "='成本费用表'!B8", "='成本费用表'!C8", "='成本费用表'!D8",
         "='成本费用表'!E8", "='成本费用表'!F8", "='成本费用表'!G8"),
        ("利润总额", "=B4-B5-B6", "=C4-C5-C6", "=D4-D5-D6",
         "=E4-E5-E6", "=F4-F5-F6", "=G4-G5-G6"),
        ("所得税", "=MAX(B7*0.25,0)", "=MAX(C7*0.25,0)", "=MAX(D7*0.25,0)",
         "=MAX(E7*0.25,0)", "=MAX(F7*0.25,0)", "=MAX(G7*0.25,0)"),
        ("净利润", "=B7-B8", "=C7-C8", "=D7-D8", "=E7-E8", "=F7-F8", "=G7-G8"),
    ]

    for idx, row_data in enumerate(profit_data, 4):
        for col, value in enumerate(row_data, 1):
            cell = ws5.cell(row=idx, column=col, value=value)

    # Save
    wb.save(output_path)
    wb.close()

    print(f"Sample Excel created: {output_path}")
    print(f"Sheets: {wb.sheetnames}")
    return output_path


if __name__ == "__main__":
    create_sample_excel()
