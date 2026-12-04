from pathlib import Path
import openpyxl
p = Path('CRF_Yolo_Subject_X.xlsx')
wb = openpyxl.load_workbook(p, data_only=True)
print('sheets:', wb.sheetnames)
for name in wb.sheetnames:
    ws = wb[name]
    print('\nSheet:', name)
    for row in range(1, 31):
        values = [ws.cell(row=row, column=col).value for col in range(1, 7)]
        if any(values):
            print(row, values)
