from openpyxl import load_workbook
wb = load_workbook(r'C:\RC08\resultados\validacion_v5.xlsx')
print('Hojas:', wb.sheetnames)
