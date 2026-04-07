import pandas as pd

rc01 = pd.read_excel('C:/RC08/datos/RC01 FEBRERO 2024.xlsx')
result = rc01['TipodeCredito'].value_counts()

with open('C:/RC08/check_output.txt', 'w') as f:
    f.write("=== Columnas RC01 ===\n")
    f.write(str(list(rc01.columns)) + "\n\n")
    f.write("=== Valores TipodeCredito ===\n")
    f.write(str(result) + "\n\n")
    f.write("=== Total registros RC01 ===\n")
    f.write(str(len(rc01)) + "\n")

    # Check RC02 Feb 2024
    rc02 = pd.read_excel('C:/RC08/datos/RC02 FEBRERO  2024.xlsx')
    f.write("\n=== Columnas RC02 Feb 2024 ===\n")
    f.write(str(list(rc02.columns)) + "\n")
    f.write("=== Total registros RC02 ===\n")
    f.write(str(len(rc02)) + "\n")

print("Listo")
