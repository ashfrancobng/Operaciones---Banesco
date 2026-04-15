import pandas as pd

CREDITO_EJEMPLO = 15300001758

# 1. Inspeccionar RC02 FEBRERO
print("=== RC02 FEBRERO 2024 ===")
rc02 = pd.read_excel(r"C:\RC08\datos\RC02 FEBRERO  2024.xlsx")
rc02.columns = rc02.columns.str.strip()
print("Columnas:", list(rc02.columns))
print(f"Filas totales: {len(rc02):,}")

# Buscar el credito ejemplo
fila_credito = rc02[rc02.iloc[:, 1].astype(str).str.strip() == str(CREDITO_EJEMPLO)]
print(f"\nCredito {CREDITO_EJEMPLO} en RC02 FEBRERO:")
print(fila_credito.to_string())

# 2. Inspeccionar el Consolidado ENERO (el que usa el script)
print("\n=== CONSOLIDADO ENERO (Downloads) ===")
try:
    enero = pd.read_excel(r"C:\Users\oafranco\Downloads\RC02 Y RC04 ENERO 2024 - CONSOLIDADO.xlsx")
    enero.columns = enero.columns.str.strip()
    print("Columnas:", list(enero.columns))
    print(f"Filas totales: {len(enero):,}")

    # Buscar si hay algun campo que se parezca al credito
    for col in enero.columns:
        matches = enero[enero[col].astype(str).str.strip() == str(CREDITO_EJEMPLO)]
        if len(matches) > 0:
            print(f"\nEncontrado en columna '{col}':")
            print(matches.to_string())
except Exception as e:
    print("ERROR:", e)

# 3. Inspeccionar el Consolidado en datos (si existe)
print("\n=== CONSOLIDADO en RC08/datos ===")
try:
    cons_datos = pd.read_excel(r"C:\RC08\datos\RC02 Y RC04 ENERO 2024 - CONSOLIDADO.xlsx")
    cons_datos.columns = cons_datos.columns.str.strip()
    print("Columnas:", list(cons_datos.columns))
    print(f"Filas totales: {len(cons_datos):,}")
    print(cons_datos.head(3).to_string())
except Exception as e:
    print("ERROR:", e)

print("\nListo.")
