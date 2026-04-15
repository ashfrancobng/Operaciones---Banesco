import pandas as pd
import glob, os

IDENTIFICACION = "PR567745752"
CREDITO = 15300001758

# 1. Buscar en archivos RC08 si aparece este cliente
print(f"=== Buscando {IDENTIFICACION} en archivos RC08 diarios ===")
archivos = sorted(glob.glob(r"C:\RC08\datos\RC08\RC08 *.xlsx"))
print(f"Total archivos RC08: {len(archivos)}")

encontrado = False
for ruta in archivos[:5]:  # primeros 5 para ser rapido
    rc08 = pd.read_excel(ruta, header=0)
    rc08.columns = rc08.columns.str.strip()
    if "identificacionDeudor" not in rc08.columns:
        print(f"  SIN columna identificacionDeudor: {os.path.basename(ruta)}")
        print(f"  Columnas: {list(rc08.columns)[:10]}")
        break

    # Buscar el cliente
    mask = rc08["identificacionDeudor"].astype(str).str.strip() == IDENTIFICACION
    if mask.any():
        print(f"\n  ENCONTRADO en {os.path.basename(ruta)}:")
        print(rc08[mask].to_string())
        encontrado = True
    else:
        # Buscar variantes del ID
        id_sin_pr = IDENTIFICACION.replace("PR", "")
        mask2 = rc08["identificacionDeudor"].astype(str).str.contains(id_sin_pr, na=False)
        if mask2.any():
            print(f"\n  ENCONTRADO (variante) en {os.path.basename(ruta)}:")
            print(rc08[mask2][["identificacionDeudor"] + [c for c in rc08.columns if "mora" in c.lower() or "Mora" in c]].to_string())
            encontrado = True

if not encontrado:
    print("\n  No encontrado en primeros 5 archivos. Verificando formato de IDs...")
    rc08 = pd.read_excel(archivos[0], header=0)
    rc08.columns = rc08.columns.str.strip()
    if "identificacionDeudor" in rc08.columns:
        print(f"  Columnas del RC08: {list(rc08.columns)}")
        print(f"\n  Muestra de identificacionDeudor:")
        print(rc08["identificacionDeudor"].dropna().astype(str).head(10).to_string())

# 2. Verificar el MAX del cliente en el consolidado
print(f"\n=== MAX dias para {IDENTIFICACION} en CONSOLIDADO ===")
enero = pd.read_excel(
    r"C:\RC08\datos\RC02 Y RC04 ENERO 2024 - CONSOLIDADO.xlsx",
    usecols=["Identificacion", "dias", "ARCHIVO"]
)
enero["Identificacion"] = enero["Identificacion"].astype(str).str.strip()
enero["dias"] = pd.to_numeric(enero["dias"], errors="coerce").fillna(0)

cliente_enero = enero[enero["Identificacion"] == IDENTIFICACION]
print(f"Filas del cliente en consolidado: {len(cliente_enero)}")
print(cliente_enero.to_string())
print(f"\nMAX dias: {cliente_enero['dias'].max()}")

# 3. Revisar el resultado actual del analisis para este cliente
print(f"\n=== Cliente en resultados del analisis ===")
try:
    res = pd.read_excel(r"C:\RC08\resultados\inconsistencias_mora_v3.xlsx", sheet_name="Inconsistencias")
    mask = res["Identificacion Deudor"].astype(str).str.strip() == IDENTIFICACION
    if mask.any():
        print(res[mask].to_string())
    else:
        print(f"  {IDENTIFICACION} NO aparece en resultados con ese formato")
        # Buscar variantes
        id_sin_pr = IDENTIFICACION.replace("PR", "")
        mask2 = res["Identificacion Deudor"].astype(str).str.contains(id_sin_pr, na=False)
        if mask2.any():
            print("  Encontrado con formato diferente:")
            print(res[mask2].to_string())
        else:
            print("  No encontrado con ninguna variante")
except Exception as e:
    print("ERROR:", e)

print("\nListo.")
