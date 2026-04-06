"""
Reconciliacion RC08 (febrero 2024) vs Consolidado Enero 2024
Superintendencia de Bancos - IDD-20251114194324

Metodologia SB: RC08 diario de febrero vs corte mensual de enero (mes anterior)

Mapeo de carteras:
  maximaMoraComercial   <- ARCHIVO=RC02, Tipo != HIPOTECARIO
  maximaMoraHipotecaria <- Tipo = HIPOTECARIO
  maximaMoraConsumo     <- ARCHIVO=RC04, Tipo != TDC
  maximaMoraTarjeta     <- Tipo = TDC
"""

import pandas as pd
import glob
import os
from pathlib import Path

DIRECTORIO_RC08   = r"C:\RC08"
ARCHIVO_ENERO     = r"C:\Users\oafranco\Downloads\RC02 Y RC04 ENERO 2024 - CONSOLIDADO.xlsx"
SALIDA_DETALLE    = r"C:\RC08\inconsistencias_mora_v2.xlsx"
SALIDA_PRESENTACION = r"C:\RC08\presentacion_v2.xlsx"
UMBRAL_DIAS       = 31

# ── Cargar y preparar mora mensual enero 2024 ────────────────────────────────

print("Cargando archivo consolidado enero 2024...")
enero = pd.read_excel(
    ARCHIVO_ENERO,
    header=0,
    usecols=["Identificacion", "dias", "Tipo Deudor Actual", "ARCHIVO"]
)
enero["Identificacion"] = enero["Identificacion"].astype(str).str.strip()
enero["dias"] = pd.to_numeric(enero["dias"], errors="coerce").fillna(0)
print(f"  Registros cargados: {len(enero):,}")
print(f"  Deudores unicos: {enero['Identificacion'].nunique():,}")

# Asignar cartera segun ARCHIVO y Tipo Deudor Actual
def asignar_cartera(row):
    tipo   = str(row["Tipo Deudor Actual"]).strip().upper()
    archivo = str(row["ARCHIVO"]).strip().upper()
    if tipo == "HIPOTECARIO":
        return "Hipotecaria"
    if tipo == "TDC":
        return "Tarjeta"
    if archivo == "RC02":
        return "Comercial"
    return "Consumo"  # RC04, tipos: CONSUMO, MULTICREDITO, MENOR, MAYOR, MEDIANO

enero["cartera"] = enero.apply(asignar_cartera, axis=1)

# MAX(dias) por deudor y cartera
mora_enero = (
    enero.groupby(["Identificacion", "cartera"], as_index=False)["dias"]
    .max()
    .rename(columns={"dias": "mora_maxima_enero"})
)
print(f"  Combinaciones deudor-cartera: {len(mora_enero):,}")
print("\nMax mora por cartera (enero):")
print(mora_enero.groupby("cartera")["mora_maxima_enero"].describe().round(1).to_string())

# ── Procesar archivos RC08 de febrero 2024 ───────────────────────────────────

def extraer_fecha(ruta):
    nombre = Path(ruta).stem
    partes = nombre.split(" ")[1]
    return pd.to_datetime(partes, format="%d.%m.%Y")

archivos_rc08 = sorted(glob.glob(os.path.join(DIRECTORIO_RC08, "RC08 *.xlsx")))
print(f"\nProcesando {len(archivos_rc08)} archivos RC08 de febrero 2024...")

# Mapeo RC08 columna -> nombre cartera
COLS_MORA = {
    "maximaMoraComercial":   "Comercial",
    "maximaMoraConsumo":     "Consumo",
    "maximaMoraTarjeta":     "Tarjeta",
    "maximaMoraHipotecaria": "Hipotecaria",
}

resultados = []

for ruta in archivos_rc08:
    fecha = extraer_fecha(ruta)
    try:
        rc08 = pd.read_excel(ruta, header=0)
        rc08.columns = rc08.columns.str.strip()
        rc08["identificacionDeudor"] = rc08["identificacionDeudor"].astype(str).str.strip()

        for col_rc08, cartera in COLS_MORA.items():
            if col_rc08 not in rc08.columns:
                continue

            sub = rc08[["identificacionDeudor", col_rc08]].copy()
            sub.columns = ["Identificacion", "mora_rc08"]
            sub["mora_rc08"] = pd.to_numeric(sub["mora_rc08"], errors="coerce").fillna(0)
            sub["cartera"] = cartera

            # Unir con mora de enero
            merged = sub.merge(
                mora_enero[mora_enero["cartera"] == cartera],
                on=["Identificacion", "cartera"],
                how="left"
            )
            merged["mora_maxima_enero"] = merged["mora_maxima_enero"].fillna(0)
            merged["diferencia"] = (merged["mora_rc08"] - merged["mora_maxima_enero"]).abs()
            merged["fecha_rc08"] = fecha

            inconsistentes = merged[merged["diferencia"] > UMBRAL_DIAS].copy()
            resultados.append(inconsistentes)

        n_dia = sum(len(r) for r in resultados[-4:]) if len(resultados) >= 4 else 0
        print(f"  {fecha.strftime('%d/%m/%Y')}: {n_dia} inconsistencias")

    except Exception as e:
        print(f"  ERROR en {ruta}: {e}")

# ── Consolidar y guardar ─────────────────────────────────────────────────────

df_final = pd.concat(resultados, ignore_index=True)
df_final = df_final.sort_values(["fecha_rc08", "diferencia"], ascending=[True, False])

print(f"\n{'='*55}")
print(f"TOTAL INCONSISTENCIAS: {len(df_final):,}")
print(f"\nResumen por cartera:")
print(df_final.groupby("cartera")["diferencia"].describe().round(1).to_string())

# Guardar detalle completo
with pd.ExcelWriter(SALIDA_DETALLE, engine="openpyxl") as writer:
    df_final.to_excel(writer, sheet_name="Inconsistencias", index=False)
    resumen = (
        df_final.groupby("cartera")
        .agg(
            cantidad_casos=("Identificacion","count"),
            diferencia_maxima=("diferencia","max"),
            diferencia_promedio=("diferencia","mean"),
        )
        .reset_index()
        .sort_values("diferencia_maxima", ascending=False)
    )
    resumen["diferencia_promedio"] = resumen["diferencia_promedio"].round(1)
    resumen.to_excel(writer, sheet_name="Resumen", index=False)

print(f"\nDetalle guardado en: {SALIDA_DETALLE}")

# ── Generar Excel de presentacion ────────────────────────────────────────────

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

AZUL_HEADER = "1F4E79"
BLANCO = "FFFFFF"
GRIS   = "F2F2F2"
ROJO   = "C00000"
NARANJA = "FF6600"

thin = Side(style="thin", color="BFBFBF")
borde = Border(left=thin, right=thin, top=thin, bottom=thin)

def formato_hoja(ws, anchos):
    for cell in ws[1]:
        cell.font = Font(bold=True, color=BLANCO, name="Arial", size=10)
        cell.fill = PatternFill("solid", fgColor=AZUL_HEADER)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = borde
    ws.row_dimensions[1].height = 35
    for i, row in enumerate(ws.iter_rows(min_row=2), start=2):
        color = GRIS if i % 2 == 0 else BLANCO
        for cell in row:
            cell.fill = PatternFill("solid", fgColor=color)
            cell.font = Font(name="Arial", size=9)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = borde
    for idx, ancho in enumerate(anchos, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = ancho
    ws.freeze_panes = "A2"

# Resumen ejecutivo
resumen_pres = resumen.copy()
total = pd.DataFrame([{
    "cartera": "TOTAL",
    "cantidad_casos": resumen["cantidad_casos"].sum(),
    "diferencia_maxima": resumen["diferencia_maxima"].max(),
    "diferencia_promedio": round(resumen["diferencia_promedio"].mean(), 1),
}])
resumen_pres = pd.concat([resumen_pres, total], ignore_index=True)
resumen_pres.columns = ["Cartera","Cantidad de Casos","Diferencia Maxima (dias)","Diferencia Promedio (dias)"]

# Top 100
top100 = (
    df_final.sort_values("diferencia", ascending=False)
    .head(100)
    [["fecha_rc08","Identificacion","cartera","mora_rc08","mora_maxima_enero","diferencia"]]
    .copy()
)
top100.columns = ["Fecha RC08","Identificacion Deudor","Cartera",
                  "Mora RC08 (dias)","Mora Enero RC02/RC04 (dias)","Diferencia (dias)"]
top100["Fecha RC08"] = top100["Fecha RC08"].dt.strftime("%d/%m/%Y")

# Top 25 por cartera
top_cartera = (
    df_final.sort_values("diferencia", ascending=False)
    .groupby("cartera").head(25)
    .sort_values(["cartera","diferencia"], ascending=[True,False])
    [["fecha_rc08","Identificacion","cartera","mora_rc08","mora_maxima_enero","diferencia"]]
    .copy()
)
top_cartera.columns = ["Fecha RC08","Identificacion Deudor","Cartera",
                       "Mora RC08 (dias)","Mora Enero RC02/RC04 (dias)","Diferencia (dias)"]
top_cartera["Fecha RC08"] = top_cartera["Fecha RC08"].dt.strftime("%d/%m/%Y")

# Por fecha
por_fecha = (
    df_final.groupby(["fecha_rc08","cartera"])
    .agg(cantidad=("Identificacion","count"), diferencia_max=("diferencia","max"))
    .reset_index()
    .sort_values(["fecha_rc08","cartera"])
)
por_fecha["fecha_rc08"] = por_fecha["fecha_rc08"].dt.strftime("%d/%m/%Y")

with pd.ExcelWriter(SALIDA_PRESENTACION, engine="openpyxl") as writer:
    resumen_pres.to_excel(writer, sheet_name="Resumen Ejecutivo", index=False)
    top100.to_excel(writer, sheet_name="Top 100 Casos Criticos", index=False)
    top_cartera.to_excel(writer, sheet_name="Top 25 por Cartera", index=False)
    por_fecha.to_excel(writer, sheet_name="Casos por Fecha", index=False)

wb = load_workbook(SALIDA_PRESENTACION)

ws = wb["Resumen Ejecutivo"]
formato_hoja(ws, [18, 20, 24, 24])
ultima = ws.max_row
for cell in ws[ultima]:
    cell.font = Font(bold=True, color=BLANCO, name="Arial", size=10)
    cell.fill = PatternFill("solid", fgColor=AZUL_HEADER)

for sheet in ["Top 100 Casos Criticos", "Top 25 por Cartera"]:
    ws = wb[sheet]
    formato_hoja(ws, [14, 22, 14, 18, 26, 16])
    for row in ws.iter_rows(min_row=2):
        dif_cell = row[5]
        try:
            val = float(dif_cell.value)
            if val >= 300:
                dif_cell.fill = PatternFill("solid", fgColor=ROJO)
                dif_cell.font = Font(bold=True, color=BLANCO, name="Arial", size=9)
            elif val >= 150:
                dif_cell.fill = PatternFill("solid", fgColor=NARANJA)
                dif_cell.font = Font(bold=True, color=BLANCO, name="Arial", size=9)
        except (TypeError, ValueError):
            pass

formato_hoja(wb["Casos por Fecha"], [14, 16, 16, 16])

wb.save(SALIDA_PRESENTACION)
print(f"Presentacion guardada en: {SALIDA_PRESENTACION}")
