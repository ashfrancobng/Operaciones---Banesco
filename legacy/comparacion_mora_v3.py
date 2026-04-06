"""
Reconciliacion RC08 (febrero 2024) vs Consolidado Enero 2024
Superintendencia de Bancos - IDD-20251114194324

Criterio Francely:
  Prestamos (Comercial, Consumo, Hipotecario) -> MAX(dias) del cliente en RC02
  Tarjeta                                     -> MAX(dias) del cliente en RC04
"""

import pandas as pd
import glob
import os
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

DIRECTORIO_RC08     = r"C:\RC08"
ARCHIVO_ENERO       = r"C:\Users\oafranco\Downloads\RC02 Y RC04 ENERO 2024 - CONSOLIDADO.xlsx"
SALIDA_DETALLE      = r"C:\RC08\inconsistencias_mora_v3.xlsx"
SALIDA_PRESENTACION = r"C:\RC08\presentacion_v3.xlsx"
UMBRAL_DIAS         = 31

# ── Cargar enero 2024 y separar por archivo ──────────────────────────────────

print("Cargando archivo consolidado enero 2024...")
enero = pd.read_excel(
    ARCHIVO_ENERO,
    header=0,
    usecols=["Identificacion", "dias", "ARCHIVO"]
)
enero["Identificacion"] = enero["Identificacion"].astype(str).str.strip()
enero["dias"] = pd.to_numeric(enero["dias"], errors="coerce").fillna(0)
enero["ARCHIVO"] = enero["ARCHIVO"].astype(str).str.strip().str.upper()

# MAX(dias) por cliente segun archivo
mora_rc02 = (
    enero[enero["ARCHIVO"] == "RC02"]
    .groupby("Identificacion", as_index=False)["dias"]
    .max()
    .rename(columns={"dias": "mora_ref"})
)
mora_rc04 = (
    enero[enero["ARCHIVO"] == "RC04"]
    .groupby("Identificacion", as_index=False)["dias"]
    .max()
    .rename(columns={"dias": "mora_ref"})
)

print(f"  Clientes con referencia RC02 (prestamos): {len(mora_rc02):,}")
print(f"  Clientes con referencia RC04 (tarjeta):   {len(mora_rc04):,}")

# ── Mapeo RC08 columna -> referencia mensual ─────────────────────────────────
# Prestamos usan RC02, Tarjeta usa RC04
COMPARACIONES = {
    "maximaMoraComercial":   ("Comercial",   mora_rc02),
    "maximaMoraConsumo":     ("Consumo",     mora_rc02),
    "maximaMoraHipotecaria": ("Hipotecaria", mora_rc02),
    "maximaMoraTarjeta":     ("Tarjeta",     mora_rc04),
}

# ── Procesar RC08 ────────────────────────────────────────────────────────────

def extraer_fecha(ruta):
    return pd.to_datetime(Path(ruta).stem.split(" ")[1], format="%d.%m.%Y")

archivos_rc08 = sorted(glob.glob(os.path.join(DIRECTORIO_RC08, "RC08 *.xlsx")))
print(f"\nProcesando {len(archivos_rc08)} archivos RC08...")

resultados = []

for ruta in archivos_rc08:
    fecha = extraer_fecha(ruta)
    try:
        rc08 = pd.read_excel(ruta, header=0)
        rc08.columns = rc08.columns.str.strip()
        rc08["identificacionDeudor"] = rc08["identificacionDeudor"].astype(str).str.strip()

        dia_total = 0
        for col_rc08, (cartera, mora_ref) in COMPARACIONES.items():
            if col_rc08 not in rc08.columns:
                continue

            sub = rc08[["identificacionDeudor", col_rc08]].copy()
            sub.columns = ["Identificacion", "mora_rc08"]
            sub["mora_rc08"] = pd.to_numeric(sub["mora_rc08"], errors="coerce").fillna(0)

            merged = sub.merge(mora_ref, on="Identificacion", how="left")
            merged["mora_ref"] = merged["mora_ref"].fillna(0)
            merged["diferencia"] = merged["mora_rc08"] - merged["mora_ref"]  # RC08 - RC02/RC04
            merged["cartera"] = cartera
            merged["fecha_rc08"] = fecha
            merged["fuente_referencia"] = "RC04" if cartera == "Tarjeta" else "RC02"

            # Solo positivas > 31: cliente con mas mora en RC08 que en mensual
            inconsistentes = merged[merged["diferencia"] > UMBRAL_DIAS].copy()
            dia_total += len(inconsistentes)
            resultados.append(inconsistentes)

        print(f"  {fecha.strftime('%d/%m/%Y')}: {dia_total} inconsistencias")

    except Exception as e:
        print(f"  ERROR en {ruta}: {e}")

# ── Consolidar ───────────────────────────────────────────────────────────────

df = pd.concat(resultados, ignore_index=True)
df = df.sort_values(["cartera", "diferencia"], ascending=[True, False])
df.columns = ["Identificacion Deudor", "Mora RC08 (dias)",
              "Mora Max Enero (dias)", "Diferencia (dias)",
              "Cartera", "Fecha RC08", "Fuente Referencia"]

print(f"\n{'='*55}")
print(f"TOTAL INCONSISTENCIAS: {len(df):,}")
print(f"\nPor cartera:")
resumen = (
    df.groupby("Cartera")
    .agg(
        Casos=("Identificacion Deudor", "count"),
        Dif_Max=("Diferencia (dias)", "max"),
        Dif_Prom=("Diferencia (dias)", "mean"),
    )
    .reset_index()
    .sort_values("Dif_Max", ascending=False)
)
resumen["Dif_Prom"] = resumen["Dif_Prom"].round(1)
print(resumen.to_string(index=False))

# ── Guardar detalle ──────────────────────────────────────────────────────────

with pd.ExcelWriter(SALIDA_DETALLE, engine="openpyxl") as writer:
    df.to_excel(writer, sheet_name="Inconsistencias", index=False)
    total_row = pd.DataFrame([{
        "Cartera": "TOTAL",
        "Casos": resumen["Casos"].sum(),
        "Dif_Max": resumen["Dif_Max"].max(),
        "Dif_Prom": round(resumen["Dif_Prom"].mean(), 1),
    }])
    pd.concat([resumen, total_row], ignore_index=True).to_excel(
        writer, sheet_name="Resumen", index=False
    )

# ── Excel de presentacion ────────────────────────────────────────────────────

AZUL  = "1F4E79"
BLANC = "FFFFFF"
GRIS  = "F2F2F2"
ROJO  = "C00000"
NARA  = "FF6600"
AMAR  = "FFF2CC"
VERD  = "E2EFDA"
AZUL2 = "2E75B6"
AZULC = "D6E4F0"

thin  = Side(style="thin", color="BFBFBF")
borde = Border(left=thin, right=thin, top=thin, bottom=thin)

def celda(ws, fila, col, valor, bold=False, size=10, fg="000000", bg=None, wrap=False, align="center"):
    c = ws.cell(row=fila, column=col, value=valor)
    c.font = Font(name="Arial", size=size, bold=bold, color=fg)
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    if bg:
        c.fill = PatternFill("solid", fgColor=bg)
    c.border = borde
    return c

def fmt(ws, anchos):
    for cell in ws[1]:
        cell.font = Font(bold=True, color=BLANC, name="Arial", size=10)
        cell.fill = PatternFill("solid", fgColor=AZUL)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = borde
    ws.row_dimensions[1].height = 35
    for i, row in enumerate(ws.iter_rows(min_row=2), 2):
        bg = GRIS if i % 2 == 0 else BLANC
        for c in row:
            c.fill = PatternFill("solid", fgColor=bg)
            c.font = Font(name="Arial", size=9)
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = borde
    for i, w in enumerate(anchos, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

def colorear_diferencias(ws, col_dif=6):
    for row in ws.iter_rows(min_row=2):
        c = row[col_dif - 1]
        try:
            v = float(c.value)
            if v >= 300:
                c.fill = PatternFill("solid", fgColor=ROJO)
                c.font = Font(bold=True, color=BLANC, name="Arial", size=9)
            elif v >= 150:
                c.fill = PatternFill("solid", fgColor=NARA)
                c.font = Font(bold=True, color=BLANC, name="Arial", size=9)
        except (TypeError, ValueError):
            pass

# Preparar hojas de presentacion
resumen_pres = resumen.copy()
resumen_pres.columns = ["Cartera", "Cantidad de Casos",
                        "Diferencia Maxima (dias)", "Diferencia Promedio (dias)"]
total_pres = pd.DataFrame([{
    "Cartera": "TOTAL",
    "Cantidad de Casos": resumen["Casos"].sum(),
    "Diferencia Maxima (dias)": resumen["Dif_Max"].max(),
    "Diferencia Promedio (dias)": round(resumen["Dif_Prom"].mean(), 1),
}])
resumen_pres = pd.concat([resumen_pres, total_pres], ignore_index=True)

# Top 100
top100 = df.sort_values("Diferencia (dias)", ascending=False).head(100).copy()
top100["Fecha RC08"] = pd.to_datetime(top100["Fecha RC08"]).dt.strftime("%d/%m/%Y")

# Top 25 por cartera
top_cartera = (
    df.sort_values("Diferencia (dias)", ascending=False)
    .groupby("Cartera").head(25)
    .sort_values(["Cartera", "Diferencia (dias)"], ascending=[True, False])
    .copy()
)
top_cartera["Fecha RC08"] = pd.to_datetime(top_cartera["Fecha RC08"]).dt.strftime("%d/%m/%Y")

# Por fecha
por_fecha = (
    df.assign(fecha_str=pd.to_datetime(df["Fecha RC08"]).dt.strftime("%d/%m/%Y"))
    .groupby(["fecha_str", "Cartera"])
    .agg(Cantidad=("Identificacion Deudor", "count"),
         Dif_Max=("Diferencia (dias)", "max"))
    .reset_index()
    .rename(columns={"fecha_str": "Fecha RC08"})
    .sort_values(["Fecha RC08", "Cartera"])
)

with pd.ExcelWriter(SALIDA_PRESENTACION, engine="openpyxl") as writer:
    resumen_pres.to_excel(writer, sheet_name="Resumen Ejecutivo", index=False)
    top100.to_excel(writer, sheet_name="Top 100 Casos Criticos", index=False)
    top_cartera.to_excel(writer, sheet_name="Top 25 por Cartera", index=False)
    por_fecha.to_excel(writer, sheet_name="Casos por Fecha", index=False)

wb = load_workbook(SALIDA_PRESENTACION)

# Guia
ws_g = wb.create_sheet("Guia", 0)
ws_g.column_dimensions["A"].width = 28
ws_g.column_dimensions["B"].width = 70

ws_g.merge_cells("A1:B1")
c = ws_g["A1"]
c.value = "GUIA — Analisis de Inconsistencias de Mora (IDD-20251114194324)"
c.font = Font(name="Arial", size=13, bold=True, color=BLANC)
c.fill = PatternFill("solid", fgColor=AZUL)
c.alignment = Alignment(horizontal="center", vertical="center")
ws_g.row_dimensions[1].height = 35

secciones = [
    ("¿QUE ES ESTE ARCHIVO?", AZUL2, None, None),
    (None, None,
     "Este archivo muestra los deudores donde la mora reportada en el RC08 (febrero 2024) difiere en mas de 31 dias de la mora maxima en sus creditos individuales de enero 2024.",
     None),
    ("CRITERIO DE CRUCE", AZUL2, None, None),
    (None, None, "Prestamos (Comercial, Consumo, Hipotecario)", "MAX(dias) del cliente en RC02 enero 2024"),
    (None, None, "Tarjeta", "MAX(dias) del cliente en RC04 enero 2024"),
    ("UMBRAL", AZUL2, None, None),
    (None, None, "Diferencia mayor a 31 dias", "Se considera inconsistencia porque entre el cierre de enero y cualquier dia de febrero solo transcurre un mes."),
    ("HOJAS", AZUL2, None, None),
    (None, None, "Resumen Ejecutivo", "Totales por cartera: cantidad de casos, diferencia maxima y promedio."),
    (None, None, "Top 100 Casos Criticos", "Los 100 deudores con mayor diferencia. ROJO >= 300 dias, NARANJA >= 150 dias."),
    (None, None, "Top 25 por Cartera", "Los 25 peores casos de cada cartera por separado."),
    (None, None, "Casos por Fecha", "Cantidad de inconsistencias por dia de febrero 2024."),
    ("COLUMNAS", AZUL2, None, None),
    (None, None, "Identificacion Deudor", "Cedula o RNC del cliente."),
    (None, None, "Mora RC08 (dias)", "Mora reportada en el RC08 para ese deudor."),
    (None, None, "Mora Max Enero (dias)", "Mayor mora del cliente en RC02 o RC04 de enero 2024."),
    (None, None, "Diferencia (dias)", "Valor absoluto de la resta. Si supera 31 dias es inconsistencia."),
    (None, None, "Cartera", "Comercial, Consumo, Hipotecaria o Tarjeta."),
    (None, None, "Fuente Referencia", "RC02 = prestamos, RC04 = tarjeta."),
]

f = 3
for item in secciones:
    titulo, bg_titulo, etiqueta, desc = item
    if titulo:
        ws_g.merge_cells(f"A{f}:B{f}")
        c = ws_g[f"A{f}"]
        c.value = titulo
        c.font = Font(name="Arial", size=11, bold=True, color=BLANC)
        c.fill = PatternFill("solid", fgColor=bg_titulo)
        c.alignment = Alignment(horizontal="left", vertical="center")
        ws_g.row_dimensions[f].height = 22
    elif etiqueta and desc:
        celda(ws_g, f, 1, etiqueta, bold=True, bg=AZULC, wrap=True, align="left")
        celda(ws_g, f, 2, desc, bg=GRIS, wrap=True, align="left")
        ws_g.row_dimensions[f].height = 40
    else:
        ws_g.merge_cells(f"A{f}:B{f}")
        c = ws_g[f"A{f}"]
        c.value = etiqueta
        c.font = Font(name="Arial", size=10)
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_g.row_dimensions[f].height = 45
    f += 1

# Formato hojas
ws_res = wb["Resumen Ejecutivo"]
fmt(ws_res, [18, 20, 24, 24])
ultima = ws_res.max_row
for c in ws_res[ultima]:
    c.font = Font(bold=True, color=BLANC, name="Arial", size=10)
    c.fill = PatternFill("solid", fgColor=AZUL)

for sn in ["Top 100 Casos Criticos", "Top 25 por Cartera"]:
    ws = wb[sn]
    fmt(ws, [14, 22, 16, 20, 16, 14, 16])
    colorear_diferencias(ws, col_dif=4)

fmt(wb["Casos por Fecha"], [14, 16, 14, 14])

wb.save(SALIDA_PRESENTACION)

print(f"\nDetalle:      {SALIDA_DETALLE}")
print(f"Presentacion: {SALIDA_PRESENTACION}")
print("Listo.")
