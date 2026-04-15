"""
Validacion RC08 Marzo 2024 — IDD-20251114194324
Cruce: RC08 diarios Marzo 2024 vs RC02/RC04 Febrero 2024

Criterio Francelys:
  Comercial, Consumo, Hipotecaria -> MAX(dias) del cliente en RC02 febrero
  Tarjeta                         -> MAX(dias) del cliente en RC04 febrero

Mora referencia construida via join:
  RC02 feb: RC01.CodigoCredito = RC02.Credito  -> MAX(dias) por Identificacion
  RC04 feb: RC03.CODIGO_CREDITO = RC04.CODIGO_CREDITO -> MAX(DIAS_CALCULADO) por Identificacion

Productos (fuente: RC01 y RC03 Febrero 2024):
  Comercial   -> RC01 TipodeCredito in {C, D, M, R}
  Consumo     -> RC01 TipodeCredito = O
  Hipotecaria -> RC01 TipodeCredito in {H, A}
  Tarjeta     -> RC01 TipodeCredito in {E, T} + RC03 (todos)

Mapeo oficial SB TipodeCredito (RC01):
  C = Comerciales Mayores Deudores   -> Comercial
  D = Comerciales Medianos Deudores  -> Comercial
  M = Comerciales Menores Deudores   -> Comercial
  R = Comerciales Microcrédito       -> Comercial
  O = Créditos de Consumo            -> Consumo
  H = Créditos Hipotecarios          -> Hipotecaria
  A = Hipotecarios Titularizacion    -> Hipotecaria
  E = Tarjetas Comerciales           -> Tarjeta
  T = Tarjetas Personales            -> Tarjeta
"""

import re
import pandas as pd
import glob
import os
from pathlib import Path


def normalizar_id(id_str):
    """Elimina prefijos de letras de identificaciones (max 3 letras al inicio).
    US567745752   -> 567745752
    PR567745752   -> 567745752
    402-1234567-8 -> 402-1234567-8  (cedulas no se afectan)
    1-12-34567-8  -> 1-12-34567-8   (RNC no se afecta)
    """
    s = str(id_str).strip()
    return re.sub(r'^[A-Za-z]{1,3}(?=\d)', '', s)
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Rutas ─────────────────────────────────────────────────────────────────────

BASE_MARZO     = Path(r"C:\RC08\MARZO 2024")
ARCHIVO_RC01   = BASE_MARZO / "RC01 FEBRERO 2024 (1).xlsx"
ARCHIVO_RC02   = BASE_MARZO / "RC02 FEBRERO  2024 (1).xlsx"   # doble espacio en nombre
ARCHIVO_RC03   = BASE_MARZO / "RC03 FEBRERO 2024 (1).xlsx"
ARCHIVO_RC04   = BASE_MARZO / "RC04 FEBRERO 2024 (1).xlsx"
DIR_RC08       = str(BASE_MARZO)

BASE_RESULTADOS = Path(r"C:\RC08\resultados")
SALIDA_DETALLE      = str(BASE_RESULTADOS / "inconsistencias_mora_marzo2024.xlsx")
SALIDA_PRESENTACION = str(BASE_RESULTADOS / "presentacion_marzo2024.xlsx")

UMBRAL_DIAS = 31

# Mapeo oficial SB
TIPOS_COMERCIAL   = {'C', 'D', 'M', 'R'}
TIPOS_CONSUMO     = {'O'}
TIPOS_HIPOTECARIA = {'H', 'A'}
TIPOS_TARJETA     = {'E', 'T'}

CARTERA_MAP = {
    "maximaMoraComercial":   "Comercial",
    "maximaMoraConsumo":     "Consumo",
    "maximaMoraHipotecaria": "Hipotecaria",
    "maximaMoraTarjeta":     "Tarjeta",
}

# ── Mora referencia Febrero — via join RC01/RC02 ──────────────────────────────

print("Construyendo mora referencia Febrero 2024...")

rc01_mora = pd.read_excel(ARCHIVO_RC01, usecols=["Identificacion", "CodigoCredito"])
rc01_mora["Identificacion"]  = rc01_mora["Identificacion"].astype(str).str.strip().apply(normalizar_id)
rc01_mora["CodigoCredito"]   = rc01_mora["CodigoCredito"].astype(str).str.strip()

rc02 = pd.read_excel(ARCHIVO_RC02, usecols=["Credito", "dias"])
rc02["Credito"] = rc02["Credito"].astype(str).str.strip()
rc02["dias"]    = pd.to_numeric(rc02["dias"], errors="coerce").fillna(0)

joined_rc02 = rc01_mora.merge(rc02, left_on="CodigoCredito", right_on="Credito", how="inner")
mora_rc02 = (
    joined_rc02.groupby("Identificacion", as_index=False)["dias"]
    .max()
    .rename(columns={"dias": "mora_ref"})
)
print(f"  RC02: {len(mora_rc02):,} clientes con mora referencia (prestamos)")

rc03_mora = pd.read_excel(ARCHIVO_RC03, usecols=["IDENTIFICACION", "CODIGO_CREDITO"])
rc03_mora["IDENTIFICACION"] = rc03_mora["IDENTIFICACION"].astype(str).str.strip().apply(normalizar_id)
rc03_mora["CODIGO_CREDITO"] = rc03_mora["CODIGO_CREDITO"].astype(str).str.strip()

rc04 = pd.read_excel(ARCHIVO_RC04, usecols=["CODIGO_CREDITO", "DIAS_CALCULADO"])
rc04["CODIGO_CREDITO"]  = rc04["CODIGO_CREDITO"].astype(str).str.strip()
rc04["DIAS_CALCULADO"]  = pd.to_numeric(rc04["DIAS_CALCULADO"], errors="coerce").fillna(0)

joined_rc04 = rc03_mora.merge(rc04, on="CODIGO_CREDITO", how="inner")
mora_rc04 = (
    joined_rc04.groupby("IDENTIFICACION", as_index=False)["DIAS_CALCULADO"]
    .max()
    .rename(columns={"IDENTIFICACION": "Identificacion", "DIAS_CALCULADO": "mora_ref"})
)
print(f"  RC04: {len(mora_rc04):,} clientes con mora referencia (tarjeta)")

REF_DF = {
    "Comercial":   mora_rc02,
    "Consumo":     mora_rc02,
    "Hipotecaria": mora_rc02,
    "Tarjeta":     mora_rc04,
}

# ── Catalogo de productos Febrero 2024 ───────────────────────────────────────

print("\nCargando catalogos de productos (RC01 y RC03 Febrero 2024)...")

rc01 = pd.read_excel(ARCHIVO_RC01, usecols=["Identificacion", "CodigoCredito", "TipodeCredito"])
rc01["Identificacion"] = rc01["Identificacion"].astype(str).str.strip().apply(normalizar_id)
rc01["CodigoCredito"]  = rc01["CodigoCredito"].astype(str).str.strip()
rc01["TipodeCredito"]  = rc01["TipodeCredito"].astype(str).str.strip().str.upper()

rc03 = pd.read_excel(ARCHIVO_RC03, usecols=["IDENTIFICACION", "CODIGO_CREDITO", "TIPO_OPERACION"])
rc03 = rc03.rename(columns={
    "IDENTIFICACION": "Identificacion",
    "CODIGO_CREDITO": "CodigoCredito",
})
rc03["Identificacion"] = rc03["Identificacion"].astype(str).str.strip().apply(normalizar_id)
rc03["CodigoCredito"]  = rc03["CodigoCredito"].astype(str).str.strip()
rc03["TIPO_OPERACION"] = rc03["TIPO_OPERACION"].astype(str).str.strip().str.upper()

# Mapa producto -> tipo de tarjeta (Comercial / Personal)
tipo_tarjeta_map = (
    rc03[["CodigoCredito", "TIPO_OPERACION"]]
    .drop_duplicates(subset=["CodigoCredito"])
    .set_index("CodigoCredito")["TIPO_OPERACION"]
    .map({"E": "Tarjeta Comercial", "T": "Tarjeta Personal"})
)

tipos_presentes = rc01["TipodeCredito"].value_counts()
print(f"  TipodeCredito en RC01:\n{tipos_presentes.to_string()}")
print(f"  RC01: {len(rc01):,} registros  |  RC03: {len(rc03):,} registros")

def productos_agrupados(df_cat, col_id="Identificacion", col_cod="CodigoCredito"):
    if df_cat.empty:
        return pd.DataFrame(columns=["Identificacion", "Numeros de Producto"])
    return (
        df_cat.groupby(col_id)[col_cod]
        .apply(lambda x: ", ".join(sorted(set(str(v) for v in x.dropna()))))
        .reset_index()
        .rename(columns={col_id: "Identificacion", col_cod: "Numeros de Producto"})
    )

prod_comercial   = productos_agrupados(rc01[rc01["TipodeCredito"].isin(TIPOS_COMERCIAL)])
prod_consumo     = productos_agrupados(rc01[rc01["TipodeCredito"].isin(TIPOS_CONSUMO)])
prod_hipotecaria = productos_agrupados(rc01[rc01["TipodeCredito"].isin(TIPOS_HIPOTECARIA)])

prod_tarjeta_rc01 = productos_agrupados(rc01[rc01["TipodeCredito"].isin(TIPOS_TARJETA)])
prod_tarjeta_rc03 = productos_agrupados(rc03)
prod_tarjeta = pd.concat([prod_tarjeta_rc01, prod_tarjeta_rc03], ignore_index=True)
if not prod_tarjeta.empty:
    prod_tarjeta = (
        prod_tarjeta.groupby("Identificacion")["Numeros de Producto"]
        .apply(lambda x: ", ".join(sorted(set(
            cod.strip()
            for entrada in x
            for cod in str(entrada).split(",")
            if cod.strip()
        ))))
        .reset_index()
    )

prod_comercial["_cartera"]   = "Comercial"
prod_consumo["_cartera"]     = "Consumo"
prod_hipotecaria["_cartera"] = "Hipotecaria"
prod_tarjeta["_cartera"]     = "Tarjeta"

catalogo_productos = pd.concat(
    [prod_comercial, prod_consumo, prod_hipotecaria, prod_tarjeta],
    ignore_index=True
)

print(f"  Productos Comercial:   {len(prod_comercial):,} deudores")
print(f"  Productos Consumo:     {len(prod_consumo):,} deudores")
print(f"  Productos Hipotecaria: {len(prod_hipotecaria):,} deudores")
print(f"  Productos Tarjeta:     {len(prod_tarjeta):,} deudores")

# ── Procesar RC08 Marzo 2024 ──────────────────────────────────────────────────

def extraer_fecha(ruta):
    return pd.to_datetime(Path(ruta).stem.split(" ")[1], format="%d.%m.%Y")

archivos_rc08 = sorted(glob.glob(os.path.join(DIR_RC08, "RC08 *.xlsx")))
print(f"\nProcesando {len(archivos_rc08)} archivos RC08 de Marzo 2024...")

resultados = []

for ruta in archivos_rc08:
    fecha = extraer_fecha(ruta)
    try:
        rc08 = pd.read_excel(ruta, header=0)
        rc08.columns = rc08.columns.str.strip()
        rc08["identificacionDeudor"] = rc08["identificacionDeudor"].astype(str).str.strip()

        dia_total = 0
        for col_rc08, cartera in CARTERA_MAP.items():
            if col_rc08 not in rc08.columns:
                continue

            mora_ref = REF_DF[cartera]
            sub = rc08[["identificacionDeudor", col_rc08]].copy()
            sub.columns = ["Identificacion_orig", "mora_rc08"]
            sub["mora_rc08"]     = pd.to_numeric(sub["mora_rc08"], errors="coerce").fillna(0)
            sub["Identificacion"] = sub["Identificacion_orig"].apply(normalizar_id)

            merged = sub.merge(mora_ref, on="Identificacion", how="left")
            merged["mora_ref"]   = merged["mora_ref"].fillna(0)
            merged["diferencia"] = merged["mora_rc08"] - merged["mora_ref"]
            merged["cartera"]    = cartera
            merged["fecha_rc08"] = fecha

            inconsistentes = merged[merged["diferencia"] > UMBRAL_DIAS].copy()
            dia_total += len(inconsistentes)
            resultados.append(inconsistentes)

        print(f"  {fecha.strftime('%d/%m/%Y')}: {dia_total} inconsistencias")

    except Exception as e:
        print(f"  ERROR en {ruta}: {e}")

if not resultados:
    print("\nSin inconsistencias encontradas.")
    exit()

df = pd.concat(resultados, ignore_index=True)

# ── Agregar productos ─────────────────────────────────────────────────────────

df = df.merge(
    catalogo_productos,
    left_on=["Identificacion", "cartera"],
    right_on=["Identificacion", "_cartera"],
    how="left"
).drop(columns=["_cartera"])

df["Numeros de Producto"] = df["Numeros de Producto"].fillna("Sin registro en catalogo")

# ── Expandir: un producto por fila ───────────────────────────────────────────

df["Numeros de Producto"] = df["Numeros de Producto"].str.split(r",\s*")
df = df.explode("Numeros de Producto").reset_index(drop=True)
df["Numeros de Producto"] = df["Numeros de Producto"].str.strip()

print(f"\n  Filas tras expandir productos: {len(df):,}")

# ── Tipo de tarjeta ───────────────────────────────────────────────────────────

df["Tipo Tarjeta"] = df.apply(
    lambda row: tipo_tarjeta_map.get(row["Numeros de Producto"], "")
    if row["cartera"] == "Tarjeta" else "",
    axis=1
)

# ── Ordenar y renombrar ───────────────────────────────────────────────────────

df = df[[
    "Identificacion_orig", "mora_rc08", "mora_ref", "diferencia",
    "cartera", "fecha_rc08", "Numeros de Producto", "Tipo Tarjeta"
]]
df = df.sort_values(["cartera", "diferencia"], ascending=[True, False])
df = df.rename(columns={
    "Identificacion_orig": "Identificacion Deudor",
    "mora_rc08":           "Mora RC08 (dias)",
    "mora_ref":            "Mora Max Feb (dias)",
    "diferencia":          "Diferencia (dias)",
    "cartera":             "Cartera",
    "fecha_rc08":          "Fecha RC08",
})
df["Fecha RC08"] = pd.to_datetime(df["Fecha RC08"]).dt.strftime("%d/%m/%Y")

# ── Resumen ───────────────────────────────────────────────────────────────────

resumen = (
    df.drop_duplicates(subset=["Identificacion Deudor", "Cartera", "Fecha RC08"])
    .groupby("Cartera")
    .agg(
        Casos=("Identificacion Deudor", "count"),
        Dif_Max=("Diferencia (dias)", "max"),
        Dif_Prom=("Diferencia (dias)", "mean"),
    )
    .reset_index()
    .sort_values("Dif_Max", ascending=False)
)
resumen["Dif_Prom"] = resumen["Dif_Prom"].round(1)

print(f"\n{'='*55}")
print(f"TOTAL INCONSISTENCIAS (filas por producto): {len(df):,}")
print(f"\nPor cartera:")
print(resumen.to_string(index=False))

total_row = pd.DataFrame([{
    "Cartera": "TOTAL",
    "Casos": resumen["Casos"].sum(),
    "Dif_Max": resumen["Dif_Max"].max(),
    "Dif_Prom": round(resumen["Dif_Prom"].mean(), 1),
}])
resumen_con_total = pd.concat([resumen, total_row], ignore_index=True)

# ── Guardar detalle ───────────────────────────────────────────────────────────

with pd.ExcelWriter(SALIDA_DETALLE, engine="openpyxl") as writer:
    df.to_excel(writer, sheet_name="Inconsistencias", index=False)
    resumen_con_total.to_excel(writer, sheet_name="Resumen", index=False)

print(f"\nDetalle guardado: {SALIDA_DETALLE}")

# ── Excel de presentacion ─────────────────────────────────────────────────────

AZUL  = "1F4E79"
BLANC = "FFFFFF"
GRIS  = "F2F2F2"
ROJO  = "C00000"
NARA  = "FF6600"
AZUL2 = "2E75B6"
AZULC = "D6E4F0"

thin  = Side(style="thin", color="BFBFBF")
borde = Border(left=thin, right=thin, top=thin, bottom=thin)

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
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = borde
    for i, w in enumerate(anchos, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

def colorear_diferencias(ws, col_dif=4):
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

resumen_pres = resumen_con_total.copy()
resumen_pres.columns = ["Cartera", "Cantidad de Casos",
                        "Diferencia Maxima (dias)", "Diferencia Promedio (dias)"]

top100 = df.sort_values("Diferencia (dias)", ascending=False).head(100).copy()

top_cartera = (
    df.sort_values("Diferencia (dias)", ascending=False)
    .groupby("Cartera").head(25)
    .sort_values(["Cartera", "Diferencia (dias)"], ascending=[True, False])
    .copy()
)

por_fecha = (
    df.groupby(["Fecha RC08", "Cartera"])
    .agg(Cantidad=("Identificacion Deudor", "count"),
         Dif_Max=("Diferencia (dias)", "max"))
    .reset_index()
    .rename(columns={"Fecha RC08": "Fecha RC08"})
    .sort_values(["Fecha RC08", "Cartera"])
)

with pd.ExcelWriter(SALIDA_PRESENTACION, engine="openpyxl") as writer:
    resumen_pres.to_excel(writer, sheet_name="Resumen Ejecutivo", index=False)
    top100.to_excel(writer, sheet_name="Top 100 Casos Criticos", index=False)
    top_cartera.to_excel(writer, sheet_name="Top 25 por Cartera", index=False)
    por_fecha.to_excel(writer, sheet_name="Casos por Fecha", index=False)

wb = load_workbook(SALIDA_PRESENTACION)

# ── Hoja Guia ─────────────────────────────────────────────────────────────────

ws_g = wb.create_sheet("Guia", 0)
ws_g.column_dimensions["A"].width = 30
ws_g.column_dimensions["B"].width = 72

ws_g.merge_cells("A1:B1")
c = ws_g["A1"]
c.value = "GUIA — Analisis Inconsistencias Mora RC08 Marzo 2024 vs Referencia Febrero 2024 | IDD-20251114194324"
c.font = Font(name="Arial", size=13, bold=True, color=BLANC)
c.fill = PatternFill("solid", fgColor=AZUL)
c.alignment = Alignment(horizontal="center", vertical="center")
ws_g.row_dimensions[1].height = 35

def celda_g(ws, fila, col, valor, bold=False, bg=None, wrap=True, align="left"):
    c = ws.cell(row=fila, column=col, value=valor)
    c.font = Font(name="Arial", size=10, bold=bold)
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    if bg:
        c.fill = PatternFill("solid", fgColor=bg)
    c.border = borde
    ws.row_dimensions[fila].height = 38
    return c

def seccion(ws, fila, titulo):
    ws.merge_cells(f"A{fila}:B{fila}")
    c = ws.cell(row=fila, column=1, value=titulo)
    c.font = Font(name="Arial", size=11, bold=True, color=BLANC)
    c.fill = PatternFill("solid", fgColor=AZUL2)
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[fila].height = 22

secciones = [
    ("OBJETIVO", None, None),
    (None, "Identificar creditos donde la mora reportada en RC08 (Marzo 2024) supera en mas de 31 dias "
           "la mora maxima del cliente en los archivos de referencia de Febrero 2024 (RC02 y RC04).", None),
    ("CRITERIO DE CRUCE", None, None),
    (None, "Comercial, Consumo, Hipotecaria", "MAX(dias) del cliente en RC02 Febrero 2024"),
    (None, "Tarjeta",                         "MAX(DIAS_CALCULADO) del cliente en RC04 Febrero 2024"),
    ("CONSTRUCCION DE MORA REFERENCIA", None, None),
    (None, "RC02 feb: RC01.CodigoCredito = RC02.Credito -> MAX(dias) por cliente",     None),
    (None, "RC04 feb: RC03.CODIGO_CREDITO = RC04.CODIGO_CREDITO -> MAX(dias) por cliente", None),
    ("UMBRAL", None, None),
    (None, "Diferencia > 31 dias (positiva, no valor absoluto)",
           "Solo se reportan casos donde mora RC08 supera en mas de 31 dias la referencia de febrero."),
    ("NUMEROS DE PRODUCTO (fuente: RC01 y RC03 Febrero 2024)", None, None),
    (None, "Comercial (C, D, M, R en RC01)",   "Mayores, Medianos, Menores, Microcrédito"),
    (None, "Consumo (O en RC01)",               "Créditos de Consumo"),
    (None, "Hipotecaria (H, A en RC01)",        "Hipotecarios e Hipotecarios Titularizacion"),
    (None, "Tarjeta (E, T en RC01 + RC03)",     "Tarjetas Comerciales y Personales. Cada producto en su propia fila."),
    ("HOJAS", None, None),
    (None, "Resumen Ejecutivo",       "Totales por cartera: cantidad de casos, diferencia maxima y promedio."),
    (None, "Top 100 Casos Criticos",  "Los 100 deudores con mayor diferencia. ROJO >= 300 dias, NARANJA >= 150 dias."),
    (None, "Top 25 por Cartera",      "Los 25 peores casos de cada cartera."),
    (None, "Casos por Fecha",         "Cantidad de inconsistencias por dia de Marzo 2024."),
    ("COLUMNAS", None, None),
    (None, "Identificacion Deudor",   "Cedula o RNC del cliente."),
    (None, "Mora RC08 (dias)",         "Mora maxima reportada en el RC08 para esa cartera."),
    (None, "Mora Max Feb (dias)",      "Mayor mora del cliente en RC02 o RC04 de Febrero 2024."),
    (None, "Diferencia (dias)",        "RC08 menos referencia febrero. Solo valores > 31 dias."),
    (None, "Numeros de Producto",      "Un codigo de credito por fila (RC01/RC03 Feb 2024)."),
    (None, "Tipo Tarjeta",             "Tarjeta Comercial o Tarjeta Personal (segun TIPO_OPERACION en RC03)."),
]

f = 3
for item in secciones:
    titulo, etq, desc = item
    if titulo:
        seccion(ws_g, f, titulo)
    elif desc:
        celda_g(ws_g, f, 1, etq, bold=True, bg=AZULC)
        celda_g(ws_g, f, 2, desc, bg=GRIS)
    else:
        ws_g.merge_cells(f"A{f}:B{f}")
        c = ws_g.cell(row=f, column=1, value=etq)
        c.font = Font(name="Arial", size=10)
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_g.row_dimensions[f].height = 38
    f += 1

# ── Formato hojas ─────────────────────────────────────────────────────────────

ws_res = wb["Resumen Ejecutivo"]
fmt(ws_res, [18, 20, 24, 24])
ultima = ws_res.max_row
for c in ws_res[ultima]:
    c.font = Font(bold=True, color=BLANC, name="Arial", size=10)
    c.fill = PatternFill("solid", fgColor=AZUL)

# Columnas: Identificacion, Mora RC08, Mora Ref, Diferencia, Cartera, Fecha, Numeros Producto, Tipo Tarjeta
anchos_detalle = [18, 16, 16, 16, 16, 14, 42, 16]
for sn in ["Top 100 Casos Criticos", "Top 25 por Cartera"]:
    ws = wb[sn]
    fmt(ws, anchos_detalle)
    colorear_diferencias(ws, col_dif=4)

fmt(wb["Casos por Fecha"], [14, 16, 16, 16])

wb.save(SALIDA_PRESENTACION)

print(f"Presentacion guardada: {SALIDA_PRESENTACION}")
print("\nListo.")
