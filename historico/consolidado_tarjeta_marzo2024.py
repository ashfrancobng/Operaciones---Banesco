"""
Consolidado RC08 Marzo 2024 — Tarjeta
======================================
Todos los clientes con maximaMoraTarjeta > 0 en los RC08 diarios de Marzo 2024.
Sin filtro de umbral de dias — muestra TODOS los casos para ejercicio de morosidad.
Abraham puede ordenar por mayor mora y determinar los casos finales reales.

Referencia: MAX(DIAS_CALCULADO) por cliente en RC04 Febrero 2024 (via RC03).
Productos : RC01 (E/T) + RC03 de Febrero 2024.

Salida: C:\\RC08\\resultados\\consolidado_tarjeta_marzo2024.xlsx
"""

import re
import glob
import os
import pandas as pd
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


def normalizar_id(id_str):
    """Elimina prefijos de letras: US567745752 -> 567745752."""
    s = str(id_str).strip()
    return re.sub(r'^[A-Za-z]{1,3}(?=\d)', '', s)


# ── Rutas ──────────────────────────────────────────────────────────────────────

BASE_MARZO  = Path(r"C:\RC08\MARZO 2024")
ARCHIVO_RC01 = BASE_MARZO / "RC01 FEBRERO 2024 (1).xlsx"
ARCHIVO_RC03 = BASE_MARZO / "RC03 FEBRERO 2024 (1).xlsx"
ARCHIVO_RC04 = BASE_MARZO / "RC04 FEBRERO 2024 (1).xlsx"
DIR_RC08     = str(BASE_MARZO)

SALIDA = Path(r"C:\RC08\resultados\consolidado_tarjeta_marzo2024.xlsx")

TIPOS_TARJETA = {'E', 'T'}

AZUL  = "1F4E79"
BLANC = "FFFFFF"
GRIS  = "F2F2F2"
AZULC = "D6E4F0"
ROJO  = "C00000"
NARA  = "FF6600"
AMAR  = "FFD966"
VERD  = "70AD47"

thin  = Side(style="thin", color="BFBFBF")
borde = Border(left=thin, right=thin, top=thin, bottom=thin)


# ── Mora referencia Tarjeta — RC03 join RC04 Feb ───────────────────────────────

print("Construyendo mora referencia Tarjeta (RC04 Febrero 2024)...")

rc03_ref = pd.read_excel(ARCHIVO_RC03, usecols=["IDENTIFICACION", "CODIGO_CREDITO"])
rc03_ref["IDENTIFICACION"] = rc03_ref["IDENTIFICACION"].astype(str).str.strip().apply(normalizar_id)
rc03_ref["CODIGO_CREDITO"] = rc03_ref["CODIGO_CREDITO"].astype(str).str.strip()

rc04 = pd.read_excel(ARCHIVO_RC04, usecols=["CODIGO_CREDITO", "DIAS_CALCULADO"])
rc04["CODIGO_CREDITO"] = rc04["CODIGO_CREDITO"].astype(str).str.strip()
rc04["DIAS_CALCULADO"] = pd.to_numeric(rc04["DIAS_CALCULADO"], errors="coerce").fillna(0)

joined_rc04 = rc03_ref.merge(rc04, on="CODIGO_CREDITO", how="inner")
mora_ref_tarjeta = (
    joined_rc04.groupby("IDENTIFICACION", as_index=False)["DIAS_CALCULADO"]
    .max()
    .rename(columns={"IDENTIFICACION": "Identificacion", "DIAS_CALCULADO": "mora_ref"})
)
print(f"  RC04: {len(mora_ref_tarjeta):,} clientes con mora referencia Tarjeta")


# ── Catalogo de productos Tarjeta ──────────────────────────────────────────────

print("\nCargando catalogo de productos Tarjeta (RC01 + RC03 Febrero 2024)...")

rc01 = pd.read_excel(ARCHIVO_RC01, usecols=["Identificacion", "CodigoCredito", "TipodeCredito"])
rc01["Identificacion"] = rc01["Identificacion"].astype(str).str.strip().apply(normalizar_id)
rc01["CodigoCredito"]  = rc01["CodigoCredito"].astype(str).str.strip()
rc01["TipodeCredito"]  = rc01["TipodeCredito"].astype(str).str.strip().str.upper()

rc03_cat = pd.read_excel(ARCHIVO_RC03, usecols=["IDENTIFICACION", "CODIGO_CREDITO", "TIPO_OPERACION"])
rc03_cat = rc03_cat.rename(columns={"IDENTIFICACION": "Identificacion", "CODIGO_CREDITO": "CodigoCredito"})
rc03_cat["Identificacion"] = rc03_cat["Identificacion"].astype(str).str.strip().apply(normalizar_id)
rc03_cat["CodigoCredito"]  = rc03_cat["CodigoCredito"].astype(str).str.strip()
rc03_cat["TIPO_OPERACION"] = rc03_cat["TIPO_OPERACION"].astype(str).str.strip().str.upper()

# Tipo de tarjeta por producto
tipo_tarjeta_map = (
    rc03_cat[["CodigoCredito", "TIPO_OPERACION"]]
    .drop_duplicates(subset=["CodigoCredito"])
    .set_index("CodigoCredito")["TIPO_OPERACION"]
    .map({"E": "Tarjeta Comercial", "T": "Tarjeta Personal"})
)

# Productos Tarjeta = RC01 (E/T) + RC03 (todos)
prod_rc01 = rc01[rc01["TipodeCredito"].isin(TIPOS_TARJETA)][["Identificacion", "CodigoCredito"]]
prod_rc03 = rc03_cat[["Identificacion", "CodigoCredito"]]
prod_tarjeta_df = pd.concat([prod_rc01, prod_rc03], ignore_index=True)

catalogo_tarjeta = (
    prod_tarjeta_df.groupby("Identificacion")["CodigoCredito"]
    .apply(lambda x: ", ".join(sorted(set(str(v) for v in x.dropna()))))
    .reset_index()
    .rename(columns={"CodigoCredito": "Numeros de Producto"})
)
print(f"  Productos Tarjeta: {len(catalogo_tarjeta):,} deudores")


# ── Procesar RC08 Marzo 2024 ───────────────────────────────────────────────────

def extraer_fecha(ruta):
    return pd.to_datetime(Path(ruta).stem.split(" ")[1], format="%d.%m.%Y")

archivos_rc08 = sorted(glob.glob(os.path.join(DIR_RC08, "RC08 *.xlsx")))
print(f"\nProcesando {len(archivos_rc08)} archivos RC08 de Marzo 2024...")

filas = []

for ruta in archivos_rc08:
    fecha = extraer_fecha(ruta)
    try:
        rc08 = pd.read_excel(ruta, header=0)
        rc08.columns = rc08.columns.str.strip()
        rc08["identificacionDeudor"] = rc08["identificacionDeudor"].astype(str).str.strip()

        if "maximaMoraTarjeta" not in rc08.columns:
            print(f"  {fecha.strftime('%d/%m/%Y')}: columna maximaMoraTarjeta no encontrada — omitido")
            continue

        sub = rc08[["identificacionDeudor", "maximaMoraTarjeta"]].copy()
        sub["maximaMoraTarjeta"] = pd.to_numeric(sub["maximaMoraTarjeta"], errors="coerce").fillna(0)

        # Solo clientes con mora Tarjeta > 0
        sub = sub[sub["maximaMoraTarjeta"] > 0].copy()
        sub["Identificacion"] = sub["identificacionDeudor"].apply(normalizar_id)
        sub["fecha_rc08"]     = fecha

        print(f"  {fecha.strftime('%d/%m/%Y')}: {len(sub):,} clientes con mora Tarjeta > 0")
        filas.append(sub)

    except Exception as e:
        print(f"  ERROR en {ruta}: {e}")

if not filas:
    print("\nNo se encontraron clientes con mora Tarjeta > 0 en Marzo 2024.")
    exit()

df = pd.concat(filas, ignore_index=True)
print(f"\n  Total filas (cliente × dia): {len(df):,}")


# ── Agregar mora referencia y productos ───────────────────────────────────────

df = df.merge(mora_ref_tarjeta, on="Identificacion", how="left")
df["mora_ref"] = df["mora_ref"].fillna(0)
df["diferencia"] = df["maximaMoraTarjeta"] - df["mora_ref"]

df = df.merge(catalogo_tarjeta, on="Identificacion", how="left")
df["Numeros de Producto"] = df["Numeros de Producto"].fillna("Sin registro en catalogo")

# ── Expandir: un producto por fila ────────────────────────────────────────────

df["Numeros de Producto"] = df["Numeros de Producto"].str.split(r",\s*")
df = df.explode("Numeros de Producto").reset_index(drop=True)
df["Numeros de Producto"] = df["Numeros de Producto"].str.strip()

# Tipo de tarjeta por producto (ahora hay una fila por producto)
df["Tipo Tarjeta"] = df["Numeros de Producto"].apply(
    lambda cod: tipo_tarjeta_map.get(cod, "") if cod != "Sin registro en catalogo" else ""
)

print(f"  Filas tras expandir productos: {len(df):,}")

# ── Renombrar, agregar columnas fijas y ordenar ───────────────────────────────

df = df.rename(columns={
    "identificacionDeudor": "Identificacion Deudor",
    "maximaMoraTarjeta":    "Mora RC08 (dias)",
    "mora_ref":             "Mora Max (dias)",
    "diferencia":           "Diferencia (dias)",
    "fecha_rc08":           "Fecha RC08",
})

df["Cartera"]           = "Tarjeta"
df["Fuente Referencia"] = "RC04 Febrero 2024"
df["Fuente Producto"]   = "RC01/RC03 Febrero 2024"

df = df[[
    "Identificacion Deudor",
    "Mora RC08 (dias)",
    "Mora Max (dias)",
    "Diferencia (dias)",
    "Cartera",
    "Fecha RC08",
    "Fuente Referencia",
    "Numeros de Producto",
    "Fuente Producto",
    "Tipo Tarjeta",
]]
df["Fecha RC08"] = pd.to_datetime(df["Fecha RC08"]).dt.strftime("%d/%m/%Y")
df = df.sort_values(["Mora RC08 (dias)", "Identificacion Deudor"],
                    ascending=[False, True])


# ── Resumen: maximo por cliente (Abraham busca mayor mora) ────────────────────
# Un cliente puede tener varios productos — mostramos todos los productos del
# cliente para la fecha en que registró su mayor mora.

max_mora_por_cliente = (
    df.groupby("Identificacion Deudor", as_index=False)["Mora RC08 (dias)"]
    .max()
    .rename(columns={"Mora RC08 (dias)": "_max_mora"})
)

df_top = df.merge(max_mora_por_cliente, on="Identificacion Deudor")
df_top = df_top[df_top["Mora RC08 (dias)"] == df_top["_max_mora"]].drop(columns=["_max_mora"])

top_clientes = (
    df_top
    .drop_duplicates(subset=["Identificacion Deudor", "Numeros de Producto"])
    .sort_values(["Mora RC08 (dias)", "Identificacion Deudor"],
                 ascending=[False, True])
    [[
        "Identificacion Deudor",
        "Mora RC08 (dias)", "Mora Max (dias)", "Diferencia (dias)",
        "Cartera", "Fecha RC08", "Fuente Referencia",
        "Numeros de Producto", "Fuente Producto", "Tipo Tarjeta",
    ]]
    .reset_index(drop=True)
)

# ── Resumen por fecha ─────────────────────────────────────────────────────────
# Deduplicar por cliente × fecha antes de contar (el explode duplica filas)

df_resumen_base = df.drop_duplicates(subset=["Identificacion Deudor", "Fecha RC08"])

por_fecha = (
    df_resumen_base.groupby("Fecha RC08", as_index=False)
    .agg(
        Clientes=("Identificacion Deudor", "count"),
        Mora_Max=("Mora RC08 (dias)", "max"),
        Mora_Prom=("Mora RC08 (dias)", "mean"),
        Casos_Mayor_31=("Diferencia (dias)", lambda x: (x > 31).sum()),
    )
    .rename(columns={
        "Fecha RC08":  "Fecha RC08",
        "Clientes":    "Clientes con mora > 0",
        "Mora_Max":    "Mora Maxima (dias)",
        "Mora_Prom":   "Mora Promedio (dias)",
        "Casos_Mayor_31": "Casos con Dif > 31 dias",
    })
)
por_fecha["Mora Promedio (dias)"] = por_fecha["Mora Promedio (dias)"].round(1)

total_row = pd.DataFrame([{
    "Fecha RC08": "TOTAL MARZO 2024",
    "Clientes con mora > 0": por_fecha["Clientes con mora > 0"].sum(),
    "Mora Maxima (dias)": por_fecha["Mora Maxima (dias)"].max(),
    "Mora Promedio (dias)": round(por_fecha["Mora Promedio (dias)"].mean(), 1),
    "Casos con Dif > 31 dias": por_fecha["Casos con Dif > 31 dias"].sum(),
}])
por_fecha = pd.concat([por_fecha, total_row], ignore_index=True)

print(f"\n{'='*60}")
print(f"CONSOLIDADO TARJETA MARZO 2024")
print(f"  Total filas (cliente x dia):  {len(df):,}")
print(f"  Clientes unicos:              {df['Identificacion Deudor'].nunique():,}")
print(f"  Mora maxima observada:        {df['Mora RC08 (dias)'].max():.0f} dias")
print(f"  Casos con diferencia > 31d:   {(df['Diferencia (dias)'] > 31).sum():,}")


# ── Guardar Excel ─────────────────────────────────────────────────────────────

with pd.ExcelWriter(SALIDA, engine="openpyxl") as writer:
    top_clientes.to_excel(writer, sheet_name="Mayor Mora por Cliente", index=False)
    df.to_excel(writer, sheet_name="Todos los Casos", index=False)
    por_fecha.to_excel(writer, sheet_name="Resumen por Fecha", index=False)


# ── Formato ────────────────────────────────────────────────────────────────────

def encabezado(ws, anchos):
    for cell in ws[1]:
        cell.font      = Font(bold=True, color=BLANC, name="Arial", size=10)
        cell.fill      = PatternFill("solid", fgColor=AZUL)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border    = borde
    ws.row_dimensions[1].height = 36
    for i, row in enumerate(ws.iter_rows(min_row=2), 2):
        bg = GRIS if i % 2 == 0 else BLANC
        for c in row:
            c.fill      = PatternFill("solid", fgColor=bg)
            c.font      = Font(name="Arial", size=9)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border    = borde
    for i, w in enumerate(anchos, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"


def colorear_mora(ws, col_mora=3, col_dif=5):
    """Colorea celdas de mora y diferencia por rangos."""
    for row in ws.iter_rows(min_row=2):
        # Columna mora RC08
        cm = row[col_mora - 1]
        try:
            v = float(cm.value)
            if v >= 360:
                cm.fill = PatternFill("solid", fgColor=ROJO)
                cm.font = Font(bold=True, color=BLANC, name="Arial", size=9)
            elif v >= 180:
                cm.fill = PatternFill("solid", fgColor=NARA)
                cm.font = Font(bold=True, color=BLANC, name="Arial", size=9)
            elif v >= 90:
                cm.fill = PatternFill("solid", fgColor=AMAR)
                cm.font = Font(name="Arial", size=9)
        except (TypeError, ValueError):
            pass
        # Columna diferencia
        if col_dif:
            cd = row[col_dif - 1]
            try:
                d = float(cd.value)
                if d > 31:
                    cd.fill = PatternFill("solid", fgColor="FCE4D6")
                    cd.font = Font(bold=True, color="C00000", name="Arial", size=9)
            except (TypeError, ValueError):
                pass


wb = load_workbook(SALIDA)

# Columnas: Identificacion, Mora RC08, Mora Max, Diferencia, Cartera,
#           Fecha RC08, Fuente Referencia, Numeros Producto, Fuente Producto, Tipo Tarjeta
ANCHOS_DETALLE = [20, 16, 16, 16, 12, 14, 22, 38, 22, 18]

# ── Hoja: Mayor Mora por Cliente ──────────────────────────────────────────────
ws1 = wb["Mayor Mora por Cliente"]
encabezado(ws1, ANCHOS_DETALLE)
colorear_mora(ws1, col_mora=2, col_dif=4)

# ── Hoja: Todos los Casos ─────────────────────────────────────────────────────
ws2 = wb["Todos los Casos"]
encabezado(ws2, ANCHOS_DETALLE)
colorear_mora(ws2, col_mora=2, col_dif=4)

# ── Hoja: Resumen por Fecha ───────────────────────────────────────────────────
ws3 = wb["Resumen por Fecha"]
encabezado(ws3, [18, 22, 20, 22, 24])
# Fila TOTAL en azul
ultima = ws3.max_row
for c in ws3[ultima]:
    c.font = Font(bold=True, color=BLANC, name="Arial", size=10)
    c.fill = PatternFill("solid", fgColor=AZUL)

# ── Leyenda de colores (primera hoja) ─────────────────────────────────────────
ws_g = wb.create_sheet("Leyenda", 0)
ws_g.column_dimensions["A"].width = 28
ws_g.column_dimensions["B"].width = 58

ws_g.merge_cells("A1:B1")
c = ws_g["A1"]
c.value = "CONSOLIDADO TARJETA MARZO 2024 — Ejercicio de Morosidad | IDD-20251114194324"
c.font  = Font(name="Arial", size=13, bold=True, color=BLANC)
c.fill  = PatternFill("solid", fgColor=AZUL)
c.alignment = Alignment(horizontal="center", vertical="center")
ws_g.row_dimensions[1].height = 36

def fila_g(fila, etq, desc, bg_etq=None, bg_desc=None):
    c1 = ws_g.cell(row=fila, column=1, value=etq)
    c1.font = Font(name="Arial", size=10, bold=bool(bg_etq))
    c1.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    c1.border = borde
    ws_g.row_dimensions[fila].height = 30
    if bg_etq:
        c1.fill = PatternFill("solid", fgColor=bg_etq)
    c2 = ws_g.cell(row=fila, column=2, value=desc)
    c2.font = Font(name="Arial", size=10)
    c2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    c2.border = borde
    if bg_desc:
        c2.fill = PatternFill("solid", fgColor=bg_desc)

def seccion_g(fila, titulo):
    ws_g.merge_cells(f"A{fila}:B{fila}")
    c = ws_g.cell(row=fila, column=1, value=titulo)
    c.font = Font(name="Arial", size=11, bold=True, color=BLANC)
    c.fill = PatternFill("solid", fgColor="2E75B6")
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws_g.row_dimensions[fila].height = 22

f = 3
seccion_g(f, "OBJETIVO"); f += 1
fila_g(f, "Consolidado", "Todos los clientes con maximaMoraTarjeta > 0 en RC08 Marzo 2024, sin filtro de umbral."); f += 1
fila_g(f, "Uso", "Abraham identifica la mayor morosidad por cliente para determinar los casos finales reales."); f += 1

seccion_g(f, "FUENTES"); f += 1
fila_g(f, "RC08 Marzo", "22 archivos diarios: C:\\RC08\\MARZO 2024\\RC08 DD.MM.2024.xlsx"); f += 1
fila_g(f, "Referencia", "MAX(DIAS_CALCULADO) por cliente: RC03 Feb → RC04 Feb (join por CODIGO_CREDITO)"); f += 1
fila_g(f, "Productos",  "RC01 Feb (TipodeCredito E/T) + RC03 Feb — todos los codigos de credito Tarjeta"); f += 1

seccion_g(f, "HOJAS"); f += 1
fila_g(f, "Mayor Mora por Cliente", "Un registro por cliente — la mayor mora registrada en todo Marzo. Para revision de Abraham."); f += 1
fila_g(f, "Todos los Casos",        "Un registro por cliente × dia. Cada aparicion con mora > 0 en el RC08 diario."); f += 1
fila_g(f, "Resumen por Fecha",      "Cantidad de clientes con mora, mora maxima y promedio por dia de Marzo."); f += 1

seccion_g(f, "COLUMNAS CLAVE"); f += 1
fila_g(f, "Mora RC08 (dias)",  "Valor de maximaMoraTarjeta en el RC08 de esa fecha."); f += 1
fila_g(f, "Mora Max Feb RC04 (dias)",  "Mayor mora del cliente en RC04 Febrero (referencia SB)."); f += 1
fila_g(f, "Diferencia (dias)",         "RC08 Marzo menos referencia Feb. Valores > 31 resaltados."); f += 1
fila_g(f, "Numeros de Producto",       "Codigos de credito Tarjeta del cliente (RC01 E/T + RC03 Feb)."); f += 1
fila_g(f, "Tipo Tarjeta",              "Tarjeta Comercial (E) o Tarjeta Personal (T) segun RC03."); f += 1

seccion_g(f, "COLORES — MORA RC08"); f += 1
fila_g(f, "Rojo  (>= 360 dias)",    "Mora critica",    bg_etq=ROJO, bg_desc="F2F2F2"); f += 1
fila_g(f, "Naranja  (180-359 dias)","Mora alta",       bg_etq=NARA, bg_desc="F2F2F2"); f += 1
fila_g(f, "Amarillo  (90-179 dias)","Mora significativa", bg_etq=AMAR, bg_desc="F2F2F2"); f += 1
fila_g(f, "Sin color  (1-89 dias)", "Mora baja / incipiente"); f += 1

seccion_g(f, "COLORES — DIFERENCIA"); f += 1
fila_g(f, "Rojo claro  (> 31 dias)", "Inconsistencia segun criterio SB (IDD-20251114194324)", bg_etq="FCE4D6"); f += 1

wb.save(SALIDA)

print(f"\nArchivo guardado: {SALIDA}")
print("Listo.")
