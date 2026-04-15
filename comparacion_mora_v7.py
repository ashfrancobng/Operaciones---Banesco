"""
Reconciliacion RC08 (febrero 2024) vs Consolidado Enero 2024
Superintendencia de Bancos - IDD-20251114194324

Criterio Francely:
  Prestamos (Comercial, Consumo, Hipotecario) -> MAX(dias) del cliente en RC02
  Tarjeta                                     -> MAX(dias) del cliente en RC04

v5: Correccion del mapeo TipodeCredito en RC01 (segun tabla oficial SB):
    C = Comerciales Mayores Deudores   -> Comercial
    D = Comerciales Medianos Deudores  -> Comercial
    M = Comerciales Menores Deudores   -> Comercial
    R = Comerciales Microcrédito       -> Comercial
    O = Creditos de Consumo            -> Consumo  (en v4 estaba mal como Comercial)
    H = Creditos Hipotecarios          -> Hipotecaria
    A = Hipotecarios Titularizacion    -> Hipotecaria (faltaba en v4)
    E = Tarjetas Comerciales           -> Tarjeta
    T = Tarjetas Personales            -> Tarjeta

v6: Cada numero de producto ocupa su propia fila (explode).
    Los demas datos se duplican por fila.
    Columna "Fuente Producto" indica si viene de Feb 2024 o Enero 2024.

v7: Columna "Tipo Tarjeta" para filas de cartera Tarjeta:
    E -> Tarjeta Comercial
    T -> Tarjeta Personal
    (Otras carteras quedan en blanco)
"""

import pandas as pd
import glob
import os
from pathlib import Path

_BASE = Path(__file__).parent
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

DIRECTORIO_RC08     = str(_BASE / "datos" / "RC08")
ARCHIVO_ENERO       = str(_BASE / "datos" / "RC02 Y RC04 ENERO 2024 - CONSOLIDADO.xlsx")
ARCHIVO_RC01        = str(_BASE / "datos" / "RC01 FEBRERO 2024.xlsx")
ARCHIVO_RC03        = str(_BASE / "datos" / "RC03 FEBRERO 2024.xlsx")
SALIDA_DETALLE      = str(_BASE / "resultados" / "inconsistencias_mora_v7.xlsx")
SALIDA_PRESENTACION = str(_BASE / "resultados" / "presentacion_v7.xlsx")
UMBRAL_DIAS         = 31

# Mapeo oficial TipodeCredito -> Cartera (tabla SB)
TIPOS_COMERCIAL   = {'C', 'D', 'M', 'R'}   # Mayores, Medianos, Menores, Microcrédito
TIPOS_CONSUMO     = {'O'}                   # Creditos de Consumo
TIPOS_HIPOTECARIA = {'H', 'A'}              # Hipotecarios + Titularizacion
TIPOS_TARJETA     = {'E', 'T'}              # Tarjetas Comerciales y Personales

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

# ── Cargar catalogo de numeros de producto (RC01 y RC03 febrero 2024) ────────

print("\nCargando catalogos de productos (RC01 y RC03)...")

rc01 = pd.read_excel(ARCHIVO_RC01, usecols=["Identificacion", "CodigoCredito", "TipodeCredito"])
rc01["Identificacion"]  = rc01["Identificacion"].astype(str).str.strip()
rc01["CodigoCredito"]   = rc01["CodigoCredito"].astype(str).str.strip()
rc01["TipodeCredito"]   = rc01["TipodeCredito"].astype(str).str.strip().str.upper()

rc03 = pd.read_excel(ARCHIVO_RC03, usecols=["IDENTIFICACION", "CODIGO_CREDITO", "TIPO_OPERACION"])
rc03 = rc03.rename(columns={"IDENTIFICACION": "Identificacion", "CODIGO_CREDITO": "CodigoCredito"})
rc03["Identificacion"]  = rc03["Identificacion"].astype(str).str.strip()
rc03["CodigoCredito"]   = rc03["CodigoCredito"].astype(str).str.strip()
rc03["TIPO_OPERACION"]  = rc03["TIPO_OPERACION"].astype(str).str.strip().str.upper()

# Mapa CODIGO_CREDITO -> tipo de tarjeta (para usarlo despues del explode)
tipo_tarjeta_map = (
    rc03[["CodigoCredito", "TIPO_OPERACION"]]
    .drop_duplicates(subset=["CodigoCredito"])
    .set_index("CodigoCredito")["TIPO_OPERACION"]
    .map({"E": "Tarjeta Comercial", "T": "Tarjeta Personal"})
)

# Diagnostico de tipos presentes en RC01
tipos_presentes = rc01["TipodeCredito"].value_counts()
print(f"  TipodeCredito en RC01:\n{tipos_presentes.to_string()}")
print(f"  RC01: {len(rc01):,} registros  |  RC03: {len(rc03):,} registros")

def productos_agrupados(df_cat):
    """Devuelve Identificacion -> lista de CodigosCredito concatenados."""
    if df_cat.empty:
        return pd.DataFrame(columns=["Identificacion", "Numeros de Producto"])
    return (
        df_cat.groupby("Identificacion")["CodigoCredito"]
        .apply(lambda x: ", ".join(sorted(set(x.dropna()))))
        .reset_index()
        .rename(columns={"CodigoCredito": "Numeros de Producto"})
    )

# Productos por cartera usando mapeo correcto
prod_comercial   = productos_agrupados(rc01[rc01["TipodeCredito"].isin(TIPOS_COMERCIAL)])
prod_hipotecaria = productos_agrupados(rc01[rc01["TipodeCredito"].isin(TIPOS_HIPOTECARIA)])
prod_consumo     = productos_agrupados(rc01[rc01["TipodeCredito"].isin(TIPOS_CONSUMO)])

# Tarjeta: RC01 (E/T) + RC03 combinados
prod_tarjeta_rc01 = productos_agrupados(rc01[rc01["TipodeCredito"].isin(TIPOS_TARJETA)])
prod_tarjeta_rc03 = productos_agrupados(rc03)

# Combinar tarjeta: unir ambas fuentes por Identificacion
prod_tarjeta = pd.concat([prod_tarjeta_rc01, prod_tarjeta_rc03], ignore_index=True)
if not prod_tarjeta.empty:
    prod_tarjeta = (
        prod_tarjeta.groupby("Identificacion")["Numeros de Producto"]
        .apply(lambda x: ", ".join(sorted(set(
            cod.strip()
            for entrada in x
            for cod in entrada.split(",")
            if cod.strip()
        ))))
        .reset_index()
    )

prod_comercial["_cartera"]   = "Comercial"
prod_hipotecaria["_cartera"] = "Hipotecaria"
prod_consumo["_cartera"]     = "Consumo"
prod_tarjeta["_cartera"]     = "Tarjeta"

catalogo_productos = pd.concat(
    [prod_comercial, prod_hipotecaria, prod_consumo, prod_tarjeta],
    ignore_index=True
)

print(f"  Productos Comercial:   {len(prod_comercial):,} deudores")
print(f"  Productos Consumo:     {len(prod_consumo):,} deudores")
print(f"  Productos Hipotecaria: {len(prod_hipotecaria):,} deudores")
print(f"  Productos Tarjeta:     {len(prod_tarjeta):,} deudores")

# ── Fallback: consolidado enero 2024 para deudores sin catalogo Feb ──────────

print("Cargando fallback enero 2024 (Credito por Identificacion)...")
enero_cat = pd.read_excel(
    ARCHIVO_ENERO,
    usecols=["Identificacion", "Credito", "ARCHIVO"]
)
enero_cat["Identificacion"] = enero_cat["Identificacion"].astype(str).str.strip()
enero_cat["Credito"]        = enero_cat["Credito"].astype(str).str.strip()
enero_cat["ARCHIVO"]        = enero_cat["ARCHIVO"].astype(str).str.strip().str.upper()

def fallback_agrupados(df_cat, archivo_filtro, cartera_label):
    """Agrupa creditos del consolidado enero para la cartera indicada."""
    sub = df_cat[df_cat["ARCHIVO"] == archivo_filtro]
    if sub.empty:
        return pd.DataFrame(columns=["Identificacion", "Numeros de Producto", "_cartera"])
    result = (
        sub.groupby("Identificacion")["Credito"]
        .apply(lambda x: ", ".join(sorted(set(x.dropna()))) + " (Fuente: Enero 2024)")
        .reset_index()
        .rename(columns={"Credito": "Numeros de Producto"})
    )
    result["_cartera"] = cartera_label
    return result

# Fallback para todas las carteras de prestamo (RC02) y tarjeta (RC04)
fallback_comercial   = fallback_agrupados(enero_cat, "RC02", "Comercial")
fallback_consumo     = fallback_agrupados(enero_cat, "RC02", "Consumo")
fallback_hipotecaria = fallback_agrupados(enero_cat, "RC02", "Hipotecaria")
fallback_tarjeta     = fallback_agrupados(enero_cat, "RC04", "Tarjeta")

fallback_productos = pd.concat(
    [fallback_comercial, fallback_consumo, fallback_hipotecaria, fallback_tarjeta],
    ignore_index=True
)

print(f"  Fallback RC02 (prestamos): {len(fallback_comercial):,} deudores disponibles")
print(f"  Fallback RC04 (tarjeta):   {len(fallback_tarjeta):,} deudores disponibles")

# ── Mapeo RC08 columna -> referencia mensual ─────────────────────────────────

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
            merged["diferencia"] = merged["mora_rc08"] - merged["mora_ref"]
            merged["cartera"] = cartera
            merged["fecha_rc08"] = fecha
            merged["fuente_referencia"] = "RC04" if cartera == "Tarjeta" else "RC02"

            inconsistentes = merged[merged["diferencia"] > UMBRAL_DIAS].copy()
            dia_total += len(inconsistentes)
            resultados.append(inconsistentes)

        print(f"  {fecha.strftime('%d/%m/%Y')}: {dia_total} inconsistencias")

    except Exception as e:
        print(f"  ERROR en {ruta}: {e}")

# ── Consolidar e incorporar numeros de producto ──────────────────────────────

df = pd.concat(resultados, ignore_index=True)

# Unir con catalogo principal (RC01/RC03 febrero 2024)
df = df.merge(
    catalogo_productos,
    left_on=["Identificacion", "cartera"],
    right_on=["Identificacion", "_cartera"],
    how="left"
).drop(columns=["_cartera"])

# Fallback enero 2024 para filas sin producto
mask_sin = df["Numeros de Producto"].isna()
if mask_sin.any():
    df_sin = df.loc[mask_sin, ["Identificacion", "cartera"]].merge(
        fallback_productos,
        left_on=["Identificacion", "cartera"],
        right_on=["Identificacion", "_cartera"],
        how="left"
    ).drop(columns=["_cartera"])["Numeros de Producto"]
    df_sin.index = df.loc[mask_sin].index
    df.loc[mask_sin, "Numeros de Producto"] = df_sin

recuperados = mask_sin.sum() - df["Numeros de Producto"].isna().sum()
print(f"\n  Recuperados con fallback enero 2024: {recuperados:,}")

df["Numeros de Producto"] = df["Numeros de Producto"].fillna("Sin registro en catalogo")

# ── Expandir: un numero de producto por fila ─────────────────────────────────

# Extraer indicador de fuente antes de separar los productos
df["fuente_producto"] = df["Numeros de Producto"].apply(
    lambda x: "Enero 2024" if "(Fuente: Enero 2024)" in str(x) else "Feb 2024"
)
# Limpiar el sufijo del string de productos
df["Numeros de Producto"] = (
    df["Numeros de Producto"]
    .str.replace(" (Fuente: Enero 2024)", "", regex=False)
    .str.strip()
)

# Separar por coma y explotar a filas individuales
df["Numeros de Producto"] = df["Numeros de Producto"].str.split(r",\s*")
df = df.explode("Numeros de Producto").reset_index(drop=True)
df["Numeros de Producto"] = df["Numeros de Producto"].str.strip()

print(f"  Filas tras expandir productos: {len(df):,}")

# ── Tipo de tarjeta (Comercial / Personal) ────────────────────────────────────
df["tipo_tarjeta"] = df.apply(
    lambda row: tipo_tarjeta_map.get(row["Numeros de Producto"], "")
    if row["cartera"] == "Tarjeta" else "",
    axis=1
)

comercial_count = (df["tipo_tarjeta"] == "Tarjeta Comercial").sum()
personal_count  = (df["tipo_tarjeta"] == "Tarjeta Personal").sum()
print(f"  Tarjeta Comercial: {comercial_count:,} | Tarjeta Personal: {personal_count:,}")

df = df.sort_values(["cartera", "diferencia"], ascending=[True, False])
df.columns = [
    "Identificacion Deudor",
    "Mora RC08 (dias)",
    "Mora Max Enero (dias)",
    "Diferencia (dias)",
    "Cartera",
    "Fecha RC08",
    "Fuente Referencia",
    "Numeros de Producto",
    "Fuente Producto",
    "Tipo Tarjeta",
]

print(f"\n{'='*55}")
print(f"TOTAL FILAS (una por producto): {len(df):,}")
print(f"\nPor cartera (deudores unicos):")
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

top100 = df.sort_values("Diferencia (dias)", ascending=False).head(100).copy()
top100["Fecha RC08"] = pd.to_datetime(top100["Fecha RC08"]).dt.strftime("%d/%m/%Y")

top_cartera = (
    df.sort_values("Diferencia (dias)", ascending=False)
    .groupby("Cartera").head(25)
    .sort_values(["Cartera", "Diferencia (dias)"], ascending=[True, False])
    .copy()
)
top_cartera["Fecha RC08"] = pd.to_datetime(top_cartera["Fecha RC08"]).dt.strftime("%d/%m/%Y")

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

# ── Hoja Guia ────────────────────────────────────────────────────────────────

ws_g = wb.create_sheet("Guia", 0)
ws_g.column_dimensions["A"].width = 28
ws_g.column_dimensions["B"].width = 70

ws_g.merge_cells("A1:B1")
c = ws_g["A1"]
c.value = "GUIA — Analisis de Inconsistencias de Mora con Numeros de Producto (IDD-20251114194324) | v7: tipo de tarjeta (Comercial/Personal)"
c.font = Font(name="Arial", size=13, bold=True, color=BLANC)
c.fill = PatternFill("solid", fgColor=AZUL)
c.alignment = Alignment(horizontal="center", vertical="center")
ws_g.row_dimensions[1].height = 35

secciones = [
    ("QUE ES ESTE ARCHIVO", AZUL2, None, None),
    (None, None,
     "Este archivo muestra los deudores donde la mora reportada en el RC08 (febrero 2024) supera en mas de 31 dias la mora maxima en sus creditos individuales de enero 2024, incluyendo los numeros de producto asociados.",
     None),
    ("CRITERIO DE CRUCE", AZUL2, None, None),
    (None, None, "Prestamos (Comercial, Consumo, Hipotecario)", "MAX(dias) del cliente en RC02 enero 2024"),
    (None, None, "Tarjeta", "MAX(dias) del cliente en RC04 enero 2024"),
    ("UMBRAL", AZUL2, None, None),
    (None, None, "Diferencia mayor a 31 dias (positiva)", "Solo se reportan casos donde RC08 > referencia enero + 31 dias."),
    ("NUMEROS DE PRODUCTO — FUENTES", AZUL2, None, None),
    (None, None, "Comercial (C, D, M, R en RC01)", "Mayores, Medianos, Menores Deudores y Microcrédito — fuente RC01 Feb 2024"),
    (None, None, "Consumo (O en RC01)", "Creditos de Consumo — fuente RC01 Feb 2024"),
    (None, None, "Hipotecaria (H, A en RC01)", "Hipotecarios y Titularizacion — fuente RC01 Feb 2024"),
    (None, None, "Tarjeta (E, T en RC01 + RC03)", "Tarjetas Comerciales y Personales — fuente RC01 y RC03 Feb 2024"),
    (None, None, "Fallback (todas las carteras)", "Si el deudor NO aparece en los catalogos de Feb 2024, se busca en el Consolidado Enero 2024. Estos casos se identifican en la columna 'Fuente Producto' como 'Enero 2024'."),
    (None, None, "Estructura de filas", "Cada numero de producto ocupa su propia fila. Si un deudor tiene 3 productos, aparece 3 veces con los mismos datos de mora."),
    ("HOJAS", AZUL2, None, None),
    (None, None, "Resumen Ejecutivo", "Totales por cartera: cantidad, diferencia maxima y promedio."),
    (None, None, "Top 100 Casos Criticos", "Los 100 deudores con mayor diferencia. ROJO >= 300 dias, NARANJA >= 150 dias."),
    (None, None, "Top 25 por Cartera", "Los 25 peores casos de cada cartera."),
    (None, None, "Casos por Fecha", "Cantidad de inconsistencias por dia de febrero 2024."),
    ("COLUMNAS PRINCIPALES", AZUL2, None, None),
    (None, None, "Identificacion Deudor", "Cedula o RNC del cliente."),
    (None, None, "Mora RC08 (dias)", "Mora maxima reportada en el RC08 para esa cartera."),
    (None, None, "Mora Max Enero (dias)", "Mayor mora del cliente en RC02 o RC04 de enero 2024."),
    (None, None, "Diferencia (dias)", "RC08 menos referencia enero. Solo valores > 31 dias."),
    (None, None, "Cartera", "Comercial, Consumo, Hipotecaria o Tarjeta."),
    (None, None, "Fuente Referencia", "RC02 = prestamos, RC04 = tarjeta."),
    (None, None, "Numeros de Producto", "Un solo codigo de credito por fila. Si el deudor tiene varios productos, cada uno aparece en su propia fila."),
    (None, None, "Fuente Producto", "Indica de donde vino el numero de producto: 'Feb 2024' (RC01/RC03) o 'Enero 2024' (fallback consolidado)."),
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

# ── Formato hojas ─────────────────────────────────────────────────────────────

ws_res = wb["Resumen Ejecutivo"]
fmt(ws_res, [18, 20, 24, 24])
ultima = ws_res.max_row
for c in ws_res[ultima]:
    c.font = Font(bold=True, color=BLANC, name="Arial", size=10)
    c.fill = PatternFill("solid", fgColor=AZUL)

for sn in ["Top 100 Casos Criticos", "Top 25 por Cartera"]:
    ws = wb[sn]
    fmt(ws, [14, 22, 16, 20, 16, 14, 16, 30, 14, 18])
    colorear_diferencias(ws, col_dif=4)

fmt(wb["Casos por Fecha"], [14, 16, 14, 14])

wb.save(SALIDA_PRESENTACION)

print(f"\nDetalle:      {SALIDA_DETALLE}")
print(f"Presentacion: {SALIDA_PRESENTACION}")
print("Listo.")
