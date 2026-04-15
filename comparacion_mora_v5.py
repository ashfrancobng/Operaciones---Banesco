"""
Validacion correcciones RC08 — IDD-20251114194324
v5: Dos comparaciones post-correccion Abraham

  COMPARACION 1 — Nuevos RC08 vs Referencia Enero (RC02/RC04)
    - Tarjeta  -> MAX(dias) RC04 enero
    - Resto    -> MAX(dias) RC02 enero
    - Muestra TODAS las diferencias (positivas y negativas)
    - Esperado: 0 tarjetas con diferencia > 31 dias, ~3 consumo

  COMPARACION 2 — Nuevos RC08 vs Viejos RC08 (integridad)
    - Compara archivo nuevo contra archivo viejo por fecha + deudor
    - Muestra solo filas con diferencia
    - Esperado: solo columna maximaMoraTarjeta tiene cambios
"""

import pandas as pd
import glob
import os
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

_BASE = Path(__file__).parent

# ── Rutas ─────────────────────────────────────────────────────────────────────
DIR_RC08_NUEVO   = str(_BASE / "RC08")
DIR_RC08_VIEJO   = str(_BASE / "datos" / "RC08")
ARCHIVO_ENERO    = str(_BASE / "datos" / "RC02 Y RC04 ENERO 2024 - CONSOLIDADO.xlsx")
ARCHIVO_RC01     = str(_BASE / "datos" / "RC01 FEBRERO 2024.xlsx")
ARCHIVO_RC03     = str(_BASE / "datos" / "RC03 FEBRERO 2024.xlsx")
SALIDA           = str(_BASE / "resultados" / "validacion_v5.xlsx")

UMBRAL           = 31
COLS_MORA = [
    "maximaMoraComercial",
    "maximaMoraConsumo",
    "maximaMoraHipotecaria",
    "maximaMoraTarjeta",
]
CARTERA_MAP = {
    "maximaMoraComercial":   "Comercial",
    "maximaMoraConsumo":     "Consumo",
    "maximaMoraHipotecaria": "Hipotecaria",
    "maximaMoraTarjeta":     "Tarjeta",
}
REF_MAP = {
    "Comercial":   "RC02",
    "Consumo":     "RC02",
    "Hipotecaria": "RC02",
    "Tarjeta":     "RC04",
}

# ── Helpers ───────────────────────────────────────────────────────────────────

def extraer_fecha(ruta):
    return pd.to_datetime(Path(ruta).stem.split(" ")[1], format="%d.%m.%Y")

def leer_rc08_dir(directorio):
    """Lee todos los RC08 de una carpeta y devuelve DataFrame unificado."""
    archivos = sorted(glob.glob(os.path.join(directorio, "RC08 *.xlsx")))
    frames = []
    for ruta in archivos:
        try:
            df = pd.read_excel(ruta, header=0)
            df.columns = df.columns.str.strip()
            df["fecha_rc08"] = extraer_fecha(ruta)
            df["identificacionDeudor"] = df["identificacionDeudor"].astype(str).str.strip()
            for col in COLS_MORA:
                if col in df.columns:
                    df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
            frames.append(df)
        except Exception as e:
            print(f"  ERROR leyendo {ruta}: {e}")
    return pd.concat(frames, ignore_index=True)

# ── Cargar referencia enero ───────────────────────────────────────────────────

print("Cargando referencia enero 2024...")
enero = pd.read_excel(ARCHIVO_ENERO, usecols=["Identificacion", "dias", "ARCHIVO"])
enero["Identificacion"] = enero["Identificacion"].astype(str).str.strip()
enero["dias"]           = pd.to_numeric(enero["dias"], errors="coerce").fillna(0)
enero["ARCHIVO"]        = enero["ARCHIVO"].astype(str).str.strip().str.upper()

mora_rc02 = (
    enero[enero["ARCHIVO"] == "RC02"]
    .groupby("Identificacion", as_index=False)["dias"]
    .max().rename(columns={"dias": "mora_ref"})
)
mora_rc04 = (
    enero[enero["ARCHIVO"] == "RC04"]
    .groupby("Identificacion", as_index=False)["dias"]
    .max().rename(columns={"dias": "mora_ref"})
)
print(f"  RC02 clientes: {len(mora_rc02):,}  |  RC04 clientes: {len(mora_rc04):,}")

REF_DF = {"RC02": mora_rc02, "RC04": mora_rc04}

# ── Mapeo oficial SB de TipodeCredito (usado en clasificacion de cartera) ──────
TIPOS_COMERCIAL   = {'C', 'D', 'M', 'R'}
TIPOS_CONSUMO_RC1 = {'O'}
TIPOS_HIPOTECARIA = {'H', 'A'}
TIPOS_TARJETA_RC1 = {'E', 'T'}

# ── Catalogo de productos: SOLO Enero 2024 ────────────────────────────────────
# Acuerdo con Francelis: RC08 Feb se compara contra RC01-04 Enero.
# Fuente unica de numeros de producto = consolidado enero.
# RC04 enero = Tarjeta; RC02 enero = Comercial / Consumo / Hipotecaria
print("Cargando catalogo de productos desde Enero 2024...")
enero_cat = pd.read_excel(ARCHIVO_ENERO, usecols=["Identificacion", "Credito", "ARCHIVO"])
enero_cat["Identificacion"] = enero_cat["Identificacion"].astype(str).str.strip()
enero_cat["Credito"]        = enero_cat["Credito"].astype(str).str.strip()
enero_cat["ARCHIVO"]        = enero_cat["ARCHIVO"].astype(str).str.strip().str.upper()

def catalogo_enero(archivo_filtro, cartera):
    sub = enero_cat[enero_cat["ARCHIVO"] == archivo_filtro]
    df = (
        sub.groupby("Identificacion")["Credito"]
        .apply(lambda x: ", ".join(sorted(set(str(v) for v in x.dropna()))))
        .reset_index()
        .rename(columns={"Credito": "Numeros de Producto"})
    )
    df["_cartera"] = cartera
    return df

catalogo = pd.concat([
    catalogo_enero("RC02", "Comercial"),
    catalogo_enero("RC02", "Consumo"),
    catalogo_enero("RC02", "Hipotecaria"),
    catalogo_enero("RC04", "Tarjeta"),
], ignore_index=True)

def agregar_productos(df):
    """Agrega numeros de producto al DataFrame de comparacion (fuente: enero 2024)."""
    df = df.merge(
        catalogo, left_on=["Identificacion", "cartera"],
        right_on=["Identificacion", "_cartera"], how="left"
    ).drop(columns=["_cartera"])
    df["Numeros de Producto"] = df["Numeros de Producto"].fillna("Sin registro en catalogo")
    return df

# ═════════════════════════════════════════════════════════════════════════════
# COMPARACION 1 — Nuevos RC08 vs Referencia Enero (FORMATO ANCHO)
# Una fila por cliente por fecha, igual que la estructura del RC08
# ═════════════════════════════════════════════════════════════════════════════

print("\nCargando RC08 nuevos...")
rc08_nuevo = leer_rc08_dir(DIR_RC08_NUEVO)
print(f"  {rc08_nuevo['fecha_rc08'].nunique()} fechas, {len(rc08_nuevo):,} registros")

# ── Catalogo completo por cliente (todas las carteras combinadas, fuente: enero) ─
catalogo_cliente = (
    catalogo.groupby("Identificacion")["Numeros de Producto"]
    .apply(lambda x: ", ".join(sorted(set(
        c.strip() for e in x for c in e.split(",") if c.strip()
    ))))
    .reset_index()
)

# ── Base: una fila por cliente por fecha ─────────────────────────────────────
cols_base = ["identificacionDeudor", "fecha_rc08"] + [c for c in COLS_MORA if c in rc08_nuevo.columns]
rc08_comp = rc08_nuevo[cols_base].copy()

# Merge referencias por cartera y calcular diferencias
for col_mora, cartera in CARTERA_MAP.items():
    if col_mora not in rc08_comp.columns:
        continue
    fuente = REF_MAP[cartera]
    ref_df = REF_DF[fuente].rename(columns={
        "mora_ref": f"ref_{cartera}",
        "Identificacion": "identificacionDeudor"
    })
    rc08_comp = rc08_comp.merge(ref_df, on="identificacionDeudor", how="left")
    rc08_comp[f"ref_{cartera}"] = rc08_comp[f"ref_{cartera}"].fillna(0)
    rc08_comp[f"dif_{cartera}"] = rc08_comp[col_mora] - rc08_comp[f"ref_{cartera}"]

# Agregar numeros de producto por cliente (fuente: enero 2024)
rc08_comp = rc08_comp.merge(
    catalogo_cliente.rename(columns={"Identificacion": "identificacionDeudor"}),
    on="identificacionDeudor", how="left"
)
rc08_comp["Numeros de Producto"] = rc08_comp["Numeros de Producto"].fillna("Sin registro en catalogo")

# ── Filtros ───────────────────────────────────────────────────────────────────
dif_cols = [f"dif_{c}" for c in ["Comercial", "Consumo", "Hipotecaria", "Tarjeta"]
            if f"dif_{c}" in rc08_comp.columns]
mask_incons  = rc08_comp[dif_cols].gt(UMBRAL).any(axis=1)
mask_any_dif = rc08_comp[dif_cols].ne(0).any(axis=1)

incons = rc08_comp[mask_incons].copy()
resto  = rc08_comp[mask_any_dif & ~mask_incons].copy()

# ── Columnas de salida ────────────────────────────────────────────────────────
RENAME_WIDE = {
    "identificacionDeudor":  "Identificacion Deudor",
    "fecha_rc08":            "Fecha RC08",
    "maximaMoraComercial":   "Mora RC08 Comercial",   "ref_Comercial":   "Mora Ref Enero Comercial",   "dif_Comercial":   "Diferencia Comercial",
    "maximaMoraConsumo":     "Mora RC08 Consumo",     "ref_Consumo":     "Mora Ref Enero Consumo",     "dif_Consumo":     "Diferencia Consumo",
    "maximaMoraHipotecaria": "Mora RC08 Hipotecaria", "ref_Hipotecaria": "Mora Ref Enero Hipotecaria", "dif_Hipotecaria": "Diferencia Hipotecaria",
    "maximaMoraTarjeta":     "Mora RC08 Tarjeta",     "ref_Tarjeta":     "Mora Ref Enero Tarjeta",     "dif_Tarjeta":     "Diferencia Tarjeta",
}
COLS_WIDE_ORDER = [
    "identificacionDeudor", "fecha_rc08",
    "maximaMoraComercial", "ref_Comercial", "dif_Comercial",
    "maximaMoraConsumo", "ref_Consumo", "dif_Consumo",
    "maximaMoraHipotecaria", "ref_Hipotecaria", "dif_Hipotecaria",
    "maximaMoraTarjeta", "ref_Tarjeta", "dif_Tarjeta",
    "Numeros de Producto"
]

def preparar_wide(df):
    cols = [c for c in COLS_WIDE_ORDER if c in df.columns]
    df = df[cols].copy().rename(columns=RENAME_WIDE)
    df["Fecha RC08"] = pd.to_datetime(df["Fecha RC08"]).dt.strftime("%d/%m/%Y")
    return df.sort_values("Fecha RC08")

incons_out = preparar_wide(incons)
resto_out  = preparar_wide(resto)

# ── Resumen por cartera (melt para estadísticas) ──────────────────────────────
filas_resumen = []
for cartera in ["Comercial", "Consumo", "Hipotecaria", "Tarjeta"]:
    dif_col = f"dif_{cartera}"
    if dif_col not in rc08_comp.columns:
        continue
    sub = rc08_comp[dif_col].copy()
    sub_dif = sub[sub != 0]
    filas_resumen.append({
        "Cartera":             cartera,
        "Total_Diferencias":   int((sub != 0).sum()),
        "Casos_Positivos":     int((sub > 0).sum()),
        "Casos_Negativos":     int((sub < 0).sum()),
        "Inconsistencias_31":  int((sub > UMBRAL).sum()),
        "Dif_Max":             float(sub.max()),
        "Dif_Min":             float(sub.min()),
    })
res1_todas = pd.DataFrame(filas_resumen)

print(f"\n--- COMPARACION 1: Nuevos RC08 vs Enero ---")
print(f"Clientes con inconsistencia >31 dias: {len(incons):,}")
print(f"Clientes con diferencia <=31 dias:    {len(resto):,}")
print("\nInconsistencias >31 dias por cartera:")
print(res1_todas[["Cartera", "Inconsistencias_31", "Dif_Max"]].to_string(index=False))

# ═════════════════════════════════════════════════════════════════════════════
# COMPARACION 2 — Nuevos RC08 vs Viejos RC08 (integridad)
# ═════════════════════════════════════════════════════════════════════════════

print("\nCargando RC08 anteriores...")
rc08_viejo = leer_rc08_dir(DIR_RC08_VIEJO)
print(f"  {rc08_viejo['fecha_rc08'].nunique()} fechas, {len(rc08_viejo):,} registros")

# Merge por fecha + deudor
cols_merge = ["identificacionDeudor", "fecha_rc08"] + [c for c in COLS_MORA if c in rc08_nuevo.columns]
nuevo_sub = rc08_nuevo[cols_merge].copy()
viejo_sub = rc08_viejo[[c for c in cols_merge if c in rc08_viejo.columns]].copy()

comp2 = nuevo_sub.merge(
    viejo_sub,
    on=["identificacionDeudor", "fecha_rc08"],
    how="outer",
    suffixes=("_nuevo", "_viejo")
)

# Cargar RC01/RC03 para clasificar cartera de cada cliente (solo clasificacion, no productos)
print("Cargando RC01/RC03 para clasificacion de carteras en Delta...")
rc01 = pd.read_excel(ARCHIVO_RC01, usecols=["Identificacion", "TipodeCredito"])
rc01["Identificacion"] = rc01["Identificacion"].astype(str).str.strip()
rc01["TipodeCredito"]  = rc01["TipodeCredito"].astype(str).str.strip().str.upper()

rc03 = pd.read_excel(ARCHIVO_RC03, usecols=["IDENTIFICACION"])
rc03 = rc03.rename(columns={"IDENTIFICACION": "Identificacion"})
rc03["Identificacion"] = rc03["Identificacion"].astype(str).str.strip()

# Catalogo de cartera por cliente segun TipodeCredito (para validar cartera en Delta)
cartera_por_cliente = pd.concat([
    rc01[rc01["TipodeCredito"].isin(TIPOS_COMERCIAL)][["Identificacion"]].assign(Cartera_Catalogo="Comercial"),
    rc01[rc01["TipodeCredito"].isin(TIPOS_CONSUMO_RC1)][["Identificacion"]].assign(Cartera_Catalogo="Consumo"),
    rc01[rc01["TipodeCredito"].isin(TIPOS_HIPOTECARIA)][["Identificacion"]].assign(Cartera_Catalogo="Hipotecaria"),
    rc01[rc01["TipodeCredito"].isin(TIPOS_TARJETA_RC1)][["Identificacion"]].assign(Cartera_Catalogo="Tarjeta"),
    rc03[["Identificacion"]].assign(Cartera_Catalogo="Consumo/Tarjeta"),
], ignore_index=True).drop_duplicates(subset=["Identificacion", "Cartera_Catalogo"])

# Agrupar: un cliente puede tener multiples carteras en el catalogo
cartera_por_cliente = (
    cartera_por_cliente.groupby("Identificacion")["Cartera_Catalogo"]
    .apply(lambda x: ", ".join(sorted(set(x))))
    .reset_index()
)

filas_delta = []
for col in COLS_MORA:
    col_n = col + "_nuevo"
    col_v = col + "_viejo"
    if col_n not in comp2.columns or col_v not in comp2.columns:
        continue
    cartera = CARTERA_MAP[col]
    sub = comp2[["identificacionDeudor", "fecha_rc08", col_n, col_v]].copy()
    sub.columns = ["Identificacion", "fecha_rc08", "mora_nuevo", "mora_viejo"]
    sub["mora_nuevo"] = pd.to_numeric(sub["mora_nuevo"], errors="coerce").fillna(0)
    sub["mora_viejo"] = pd.to_numeric(sub["mora_viejo"], errors="coerce").fillna(0)
    sub["delta"] = sub["mora_nuevo"] - sub["mora_viejo"]
    sub["cartera_rc08"] = cartera
    delta = sub[sub["delta"] != 0].copy()
    filas_delta.append(delta)

df_comp2 = pd.concat(filas_delta, ignore_index=True)

# Agregar cartera segun catalogo para detectar discrepancias
df_comp2 = df_comp2.merge(
    cartera_por_cliente.rename(columns={"Identificacion": "Identificacion"}),
    left_on="Identificacion", right_on="Identificacion", how="left"
)
df_comp2["Cartera_Catalogo"] = df_comp2["Cartera_Catalogo"].fillna("Sin registro en catalogo")
df_comp2["Discrepancia"] = df_comp2.apply(
    lambda r: "SI" if r["cartera_rc08"] not in r["Cartera_Catalogo"] else "NO", axis=1
)

# Agregar numeros de producto segun la cartera que cambio en RC08 (fuente: enero 2024)
df_comp2 = df_comp2.merge(
    catalogo,
    left_on=["Identificacion", "cartera_rc08"],
    right_on=["Identificacion", "_cartera"],
    how="left"
).drop(columns=["_cartera"])
df_comp2["Numeros de Producto"] = df_comp2["Numeros de Producto"].fillna("Sin registro en catalogo")

df_comp2["fecha_rc08"] = pd.to_datetime(df_comp2["fecha_rc08"]).dt.strftime("%d/%m/%Y")
df_comp2 = df_comp2.rename(columns={
    "Identificacion":  "Identificacion Deudor",
    "fecha_rc08":      "Fecha RC08",
    "cartera_rc08":    "Cartera RC08",
    "mora_nuevo":      "Mora RC08 Nuevo (dias)",
    "mora_viejo":      "Mora RC08 Anterior (dias)",
    "delta":           "Delta (dias)",
    "Cartera_Catalogo":"Cartera Segun Catalogo",
    "Discrepancia":    "Discrepancia Cartera",
})
df_comp2 = df_comp2[["Identificacion Deudor", "Fecha RC08", "Cartera RC08",
                      "Mora RC08 Nuevo (dias)", "Mora RC08 Anterior (dias)", "Delta (dias)",
                      "Cartera Segun Catalogo", "Discrepancia Cartera", "Numeros de Producto"]]
df_comp2 = df_comp2.sort_values(["Cartera RC08", "Delta (dias)"], ascending=[True, False])

print(f"\n--- COMPARACION 2: Nuevos RC08 vs Anteriores ---")
print(f"Filas con diferencias: {len(df_comp2):,}")
if len(df_comp2) > 0:
    res2 = (
        df_comp2.groupby("Cartera RC08")
        .agg(
            Casos=("Delta (dias)", "count"),
            Delta_Max=("Delta (dias)", "max"),
            Delta_Min=("Delta (dias)", "min"),
            Discrepancias=("Discrepancia Cartera", lambda x: (x == "SI").sum()),
        )
        .reset_index()
    )
    print(res2.to_string(index=False))
else:
    res2 = pd.DataFrame(columns=["Cartera", "Casos", "Delta_Max", "Delta_Min"])
    print("  Sin diferencias entre RC08 nuevo y anterior")

# ═════════════════════════════════════════════════════════════════════════════
# GUARDAR EXCEL
# ═════════════════════════════════════════════════════════════════════════════

print(f"\nGenerando {SALIDA}...")

# ── Estilos ──────────────────────────────────────────────────────────────────

AZUL    = "1F4E79"
BLANC   = "FFFFFF"
GRIS    = "F2F2F2"
ROJO    = "C00000"
NARA    = "FF6600"
AZUL2   = "2E75B6"
AZULC   = "D6E4F0"
VERDE_C = "E2EFDA"

thin  = Side(style="thin", color="BFBFBF")
borde = Border(left=thin, right=thin, top=thin, bottom=thin)

def fmt_hoja(ws, anchos, freeze="A2"):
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
    if freeze:
        ws.freeze_panes = freeze

def colorear_diferencia(ws, col_idx):
    """Verde = negativo (pago), amarillo/naranja/rojo = positivo segun magnitud."""
    for row in ws.iter_rows(min_row=2):
        c = row[col_idx - 1]
        try:
            v = float(c.value)
            if v < 0:
                c.fill = PatternFill("solid", fgColor=VERDE_C)
                c.font = Font(name="Arial", size=9, color="375623")
            elif v > UMBRAL:
                if v >= 300:
                    c.fill = PatternFill("solid", fgColor=ROJO)
                    c.font = Font(bold=True, color=BLANC, name="Arial", size=9)
                elif v >= 150:
                    c.fill = PatternFill("solid", fgColor=NARA)
                    c.font = Font(bold=True, color=BLANC, name="Arial", size=9)
                else:
                    c.fill = PatternFill("solid", fgColor="FFF2CC")
                    c.font = Font(name="Arial", size=9, color="7F6000")
        except (TypeError, ValueError):
            pass

def colorear_delta(ws, col_idx):
    """Verde = mora bajo (correccion), rojo claro = mora subio (inesperado)."""
    for row in ws.iter_rows(min_row=2):
        c = row[col_idx - 1]
        try:
            v = float(c.value)
            if v < 0:
                c.fill = PatternFill("solid", fgColor=VERDE_C)
                c.font = Font(name="Arial", size=9, color="375623")
            elif v > 0:
                c.fill = PatternFill("solid", fgColor="FFE7E7")
                c.font = Font(name="Arial", size=9, color=ROJO)
        except (TypeError, ValueError):
            pass

with pd.ExcelWriter(SALIDA, engine="openpyxl") as writer:
    res1_todas.to_excel(writer, sheet_name="Resumen Comp1 Vs Enero", index=False)
    incons_out.to_excel(writer, sheet_name="Inconsistencias >31 dias", index=False)
    resto_out.to_excel(writer, sheet_name="Diferencias <=31 dias", index=False)
    df_comp2.to_excel(writer, sheet_name="Delta RC08 Nuevo vs Anterior", index=False)
    res2.to_excel(writer, sheet_name="Resumen Delta", index=False)

wb = load_workbook(SALIDA)

fmt_hoja(wb["Resumen Comp1 Vs Enero"],      [18, 20, 18, 22, 18, 14, 14])

# Formato ancho: ID, Fecha, [Mora/Ref/Dif] x4 carteras, Productos
anchos_wide = [18, 12, 14, 16, 14,  14, 16, 14,  16, 18, 14,  14, 16, 14,  50]
fmt_hoja(wb["Inconsistencias >31 dias"], anchos_wide)
# Colorear columnas de diferencia (posiciones 5, 8, 11, 14 en base 1)
for col_dif in [5, 8, 11, 14]:
    colorear_diferencia(wb["Inconsistencias >31 dias"], col_idx=col_dif)
fmt_hoja(wb["Diferencias <=31 dias"], anchos_wide)
for col_dif in [5, 8, 11, 14]:
    colorear_diferencia(wb["Diferencias <=31 dias"], col_idx=col_dif)
fmt_hoja(wb["Delta RC08 Nuevo vs Anterior"],[18, 14, 16, 22, 22, 14, 25, 18, 50])
colorear_delta(wb["Delta RC08 Nuevo vs Anterior"], col_idx=6)
# Colorear en rojo las discrepancias de cartera
for row in wb["Delta RC08 Nuevo vs Anterior"].iter_rows(min_row=2):
    try:
        if row[7].value == "SI":
            for cell in row:
                cell.fill = PatternFill("solid", fgColor="FFE7E7")
    except (IndexError, TypeError):
        pass
fmt_hoja(wb["Resumen Delta"],               [18, 14, 14, 14])

# ── Hoja Guia ─────────────────────────────────────────────────────────────────

def escribir_seccion(ws, fila, titulo, color=AZUL2):
    ws.merge_cells(f"A{fila}:B{fila}")
    gc = ws.cell(row=fila, column=1, value=titulo)
    gc.font = Font(name="Arial", size=11, bold=True, color=BLANC)
    gc.fill = PatternFill("solid", fgColor=color)
    gc.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[fila].height = 22

def escribir_fila(ws, fila, etiqueta, descripcion):
    gc1 = ws.cell(row=fila, column=1, value=etiqueta)
    gc1.font = Font(name="Arial", size=10, bold=True)
    gc1.fill = PatternFill("solid", fgColor=AZULC)
    gc1.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    gc1.border = borde
    gc2 = ws.cell(row=fila, column=2, value=descripcion)
    gc2.font = Font(name="Arial", size=10)
    gc2.fill = PatternFill("solid", fgColor=GRIS)
    gc2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    gc2.border = borde
    ws.row_dimensions[fila].height = 35

def escribir_texto(ws, fila, texto):
    ws.merge_cells(f"A{fila}:B{fila}")
    gc = ws.cell(row=fila, column=1, value=texto)
    gc.font = Font(name="Arial", size=10)
    gc.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[fila].height = 45

ws_g = wb.create_sheet("Guia", 0)
ws_g.column_dimensions["A"].width = 32
ws_g.column_dimensions["B"].width = 70

ws_g.merge_cells("A1:B1")
gh = ws_g.cell(row=1, column=1, value="GUIA — Validacion Correcciones RC08 | v5 | IDD-20251114194324")
gh.font = Font(name="Arial", size=13, bold=True, color=BLANC)
gh.fill = PatternFill("solid", fgColor=AZUL)
gh.alignment = Alignment(horizontal="center", vertical="center")
ws_g.row_dimensions[1].height = 35

f = 3
escribir_seccion(ws_g, f, "OBJETIVO"); f += 1
escribir_texto(ws_g, f, "Validar que las correcciones de Abraham resolvieron las inconsistencias de mora en RC08 vs referencia enero 2024, y verificar que solo las tarjetas fueron modificadas."); f += 1

escribir_seccion(ws_g, f, "COMPARACION 1 - Nuevos RC08 vs Referencia Enero (RC02/RC04)"); f += 1
escribir_fila(ws_g, f, "Tarjeta", "RC04 enero 2024 - MAX(dias) por cliente"); f += 1
escribir_fila(ws_g, f, "Resto (Comercial, Consumo, Hipotecaria)", "RC02 enero 2024 - MAX(dias) por cliente"); f += 1
escribir_fila(ws_g, f, "Resultado esperado", "0 tarjetas con diferencia > 31 dias. ~3 casos consumo pendientes."); f += 1
escribir_fila(ws_g, f, "Diferencias negativas", "El cliente pago y su mora bajo respecto a enero (normal/esperado)."); f += 1

escribir_seccion(ws_g, f, "COMPARACION 2 - Delta RC08 Nuevo vs RC08 Anterior"); f += 1
escribir_fila(ws_g, f, "Objetivo", "Verificar integridad: solo deberian cambiar columnas de Tarjeta."); f += 1
escribir_fila(ws_g, f, "Delta negativo (verde)", "Mora bajo en el RC08 nuevo - correcciones de Abraham."); f += 1
escribir_fila(ws_g, f, "Delta positivo (rojo claro)", "Mora subio en el RC08 nuevo - inesperado si no es Tarjeta."); f += 1

escribir_seccion(ws_g, f, "HOJAS"); f += 1
escribir_fila(ws_g, f, "Resumen Comp1 Vs Enero", "Totales: diferencias positivas, negativas e inconsistencias >31 por cartera."); f += 1
escribir_fila(ws_g, f, "Inconsistencias >31 dias", "Casos donde RC08 nuevo supera referencia enero en mas de 31 dias."); f += 1
escribir_fila(ws_g, f, "Diferencias <=31 dias", "Diferencias dentro del umbral (positivas y negativas)."); f += 1
escribir_fila(ws_g, f, "Delta RC08 Nuevo vs Anterior", "Filas donde el RC08 corregido difiere del RC08 original."); f += 1
escribir_fila(ws_g, f, "Resumen Delta", "Resumen por cartera de los cambios entre RC08 nuevo y anterior."); f += 1

escribir_seccion(ws_g, f, "COLORES EN DIFERENCIA/DELTA"); f += 1
escribir_fila(ws_g, f, "Verde", "Diferencia negativa - mora bajo (pago del cliente o correccion)."); f += 1
escribir_fila(ws_g, f, "Amarillo claro", "Diferencia positiva 32-149 dias (inconsistencia moderada)."); f += 1
escribir_fila(ws_g, f, "Naranja", "Diferencia positiva 150-299 dias."); f += 1
escribir_fila(ws_g, f, "Rojo", "Diferencia positiva >= 300 dias."); f += 1

wb.save(SALIDA)

print(f"\nArchivo guardado: {SALIDA}")
print("Listo.")
