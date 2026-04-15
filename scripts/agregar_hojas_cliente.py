"""
Agrega dos hojas al Excel ya generado:
  1. "Por Cliente"        — una fila por cliente+cartera, productos en una celda
  2. "Clientes por Producto" — cuantos clientes afecta cada numero de producto
"""
import pandas as pd
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

DETALLE      = Path(r"C:\RC08\resultados\inconsistencias_mora_marzo2024.xlsx")
PRESENTACION = Path(r"C:\RC08\resultados\presentacion_marzo2024.xlsx")

AZUL   = "1F4E79"
BLANC  = "FFFFFF"
GRIS   = "F2F2F2"
ROJO   = "C00000"
NARA   = "FF6600"
VERDE  = "E2EFDA"

thin  = Side(style="thin", color="BFBFBF")
borde = Border(left=thin, right=thin, top=thin, bottom=thin)

def fmt_hoja(ws, anchos):
    for cell in ws[1]:
        cell.font      = Font(bold=True, color=BLANC, name="Arial", size=10)
        cell.fill      = PatternFill("solid", fgColor=AZUL)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border    = borde
    ws.row_dimensions[1].height = 35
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

def colorear_col(ws, col_idx, umbral_rojo=300, umbral_nara=150):
    for row in ws.iter_rows(min_row=2):
        c = row[col_idx - 1]
        try:
            v = float(c.value)
            if v >= umbral_rojo:
                c.fill = PatternFill("solid", fgColor=ROJO)
                c.font = Font(bold=True, color=BLANC, name="Arial", size=9)
            elif v >= umbral_nara:
                c.fill = PatternFill("solid", fgColor=NARA)
                c.font = Font(bold=True, color=BLANC, name="Arial", size=9)
        except (TypeError, ValueError):
            pass

# ── Leer datos originales ─────────────────────────────────────────────────────
print("Leyendo datos de inconsistencias...")
df = pd.read_excel(DETALLE, sheet_name="Inconsistencias")
df["Identificacion Deudor"] = df["Identificacion Deudor"].astype(str).str.strip()
df["Numeros de Producto"]   = df["Numeros de Producto"].astype(str).str.strip()

# ── Hoja 1: Por Cliente ───────────────────────────────────────────────────────
# Una fila por cliente+cartera: productos agregados, mora maxima, fechas count

por_cliente = (
    df.groupby(["Identificacion Deudor", "Cartera", "Fecha RC08"], sort=False)
    .agg(
        Productos        = ("Numeros de Producto",
                            lambda x: ", ".join(sorted(set(
                                v for v in x if v != "Sin registro en catalogo"
                            ))) or "Sin registro en catalogo"),
        Mora_RC08_Max    = ("Mora RC08 (dias)",    "max"),
        Mora_Ref_Feb_Max = ("Mora Max Feb (dias)",  "max"),
        Diferencia_Max   = ("Diferencia (dias)",    "max"),
        Tipo_Tarjeta     = ("Tipo Tarjeta",
                            lambda x: ", ".join(sorted(set(str(v) for v in x if pd.notna(v) and str(v).strip()))) or ""),
    )
    .reset_index()
    .rename(columns={
        "Identificacion Deudor": "Identificacion Deudor",
        "Cartera":               "Cartera",
        "Fecha RC08":            "Fecha RC08",
        "Productos":             "Numeros de Producto",
        "Mora_RC08_Max":         "Mora RC08 (dias)",
        "Mora_Ref_Feb_Max":      "Mora Max Feb (dias)",
        "Diferencia_Max":        "Diferencia (dias)",
        "Tipo_Tarjeta":          "Tipo Tarjeta",
    })
    .sort_values(["Cartera", "Fecha RC08", "Diferencia (dias)"], ascending=[True, True, False])
)

print(f"  Por Cliente: {len(por_cliente):,} filas (clientes unicos por cartera)")

# ── Hoja 2: Clientes por Producto ─────────────────────────────────────────────
# Expandir productos de la hoja Por Cliente y contar clientes por producto

expandido = por_cliente.copy()
expandido["Numeros de Producto"] = expandido["Numeros de Producto"].str.split(r",\s*")
expandido = expandido.explode("Numeros de Producto")
expandido["Numeros de Producto"] = expandido["Numeros de Producto"].str.strip()
expandido = expandido[expandido["Numeros de Producto"] != "Sin registro en catalogo"]

clientes_por_producto = (
    expandido.groupby(["Numeros de Producto", "Cartera"])
    .agg(Clientes_Afectados=("Identificacion Deudor", "nunique"))
    .reset_index()
    .rename(columns={
        "Numeros de Producto":  "Numero de Producto",
        "Cartera":              "Cartera",
        "Clientes_Afectados":   "Clientes Afectados",
    })
    .sort_values(["Cartera", "Clientes Afectados"], ascending=[True, False])
)

print(f"  Clientes por Producto: {len(clientes_por_producto):,} productos distintos")

# ── Escribir en ambos archivos ────────────────────────────────────────────────

for archivo in [DETALLE, PRESENTACION]:
    print(f"\nActualizando {archivo.name}...")
    wb = load_workbook(archivo)

    # Eliminar hojas si ya existen (re-run seguro)
    for nombre in ["Por Cliente", "Clientes por Producto"]:
        if nombre in wb.sheetnames:
            del wb[nombre]

    # ── Hoja Por Cliente ──────────────────────────────────────────────────────
    ws1 = wb.create_sheet("Por Cliente")
    # Escribir header
    for col, nombre in enumerate(por_cliente.columns, 1):
        ws1.cell(row=1, column=col, value=nombre)
    # Escribir datos
    for r, row in enumerate(por_cliente.itertuples(index=False), 2):
        for c, val in enumerate(row, 1):
            ws1.cell(row=r, column=c, value=val)

    # Columnas: ID, Cartera, Productos, MoraRC08, MoraRef, DifMax, DiasCount, TipoTarjeta
    # Columnas: ID, Cartera, Fecha, Productos, MoraRC08, MoraRef, Dif, TipoTarjeta
    fmt_hoja(ws1, [18, 14, 14, 52, 18, 18, 18, 16])
    colorear_col(ws1, col_idx=7)  # Diferencia (dias)

    # ── Hoja Clientes por Producto ────────────────────────────────────────────
    ws2 = wb.create_sheet("Clientes por Producto")
    for col, nombre in enumerate(clientes_por_producto.columns, 1):
        ws2.cell(row=1, column=col, value=nombre)
    for r, row in enumerate(clientes_por_producto.itertuples(index=False), 2):
        for c, val in enumerate(row, 1):
            ws2.cell(row=r, column=c, value=val)

    fmt_hoja(ws2, [42, 16, 20])

    # Colorear columna Clientes Afectados: verde si 1, naranja si >5, rojo si >20
    for row in ws2.iter_rows(min_row=2):
        c = row[2]  # columna Clientes Afectados (3ra, index 2)
        try:
            v = int(c.value)
            if v >= 20:
                c.fill = PatternFill("solid", fgColor=ROJO)
                c.font = Font(bold=True, color=BLANC, name="Arial", size=9)
            elif v >= 5:
                c.fill = PatternFill("solid", fgColor=NARA)
                c.font = Font(bold=True, color=BLANC, name="Arial", size=9)
            else:
                c.fill = PatternFill("solid", fgColor=VERDE)
                c.font = Font(name="Arial", size=9, color="375623")
        except (TypeError, ValueError):
            pass

    wb.save(archivo)
    print(f"  Guardado OK")

print("\nListo.")
