from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

AZUL  = "1F4E79"
AZUL2 = "2E75B6"
AZULC = "D6E4F0"
BLANC = "FFFFFF"
GRIS  = "F2F2F2"
AMAR  = "FFF2CC"
VERD  = "E2EFDA"

thin  = Side(style="thin", color="BFBFBF")
borde = Border(left=thin, right=thin, top=thin, bottom=thin)

def celda(ws, fila, col, valor, bold=False, size=10, fg="000000", bg=None, wrap=False, align="left"):
    c = ws.cell(row=fila, column=col, value=valor)
    c.font = Font(name="Arial", size=size, bold=bold, color=fg)
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    if bg:
        c.fill = PatternFill("solid", fgColor=bg)
    c.border = borde
    return c

def titulo_seccion(ws, fila, texto):
    ws.merge_cells(f"A{fila}:B{fila}")
    c = ws[f"A{fila}"]
    c.value = texto
    c.font = Font(name="Arial", size=11, bold=True, color=BLANC)
    c.fill = PatternFill("solid", fgColor=AZUL2)
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[fila].height = 22

# ── Guia para inconsistencias_mora_v3.xlsx ───────────────────────────────────
wb_det = load_workbook(r"C:\RC08\inconsistencias_mora_v3.xlsx")
if "Guia" in wb_det.sheetnames:
    del wb_det["Guia"]
ws = wb_det.create_sheet("Guia", 0)
ws.column_dimensions["A"].width = 30
ws.column_dimensions["B"].width = 68

ws.merge_cells("A1:B1")
c = ws["A1"]
c.value = "GUIA — Detalle Completo de Inconsistencias (IDD-20251114194324)"
c.font = Font(name="Arial", size=13, bold=True, color=BLANC)
c.fill = PatternFill("solid", fgColor=AZUL)
c.alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[1].height = 35

f = 3
titulo_seccion(ws, f, "¿QUE ES ESTE ARCHIVO?"); f += 1
ws.merge_cells(f"A{f}:B{f}")
c = ws[f"A{f}"]
c.value = ("Archivo tecnico con los 174,158 registros donde la mora del RC08 (febrero 2024) "
           "difiere en mas de 31 dias respecto a la mora maxima del cliente en enero 2024. "
           "Para la presentacion ejecutiva use 'presentacion_v3.xlsx'.")
c.font = Font(name="Arial", size=10)
c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
ws.row_dimensions[f].height = 55; f += 2

titulo_seccion(ws, f, "CRITERIO DE CRUCE (segun Francely Ramirez)"); f += 1
filas_crit = [
    ("Prestamos (Comercial, Consumo, Hipotecario)", "Se compara contra el MAX(dias) del cliente en el RC02 de enero 2024."),
    ("Tarjeta", "Se compara contra el MAX(dias) del cliente en el RC04 de enero 2024."),
    ("Umbral de inconsistencia", "Diferencia mayor a 31 dias entre la mora del RC08 y la mora maxima de enero."),
]
for etiq, desc in filas_crit:
    celda(ws, f, 1, etiq, bold=True, bg=AZULC, wrap=True); celda(ws, f, 2, desc, bg=GRIS, wrap=True)
    ws.row_dimensions[f].height = 40; f += 1

f += 1
titulo_seccion(ws, f, "DESCRIPCION DE HOJAS"); f += 1
filas_hojas = [
    ("Inconsistencias", "Todos los casos (174,158 filas). Cada fila es un deudor en una fecha y cartera con diferencia > 31 dias."),
    ("Resumen", "Totales por cartera: cantidad de casos, diferencia maxima y diferencia promedio."),
]
for etiq, desc in filas_hojas:
    celda(ws, f, 1, etiq, bold=True, bg=AMAR, wrap=True); celda(ws, f, 2, desc, bg=GRIS, wrap=True)
    ws.row_dimensions[f].height = 45; f += 1

f += 1
titulo_seccion(ws, f, "DESCRIPCION DE COLUMNAS (hoja Inconsistencias)"); f += 1
filas_col = [
    ("Identificacion Deudor", "Cedula o RNC del cliente."),
    ("Mora RC08 (dias)", "Dias de mora reportados en el RC08 para ese deudor en esa fecha."),
    ("Mora Max Enero (dias)", "Mayor mora del cliente en el RC02 (prestamos) o RC04 (tarjeta) de enero 2024."),
    ("Diferencia (dias)", "Valor absoluto de la resta. Todos los registros aqui superan 31 dias."),
    ("Cartera", "Comercial, Consumo, Hipotecaria o Tarjeta."),
    ("Fecha RC08", "Fecha del archivo RC08 diario donde se detecto la inconsistencia."),
    ("Fuente Referencia", "RC02 = prestamos, RC04 = tarjeta de credito."),
]
for etiq, desc in filas_col:
    celda(ws, f, 1, etiq, bold=True, bg=VERD, wrap=True); celda(ws, f, 2, desc, bg=GRIS, wrap=True)
    ws.row_dimensions[f].height = 35; f += 1

wb_det.save(r"C:\RC08\inconsistencias_mora_v3.xlsx")
print("Guia agregada a inconsistencias_mora_v3.xlsx")

# ── Verificar que presentacion_v3 ya tiene la guia ──────────────────────────
wb_pres = load_workbook(r"C:\RC08\presentacion_v3.xlsx")
hojas = wb_pres.sheetnames
print(f"Hojas en presentacion_v3.xlsx: {hojas}")
if "Guia" not in hojas:
    print("FALTA la guia en presentacion_v3 - requiere agregar")
else:
    print("presentacion_v3.xlsx ya tiene Guia OK")

print("\nListo.")
