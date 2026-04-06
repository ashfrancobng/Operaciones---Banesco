from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

AZUL_OSCURO  = "1F4E79"
AZUL_MEDIO   = "2E75B6"
AZUL_CLARO   = "D6E4F0"
BLANCO       = "FFFFFF"
GRIS_CLARO   = "F2F2F2"
AMARILLO     = "FFF2CC"
VERDE        = "E2EFDA"

thin = Side(style="thin", color="BFBFBF")
borde = Border(left=thin, right=thin, top=thin, bottom=thin)

def celda(ws, fila, col, valor, bold=False, size=10, color_texto="000000",
          bg=None, alineacion="left", wrap=False):
    c = ws.cell(row=fila, column=col, value=valor)
    c.font = Font(name="Arial", size=size, bold=bold, color=color_texto)
    c.alignment = Alignment(horizontal=alineacion, vertical="center", wrap_text=wrap)
    if bg:
        c.fill = PatternFill("solid", fgColor=bg)
    c.border = borde
    return c

def crear_hoja_explicacion_presentacion(wb):
    if "Guia" in wb.sheetnames:
        del wb["Guia"]
    ws = wb.create_sheet("Guia", 0)
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 70

    # Titulo
    ws.merge_cells("A1:B1")
    c = ws["A1"]
    c.value = "GUIA DE USO — Analisis de Inconsistencias de Mora (IDD-20251114194324)"
    c.font = Font(name="Arial", size=13, bold=True, color=BLANCO)
    c.fill = PatternFill("solid", fgColor=AZUL_OSCURO)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 35

    # Contexto
    fila = 3
    ws.merge_cells(f"A{fila}:B{fila}")
    c = ws[f"A{fila}"]
    c.value = "¿QUE ES ESTE ARCHIVO?"
    c.font = Font(name="Arial", size=11, bold=True, color=BLANCO)
    c.fill = PatternFill("solid", fgColor=AZUL_MEDIO)
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[fila].height = 22

    fila += 1
    ws.merge_cells(f"A{fila}:B{fila}")
    c = ws[f"A{fila}"]
    c.value = (
        "Este archivo contiene el resultado del cruce entre el reporte diario RC08 (febrero 2024) "
        "y el reporte mensual consolidado RC02/RC04 (enero 2024), para identificar deudores cuya mora "
        "reportada en el RC08 difiere en mas de 31 dias de la mora registrada en los creditos individuales."
    )
    c.font = Font(name="Arial", size=10)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[fila].height = 50

    # Metodologia
    fila += 2
    ws.merge_cells(f"A{fila}:B{fila}")
    c = ws[f"A{fila}"]
    c.value = "METODOLOGIA (criterio Superintendencia de Bancos)"
    c.font = Font(name="Arial", size=11, bold=True, color=BLANCO)
    c.fill = PatternFill("solid", fgColor=AZUL_MEDIO)
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[fila].height = 22

    metodologia = [
        ("Reporte diario (RC08)", "Contiene la Maxima Mora consolidada por deudor, reportada cada dia a la SB."),
        ("Reporte mensual (RC02/RC04)", "Contiene los creditos individuales de cada deudor con sus dias de mora al cierre del mes anterior (enero 2024)."),
        ("Umbral de inconsistencia", "Si la diferencia entre la mora del RC08 y la mora maxima del RC02/RC04 supera 31 dias, se considera una inconsistencia."),
        ("Razon del umbral", "El RC08 es de febrero y el RC02/RC04 es de enero. Solo ha pasado un mes (~31 dias), por lo que la mora no deberia aumentar mas que eso."),
    ]
    for etiqueta, descripcion in metodologia:
        fila += 1
        celda(ws, fila, 1, etiqueta, bold=True, bg=AZUL_CLARO, wrap=True)
        celda(ws, fila, 2, descripcion, bg=GRIS_CLARO, wrap=True)
        ws.row_dimensions[fila].height = 40

    # Hojas
    fila += 2
    ws.merge_cells(f"A{fila}:B{fila}")
    c = ws[f"A{fila}"]
    c.value = "DESCRIPCION DE CADA HOJA"
    c.font = Font(name="Arial", size=11, bold=True, color=BLANCO)
    c.fill = PatternFill("solid", fgColor=AZUL_MEDIO)
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[fila].height = 22

    hojas = [
        ("Resumen Ejecutivo", "Vista consolidada del total de inconsistencias por cartera (Comercial, Consumo, Tarjeta, Hipotecaria). Incluye cantidad de casos, diferencia maxima y diferencia promedio."),
        ("Top 100 Casos Criticos", "Los 100 deudores con la mayor diferencia de mora entre el RC08 y el RC02/RC04. Las celdas en ROJO indican diferencias >= 300 dias; en NARANJA, >= 150 dias."),
        ("Top 25 por Cartera", "Los 25 casos mas criticos de cada cartera por separado. Util para analizar el comportamiento especifico de cada tipo de credito."),
        ("Casos por Fecha", "Cantidad de inconsistencias detectadas cada dia de febrero 2024, desglosadas por cartera."),
    ]
    for hoja, desc in hojas:
        fila += 1
        celda(ws, fila, 1, hoja, bold=True, bg=AMARILLO, wrap=True)
        celda(ws, fila, 2, desc, bg=GRIS_CLARO, wrap=True)
        ws.row_dimensions[fila].height = 45

    # Columnas
    fila += 2
    ws.merge_cells(f"A{fila}:B{fila}")
    c = ws[f"A{fila}"]
    c.value = "DESCRIPCION DE COLUMNAS (hojas de detalle)"
    c.font = Font(name="Arial", size=11, bold=True, color=BLANCO)
    c.fill = PatternFill("solid", fgColor=AZUL_MEDIO)
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[fila].height = 22

    columnas = [
        ("Fecha RC08", "Fecha del archivo diario RC08 en que se detecto la inconsistencia."),
        ("Identificacion Deudor", "Cedula o RNC del deudor (persona fisica o juridica)."),
        ("Cartera", "Tipo de credito: Comercial, Consumo, Tarjeta o Hipotecaria."),
        ("Mora RC08 (dias)", "Dias de mora reportados en el RC08 para ese deudor en esa fecha."),
        ("Mora Enero RC02/RC04 (dias)", "Maxima mora registrada en los creditos individuales del deudor en el corte de enero 2024."),
        ("Diferencia (dias)", "Valor absoluto de la resta entre Mora RC08 y Mora Enero. Si supera 31 dias, es una inconsistencia."),
    ]
    for col, desc in columnas:
        fila += 1
        celda(ws, fila, 1, col, bold=True, bg=VERDE, wrap=True)
        celda(ws, fila, 2, desc, bg=GRIS_CLARO, wrap=True)
        ws.row_dimensions[fila].height = 35

    # Carteras
    fila += 2
    ws.merge_cells(f"A{fila}:B{fila}")
    c = ws[f"A{fila}"]
    c.value = "TIPOS DE CARTERA"
    c.font = Font(name="Arial", size=11, bold=True, color=BLANCO)
    c.fill = PatternFill("solid", fgColor=AZUL_MEDIO)
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[fila].height = 22

    carteras = [
        ("Comercial", "Creditos empresariales. Fuente: RC02 (tipos MAYOR, MEDIANO, MENOR, MULTICREDITO). Se compara contra RC08.maximaMoraComercial."),
        ("Consumo", "Creditos de consumo personal. Fuente: RC04 (tipos CONSUMO, MULTICREDITO, MENOR). Se compara contra RC08.maximaMoraConsumo."),
        ("Tarjeta", "Tarjetas de credito (TDC). Fuente: RC04. Se compara contra RC08.maximaMoraTarjeta."),
        ("Hipotecaria", "Creditos hipotecarios. Fuente: RC02 (tipo HIPOTECARIO). Se compara contra RC08.maximaMoraHipotecaria."),
    ]
    for nombre, desc in carteras:
        fila += 1
        celda(ws, fila, 1, nombre, bold=True, bg=AZUL_CLARO, wrap=True)
        celda(ws, fila, 2, desc, bg=GRIS_CLARO, wrap=True)
        ws.row_dimensions[fila].height = 45

    return ws


def crear_hoja_explicacion_detalle(wb):
    if "Guia" in wb.sheetnames:
        del wb["Guia"]
    ws = wb.create_sheet("Guia", 0)
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 70

    ws.merge_cells("A1:B1")
    c = ws["A1"]
    c.value = "GUIA DE USO — Detalle Completo de Inconsistencias (IDD-20251114194324)"
    c.font = Font(name="Arial", size=13, bold=True, color=BLANCO)
    c.fill = PatternFill("solid", fgColor=AZUL_OSCURO)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 35

    fila = 3
    ws.merge_cells(f"A{fila}:B{fila}")
    c = ws[f"A{fila}"]
    c.value = "¿QUE ES ESTE ARCHIVO?"
    c.font = Font(name="Arial", size=11, bold=True, color=BLANCO)
    c.fill = PatternFill("solid", fgColor=AZUL_MEDIO)
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[fila].height = 22

    fila += 1
    ws.merge_cells(f"A{fila}:B{fila}")
    c = ws[f"A{fila}"]
    c.value = (
        "Este archivo contiene el registro completo (157,895 casos) de deudores con inconsistencias "
        "de mora superiores a 31 dias entre el RC08 diario (febrero 2024) y el RC02/RC04 mensual (enero 2024). "
        "Es el archivo tecnico de trabajo; para la presentacion ejecutiva use 'presentacion_v2.xlsx'."
    )
    c.font = Font(name="Arial", size=10)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[fila].height = 55

    fila += 2
    ws.merge_cells(f"A{fila}:B{fila}")
    c = ws[f"A{fila}"]
    c.value = "DESCRIPCION DE CADA HOJA"
    c.font = Font(name="Arial", size=11, bold=True, color=BLANCO)
    c.fill = PatternFill("solid", fgColor=AZUL_MEDIO)
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[fila].height = 22

    hojas = [
        ("Inconsistencias", "Todos los casos detectados (157,895 filas). Cada fila es un deudor en una fecha y cartera donde la diferencia de mora supera 31 dias."),
        ("Resumen", "Totales agrupados por cartera: cantidad de casos, diferencia maxima y diferencia promedio."),
    ]
    for hoja, desc in hojas:
        fila += 1
        celda(ws, fila, 1, hoja, bold=True, bg=AMARILLO, wrap=True)
        celda(ws, fila, 2, desc, bg=GRIS_CLARO, wrap=True)
        ws.row_dimensions[fila].height = 45

    fila += 2
    ws.merge_cells(f"A{fila}:B{fila}")
    c = ws[f"A{fila}"]
    c.value = "DESCRIPCION DE COLUMNAS (hoja Inconsistencias)"
    c.font = Font(name="Arial", size=11, bold=True, color=BLANCO)
    c.fill = PatternFill("solid", fgColor=AZUL_MEDIO)
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[fila].height = 22

    columnas = [
        ("Identificacion", "Cedula o RNC del deudor."),
        ("mora_rc08", "Dias de mora del deudor segun el RC08 en esa fecha."),
        ("mora_maxima_enero", "Maxima mora del deudor en sus creditos individuales (RC02/RC04) al cierre de enero 2024."),
        ("diferencia", "Diferencia absoluta entre mora_rc08 y mora_maxima_enero. Todos los registros aqui superan los 31 dias."),
        ("cartera", "Tipo de cartera: Comercial, Consumo, Tarjeta o Hipotecaria."),
        ("fecha_rc08", "Fecha del archivo RC08 diario analizado."),
    ]
    for col, desc in columnas:
        fila += 1
        celda(ws, fila, 1, col, bold=True, bg=VERDE, wrap=True)
        celda(ws, fila, 2, desc, bg=GRIS_CLARO, wrap=True)
        ws.row_dimensions[fila].height = 35

    return ws


# Aplicar a presentacion_v2.xlsx
wb1 = load_workbook(r"C:\RC08\presentacion_v2.xlsx")
crear_hoja_explicacion_presentacion(wb1)
wb1.save(r"C:\RC08\presentacion_v2.xlsx")
print("Guia agregada a presentacion_v2.xlsx")

# Aplicar a inconsistencias_mora_v2.xlsx
wb2 = load_workbook(r"C:\RC08\inconsistencias_mora_v2.xlsx")
crear_hoja_explicacion_detalle(wb2)
wb2.save(r"C:\RC08\inconsistencias_mora_v2.xlsx")
print("Guia agregada a inconsistencias_mora_v2.xlsx")

print("\nListo. Ambos archivos actualizados.")
