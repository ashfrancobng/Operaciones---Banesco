"""
Diagnostico: deudores con 'Sin registro en catalogo' en v4
Busca esos deudores en RC01, RC02, RC03, RC04 y consolidado enero 2024
"""

import pandas as pd
import traceback
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

_BASE = Path(__file__).parent
_LOG = _BASE / "diag_output.txt"

def log(msg=""):
    with open(_LOG, "a", encoding="utf-8") as f:
        f.write(str(msg) + "\n")

# Limpiar log anterior
_LOG.write_text("", encoding="utf-8")

try:
    # ── Archivos fuente ──────────────────────────────────────────────────────
    SALIDA_V4    = _BASE / "resultados" / "inconsistencias_mora_v4.xlsx"
    ARCHIVO_RC01 = _BASE / "datos" / "RC01 FEBRERO 2024.xlsx"
    ARCHIVO_RC02 = _BASE / "datos" / "RC02 FEBRERO  2024.xlsx"
    ARCHIVO_RC03 = _BASE / "datos" / "RC03 FEBRERO 2024.xlsx"
    ARCHIVO_RC04 = _BASE / "datos" / "RC04 FEBRERO 2024.xlsx"
    ARCHIVO_ENERO = _BASE / "datos" / "RC02 Y RC04 ENERO 2024 - CONSOLIDADO.xlsx"
    SALIDA       = _BASE / "resultados" / "diagnostico_sin_registro.xlsx"

    # ── Cargar inconsistencias v4 ────────────────────────────────────────────
    log("Cargando inconsistencias_mora_v4.xlsx...")
    df_v4 = pd.read_excel(SALIDA_V4, sheet_name="Inconsistencias")
    df_v4.columns = df_v4.columns.str.strip()
    log(f"  Columnas v4: {list(df_v4.columns)}")

    sin_reg = df_v4[df_v4["Numeros de Producto"] == "Sin registro en catalogo"].copy()
    sin_reg["Identificacion Deudor"] = sin_reg["Identificacion Deudor"].astype(str).str.strip()

    ids_unicos = set(sin_reg["Identificacion Deudor"].unique())
    log(f"  Total filas sin registro: {len(sin_reg):,}")
    log(f"  Deudores unicos sin registro: {len(ids_unicos):,}")
    log("  Por cartera:")
    log(sin_reg.groupby("Cartera").size().to_string())

    # ── Cargar catalogos ─────────────────────────────────────────────────────
    log("\nCargando catalogos...")

    rc01 = pd.read_excel(ARCHIVO_RC01, usecols=["Identificacion", "CodigoCredito", "TipodeCredito"])
    rc01["Identificacion"] = rc01["Identificacion"].astype(str).str.strip()
    rc01["CodigoCredito"]  = rc01["CodigoCredito"].astype(str).str.strip()
    rc01["TipodeCredito"]  = rc01["TipodeCredito"].astype(str).str.strip().str.upper()
    log(f"  RC01: {len(rc01):,} registros")

    log("  Cargando RC02...")
    rc02 = pd.read_excel(ARCHIVO_RC02, header=0)
    rc02.columns = rc02.columns.str.strip()
    log(f"  RC02 columnas: {list(rc02.columns)}")
    id_col_rc02 = next((c for c in rc02.columns if "identif" in c.lower()), None)
    if id_col_rc02:
        rc02[id_col_rc02] = rc02[id_col_rc02].astype(str).str.strip()
    log(f"  RC02: {len(rc02):,} registros, col id = {id_col_rc02}")

    log("  Cargando RC03...")
    rc03 = pd.read_excel(ARCHIVO_RC03, usecols=["IDENTIFICACION", "CODIGO_CREDITO"])
    rc03["IDENTIFICACION"] = rc03["IDENTIFICACION"].astype(str).str.strip()
    rc03["CODIGO_CREDITO"]  = rc03["CODIGO_CREDITO"].astype(str).str.strip()
    log(f"  RC03: {len(rc03):,} registros")

    log("  Cargando RC04...")
    rc04 = pd.read_excel(ARCHIVO_RC04, header=0)
    rc04.columns = rc04.columns.str.strip()
    log(f"  RC04 columnas: {list(rc04.columns)}")
    id_col_rc04 = next((c for c in rc04.columns if "identif" in c.lower()), None)
    if id_col_rc04:
        rc04[id_col_rc04] = rc04[id_col_rc04].astype(str).str.strip()
    log(f"  RC04: {len(rc04):,} registros, col id = {id_col_rc04}")

    log("  Cargando consolidado enero 2024...")
    enero = pd.read_excel(ARCHIVO_ENERO, header=0)
    enero.columns = enero.columns.str.strip()
    log(f"  Enero columnas: {list(enero.columns)}")
    id_col_enero = next((c for c in enero.columns if "identif" in c.lower()), None)
    if id_col_enero:
        enero[id_col_enero] = enero[id_col_enero].astype(str).str.strip()
    log(f"  Enero: {len(enero):,} registros, col id = {id_col_enero}")

    # ── Busqueda en cada catalogo ────────────────────────────────────────────
    log("\nBuscando deudores en cada catalogo...")

    resultados_busqueda = []

    for id_deudor in sorted(ids_unicos):
        carteras_incons = sorted(sin_reg[sin_reg["Identificacion Deudor"] == id_deudor]["Cartera"].unique())

        # RC01
        rc01_rows = rc01[rc01["Identificacion"] == id_deudor]
        tipos_rc01 = ", ".join(sorted(rc01_rows["TipodeCredito"].unique())) if len(rc01_rows) > 0 else ""
        codigos_rc01 = ", ".join(sorted(rc01_rows["CodigoCredito"].unique())) if len(rc01_rows) > 0 else ""

        # RC03
        rc03_rows = rc03[rc03["IDENTIFICACION"] == id_deudor]
        codigos_rc03 = ", ".join(sorted(rc03_rows["CODIGO_CREDITO"].unique())) if len(rc03_rows) > 0 else ""

        # RC02
        en_rc02 = False
        codigos_rc02 = ""
        if id_col_rc02:
            rc02_rows = rc02[rc02[id_col_rc02] == id_deudor]
            en_rc02 = len(rc02_rows) > 0
            cod_col = next((c for c in rc02_rows.columns if "codigo" in c.lower() or "credito" in c.lower()), None)
            if cod_col and en_rc02:
                codigos_rc02 = ", ".join(sorted(rc02_rows[cod_col].astype(str).unique()))

        # RC04
        en_rc04 = False
        codigos_rc04 = ""
        if id_col_rc04:
            rc04_rows = rc04[rc04[id_col_rc04] == id_deudor]
            en_rc04 = len(rc04_rows) > 0
            cod_col = next((c for c in rc04_rows.columns if "codigo" in c.lower() or "credito" in c.lower()), None)
            if cod_col and en_rc04:
                codigos_rc04 = ", ".join(sorted(rc04_rows[cod_col].astype(str).unique()))

        # Enero consolidado
        en_enero = False
        archivo_enero_val = ""
        if id_col_enero:
            enero_rows = enero[enero[id_col_enero] == id_deudor]
            en_enero = len(enero_rows) > 0
            if en_enero and "ARCHIVO" in enero_rows.columns:
                archivo_enero_val = ", ".join(sorted(enero_rows["ARCHIVO"].astype(str).unique()))

        # Diagnostico
        en_rc01_flag = len(rc01_rows) > 0
        en_rc03_flag = len(rc03_rows) > 0
        diagnostico = []
        if en_rc01_flag:
            diagnostico.append(f"RC01 (TipoCredito: {tipos_rc01})")
        if en_rc03_flag:
            diagnostico.append("RC03")
        if en_rc02:
            diagnostico.append("RC02 feb")
        if en_rc04:
            diagnostico.append("RC04 feb")
        if en_enero:
            diagnostico.append(f"Enero consolidado ({archivo_enero_val})")
        if not diagnostico:
            diagnostico.append("NO encontrado en ningun catalogo")

        resultados_busqueda.append({
            "Identificacion Deudor": id_deudor,
            "Cartera(s) con Inconsistencia": ", ".join(carteras_incons),
            "En RC01 Feb": "SI" if en_rc01_flag else "NO",
            "Tipos RC01": tipos_rc01,
            "Codigos RC01": codigos_rc01,
            "En RC03 Feb": "SI" if en_rc03_flag else "NO",
            "Codigos RC03": codigos_rc03,
            "En RC02 Feb": "SI" if en_rc02 else "NO",
            "Codigos RC02 Feb": codigos_rc02,
            "En RC04 Feb": "SI" if en_rc04 else "NO",
            "Codigos RC04 Feb": codigos_rc04,
            "En Enero Consolidado": "SI" if en_enero else "NO",
            "Archivo Enero": archivo_enero_val,
            "Encontrado En": " | ".join(diagnostico),
        })

    df_resultado = pd.DataFrame(resultados_busqueda)

    # ── Resumen ──────────────────────────────────────────────────────────────
    log("=" * 60)
    log("DIAGNOSTICO DEUDORES SIN REGISTRO EN CATALOGO")
    log("=" * 60)
    log(f"Total deudores unicos analizados: {len(df_resultado):,}")
    log("\nDesglose por donde fueron encontrados:")
    for col in ["En RC01 Feb", "En RC03 Feb", "En RC02 Feb", "En RC04 Feb", "En Enero Consolidado"]:
        si = (df_resultado[col] == "SI").sum()
        log(f"  {col}: {si} ({si/len(df_resultado)*100:.1f}%)")

    no_encontrados = df_resultado[df_resultado["Encontrado En"] == "NO encontrado en ningun catalogo"]
    log(f"\nNo encontrados en NINGUN catalogo: {len(no_encontrados)}")
    if len(no_encontrados) > 0:
        log("  IDs: " + ", ".join(no_encontrados["Identificacion Deudor"].tolist()[:20]))

    # ── Guardar ──────────────────────────────────────────────────────────────
    log(f"\nGuardando en {SALIDA}...")

    with pd.ExcelWriter(SALIDA, engine="openpyxl") as writer:
        df_resultado.to_excel(writer, sheet_name="Busqueda por Deudor", index=False)

        resumen_data = {
            "Descripcion": [
                "Total filas sin registro en v4",
                "Deudores unicos sin registro",
                "Encontrados en RC01 (Feb 2024)",
                "Encontrados en RC03 (Feb 2024)",
                "Encontrados en RC02 (Feb 2024)",
                "Encontrados en RC04 (Feb 2024)",
                "Encontrados en Enero Consolidado",
                "NO encontrados en ningun catalogo",
            ],
            "Cantidad": [
                len(sin_reg),
                len(df_resultado),
                (df_resultado["En RC01 Feb"] == "SI").sum(),
                (df_resultado["En RC03 Feb"] == "SI").sum(),
                (df_resultado["En RC02 Feb"] == "SI").sum(),
                (df_resultado["En RC04 Feb"] == "SI").sum(),
                (df_resultado["En Enero Consolidado"] == "SI").sum(),
                len(no_encontrados),
            ],
        }
        pd.DataFrame(resumen_data).to_excel(writer, sheet_name="Resumen", index=False)

        if len(no_encontrados) > 0:
            no_encontrados.to_excel(writer, sheet_name="No encontrados en ninguno", index=False)

    # ── Formato ──────────────────────────────────────────────────────────────
    wb = load_workbook(SALIDA)
    AZUL = "1F4E79"; BLANC = "FFFFFF"; GRIS = "F2F2F2"; VERDE = "70AD47"; ROJO_C = "C00000"
    thin = Side(style="thin", color="BFBFBF")
    borde = Border(left=thin, right=thin, top=thin, bottom=thin)

    def fmt_hoja(ws, anchos):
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

    ws_b = wb["Busqueda por Deudor"]
    fmt_hoja(ws_b, [18, 24, 12, 22, 35, 12, 35, 14, 35, 14, 35, 20, 15, 45])
    si_no_cols = [3, 6, 8, 10, 12]
    for row in ws_b.iter_rows(min_row=2):
        for idx in si_no_cols:
            c = row[idx - 1]
            if c.value == "SI":
                c.fill = PatternFill("solid", fgColor=VERDE)
                c.font = Font(bold=True, color=BLANC, name="Arial", size=9)
            elif c.value == "NO":
                c.fill = PatternFill("solid", fgColor=ROJO_C)
                c.font = Font(bold=True, color=BLANC, name="Arial", size=9)

    fmt_hoja(wb["Resumen"], [45, 12])

    if "No encontrados en ninguno" in wb.sheetnames:
        fmt_hoja(wb["No encontrados en ninguno"], [18, 24, 12, 22, 35, 12, 35, 14, 35, 14, 35, 20, 15, 45])

    wb.save(SALIDA)
    log(f"\nListo: {SALIDA}")

except Exception as e:
    log(f"\nERROR: {e}")
    log(traceback.format_exc())
