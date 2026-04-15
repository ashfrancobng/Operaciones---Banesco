"""
Reporte: Consolidado Tarjeta — todos los casos sin filtro de umbral
===================================================================
Genera todos los clientes con maximaMoraTarjeta > 0 en los RC08 diarios
del mes configurado. Sin filtro de dias — muestra TODOS los casos para
que Abraham identifique la mayor morosidad y determine los casos reales.

Uso directo : py reporte_consolidado_tarjeta.py
Uso desde   : generar_todo.py  (llama a main(cfg))
"""

import sys
import re
import glob
import os
import pandas as pd
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Permite correr standalone: busca configuracion.py en la carpeta padre
_ROOT = Path(__file__).resolve().parent.parent
if str(_ROOT) not in sys.path:
    sys.path.insert(0, str(_ROOT))


# ── Estilos ───────────────────────────────────────────────────────────────────

AZUL  = "1F4E79"
AZUL2 = "2E75B6"
AZULC = "D6E4F0"
BLANC = "FFFFFF"
GRIS  = "F2F2F2"
ROJO  = "C00000"
NARA  = "FF6600"
AMAR  = "FFD966"

thin  = Side(style="thin", color="BFBFBF")
borde = Border(left=thin, right=thin, top=thin, bottom=thin)

TIPOS_TARJETA = {'E', 'T'}


def normalizar_id(id_str):
    s = str(id_str).strip()
    return re.sub(r'^[A-Za-z]{1,3}(?=\d)', '', s)


def main(cfg):

    print(f"\n{'='*60}")
    print(f"CONSOLIDADO TARJETA — {cfg.MES_ANALISIS.upper()}")
    print(f"Referencia: {cfg.MES_REFERENCIA}")
    print(f"{'='*60}")

    # ── Mora referencia Tarjeta — RC03 join RC04 ──────────────────────────────

    print(f"\nConstruyendo mora referencia Tarjeta ({cfg.MES_REFERENCIA})...")

    rc03_ref = pd.read_excel(cfg.ARCHIVO_RC03, usecols=["IDENTIFICACION", "CODIGO_CREDITO"])
    rc03_ref["IDENTIFICACION"] = rc03_ref["IDENTIFICACION"].astype(str).str.strip().apply(normalizar_id)
    rc03_ref["CODIGO_CREDITO"] = rc03_ref["CODIGO_CREDITO"].astype(str).str.strip()

    rc04 = pd.read_excel(cfg.ARCHIVO_RC04, usecols=["CODIGO_CREDITO", "DIAS_CALCULADO"])
    rc04["CODIGO_CREDITO"] = rc04["CODIGO_CREDITO"].astype(str).str.strip()
    rc04["DIAS_CALCULADO"] = pd.to_numeric(rc04["DIAS_CALCULADO"], errors="coerce").fillna(0)

    joined_rc04 = rc03_ref.merge(rc04, on="CODIGO_CREDITO", how="inner")
    mora_ref_tarjeta = (
        joined_rc04.groupby("IDENTIFICACION", as_index=False)["DIAS_CALCULADO"]
        .max()
        .rename(columns={"IDENTIFICACION": "Identificacion", "DIAS_CALCULADO": "mora_ref"})
    )
    print(f"  RC04: {len(mora_ref_tarjeta):,} clientes con mora referencia")

    # ── Catalogo de productos Tarjeta — RC01 (E/T) + RC03 ────────────────────

    print(f"\nCargando catalogo de productos Tarjeta ({cfg.MES_REFERENCIA})...")

    rc01 = pd.read_excel(cfg.ARCHIVO_RC01, usecols=["Identificacion", "CodigoCredito", "TipodeCredito"])
    rc01["Identificacion"] = rc01["Identificacion"].astype(str).str.strip().apply(normalizar_id)
    rc01["CodigoCredito"]  = rc01["CodigoCredito"].astype(str).str.strip()
    rc01["TipodeCredito"]  = rc01["TipodeCredito"].astype(str).str.strip().str.upper()

    rc03_cat = pd.read_excel(cfg.ARCHIVO_RC03, usecols=["IDENTIFICACION", "CODIGO_CREDITO", "TIPO_OPERACION"])
    rc03_cat = rc03_cat.rename(columns={"IDENTIFICACION": "Identificacion", "CODIGO_CREDITO": "CodigoCredito"})
    rc03_cat["Identificacion"] = rc03_cat["Identificacion"].astype(str).str.strip().apply(normalizar_id)
    rc03_cat["CodigoCredito"]  = rc03_cat["CodigoCredito"].astype(str).str.strip()
    rc03_cat["TIPO_OPERACION"] = rc03_cat["TIPO_OPERACION"].astype(str).str.strip().str.upper()

    tipo_tarjeta_map = (
        rc03_cat[["CodigoCredito", "TIPO_OPERACION"]]
        .drop_duplicates(subset=["CodigoCredito"])
        .set_index("CodigoCredito")["TIPO_OPERACION"]
        .map({"E": "Tarjeta Comercial", "T": "Tarjeta Personal"})
    )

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

    # ── Procesar RC08 diarios ─────────────────────────────────────────────────

    def extraer_fecha(ruta):
        return pd.to_datetime(Path(ruta).stem.split(" ")[1], format="%d.%m.%Y")

    archivos_rc08 = sorted(glob.glob(os.path.join(str(cfg.DIR_RC08), "RC08 *.xlsx")))
    print(f"\nProcesando {len(archivos_rc08)} archivos RC08 de {cfg.MES_ANALISIS}...")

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
            sub = sub[sub["maximaMoraTarjeta"] > 0].copy()
            sub["Identificacion"] = sub["identificacionDeudor"].apply(normalizar_id)
            sub["fecha_rc08"]     = fecha

            print(f"  {fecha.strftime('%d/%m/%Y')}: {len(sub):,} clientes con mora Tarjeta > 0")
            filas.append(sub)

        except Exception as e:
            print(f"  ERROR en {ruta}: {e}")

    if not filas:
        print(f"\nNo se encontraron clientes con mora Tarjeta > 0 en {cfg.MES_ANALISIS}.")
        return

    df = pd.concat(filas, ignore_index=True)
    print(f"\n  Total filas (cliente x dia): {len(df):,}")

    # ── Mora referencia y productos ───────────────────────────────────────────

    df = df.merge(mora_ref_tarjeta, on="Identificacion", how="left")
    df["mora_ref"]   = df["mora_ref"].fillna(0)
    df["diferencia"] = df["maximaMoraTarjeta"] - df["mora_ref"]

    df = df.merge(catalogo_tarjeta, on="Identificacion", how="left")
    df["Numeros de Producto"] = df["Numeros de Producto"].fillna("Sin registro en catalogo")

    # Expandir: una fila por producto
    df["Numeros de Producto"] = df["Numeros de Producto"].str.split(r",\s*")
    df = df.explode("Numeros de Producto").reset_index(drop=True)
    df["Numeros de Producto"] = df["Numeros de Producto"].str.strip()

    df["Tipo Tarjeta"] = df["Numeros de Producto"].apply(
        lambda cod: tipo_tarjeta_map.get(cod, "") if cod != "Sin registro en catalogo" else ""
    )
    print(f"  Filas tras expandir productos: {len(df):,}")

    # ── Renombrar y agregar columnas fijas ────────────────────────────────────

    df = df.rename(columns={
        "identificacionDeudor": "Identificacion Deudor",
        "maximaMoraTarjeta":    "Mora RC08 (dias)",
        "mora_ref":             "Mora Max (dias)",
        "diferencia":           "Diferencia (dias)",
        "fecha_rc08":           "Fecha RC08",
    })

    df["Cartera"]           = "Tarjeta"
    df["Fuente Referencia"] = f"RC04 {cfg.MES_REFERENCIA}"
    df["Fuente Producto"]   = f"RC01/RC03 {cfg.MES_REFERENCIA}"

    COLUMNAS = [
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
    ]
    df = df[COLUMNAS]
    df["Fecha RC08"] = pd.to_datetime(df["Fecha RC08"]).dt.strftime("%d/%m/%Y")
    df = df.sort_values(["Mora RC08 (dias)", "Identificacion Deudor"], ascending=[False, True])

    # ── Hoja Mayor Mora por Cliente ───────────────────────────────────────────

    max_mora = (
        df.groupby("Identificacion Deudor", as_index=False)["Mora RC08 (dias)"]
        .max().rename(columns={"Mora RC08 (dias)": "_max"})
    )
    df_top = df.merge(max_mora, on="Identificacion Deudor")
    df_top = df_top[df_top["Mora RC08 (dias)"] == df_top["_max"]].drop(columns=["_max"])

    top_clientes = (
        df_top
        .drop_duplicates(subset=["Identificacion Deudor", "Numeros de Producto"])
        .sort_values(["Mora RC08 (dias)", "Identificacion Deudor"], ascending=[False, True])
        [COLUMNAS]
        .reset_index(drop=True)
    )

    # ── Resumen por fecha ─────────────────────────────────────────────────────

    base_resumen = df.drop_duplicates(subset=["Identificacion Deudor", "Fecha RC08"])
    por_fecha = (
        base_resumen.groupby("Fecha RC08", as_index=False)
        .agg(
            Clientes      =("Identificacion Deudor", "count"),
            Mora_Max      =("Mora RC08 (dias)", "max"),
            Mora_Prom     =("Mora RC08 (dias)", "mean"),
            Casos_Mayor_31=("Diferencia (dias)", lambda x: (x > cfg.UMBRAL_DIAS).sum()),
        )
        .rename(columns={
            "Clientes":       "Clientes con mora > 0",
            "Mora_Max":       "Mora Maxima (dias)",
            "Mora_Prom":      "Mora Promedio (dias)",
            "Casos_Mayor_31": f"Casos con Dif > {cfg.UMBRAL_DIAS} dias",
        })
    )
    por_fecha["Mora Promedio (dias)"] = por_fecha["Mora Promedio (dias)"].round(1)

    total_row = pd.DataFrame([{
        "Fecha RC08":                         f"TOTAL {cfg.MES_ANALISIS.upper()}",
        "Clientes con mora > 0":              por_fecha["Clientes con mora > 0"].sum(),
        "Mora Maxima (dias)":                 por_fecha["Mora Maxima (dias)"].max(),
        "Mora Promedio (dias)":               round(por_fecha["Mora Promedio (dias)"].mean(), 1),
        f"Casos con Dif > {cfg.UMBRAL_DIAS} dias": por_fecha[f"Casos con Dif > {cfg.UMBRAL_DIAS} dias"].sum(),
    }])
    por_fecha = pd.concat([por_fecha, total_row], ignore_index=True)

    print(f"\n  Clientes unicos:            {df['Identificacion Deudor'].nunique():,}")
    print(f"  Mora maxima observada:      {df['Mora RC08 (dias)'].max():.0f} dias")
    print(f"  Casos con diferencia > {cfg.UMBRAL_DIAS}d: {(df['Diferencia (dias)'] > cfg.UMBRAL_DIAS).sum():,}")

    # ── Guardar ───────────────────────────────────────────────────────────────

    cfg.DIR_RESULTADOS.mkdir(parents=True, exist_ok=True)
    salida = cfg.DIR_RESULTADOS / f"consolidado_tarjeta_{cfg.SLUG}.xlsx"

    with pd.ExcelWriter(salida, engine="openpyxl") as writer:
        top_clientes.to_excel(writer, sheet_name="Mayor Mora por Cliente", index=False)
        df.to_excel(writer, sheet_name="Todos los Casos", index=False)
        por_fecha.to_excel(writer, sheet_name="Resumen por Fecha", index=False)

    # ── Formato ───────────────────────────────────────────────────────────────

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

    def colorear(ws, col_mora=2, col_dif=4):
        for row in ws.iter_rows(min_row=2):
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
            cd = row[col_dif - 1]
            try:
                d = float(cd.value)
                if d > cfg.UMBRAL_DIAS:
                    cd.fill = PatternFill("solid", fgColor="FCE4D6")
                    cd.font = Font(bold=True, color="C00000", name="Arial", size=9)
            except (TypeError, ValueError):
                pass

    # Columnas: Identificacion, Mora RC08, Mora Max, Diferencia, Cartera,
    #           Fecha RC08, Fuente Ref, Numeros Producto, Fuente Producto, Tipo Tarjeta
    ANCHOS = [20, 16, 16, 16, 12, 14, 22, 38, 24, 18]

    wb = load_workbook(salida)
    encabezado(wb["Mayor Mora por Cliente"], ANCHOS)
    colorear(wb["Mayor Mora por Cliente"], col_mora=2, col_dif=4)
    encabezado(wb["Todos los Casos"], ANCHOS)
    colorear(wb["Todos los Casos"], col_mora=2, col_dif=4)

    ws3 = wb["Resumen por Fecha"]
    encabezado(ws3, [18, 22, 20, 22, 26])
    ultima = ws3.max_row
    for c in ws3[ultima]:
        c.font = Font(bold=True, color=BLANC, name="Arial", size=10)
        c.fill = PatternFill("solid", fgColor=AZUL)

    # Hoja Leyenda
    ws_g = wb.create_sheet("Leyenda", 0)
    ws_g.column_dimensions["A"].width = 28
    ws_g.column_dimensions["B"].width = 60

    ws_g.merge_cells("A1:B1")
    c = ws_g["A1"]
    c.value = f"CONSOLIDADO TARJETA {cfg.MES_ANALISIS.upper()} | Referencia: {cfg.MES_REFERENCIA} | IDD-20251114194324"
    c.font  = Font(name="Arial", size=12, bold=True, color=BLANC)
    c.fill  = PatternFill("solid", fgColor=AZUL)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws_g.row_dimensions[1].height = 36

    def seccion_g(fila, titulo):
        ws_g.merge_cells(f"A{fila}:B{fila}")
        c = ws_g.cell(row=fila, column=1, value=titulo)
        c.font = Font(name="Arial", size=11, bold=True, color=BLANC)
        c.fill = PatternFill("solid", fgColor=AZUL2)
        c.alignment = Alignment(horizontal="left", vertical="center")
        ws_g.row_dimensions[fila].height = 22

    def fila_g(fila, etq, desc, bg_etq=None):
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
        c2.fill = PatternFill("solid", fgColor=GRIS)

    f = 3
    seccion_g(f, "FUENTES"); f += 1
    fila_g(f, "RC08 Analizados",   f"{cfg.MES_ANALISIS} — {len(archivos_rc08)} archivos diarios"); f += 1
    fila_g(f, "Mora Referencia",   f"MAX(DIAS_CALCULADO) por cliente: RC03 x RC04 {cfg.MES_REFERENCIA}"); f += 1
    fila_g(f, "Numeros Producto",  f"RC01 (E/T) + RC03 {cfg.MES_REFERENCIA}"); f += 1
    seccion_g(f, "HOJAS"); f += 1
    fila_g(f, "Mayor Mora por Cliente", "Un registro por cliente x producto — la mayor mora de todo el mes. Para revision de Abraham."); f += 1
    fila_g(f, "Todos los Casos",        "Un registro por cliente x dia x producto. Cada aparicion con mora > 0."); f += 1
    fila_g(f, "Resumen por Fecha",      "Clientes con mora, mora maxima y promedio por cada dia del mes."); f += 1
    seccion_g(f, "COLORES — MORA RC08"); f += 1
    fila_g(f, "Rojo  (>= 360 dias)",     "Mora critica",          bg_etq=ROJO); f += 1
    fila_g(f, "Naranja  (180-359 dias)", "Mora alta",             bg_etq=NARA); f += 1
    fila_g(f, "Amarillo  (90-179 dias)", "Mora significativa",    bg_etq=AMAR); f += 1
    seccion_g(f, "COLORES — DIFERENCIA"); f += 1
    fila_g(f, f"Rojo claro  (> {cfg.UMBRAL_DIAS} dias)", f"Inconsistencia segun criterio SB (IDD-20251114194324)", bg_etq="FCE4D6"); f += 1

    wb.save(salida)
    print(f"\n  Guardado: {salida}")


if __name__ == "__main__":
    import configuracion as cfg
    main(cfg)
