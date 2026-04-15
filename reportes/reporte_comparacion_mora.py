"""
Reporte: Comparacion Mora RC08 vs Referencia — Inconsistencias > umbral dias
=============================================================================
Compara los RC08 diarios del mes configurado contra la mora maxima del mes
anterior (RC02/RC04). Reporta casos donde mora RC08 supera la referencia
en mas de UMBRAL_DIAS dias (criterio SB: IDD-20251114194324).

Cubre todas las carteras: Comercial, Consumo, Hipotecaria, Tarjeta.

Uso directo : py reporte_comparacion_mora.py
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

thin  = Side(style="thin", color="BFBFBF")
borde = Border(left=thin, right=thin, top=thin, bottom=thin)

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


def normalizar_id(id_str):
    s = str(id_str).strip()
    return re.sub(r'^[A-Za-z]{1,3}(?=\d)', '', s)


def main(cfg):

    print(f"\n{'='*60}")
    print(f"COMPARACION MORA — {cfg.MES_ANALISIS.upper()} vs {cfg.MES_REFERENCIA.upper()}")
    print(f"Umbral: > {cfg.UMBRAL_DIAS} dias")
    print(f"{'='*60}")

    # ── Mora referencia via RC01/RC02 (Comercial, Consumo, Hipotecaria) ───────

    print(f"\nConstruyendo mora referencia ({cfg.MES_REFERENCIA})...")

    rc01_mora = pd.read_excel(cfg.ARCHIVO_RC01, usecols=["Identificacion", "CodigoCredito"])
    rc01_mora["Identificacion"] = rc01_mora["Identificacion"].astype(str).str.strip().apply(normalizar_id)
    rc01_mora["CodigoCredito"]  = rc01_mora["CodigoCredito"].astype(str).str.strip()

    rc02 = pd.read_excel(cfg.ARCHIVO_RC02, usecols=["Credito", "dias"])
    rc02["Credito"] = rc02["Credito"].astype(str).str.strip()
    rc02["dias"]    = pd.to_numeric(rc02["dias"], errors="coerce").fillna(0)

    joined_rc02 = rc01_mora.merge(rc02, left_on="CodigoCredito", right_on="Credito", how="inner")
    mora_rc02 = (
        joined_rc02.groupby("Identificacion", as_index=False)["dias"]
        .max().rename(columns={"dias": "mora_ref"})
    )
    print(f"  RC02: {len(mora_rc02):,} clientes (prestamos)")

    rc03_mora = pd.read_excel(cfg.ARCHIVO_RC03, usecols=["IDENTIFICACION", "CODIGO_CREDITO"])
    rc03_mora["IDENTIFICACION"] = rc03_mora["IDENTIFICACION"].astype(str).str.strip().apply(normalizar_id)
    rc03_mora["CODIGO_CREDITO"] = rc03_mora["CODIGO_CREDITO"].astype(str).str.strip()

    rc04 = pd.read_excel(cfg.ARCHIVO_RC04, usecols=["CODIGO_CREDITO", "DIAS_CALCULADO"])
    rc04["CODIGO_CREDITO"] = rc04["CODIGO_CREDITO"].astype(str).str.strip()
    rc04["DIAS_CALCULADO"] = pd.to_numeric(rc04["DIAS_CALCULADO"], errors="coerce").fillna(0)

    joined_rc04 = rc03_mora.merge(rc04, on="CODIGO_CREDITO", how="inner")
    mora_rc04 = (
        joined_rc04.groupby("IDENTIFICACION", as_index=False)["DIAS_CALCULADO"]
        .max()
        .rename(columns={"IDENTIFICACION": "Identificacion", "DIAS_CALCULADO": "mora_ref"})
    )
    print(f"  RC04: {len(mora_rc04):,} clientes (tarjeta)")

    REF_DF = {
        "Comercial":   mora_rc02,
        "Consumo":     mora_rc02,
        "Hipotecaria": mora_rc02,
        "Tarjeta":     mora_rc04,
    }

    # ── Catalogo de productos ─────────────────────────────────────────────────

    print(f"\nCargando catalogo de productos ({cfg.MES_REFERENCIA})...")

    rc01 = pd.read_excel(cfg.ARCHIVO_RC01, usecols=["Identificacion", "CodigoCredito", "TipodeCredito"])
    rc01["Identificacion"] = rc01["Identificacion"].astype(str).str.strip().apply(normalizar_id)
    rc01["CodigoCredito"]  = rc01["CodigoCredito"].astype(str).str.strip()
    rc01["TipodeCredito"]  = rc01["TipodeCredito"].astype(str).str.strip().str.upper()

    rc03 = pd.read_excel(cfg.ARCHIVO_RC03, usecols=["IDENTIFICACION", "CODIGO_CREDITO", "TIPO_OPERACION"])
    rc03 = rc03.rename(columns={"IDENTIFICACION": "Identificacion", "CODIGO_CREDITO": "CodigoCredito"})
    rc03["Identificacion"] = rc03["Identificacion"].astype(str).str.strip().apply(normalizar_id)
    rc03["CodigoCredito"]  = rc03["CodigoCredito"].astype(str).str.strip()
    rc03["TIPO_OPERACION"] = rc03["TIPO_OPERACION"].astype(str).str.strip().str.upper()

    tipo_tarjeta_map = (
        rc03[["CodigoCredito", "TIPO_OPERACION"]]
        .drop_duplicates(subset=["CodigoCredito"])
        .set_index("CodigoCredito")["TIPO_OPERACION"]
        .map({"E": "Tarjeta Comercial", "T": "Tarjeta Personal"})
    )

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
                cod.strip() for entrada in x
                for cod in str(entrada).split(",") if cod.strip()
            ))))
            .reset_index()
        )

    for df_prod, cartera in [
        (prod_comercial, "Comercial"), (prod_consumo, "Consumo"),
        (prod_hipotecaria, "Hipotecaria"), (prod_tarjeta, "Tarjeta"),
    ]:
        df_prod["_cartera"] = cartera

    catalogo = pd.concat(
        [prod_comercial, prod_consumo, prod_hipotecaria, prod_tarjeta],
        ignore_index=True
    )
    print(f"  Comercial: {len(prod_comercial):,} | Consumo: {len(prod_consumo):,} "
          f"| Hipotecaria: {len(prod_hipotecaria):,} | Tarjeta: {len(prod_tarjeta):,}")

    # ── Procesar RC08 diarios ─────────────────────────────────────────────────

    def extraer_fecha(ruta):
        return pd.to_datetime(Path(ruta).stem.split(" ")[1], format="%d.%m.%Y")

    archivos_rc08 = sorted(glob.glob(os.path.join(str(cfg.DIR_RC08), "RC08 *.xlsx")))
    print(f"\nProcesando {len(archivos_rc08)} archivos RC08 de {cfg.MES_ANALISIS}...")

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
                inconsistentes = merged[merged["diferencia"] > cfg.UMBRAL_DIAS].copy()
                dia_total += len(inconsistentes)
                resultados.append(inconsistentes)

            print(f"  {fecha.strftime('%d/%m/%Y')}: {dia_total} inconsistencias")

        except Exception as e:
            print(f"  ERROR en {ruta}: {e}")

    if not resultados:
        print(f"\nSin inconsistencias en {cfg.MES_ANALISIS}.")
        return

    df = pd.concat(resultados, ignore_index=True)

    # ── Agregar productos ─────────────────────────────────────────────────────

    df = df.merge(
        catalogo, left_on=["Identificacion", "cartera"],
        right_on=["Identificacion", "_cartera"], how="left"
    ).drop(columns=["_cartera"])
    df["Numeros de Producto"] = df["Numeros de Producto"].fillna("Sin registro en catalogo")

    # Expandir: una fila por producto
    df["Numeros de Producto"] = df["Numeros de Producto"].str.split(r",\s*")
    df = df.explode("Numeros de Producto").reset_index(drop=True)
    df["Numeros de Producto"] = df["Numeros de Producto"].str.strip()

    df["Tipo Tarjeta"] = df.apply(
        lambda row: tipo_tarjeta_map.get(row["Numeros de Producto"], "")
        if row["cartera"] == "Tarjeta" else "",
        axis=1
    )

    # ── Renombrar y columnas fijas ────────────────────────────────────────────

    df = df.rename(columns={
        "Identificacion_orig": "Identificacion Deudor",
        "mora_rc08":           "Mora RC08 (dias)",
        "mora_ref":            "Mora Max (dias)",
        "diferencia":          "Diferencia (dias)",
        "cartera":             "Cartera",
        "fecha_rc08":          "Fecha RC08",
    })

    df["Fuente Referencia"] = df["Cartera"].map({
        "Comercial":   f"RC02 {cfg.MES_REFERENCIA}",
        "Consumo":     f"RC02 {cfg.MES_REFERENCIA}",
        "Hipotecaria": f"RC02 {cfg.MES_REFERENCIA}",
        "Tarjeta":     f"RC04 {cfg.MES_REFERENCIA}",
    })
    df["Fuente Producto"] = f"RC01/RC03 {cfg.MES_REFERENCIA}"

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
    df = df.sort_values(["Cartera", "Diferencia (dias)"], ascending=[True, False])
    df["Fecha RC08"] = pd.to_datetime(df["Fecha RC08"]).dt.strftime("%d/%m/%Y")

    # ── Resumen ───────────────────────────────────────────────────────────────

    resumen = (
        df.drop_duplicates(subset=["Identificacion Deudor", "Cartera", "Fecha RC08"])
        .groupby("Cartera")
        .agg(Casos=("Identificacion Deudor", "count"),
             Dif_Max=("Diferencia (dias)", "max"),
             Dif_Prom=("Diferencia (dias)", "mean"))
        .reset_index()
        .sort_values("Dif_Max", ascending=False)
    )
    resumen["Dif_Prom"] = resumen["Dif_Prom"].round(1)
    total_row = pd.DataFrame([{
        "Cartera": "TOTAL", "Casos": resumen["Casos"].sum(),
        "Dif_Max": resumen["Dif_Max"].max(),
        "Dif_Prom": round(resumen["Dif_Prom"].mean(), 1),
    }])
    resumen_con_total = pd.concat([resumen, total_row], ignore_index=True)

    print(f"\n  TOTAL INCONSISTENCIAS: {len(df):,} filas")
    print(f"\n{resumen_con_total.to_string(index=False)}")

    # ── Guardar ───────────────────────────────────────────────────────────────

    cfg.DIR_RESULTADOS.mkdir(parents=True, exist_ok=True)
    salida_detalle = cfg.DIR_RESULTADOS / f"inconsistencias_mora_{cfg.SLUG}.xlsx"
    salida_pres    = cfg.DIR_RESULTADOS / f"presentacion_{cfg.SLUG}.xlsx"

    with pd.ExcelWriter(salida_detalle, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Inconsistencias", index=False)
        resumen_con_total.to_excel(writer, sheet_name="Resumen", index=False)

    # ── Presentacion ──────────────────────────────────────────────────────────

    top100      = df.sort_values("Diferencia (dias)", ascending=False).head(100).copy()
    top_cartera = (
        df.sort_values("Diferencia (dias)", ascending=False)
        .groupby("Cartera").head(25)
        .sort_values(["Cartera", "Diferencia (dias)"], ascending=[True, False])
    )
    por_fecha = (
        df.groupby(["Fecha RC08", "Cartera"])
        .agg(Cantidad=("Identificacion Deudor", "count"),
             Dif_Max=("Diferencia (dias)", "max"))
        .reset_index()
        .sort_values(["Fecha RC08", "Cartera"])
    )
    resumen_pres = resumen_con_total.copy()
    resumen_pres.columns = ["Cartera", "Cantidad de Casos",
                            "Diferencia Maxima (dias)", "Diferencia Promedio (dias)"]

    with pd.ExcelWriter(salida_pres, engine="openpyxl") as writer:
        resumen_pres.to_excel(writer, sheet_name="Resumen Ejecutivo", index=False)
        top100.to_excel(writer, sheet_name="Top 100 Casos Criticos", index=False)
        top_cartera.to_excel(writer, sheet_name="Top 25 por Cartera", index=False)
        por_fecha.to_excel(writer, sheet_name="Casos por Fecha", index=False)

    # ── Formato ───────────────────────────────────────────────────────────────

    def fmt(ws, anchos):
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

    def colorear_dif(ws, col_dif=4):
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

    ANCHOS_DET = [20, 16, 16, 16, 12, 14, 22, 38, 24, 18]

    wb_pres = load_workbook(salida_pres)

    ws_r = wb_pres["Resumen Ejecutivo"]
    fmt(ws_r, [18, 20, 24, 24])
    for c in ws_r[ws_r.max_row]:
        c.font = Font(bold=True, color=BLANC, name="Arial", size=10)
        c.fill = PatternFill("solid", fgColor=AZUL)

    for sn in ["Top 100 Casos Criticos", "Top 25 por Cartera"]:
        fmt(wb_pres[sn], ANCHOS_DET)
        colorear_dif(wb_pres[sn], col_dif=4)

    fmt(wb_pres["Casos por Fecha"], [14, 16, 16, 16])

    # Guia
    ws_g = wb_pres.create_sheet("Guia", 0)
    ws_g.column_dimensions["A"].width = 30
    ws_g.column_dimensions["B"].width = 72
    ws_g.merge_cells("A1:B1")
    c = ws_g["A1"]
    c.value = (f"INCONSISTENCIAS MORA RC08 {cfg.MES_ANALISIS.upper()} "
               f"vs REFERENCIA {cfg.MES_REFERENCIA.upper()} | IDD-20251114194324")
    c.font  = Font(name="Arial", size=12, bold=True, color=BLANC)
    c.fill  = PatternFill("solid", fgColor=AZUL)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws_g.row_dimensions[1].height = 35

    def fila_g(fila, etq, desc):
        c1 = ws_g.cell(row=fila, column=1, value=etq)
        c1.font = Font(name="Arial", size=10, bold=True)
        c1.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c1.border = borde; c1.fill = PatternFill("solid", fgColor=AZULC)
        ws_g.row_dimensions[fila].height = 32
        c2 = ws_g.cell(row=fila, column=2, value=desc)
        c2.font = Font(name="Arial", size=10)
        c2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c2.border = borde; c2.fill = PatternFill("solid", fgColor=GRIS)

    def sec_g(fila, titulo):
        ws_g.merge_cells(f"A{fila}:B{fila}")
        c = ws_g.cell(row=fila, column=1, value=titulo)
        c.font = Font(name="Arial", size=11, bold=True, color=BLANC)
        c.fill = PatternFill("solid", fgColor=AZUL2)
        c.alignment = Alignment(horizontal="left", vertical="center")
        ws_g.row_dimensions[fila].height = 22

    f = 3
    sec_g(f, "CRITERIO"); f += 1
    fila_g(f, "Comercial / Consumo / Hipotecaria", f"MAX(dias) por cliente en RC02 {cfg.MES_REFERENCIA}"); f += 1
    fila_g(f, "Tarjeta", f"MAX(DIAS_CALCULADO) por cliente en RC04 {cfg.MES_REFERENCIA}"); f += 1
    fila_g(f, "Umbral", f"Diferencia > {cfg.UMBRAL_DIAS} dias (positiva, no valor absoluto)"); f += 1
    sec_g(f, "HOJAS"); f += 1
    fila_g(f, "Resumen Ejecutivo",     "Totales por cartera."); f += 1
    fila_g(f, "Top 100 Casos Criticos","Los 100 casos con mayor diferencia. ROJO >= 300 dias, NARANJA >= 150 dias."); f += 1
    fila_g(f, "Top 25 por Cartera",    "Los 25 peores casos de cada cartera."); f += 1
    fila_g(f, "Casos por Fecha",       f"Cantidad de inconsistencias por dia de {cfg.MES_ANALISIS}."); f += 1

    wb_pres.save(salida_pres)

    print(f"\n  Detalle guardado:     {salida_detalle}")
    print(f"  Presentacion guardada: {salida_pres}")


if __name__ == "__main__":
    import configuracion as cfg
    main(cfg)
