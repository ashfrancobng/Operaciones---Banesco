"""
Reporte: Consolidado Completo — todas las carteras, sin filtro de umbral
=========================================================================
Genera todos los clientes con mora > 0 en los RC08 diarios del mes
configurado, para las 4 carteras: Comercial, Consumo, Hipotecaria, Tarjeta.

Sin filtro de dias — muestra TODOS los casos para que Abraham identifique
la mayor morosidad real por cliente y cartera.

Referencias:
  Comercial / Consumo / Hipotecaria  →  MAX(dias) en RC02 via RC01
  Tarjeta                            →  MAX(DIAS_CALCULADO) en RC04 via RC03

Uso directo : py reporte_consolidado_completo.py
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
BLANC = "FFFFFF"
GRIS  = "F2F2F2"
ROJO  = "C00000"
NARA  = "FF6600"
AMAR  = "FFD966"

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

FUENTE_REF = {
    "Comercial":   "RC02",
    "Consumo":     "RC02",
    "Hipotecaria": "RC02",
    "Tarjeta":     "RC04",
}

FUENTE_PROD = {
    "Comercial":   "RC01",
    "Consumo":     "RC01",
    "Hipotecaria": "RC01",
    "Tarjeta":     "RC01/RC03",
}


def normalizar_id(id_str):
    s = str(id_str).strip()
    return re.sub(r'^[A-Za-z]{1,3}(?=\d)', '', s)


def main(cfg):

    print(f"\n{'='*60}")
    print(f"CONSOLIDADO COMPLETO — {cfg.MES_ANALISIS.upper()}")
    print(f"Referencia: {cfg.MES_REFERENCIA} | Todas las carteras | Sin filtro")
    print(f"{'='*60}")

    # ── Mora referencia Prestamos — RC01 join RC02 ────────────────────────────

    print(f"\nConstruyendo mora referencia ({cfg.MES_REFERENCIA})...")

    rc01_mora = pd.read_excel(cfg.ARCHIVO_RC01, usecols=["Identificacion", "CodigoCredito"])
    rc01_mora["Identificacion"] = rc01_mora["Identificacion"].astype(str).str.strip().apply(normalizar_id)
    rc01_mora["CodigoCredito"]  = rc01_mora["CodigoCredito"].astype(str).str.strip()

    rc02 = pd.read_excel(cfg.ARCHIVO_RC02, usecols=["Credito", "dias"])
    rc02["Credito"] = rc02["Credito"].astype(str).str.strip()
    rc02["dias"]    = pd.to_numeric(rc02["dias"], errors="coerce").fillna(0)

    mora_rc02 = (
        rc01_mora.merge(rc02, left_on="CodigoCredito", right_on="Credito", how="inner")
        .groupby("Identificacion", as_index=False)["dias"]
        .max()
        .rename(columns={"dias": "mora_ref"})
    )
    print(f"  RC02 (prestamos): {len(mora_rc02):,} clientes")

    rc03_mora = pd.read_excel(cfg.ARCHIVO_RC03, usecols=["IDENTIFICACION", "CODIGO_CREDITO"])
    rc03_mora["IDENTIFICACION"] = rc03_mora["IDENTIFICACION"].astype(str).str.strip().apply(normalizar_id)
    rc03_mora["CODIGO_CREDITO"] = rc03_mora["CODIGO_CREDITO"].astype(str).str.strip()

    rc04 = pd.read_excel(cfg.ARCHIVO_RC04, usecols=["CODIGO_CREDITO", "DIAS_CALCULADO"])
    rc04["CODIGO_CREDITO"] = rc04["CODIGO_CREDITO"].astype(str).str.strip()
    rc04["DIAS_CALCULADO"] = pd.to_numeric(rc04["DIAS_CALCULADO"], errors="coerce").fillna(0)

    mora_rc04 = (
        rc03_mora.merge(rc04, on="CODIGO_CREDITO", how="inner")
        .groupby("IDENTIFICACION", as_index=False)["DIAS_CALCULADO"]
        .max()
        .rename(columns={"IDENTIFICACION": "Identificacion", "DIAS_CALCULADO": "mora_ref"})
    )
    print(f"  RC04 (tarjeta):   {len(mora_rc04):,} clientes")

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

    def agrupar_productos(df_cat, col_id="Identificacion", col_cod="CodigoCredito"):
        if df_cat.empty:
            return pd.DataFrame(columns=["Identificacion", "Numeros de Producto"])
        return (
            df_cat.groupby(col_id)[col_cod]
            .apply(lambda x: ", ".join(sorted(set(str(v) for v in x.dropna()))))
            .reset_index()
            .rename(columns={col_id: "Identificacion", col_cod: "Numeros de Producto"})
        )

    prod_com  = agrupar_productos(rc01[rc01["TipodeCredito"].isin(TIPOS_COMERCIAL)])
    prod_con  = agrupar_productos(rc01[rc01["TipodeCredito"].isin(TIPOS_CONSUMO)])
    prod_hip  = agrupar_productos(rc01[rc01["TipodeCredito"].isin(TIPOS_HIPOTECARIA)])

    prod_tar_rc01 = agrupar_productos(rc01[rc01["TipodeCredito"].isin(TIPOS_TARJETA)])
    prod_tar_rc03 = agrupar_productos(rc03)
    prod_tar = pd.concat([prod_tar_rc01, prod_tar_rc03], ignore_index=True)
    if not prod_tar.empty:
        prod_tar = (
            prod_tar.groupby("Identificacion")["Numeros de Producto"]
            .apply(lambda x: ", ".join(sorted(set(
                cod.strip() for entrada in x
                for cod in str(entrada).split(",") if cod.strip()
            ))))
            .reset_index()
        )

    for df_p, cartera in [(prod_com,"Comercial"),(prod_con,"Consumo"),
                          (prod_hip,"Hipotecaria"),(prod_tar,"Tarjeta")]:
        df_p["_cartera"] = cartera

    catalogo = pd.concat([prod_com, prod_con, prod_hip, prod_tar], ignore_index=True)
    print(f"  Comercial: {len(prod_com):,} | Consumo: {len(prod_con):,} "
          f"| Hipotecaria: {len(prod_hip):,} | Tarjeta: {len(prod_tar):,}")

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

            dia_total = 0
            for col_rc08, cartera in CARTERA_MAP.items():
                if col_rc08 not in rc08.columns:
                    continue

                sub = rc08[["identificacionDeudor", col_rc08]].copy()
                sub.columns = ["Identificacion_orig", "mora_rc08"]
                sub["mora_rc08"]      = pd.to_numeric(sub["mora_rc08"], errors="coerce").fillna(0)
                sub                   = sub[sub["mora_rc08"] > 0].copy()
                sub["Identificacion"] = sub["Identificacion_orig"].apply(normalizar_id)
                sub["cartera"]        = cartera
                sub["fecha_rc08"]     = fecha

                merged = sub.merge(REF_DF[cartera], on="Identificacion", how="left")
                merged["mora_ref"]   = merged["mora_ref"].fillna(0)
                merged["diferencia"] = merged["mora_rc08"] - merged["mora_ref"]

                dia_total += len(merged)
                filas.append(merged)

            print(f"  {fecha.strftime('%d/%m/%Y')}: {dia_total:,} filas (mora > 0)")

        except Exception as e:
            print(f"  ERROR en {ruta}: {e}")

    if not filas:
        print(f"\nNo se encontraron datos en {cfg.MES_ANALISIS}.")
        return

    df = pd.concat(filas, ignore_index=True)
    print(f"\n  Total filas (cliente x cartera x dia): {len(df):,}")

    # ── Agregar productos ─────────────────────────────────────────────────────

    df = df.merge(
        catalogo,
        left_on=["Identificacion", "cartera"],
        right_on=["Identificacion", "_cartera"],
        how="left"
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
    print(f"  Filas tras expandir productos: {len(df):,}")

    # ── Renombrar y columnas fijas ────────────────────────────────────────────

    df = df.rename(columns={
        "Identificacion_orig": "Identificacion Deudor",
        "mora_rc08":           "Mora RC08 (dias)",
        "mora_ref":            "Mora Max (dias)",
        "diferencia":          "Diferencia (dias)",
        "cartera":             "Cartera",
        "fecha_rc08":          "Fecha RC08",
    })

    df["Fuente Referencia"] = df["Cartera"].map(
        {k: f"{v} {cfg.MES_REFERENCIA}" for k, v in FUENTE_REF.items()}
    )
    df["Fuente Producto"] = df["Cartera"].map(
        {k: f"{v} {cfg.MES_REFERENCIA}" for k, v in FUENTE_PROD.items()}
    )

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
    df = df.sort_values(["Cartera", "Mora RC08 (dias)", "Identificacion Deudor"],
                        ascending=[True, False, True])

    # ── Mayor mora por cliente (una fila por cliente x cartera x producto) ────

    max_mora = (
        df.groupby(["Identificacion Deudor", "Cartera"], as_index=False)["Mora RC08 (dias)"]
        .max().rename(columns={"Mora RC08 (dias)": "_max"})
    )
    df_top = df.merge(max_mora, on=["Identificacion Deudor", "Cartera"])
    df_top = df_top[df_top["Mora RC08 (dias)"] == df_top["_max"]].drop(columns=["_max"])

    top_clientes = (
        df_top
        .drop_duplicates(subset=["Identificacion Deudor", "Cartera", "Numeros de Producto"])
        .sort_values(["Cartera", "Mora RC08 (dias)"], ascending=[True, False])
        [COLUMNAS]
        .reset_index(drop=True)
    )

    # ── Resumen por cartera ───────────────────────────────────────────────────

    base_resumen = df.drop_duplicates(subset=["Identificacion Deudor", "Cartera", "Fecha RC08"])
    resumen = (
        base_resumen.groupby("Cartera", as_index=False)
        .agg(
            Clientes     =("Identificacion Deudor", "nunique"),
            Mora_Max     =("Mora RC08 (dias)", "max"),
            Mora_Prom    =("Mora RC08 (dias)", "mean"),
            Casos_Dif_31 =("Diferencia (dias)", lambda x: (x > cfg.UMBRAL_DIAS).sum()),
        )
        .rename(columns={
            "Clientes":     "Clientes unicos",
            "Mora_Max":     "Mora Maxima (dias)",
            "Mora_Prom":    "Mora Promedio (dias)",
            "Casos_Dif_31": f"Casos Dif > {cfg.UMBRAL_DIAS} dias",
        })
        .sort_values("Mora Maxima (dias)", ascending=False)
    )
    resumen["Mora Promedio (dias)"] = resumen["Mora Promedio (dias)"].round(1)

    total = pd.DataFrame([{
        "Cartera":                          "TOTAL",
        "Clientes unicos":                  base_resumen["Identificacion Deudor"].nunique(),
        "Mora Maxima (dias)":               resumen["Mora Maxima (dias)"].max(),
        "Mora Promedio (dias)":             round(resumen["Mora Promedio (dias)"].mean(), 1),
        f"Casos Dif > {cfg.UMBRAL_DIAS} dias": resumen[f"Casos Dif > {cfg.UMBRAL_DIAS} dias"].sum(),
    }])
    resumen = pd.concat([resumen, total], ignore_index=True)

    print(f"\n{resumen.to_string(index=False)}")

    # ── Guardar ───────────────────────────────────────────────────────────────

    cfg.DIR_RESULTADOS.mkdir(parents=True, exist_ok=True)
    salida = cfg.DIR_RESULTADOS / f"consolidado_completo_{cfg.SLUG}.xlsx"

    with pd.ExcelWriter(salida, engine="openpyxl") as writer:
        top_clientes.to_excel(writer, sheet_name="Mayor Mora por Cliente", index=False)
        df.to_excel(writer, sheet_name="Todos los Casos", index=False)
        resumen.to_excel(writer, sheet_name="Resumen por Cartera", index=False)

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

    ANCHOS = [20, 16, 16, 16, 14, 14, 22, 38, 22, 18]

    wb = load_workbook(salida)
    encabezado(wb["Mayor Mora por Cliente"], ANCHOS)
    colorear(wb["Mayor Mora por Cliente"])
    encabezado(wb["Todos los Casos"], ANCHOS)
    colorear(wb["Todos los Casos"])

    ws_res = wb["Resumen por Cartera"]
    encabezado(ws_res, [16, 18, 20, 20, 24])
    ultima = ws_res.max_row
    for c in ws_res[ultima]:
        c.font = Font(bold=True, color=BLANC, name="Arial", size=10)
        c.fill = PatternFill("solid", fgColor=AZUL)

    # Leyenda
    ws_g = wb.create_sheet("Leyenda", 0)
    ws_g.column_dimensions["A"].width = 28
    ws_g.column_dimensions["B"].width = 60

    ws_g.merge_cells("A1:B1")
    c = ws_g["A1"]
    c.value = f"CONSOLIDADO COMPLETO {cfg.MES_ANALISIS.upper()} | Ref: {cfg.MES_REFERENCIA} | IDD-20251114194324"
    c.font  = Font(name="Arial", size=12, bold=True, color=BLANC)
    c.fill  = PatternFill("solid", fgColor=AZUL)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws_g.row_dimensions[1].height = 36

    def sec(fila, titulo):
        ws_g.merge_cells(f"A{fila}:B{fila}")
        c = ws_g.cell(row=fila, column=1, value=titulo)
        c.font = Font(name="Arial", size=11, bold=True, color=BLANC)
        c.fill = PatternFill("solid", fgColor=AZUL2)
        c.alignment = Alignment(horizontal="left", vertical="center")
        ws_g.row_dimensions[fila].height = 22

    def fil(fila, etq, desc, bg=None):
        c1 = ws_g.cell(row=fila, column=1, value=etq)
        c1.font = Font(name="Arial", size=10, bold=bool(bg))
        c1.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c1.border = borde
        ws_g.row_dimensions[fila].height = 30
        if bg: c1.fill = PatternFill("solid", fgColor=bg)
        c2 = ws_g.cell(row=fila, column=2, value=desc)
        c2.font = Font(name="Arial", size=10)
        c2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c2.border = borde
        c2.fill = PatternFill("solid", fgColor=GRIS)

    f = 3
    sec(f, "FUENTES"); f += 1
    fil(f, "RC08 analizados",  f"{cfg.MES_ANALISIS} — {len(archivos_rc08)} archivos diarios | Carpeta: {cfg.DIR_RC08}"); f += 1
    fil(f, "Ref. Prestamos",   f"MAX(dias) por cliente: RC01 x RC02 {cfg.MES_REFERENCIA}"); f += 1
    fil(f, "Ref. Tarjeta",     f"MAX(DIAS_CALCULADO) por cliente: RC03 x RC04 {cfg.MES_REFERENCIA}"); f += 1
    fil(f, "Productos",        f"RC01 (C/D/M/R/O/H/A/E/T) + RC03 {cfg.MES_REFERENCIA}"); f += 1
    sec(f, "HOJAS"); f += 1
    fil(f, "Mayor Mora por Cliente", "Un registro por cliente x cartera x producto — la mayor mora del mes. Para revision de Abraham."); f += 1
    fil(f, "Todos los Casos",        "Un registro por cliente x cartera x dia x producto. Cada aparicion con mora > 0."); f += 1
    fil(f, "Resumen por Cartera",    "Clientes unicos, mora maxima/promedio y casos > 31 dias por cartera."); f += 1
    sec(f, "COLORES — MORA RC08"); f += 1
    fil(f, "Rojo  (>= 360 dias)",     "Mora critica",       bg=ROJO); f += 1
    fil(f, "Naranja  (180-359 dias)", "Mora alta",          bg=NARA); f += 1
    fil(f, "Amarillo  (90-179 dias)", "Mora significativa", bg=AMAR); f += 1
    sec(f, "COLORES — DIFERENCIA"); f += 1
    fil(f, f"Rojo claro  (> {cfg.UMBRAL_DIAS} dias)", "Supera umbral SB — inconsistencia IDD-20251114194324", bg="FCE4D6"); f += 1

    wb.save(salida)
    print(f"\n  Guardado: {salida}")


if __name__ == "__main__":
    import configuracion as cfg
    main(cfg)
