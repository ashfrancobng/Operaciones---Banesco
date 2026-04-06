"""
Reconciliacion RC08 vs RC02/RC04
Superintendencia de Bancos - IDD-20251114194324

Logica:
  RC01.CodigoCredito = RC02.Credito  -> MAX(dias) por Identificacion
  RC03.CODIGO_CREDITO = RC04.CODIGO_CREDITO -> MAX(DIAS_CALCULADO) por IDENTIFICACION
  Comparar contra RC08.maximaMora* por identificacionDeudor
  Alerta si diferencia > 31 dias
"""

import pandas as pd
import glob
import os
from pathlib import Path

DIRECTORIO = r"C:\RC08"
UMBRAL_DIAS = 31

# ── Utilidades ──────────────────────────────────────────────────────────────

def leer_excel(ruta, **kwargs):
    return pd.read_excel(ruta, header=0, **kwargs)

def extraer_fecha_rc08(nombre_archivo):
    """Extrae la fecha del nombre 'RC08 DD.MM.YYYY.xlsx' -> pd.Timestamp"""
    nombre = Path(nombre_archivo).stem  # "RC08 01.02.2024"
    partes = nombre.split(" ")[1]       # "01.02.2024"
    return pd.to_datetime(partes, format="%d.%m.%Y")

# ── Cargar catálogos mensuales ───────────────────────────────────────────────

def cargar_catalogo_rc01(ruta):
    """RC01: Identificacion <-> CodigoCredito (comercial/hipotecario)"""
    df = leer_excel(ruta, usecols=["Identificacion", "CodigoCredito", "TipodeCredito"])
    df["CodigoCredito"] = df["CodigoCredito"].astype(str).str.strip()
    df["Identificacion"] = df["Identificacion"].astype(str).str.strip()
    return df[["Identificacion", "CodigoCredito", "TipodeCredito"]].drop_duplicates()

def cargar_catalogo_rc03(ruta):
    """RC03: IDENTIFICACION <-> CODIGO_CREDITO (consumo/tarjetas)"""
    df = leer_excel(ruta, usecols=["IDENTIFICACION", "CODIGO_CREDITO"])
    df["CODIGO_CREDITO"] = df["CODIGO_CREDITO"].astype(str).str.strip()
    df["IDENTIFICACION"] = df["IDENTIFICACION"].astype(str).str.strip()
    return df[["IDENTIFICACION", "CODIGO_CREDITO"]].drop_duplicates()

def cargar_mora_rc02(ruta):
    """RC02: MAX(dias) por Credito"""
    df = leer_excel(ruta, usecols=["Credito", "dias"])
    df["Credito"] = df["Credito"].astype(str).str.strip()
    df["dias"] = pd.to_numeric(df["dias"], errors="coerce").fillna(0)
    return df.groupby("Credito", as_index=False)["dias"].max().rename(
        columns={"dias": "max_dias_rc02"}
    )

def cargar_mora_rc04(ruta):
    """RC04: MAX(DIAS_CALCULADO) por CODIGO_CREDITO"""
    df = leer_excel(ruta, usecols=["CODIGO_CREDITO", "DIAS_CALCULADO"])
    df["CODIGO_CREDITO"] = df["CODIGO_CREDITO"].astype(str).str.strip()
    df["DIAS_CALCULADO"] = pd.to_numeric(df["DIAS_CALCULADO"], errors="coerce").fillna(0)
    return df.groupby("CODIGO_CREDITO", as_index=False)["DIAS_CALCULADO"].max().rename(
        columns={"DIAS_CALCULADO": "max_dias_rc04"}
    )

# ── Construir mora mensual por deudor ────────────────────────────────────────

def mora_mensual_por_deudor(rc01, rc02, rc03, rc04):
    """
    Retorna DataFrame con:
      identificacion | max_mora_comercial | max_mora_hipotecaria | max_mora_consumo | max_mora_tarjeta
    """
    # Comercial / Hipotecaria via RC01+RC02
    rc01_02 = rc01.merge(rc02, left_on="CodigoCredito", right_on="Credito", how="left")
    rc01_02["max_dias_rc02"] = rc01_02["max_dias_rc02"].fillna(0)

    # TipodeCredito: asumir H=Hipotecario, resto=Comercial (ajustar segun diccionario SB)
    comercial = (
        rc01_02[rc01_02["TipodeCredito"] != "H"]
        .groupby("Identificacion", as_index=False)["max_dias_rc02"]
        .max()
        .rename(columns={"max_dias_rc02": "max_mora_comercial_mensual"})
    )
    hipotecaria = (
        rc01_02[rc01_02["TipodeCredito"] == "H"]
        .groupby("Identificacion", as_index=False)["max_dias_rc02"]
        .max()
        .rename(columns={"max_dias_rc02": "max_mora_hipotecaria_mensual"})
    )

    # Consumo / Tarjeta via RC03+RC04
    rc03_04 = rc03.merge(rc04, on="CODIGO_CREDITO", how="left")
    rc03_04["max_dias_rc04"] = rc03_04["max_dias_rc04"].fillna(0)

    # Sin diccionario de carteras en RC03, agrupamos todo como consumo/tarjeta juntos
    consumo_tarjeta = (
        rc03_04.groupby("IDENTIFICACION", as_index=False)["max_dias_rc04"]
        .max()
        .rename(columns={"IDENTIFICACION": "Identificacion", "max_dias_rc04": "max_mora_consumo_tarjeta_mensual"})
    )

    # Unir todo
    result = (
        comercial
        .merge(hipotecaria, on="Identificacion", how="outer")
        .merge(consumo_tarjeta, on="Identificacion", how="outer")
        .fillna(0)
    )
    return result

# ── Comparar RC08 con mora mensual ───────────────────────────────────────────

def comparar_rc08_con_mensual(ruta_rc08, mora_mensual):
    fecha = extraer_fecha_rc08(ruta_rc08)
    rc08 = leer_excel(ruta_rc08)
    rc08.columns = rc08.columns.str.strip()
    rc08["identificacionDeudor"] = rc08["identificacionDeudor"].astype(str).str.strip()

    mora_cols = {
        "maximaMoraComercial":   "max_mora_comercial_mensual",
        "maximaMoraConsumo":     "max_mora_consumo_tarjeta_mensual",
        "maximaMoraTarjeta":     "max_mora_consumo_tarjeta_mensual",
        "maximaMoraHipotecaria": "max_mora_hipotecaria_mensual",
    }

    df = rc08.merge(
        mora_mensual,
        left_on="identificacionDeudor",
        right_on="Identificacion",
        how="left"
    )

    filas = []
    for col_rc08, col_mensual in mora_cols.items():
        if col_rc08 not in df.columns:
            continue
        cartera = col_rc08.replace("maximaMora", "")
        subdf = df[["identificacionDeudor", col_rc08, col_mensual]].copy()
        subdf.columns = ["identificacion", "mora_rc08", "mora_mensual"]
        subdf["mora_rc08"] = pd.to_numeric(subdf["mora_rc08"], errors="coerce").fillna(0)
        subdf["mora_mensual"] = pd.to_numeric(subdf["mora_mensual"], errors="coerce").fillna(0)
        subdf["diferencia"] = (subdf["mora_rc08"] - subdf["mora_mensual"]).abs()
        subdf["cartera"] = cartera
        subdf["fecha_rc08"] = fecha
        filas.append(subdf[subdf["diferencia"] > UMBRAL_DIAS])

    return pd.concat(filas, ignore_index=True) if filas else pd.DataFrame()

# ── Main ─────────────────────────────────────────────────────────────────────

def main():
    # Buscar archivos mensuales disponibles
    archivos_rc01 = sorted(glob.glob(os.path.join(DIRECTORIO, "RC01 *.xlsx")))
    archivos_rc02 = sorted(glob.glob(os.path.join(DIRECTORIO, "RC02 *.xlsx")))
    archivos_rc03 = sorted(glob.glob(os.path.join(DIRECTORIO, "RC03 *.xlsx")))
    archivos_rc04 = sorted(glob.glob(os.path.join(DIRECTORIO, "RC04 *.xlsx")))
    archivos_rc08 = sorted(glob.glob(os.path.join(DIRECTORIO, "RC08 *.xlsx")))

    print(f"RC01 encontrados: {len(archivos_rc01)}")
    print(f"RC02 encontrados: {len(archivos_rc02)}")
    print(f"RC03 encontrados: {len(archivos_rc03)}")
    print(f"RC04 encontrados: {len(archivos_rc04)}")
    print(f"RC08 encontrados: {len(archivos_rc08)}")

    if not (archivos_rc01 and archivos_rc02 and archivos_rc03 and archivos_rc04):
        print("\nERROR: Faltan archivos mensuales (RC01/RC02/RC03/RC04).")
        return

    # Por ahora: usar el primer set mensual disponible para todos los RC08
    # (ajustar cuando haya multiples cortes mensuales)
    print(f"\nCargando catalogos mensuales...")
    rc01 = cargar_catalogo_rc01(archivos_rc01[0])
    rc02 = cargar_mora_rc02(archivos_rc02[0])
    rc03 = cargar_catalogo_rc03(archivos_rc03[0])
    rc04 = cargar_mora_rc04(archivos_rc04[0])

    print(f"  RC01: {len(rc01):,} registros credito-deudor")
    print(f"  RC02: {len(rc02):,} creditos unicos con mora")
    print(f"  RC03: {len(rc03):,} registros credito-deudor")
    print(f"  RC04: {len(rc04):,} creditos unicos con mora")

    print(f"\nCalculando mora maxima mensual por deudor...")
    mora_mensual = mora_mensual_por_deudor(rc01, rc02, rc03, rc04)
    print(f"  Deudores con mora mensual calculada: {len(mora_mensual):,}")

    print(f"\nComparando {len(archivos_rc08)} archivos RC08...")
    resultados = []
    for ruta in archivos_rc08:
        try:
            df_incon = comparar_rc08_con_mensual(ruta, mora_mensual)
            resultados.append(df_incon)
            n = len(df_incon)
            fecha = extraer_fecha_rc08(ruta)
            if n > 0:
                print(f"  {fecha.strftime('%d/%m/%Y')}: {n} inconsistencias (diferencia > {UMBRAL_DIAS} dias)")
        except Exception as e:
            print(f"  ERROR en {ruta}: {e}")

    if not resultados:
        print("Sin inconsistencias encontradas.")
        return

    df_final = pd.concat(resultados, ignore_index=True)
    df_final = df_final.sort_values(["fecha_rc08", "diferencia"], ascending=[True, False])

    # Guardar resultados
    salida = os.path.join(DIRECTORIO, "inconsistencias_mora.xlsx")
    with pd.ExcelWriter(salida, engine="openpyxl") as writer:
        df_final.to_excel(writer, sheet_name="Inconsistencias", index=False)

        # Resumen por fecha y cartera
        resumen = (
            df_final.groupby(["fecha_rc08", "cartera"])
            .agg(
                cantidad_inconsistencias=("identificacion", "count"),
                diferencia_max=("diferencia", "max"),
                diferencia_promedio=("diferencia", "mean"),
            )
            .reset_index()
        )
        resumen.to_excel(writer, sheet_name="Resumen", index=False)

    print(f"\n{'='*50}")
    print(f"TOTAL INCONSISTENCIAS: {len(df_final):,}")
    print(f"Resultado guardado en: {salida}")
    print(f"{'='*50}")
    print("\nResumen por cartera:")
    print(df_final.groupby("cartera")["diferencia"].describe().round(1).to_string())

if __name__ == "__main__":
    main()
