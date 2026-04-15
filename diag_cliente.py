"""
Diagnostico puntual: por que 001-0192299-5 aparece 'Sin registro en catalogo'
en el analisis de Marzo 2024.
"""

import pandas as pd
from pathlib import Path

ID = "001-0192299-5"
BASE = Path(r"C:\RC08\MARZO 2024")
OUT  = Path(r"C:\RC08\resultados\diag_cliente.txt")
OUT.parent.mkdir(exist_ok=True)

TIPOS_COMERCIAL   = {'C', 'D', 'M', 'R'}
TIPOS_CONSUMO     = {'O'}
TIPOS_HIPOTECARIA = {'H', 'A'}
TIPOS_TARJETA     = {'E', 'T'}

lines = []
def log(msg=""):
    print(msg)
    lines.append(str(msg))

log(f"ID buscado: {ID}")
log("=" * 60)

# ── RC01 Feb ──────────────────────────────────────────────────
log("\n[RC01 FEBRERO 2024]")
rc01 = pd.read_excel(BASE / "RC01 FEBRERO 2024 (1).xlsx",
                     usecols=["Identificacion", "CodigoCredito", "TipodeCredito"])
rc01["Identificacion"] = rc01["Identificacion"].astype(str).str.strip()
rc01["TipodeCredito"]  = rc01["TipodeCredito"].astype(str).str.strip().str.upper()
rc01["CodigoCredito"]  = rc01["CodigoCredito"].astype(str).str.strip()

rows_rc01 = rc01[rc01["Identificacion"] == ID]
if rows_rc01.empty:
    log("  NO encontrado en RC01.")
    log("  -> Esto explica 'Sin registro' para Comercial, Consumo e Hipotecaria.")
else:
    log(f"  Encontrado: {len(rows_rc01)} registro(s)")
    log(rows_rc01.to_string(index=False))
    for tipo, etiqueta in [
        (TIPOS_COMERCIAL, "Comercial"),
        (TIPOS_CONSUMO, "Consumo"),
        (TIPOS_HIPOTECARIA, "Hipotecaria"),
        (TIPOS_TARJETA, "Tarjeta (via RC01)"),
    ]:
        sub = rows_rc01[rows_rc01["TipodeCredito"].isin(tipo)]
        if not sub.empty:
            log(f"  -> Clasificaria en cartera: {etiqueta} ({sub['TipodeCredito'].unique().tolist()})")
        else:
            tipos_presentes = rows_rc01["TipodeCredito"].unique().tolist()
            log(f"  -> NO tiene TipodeCredito para {etiqueta} (tiene: {tipos_presentes})")

# ── RC03 Feb ──────────────────────────────────────────────────
log("\n[RC03 FEBRERO 2024]")
rc03 = pd.read_excel(BASE / "RC03 FEBRERO 2024 (1).xlsx",
                     usecols=["IDENTIFICACION", "CODIGO_CREDITO"])
rc03["IDENTIFICACION"] = rc03["IDENTIFICACION"].astype(str).str.strip()
rc03["CODIGO_CREDITO"] = rc03["CODIGO_CREDITO"].astype(str).str.strip()

rows_rc03 = rc03[rc03["IDENTIFICACION"] == ID]
if rows_rc03.empty:
    log("  NO encontrado en RC03.")
    log("  -> Sin productos de Tarjeta via RC03 tampoco.")
else:
    log(f"  Encontrado: {len(rows_rc03)} registro(s)")
    log(rows_rc03.to_string(index=False))
    log("  -> Tiene productos de Tarjeta via RC03.")

# ── RC02 Feb (mora referencia) ────────────────────────────────
log("\n[RC02 FEBRERO 2024 — mora referencia]")
rc01_mora = pd.read_excel(BASE / "RC01 FEBRERO 2024 (1).xlsx",
                          usecols=["Identificacion", "CodigoCredito"])
rc01_mora["Identificacion"] = rc01_mora["Identificacion"].astype(str).str.strip()
rc01_mora["CodigoCredito"]  = rc01_mora["CodigoCredito"].astype(str).str.strip()
creditos_cliente = rc01_mora[rc01_mora["Identificacion"] == ID]["CodigoCredito"].tolist()

if creditos_cliente:
    rc02 = pd.read_excel(BASE / "RC02 FEBRERO  2024 (1).xlsx",
                         usecols=["Credito", "dias"])
    rc02["Credito"] = rc02["Credito"].astype(str).str.strip()
    rc02["dias"]    = pd.to_numeric(rc02["dias"], errors="coerce").fillna(0)
    mora_rows = rc02[rc02["Credito"].isin(creditos_cliente)]
    if mora_rows.empty:
        log(f"  Creditos en RC01: {creditos_cliente}")
        log("  Ninguno encontrado en RC02 -> mora_ref = 0")
    else:
        log(f"  Creditos en RC01: {creditos_cliente}")
        log(f"  En RC02 ({len(mora_rows)} filas), mora max = {mora_rows['dias'].max()}")
else:
    log("  Sin creditos en RC01 -> no hay mora_ref en RC02.")

# ── Verificar en RC08 Marzo ───────────────────────────────────
log("\n[RC08 MARZO 2024 — presencia del cliente]")
import glob, os
CARTERA_MAP = {
    "maximaMoraComercial":   "Comercial",
    "maximaMoraConsumo":     "Consumo",
    "maximaMoraHipotecaria": "Hipotecaria",
    "maximaMoraTarjeta":     "Tarjeta",
}
apariciones = []
for ruta in sorted(glob.glob(os.path.join(str(BASE), "RC08 *.xlsx"))):
    rc08 = pd.read_excel(ruta, header=0)
    rc08.columns = rc08.columns.str.strip()
    rc08["identificacionDeudor"] = rc08["identificacionDeudor"].astype(str).str.strip()
    fila = rc08[rc08["identificacionDeudor"] == ID]
    if not fila.empty:
        fecha = Path(ruta).stem.split(" ")[1]
        for col, cartera in CARTERA_MAP.items():
            if col in fila.columns:
                val = fila[col].values[0]
                if pd.notna(val) and float(val) > 0:
                    apariciones.append(f"  {fecha}  {cartera:15s}  mora={val}")

if apariciones:
    log(f"  Aparece en {len(apariciones)} registros:")
    for a in apariciones:
        log(a)
else:
    log("  NO aparece en ningun RC08 de Marzo 2024 con mora > 0.")

# ── Guardar ───────────────────────────────────────────────────
log("\n" + "=" * 60)
log("CONCLUSION:")
if rows_rc01.empty and rows_rc03.empty:
    log("  El cliente NO aparece en RC01 ni RC03 de Febrero 2024.")
    log("  Por eso no tiene productos asignados en ningun cartera -> 'Sin registro en catalogo'.")
elif rows_rc01.empty and not rows_rc03.empty:
    log("  Solo aparece en RC03 (Tarjeta). Para Comercial/Consumo/Hipotecaria -> Sin registro.")
else:
    tipos = rows_rc01["TipodeCredito"].unique().tolist()
    log(f"  Aparece en RC01 con TipodeCredito: {tipos}")
    log("  Verificar si el tipo coincide con la cartera donde tiene inconsistencia en RC08.")

OUT.write_text("\n".join(lines), encoding="utf-8")
print(f"\nGuardado en: {OUT}")
