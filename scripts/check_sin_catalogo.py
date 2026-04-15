"""
Diagnostica por que algunos clientes quedan 'Sin registro en catalogo'
en el analisis de marzo 2024.
"""
import pandas as pd
import glob, os
from pathlib import Path

BASE_MARZO = Path(r"C:\RC08\MARZO 2024")
UMBRAL = 31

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

# ── Mora referencia ───────────────────────────────────────────────────────────
rc01_mora = pd.read_excel(BASE_MARZO / "RC01 FEBRERO 2024 (1).xlsx",
                          usecols=["Identificacion", "CodigoCredito"])
rc01_mora["Identificacion"] = rc01_mora["Identificacion"].astype(str).str.strip()
rc01_mora["CodigoCredito"]  = rc01_mora["CodigoCredito"].astype(str).str.strip()

rc02 = pd.read_excel(BASE_MARZO / "RC02 FEBRERO  2024 (1).xlsx",
                     usecols=["Credito", "dias"])
rc02["Credito"] = rc02["Credito"].astype(str).str.strip()
rc02["dias"] = pd.to_numeric(rc02["dias"], errors="coerce").fillna(0)
mora_rc02 = (rc01_mora.merge(rc02, left_on="CodigoCredito", right_on="Credito", how="inner")
             .groupby("Identificacion", as_index=False)["dias"].max()
             .rename(columns={"dias": "mora_ref"}))

rc03_mora = pd.read_excel(BASE_MARZO / "RC03 FEBRERO 2024 (1).xlsx",
                          usecols=["IDENTIFICACION", "CODIGO_CREDITO"])
rc03_mora["IDENTIFICACION"] = rc03_mora["IDENTIFICACION"].astype(str).str.strip()
rc03_mora["CODIGO_CREDITO"] = rc03_mora["CODIGO_CREDITO"].astype(str).str.strip()
rc04 = pd.read_excel(BASE_MARZO / "RC04 FEBRERO 2024 (1).xlsx",
                     usecols=["CODIGO_CREDITO", "DIAS_CALCULADO"])
rc04["CODIGO_CREDITO"] = rc04["CODIGO_CREDITO"].astype(str).str.strip()
rc04["DIAS_CALCULADO"] = pd.to_numeric(rc04["DIAS_CALCULADO"], errors="coerce").fillna(0)
mora_rc04 = (rc03_mora.merge(rc04, on="CODIGO_CREDITO", how="inner")
             .groupby("IDENTIFICACION", as_index=False)["DIAS_CALCULADO"].max()
             .rename(columns={"IDENTIFICACION": "Identificacion", "DIAS_CALCULADO": "mora_ref"}))

REF_DF = {"Comercial": mora_rc02, "Consumo": mora_rc02,
          "Hipotecaria": mora_rc02, "Tarjeta": mora_rc04}

# ── Catalogo productos ────────────────────────────────────────────────────────
rc01 = pd.read_excel(BASE_MARZO / "RC01 FEBRERO 2024 (1).xlsx",
                     usecols=["Identificacion", "CodigoCredito", "TipodeCredito"])
rc01["Identificacion"] = rc01["Identificacion"].astype(str).str.strip()
rc01["TipodeCredito"]  = rc01["TipodeCredito"].astype(str).str.strip().str.upper()

rc03 = pd.read_excel(BASE_MARZO / "RC03 FEBRERO 2024 (1).xlsx",
                     usecols=["IDENTIFICACION", "CODIGO_CREDITO"])
rc03 = rc03.rename(columns={"IDENTIFICACION": "Identificacion", "CODIGO_CREDITO": "CodigoCredito"})
rc03["Identificacion"] = rc03["Identificacion"].astype(str).str.strip()

ids_en_rc01 = set(rc01["Identificacion"])
ids_en_rc03 = set(rc03["Identificacion"])

# ── Reconstruir inconsistentes ────────────────────────────────────────────────
resultados = []
for ruta in sorted(glob.glob(os.path.join(str(BASE_MARZO), "RC08 *.xlsx"))):
    fecha = pd.to_datetime(Path(ruta).stem.split(" ")[1], format="%d.%m.%Y")
    rc08 = pd.read_excel(ruta, header=0)
    rc08.columns = rc08.columns.str.strip()
    rc08["identificacionDeudor"] = rc08["identificacionDeudor"].astype(str).str.strip()
    for col, cartera in CARTERA_MAP.items():
        if col not in rc08.columns:
            continue
        sub = rc08[["identificacionDeudor", col]].copy()
        sub.columns = ["Identificacion", "mora_rc08"]
        sub["mora_rc08"] = pd.to_numeric(sub["mora_rc08"], errors="coerce").fillna(0)
        merged = sub.merge(REF_DF[cartera], on="Identificacion", how="left")
        merged["mora_ref"]   = merged["mora_ref"].fillna(0)
        merged["diferencia"] = merged["mora_rc08"] - merged["mora_ref"]
        merged["cartera"]    = cartera
        resultados.append(merged[merged["diferencia"] > UMBRAL])

df = pd.concat(resultados, ignore_index=True).drop_duplicates(
    subset=["Identificacion", "cartera"])

# ── Diagnosticar "sin catalogo" ───────────────────────────────────────────────
carteras_rc01 = {
    "Comercial":   rc01[rc01["TipodeCredito"].isin(TIPOS_COMERCIAL)]["Identificacion"],
    "Consumo":     rc01[rc01["TipodeCredito"].isin(TIPOS_CONSUMO)]["Identificacion"],
    "Hipotecaria": rc01[rc01["TipodeCredito"].isin(TIPOS_HIPOTECARIA)]["Identificacion"],
    "Tarjeta":     pd.concat([rc01[rc01["TipodeCredito"].isin(TIPOS_TARJETA)]["Identificacion"],
                              rc03["Identificacion"]]),
}

print(f"\nTotal clientes inconsistentes unicos por cartera: {len(df):,}")
print(f"{'Cartera':<16} {'Total':>7} {'En catalogo':>12} {'Sin catalogo':>13} {'%Sin':>6}")
print("-" * 58)

for cartera in ["Comercial", "Consumo", "Hipotecaria", "Tarjeta"]:
    sub = df[df["cartera"] == cartera]
    if sub.empty:
        continue
    ids_cat = set(carteras_rc01[cartera])
    en_cat  = sub["Identificacion"].isin(ids_cat).sum()
    sin_cat = (~sub["Identificacion"].isin(ids_cat)).sum()
    pct     = 100 * sin_cat / len(sub) if len(sub) > 0 else 0
    print(f"{cartera:<16} {len(sub):>7,} {en_cat:>12,} {sin_cat:>13,} {pct:>5.1f}%")

# ── Para los "sin catalogo": estan en RC01 con otra cartera? ─────────────────
print("\n--- Analisis de los 'Sin catalogo' ---")
for cartera in ["Comercial", "Consumo", "Hipotecaria", "Tarjeta"]:
    sub = df[df["cartera"] == cartera]
    if sub.empty:
        continue
    ids_cat = set(carteras_rc01[cartera])
    sin = sub[~sub["Identificacion"].isin(ids_cat)]["Identificacion"]
    if sin.empty:
        continue

    # Estan en RC01 con diferente tipo?
    en_rc01_otro = rc01[rc01["Identificacion"].isin(sin)]
    no_en_rc01   = sin[~sin.isin(ids_en_rc01)]
    en_rc03      = sin[sin.isin(ids_en_rc03)] if cartera != "Tarjeta" else pd.Series([], dtype=str)

    print(f"\n  {cartera} — {len(sin):,} sin catalogo:")
    if not en_rc01_otro.empty:
        tipos = en_rc01_otro["TipodeCredito"].value_counts().head(8)
        print(f"    En RC01 con otro TipodeCredito:\n{tipos.to_string()}")
    print(f"    No aparecen en RC01 en absoluto: {len(no_en_rc01):,}")
    if not en_rc03.empty:
        print(f"    Aparecen en RC03 (tarjeta): {len(en_rc03):,}")
