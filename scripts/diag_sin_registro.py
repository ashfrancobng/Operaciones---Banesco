"""
Diagnostica por que ciertos clientes aparecen como 'Sin registro en catalogo'
en el analisis de marzo 2024.
"""
import re, pandas as pd, glob, os
from pathlib import Path

BASE = Path(r"C:\RC08\MARZO 2024")
CLIENTES = ["1-30-75312-1", "001-0192299-5"]

TIPOS_COMERCIAL   = {'C', 'D', 'M', 'R'}
TIPOS_CONSUMO     = {'O'}
TIPOS_HIPOTECARIA = {'H', 'A'}
TIPOS_TARJETA     = {'E', 'T'}

def normalizar_id(id_str):
    s = str(id_str).strip()
    return re.sub(r'^[A-Za-z]{1,3}(?=\d)', '', s)

ids_norm = [normalizar_id(c) for c in CLIENTES]

# ── 1. RC08 — en que carteras aparecen y con qué mora ────────────────────────

print("=" * 60)
print("1. BUSQUEDA EN ARCHIVOS RC08 MARZO 2024")
print("=" * 60)

archivos = sorted(glob.glob(str(BASE / "RC08 *.xlsx")))
for ruta in archivos:
    rc08 = pd.read_excel(ruta)
    rc08.columns = rc08.columns.str.strip()
    rc08["id_norm"] = rc08["identificacionDeudor"].astype(str).str.strip().apply(normalizar_id)
    filt = rc08[rc08["id_norm"].isin(ids_norm)]
    if not filt.empty:
        fecha = Path(ruta).stem
        print(f"\n  {fecha}:")
        cols_mora = ["identificacionDeudor", "id_norm",
                     "maximaMoraComercial", "maximaMoraConsumo",
                     "maximaMoraHipotecaria", "maximaMoraTarjeta"]
        cols_ok = [c for c in cols_mora if c in rc08.columns]
        print(filt[cols_ok].to_string(index=False))

# ── 2. RC01 — aparecen y con que TipodeCredito ───────────────────────────────

print("\n" + "=" * 60)
print("2. RC01 FEBRERO 2024")
print("=" * 60)

rc01 = pd.read_excel(BASE / "RC01 FEBRERO 2024 (1).xlsx")
rc01.columns = rc01.columns.str.strip()
rc01["id_norm"] = rc01["Identificacion"].astype(str).str.strip().apply(normalizar_id)
filt = rc01[rc01["id_norm"].isin(ids_norm)]
if filt.empty:
    print("  NO encontrados en RC01")
else:
    print(filt[["Identificacion", "id_norm", "CodigoCredito", "TipodeCredito"]].to_string(index=False))

# ── 3. RC03 — aparecen ────────────────────────────────────────────────────────

print("\n" + "=" * 60)
print("3. RC03 FEBRERO 2024")
print("=" * 60)

rc03 = pd.read_excel(BASE / "RC03 FEBRERO 2024 (1).xlsx")
rc03.columns = rc03.columns.str.strip()
id_col = "IDENTIFICACION" if "IDENTIFICACION" in rc03.columns else rc03.columns[0]
rc03["id_norm"] = rc03[id_col].astype(str).str.strip().apply(normalizar_id)
filt = rc03[rc03["id_norm"].isin(ids_norm)]
if filt.empty:
    print("  NO encontrados en RC03")
else:
    print(filt.head(10).to_string(index=False))

# ── 4. Conclusion por cliente ─────────────────────────────────────────────────

print("\n" + "=" * 60)
print("4. RESUMEN")
print("=" * 60)
for c, n in zip(CLIENTES, ids_norm):
    en_rc01 = rc01[rc01["id_norm"] == n]
    tipos = en_rc01["TipodeCredito"].unique().tolist() if not en_rc01.empty else []
    en_rc03 = rc03[rc03["id_norm"] == n] if not rc03.empty else pd.DataFrame()
    carteras_rc01 = []
    for t in tipos:
        if t in TIPOS_COMERCIAL:   carteras_rc01.append("Comercial")
        if t in TIPOS_CONSUMO:     carteras_rc01.append("Consumo")
        if t in TIPOS_HIPOTECARIA: carteras_rc01.append("Hipotecaria")
        if t in TIPOS_TARJETA:     carteras_rc01.append("Tarjeta")
    print(f"\n  {c} (norm: {n})")
    print(f"    RC01 TipodeCredito: {tipos}")
    print(f"    Carteras RC01:      {carteras_rc01 or 'NO ENCONTRADO'}")
    print(f"    En RC03:            {'SI' if not en_rc03.empty else 'NO'}")

print("\nListo.")
