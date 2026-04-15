"""
Diagnostico: verifica si RC02/RC04 febrero se pueden joinear con RC01/RC03
para obtener mora por cliente (Identificacion).
"""
import pandas as pd
from pathlib import Path

BASE = Path(r"C:\RC08\MARZO 2024")

# ── RC01 ──────────────────────────────────────────────────────────────────────
rc01 = pd.read_excel(BASE / "RC01 FEBRERO 2024 (1).xlsx",
                     usecols=["Identificacion", "CodigoCredito"])
rc01["CodigoCredito"] = rc01["CodigoCredito"].astype(str).str.strip()
rc01["Identificacion"] = rc01["Identificacion"].astype(str).str.strip()
print(f"RC01: {len(rc01):,} registros | CodigoCredito muestra: {rc01['CodigoCredito'].head(3).tolist()}")

# ── RC02 ──────────────────────────────────────────────────────────────────────
rc02 = pd.read_excel(BASE / "RC02 FEBRERO  2024 (1).xlsx",
                     usecols=["Credito", "dias"])
rc02["Credito"] = rc02["Credito"].astype(str).str.strip()
rc02["dias"] = pd.to_numeric(rc02["dias"], errors="coerce").fillna(0)
print(f"\nRC02: {len(rc02):,} registros | Credito muestra: {rc02['Credito'].head(3).tolist()}")
print(f"RC02 Credito unicos: {rc02['Credito'].nunique():,}")

# ── Join RC01 x RC02 ──────────────────────────────────────────────────────────
joined_rc02 = rc01.merge(rc02, left_on="CodigoCredito", right_on="Credito", how="inner")
print(f"\nJoin RC01.CodigoCredito = RC02.Credito: {len(joined_rc02):,} matches")
print(f"  Clientes distintos en join: {joined_rc02['Identificacion'].nunique():,}")
if len(joined_rc02) > 0:
    print(f"  Muestra:\n{joined_rc02[['Identificacion','CodigoCredito','dias']].head(3).to_string()}")

# ── RC03 ──────────────────────────────────────────────────────────────────────
rc03 = pd.read_excel(BASE / "RC03 FEBRERO 2024 (1).xlsx",
                     usecols=["IDENTIFICACION", "CODIGO_CREDITO"])
rc03["CODIGO_CREDITO"] = rc03["CODIGO_CREDITO"].astype(str).str.strip()
rc03["IDENTIFICACION"] = rc03["IDENTIFICACION"].astype(str).str.strip()
print(f"\nRC03: {len(rc03):,} registros | CODIGO_CREDITO muestra: {rc03['CODIGO_CREDITO'].head(3).tolist()}")

# ── RC04 ──────────────────────────────────────────────────────────────────────
rc04 = pd.read_excel(BASE / "RC04 FEBRERO 2024 (1).xlsx",
                     usecols=["CODIGO_CREDITO", "DIAS_CALCULADO"])
rc04["CODIGO_CREDITO"] = rc04["CODIGO_CREDITO"].astype(str).str.strip()
rc04["DIAS_CALCULADO"] = pd.to_numeric(rc04["DIAS_CALCULADO"], errors="coerce").fillna(0)
print(f"RC04: {len(rc04):,} registros | CODIGO_CREDITO muestra: {rc04['CODIGO_CREDITO'].head(3).tolist()}")

# ── Join RC03 x RC04 ──────────────────────────────────────────────────────────
joined_rc04 = rc03.merge(rc04, on="CODIGO_CREDITO", how="inner")
print(f"\nJoin RC03.CODIGO_CREDITO = RC04.CODIGO_CREDITO: {len(joined_rc04):,} matches")
print(f"  Clientes distintos en join: {joined_rc04['IDENTIFICACION'].nunique():,}")
if len(joined_rc04) > 0:
    print(f"  Muestra:\n{joined_rc04[['IDENTIFICACION','CODIGO_CREDITO','DIAS_CALCULADO']].head(3).to_string()}")
