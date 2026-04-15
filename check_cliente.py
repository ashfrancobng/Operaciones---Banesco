import pandas as pd
from pathlib import Path

BASE = Path(r"C:\RC08\MARZO 2024")
CLIENTE = "PR567745752"

# Variantes del ID a buscar
variantes = [CLIENTE, CLIENTE.replace("-",""), CLIENTE.lstrip("PR"),
             CLIENTE.replace("PR",""), CLIENTE.lower()]

print(f"Buscando: {CLIENTE}")
print(f"Variantes: {variantes}\n")

for archivo, col in [
    ("RC01 FEBRERO 2024 (1).xlsx",    "Identificacion"),
    ("RC02 FEBRERO  2024 (1).xlsx",   "Credito"),
    ("RC03 FEBRERO 2024 (1).xlsx",    "IDENTIFICACION"),
    ("RC04 FEBRERO 2024 (1).xlsx",    "CODIGO_CREDITO"),
]:
    df = pd.read_excel(BASE / archivo)
    df[col] = df[col].astype(str).str.strip()
    for v in variantes:
        match = df[df[col].str.contains(v, case=False, na=False)]
        if not match.empty:
            print(f"[{archivo}] col={col} variante='{v}': {len(match)} filas")
            print(match[[col] + [c for c in df.columns if c != col][:4]].head(3).to_string())
            print()
