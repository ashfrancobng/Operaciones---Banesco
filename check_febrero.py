import pandas as pd
from pathlib import Path

BASE = Path(r"C:\RC08\MARZO 2024")

for nombre in ["RC01 FEBRERO 2024 (1).xlsx", "RC02 FEBRERO  2024 (1).xlsx",
               "RC03 FEBRERO 2024 (1).xlsx", "RC04 FEBRERO 2024 (1).xlsx"]:
    ruta = BASE / nombre
    df = pd.read_excel(ruta, nrows=3)
    print(f"\n{'='*60}")
    print(f"{nombre}")
    print(f"Columnas: {list(df.columns)}")
    print(df.head(2).to_string())
