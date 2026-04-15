import pandas as pd
from pathlib import Path

_BASE = Path(__file__).parent
SALIDA = _BASE / "resultados" / "diagnostico_sin_registro.xlsx"
LOG = _BASE / "diag_resumen.txt"

lines = []

xl = pd.ExcelFile(SALIDA)
lines.append(f"Hojas: {xl.sheet_names}")
lines.append("")

# Resumen
df_res = pd.read_excel(SALIDA, sheet_name="Resumen")
lines.append("=== RESUMEN ===")
for _, row in df_res.iterrows():
    lines.append(f"  {row['Descripcion']}: {row['Cantidad']}")
lines.append("")

# Busqueda por deudor - primeras 30 filas
df_b = pd.read_excel(SALIDA, sheet_name="Busqueda por Deudor")
lines.append(f"=== BUSQUEDA POR DEUDOR (total {len(df_b)} filas) ===")
lines.append(f"Columnas: {list(df_b.columns)}")
lines.append("")
for _, row in df_b.head(30).iterrows():
    lines.append(
        f"  {row['Identificacion Deudor']} | {row['Cartera(s) con Inconsistencia']} | "
        f"RC01:{row['En RC01 Feb']} RC03:{row['En RC03 Feb']} RC02:{row['En RC02 Feb']} RC04:{row['En RC04 Feb']} Enero:{row['En Enero Consolidado']} | "
        f"{row['Encontrado En']}"
    )
lines.append("")
lines.append(f"... (total {len(df_b)} deudores)")

Path(LOG).write_text("\n".join(lines), encoding="utf-8")
