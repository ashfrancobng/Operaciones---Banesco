"""
Busca el producto de Tarjeta para 001-0192299-5 en los archivos de Febrero 2024.
Revisa variantes de formato del ID y RC04 directo.
"""
import pandas as pd
from pathlib import Path

ID     = "001-0192299-5"
BASE   = Path(r"C:\RC08\MARZO 2024")

# Variantes del ID para comparacion flexible
id_sin_guiones = ID.replace("-", "")        # 0010192299-5 -> 0010192299s
id_digits      = "".join(c for c in ID if c.isdigit())  # solo digitos
variantes = {ID, id_sin_guiones, id_digits, ID.lstrip("0"), id_digits.lstrip("0")}

def log(msg=""):
    print(msg)

log(f"Buscando: {ID}")
log(f"Variantes: {variantes}")
log("=" * 60)

# ── RC03 Feb — busqueda flexible ──────────────────────────────
log("\n[RC03 FEBRERO 2024 — busqueda flexible]")
rc03 = pd.read_excel(BASE / "RC03 FEBRERO 2024 (1).xlsx",
                     usecols=["IDENTIFICACION", "CODIGO_CREDITO", "TIPO_OPERACION"])
rc03["IDENTIFICACION_orig"] = rc03["IDENTIFICACION"].astype(str).str.strip()
rc03["IDENTIFICACION_digits"] = rc03["IDENTIFICACION_orig"].str.replace("-","").str.replace(" ","")

# Buscar exacto
exacto = rc03[rc03["IDENTIFICACION_orig"] == ID]
log(f"  Match exacto: {len(exacto)} filas")

# Buscar sin guiones
sin_g = rc03[rc03["IDENTIFICACION_digits"] == id_sin_guiones.replace("-","")]
log(f"  Match sin guiones: {len(sin_g)} filas")

# Buscar parcial (contiene los digitos)
parcial = rc03[rc03["IDENTIFICACION_digits"].str.contains(id_digits, na=False)]
log(f"  Match parcial (digitos): {len(parcial)} filas")
if not parcial.empty:
    log(parcial[["IDENTIFICACION_orig","CODIGO_CREDITO","TIPO_OPERACION"]].to_string(index=False))

# ── RC04 Feb — ver si el credito 1300004524 aparece ──────────
log("\n[RC04 FEBRERO 2024 — buscar producto 1300004524]")
PRODUCTO = "1300004524"
rc04 = pd.read_excel(BASE / "RC04 FEBRERO 2024 (1).xlsx")
rc04.columns = rc04.columns.str.strip()
rc04 = rc04.astype(str).apply(lambda col: col.str.strip())
log(f"  Columnas RC04: {list(rc04.columns)}")

# Buscar el producto en cualquier columna
for col in rc04.columns:
    hits = rc04[rc04[col] == PRODUCTO]
    if not hits.empty:
        log(f"  Encontrado en columna '{col}': {len(hits)} fila(s)")
        log(hits.to_string(index=False))

# Buscar el ID en cualquier columna de RC04
log(f"\n  Buscando ID '{ID}' en todas las columnas de RC04...")
for col in rc04.columns:
    hits = rc04[rc04[col].str.contains(id_digits, na=False)]
    if not hits.empty:
        log(f"  Posible match en columna '{col}': {len(hits)} fila(s)")
        log(hits.head(3).to_string(index=False))

# ── RC01 — ver si hay otro TipodeCredito para este cliente ────
log("\n[RC01 FEBRERO 2024 — todos los registros del cliente]")
rc01 = pd.read_excel(BASE / "RC01 FEBRERO 2024 (1).xlsx",
                     usecols=["Identificacion", "CodigoCredito", "TipodeCredito"])
rc01["Identificacion"] = rc01["Identificacion"].astype(str).str.strip()

for v in variantes:
    rows = rc01[rc01["Identificacion"] == v]
    if not rows.empty:
        log(f"  Variante '{v}': {len(rows)} fila(s)")
        log(rows.to_string(index=False))

# ── RC08 13.03 — ver el valor crudo de maximaMoraTarjeta ─────
log("\n[RC08 13.03.2024 — valor crudo del cliente]")
rc08 = pd.read_excel(BASE / "RC08 13.03.2024.xlsx", header=0)
rc08.columns = rc08.columns.str.strip()
rc08["identificacionDeudor"] = rc08["identificacionDeudor"].astype(str).str.strip()
fila = rc08[rc08["identificacionDeudor"] == ID]
if not fila.empty:
    cols_mora = [c for c in rc08.columns if "mora" in c.lower() or "Mora" in c]
    log(fila[["identificacionDeudor"] + cols_mora].to_string(index=False))
else:
    log("  No encontrado con ID exacto.")
    # buscar parcial
    parcial_rc08 = rc08[rc08["identificacionDeudor"].str.contains(id_digits, na=False)]
    log(f"  Busqueda parcial: {len(parcial_rc08)} filas")
    if not parcial_rc08.empty:
        log(parcial_rc08[["identificacionDeudor"] + cols_mora].head(5).to_string(index=False))
