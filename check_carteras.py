import pandas as pd

with open('C:/RC08/check_carteras.txt', 'w', encoding='utf-8') as f:

    # RC01 - tipos presentes
    rc01 = pd.read_excel('C:/RC08/datos/RC01 FEBRERO 2024.xlsx',
                         usecols=["Identificacion", "CodigoCredito", "TipodeCredito"])
    rc01["TipodeCredito"] = rc01["TipodeCredito"].astype(str).str.strip().str.upper()

    f.write("=== RC01 - TipodeCredito (todos los valores) ===\n")
    f.write(str(rc01["TipodeCredito"].value_counts()) + "\n\n")

    f.write("=== RC01 - Muestra tipo O (Consumo) ===\n")
    f.write(str(rc01[rc01["TipodeCredito"] == "O"].head(5)) + "\n\n")

    f.write("=== RC01 - Muestra tipo M ===\n")
    f.write(str(rc01[rc01["TipodeCredito"] == "M"].head(5)) + "\n\n")

    f.write("=== RC01 - Muestra tipo C ===\n")
    f.write(str(rc01[rc01["TipodeCredito"] == "C"].head(5)) + "\n\n")

    f.write("=== RC01 - Muestra tipo D ===\n")
    f.write(str(rc01[rc01["TipodeCredito"] == "D"].head(5)) + "\n\n")

    # RC03 - columnas y muestra
    rc03 = pd.read_excel('C:/RC08/datos/RC03 FEBRERO 2024.xlsx')
    f.write("=== RC03 - Columnas ===\n")
    f.write(str(list(rc03.columns)) + "\n")
    f.write(f"Total registros RC03: {len(rc03):,}\n\n")
    f.write("=== RC03 - Primeras 5 filas ===\n")
    f.write(str(rc03.head(5)) + "\n\n")

    # RC04 - columnas y muestra
    rc04 = pd.read_excel('C:/RC08/datos/RC04 FEBRERO 2024.xlsx')
    f.write("=== RC04 - Columnas ===\n")
    f.write(str(list(rc04.columns)) + "\n")
    f.write(f"Total registros RC04: {len(rc04):,}\n\n")
    f.write("=== RC04 - Primeras 5 filas ===\n")
    f.write(str(rc04.head(5)) + "\n\n")

    # Inconsistencias v5: cuantos tienen "Sin registro"
    df = pd.read_excel('C:/RC08/resultados/inconsistencias_mora_v5.xlsx', sheet_name='Inconsistencias')
    f.write("=== Inconsistencias v5 - Sin registro en catalogo por cartera ===\n")
    sin = df[df["Numeros de Producto"] == "Sin registro en catalogo"]
    f.write(str(sin["Cartera"].value_counts()) + "\n\n")
    f.write(f"Total sin registro: {len(sin)} de {len(df)}\n\n")

    # Cuantos tienen multiples productos (coma en la celda)
    multi = df[df["Numeros de Producto"].str.contains(",", na=False)]
    f.write("=== Filas con multiples productos (tienen coma) ===\n")
    f.write(str(multi["Cartera"].value_counts()) + "\n")
    f.write(f"Total con multiples productos: {len(multi)}\n")

print("Listo")
