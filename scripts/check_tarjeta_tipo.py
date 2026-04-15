import pandas as pd

with open('C:/RC08/check_tarjeta_tipo.txt', 'w', encoding='utf-8') as f:

    rc03 = pd.read_excel('C:/RC08/datos/RC03 FEBRERO 2024.xlsx')

    f.write("=== RC03 - TIPO_OPERACION valores ===\n")
    f.write(str(rc03["TIPO_OPERACION"].value_counts()) + "\n\n")

    f.write("=== RC03 - FACILIDAD_CREDITICIA valores ===\n")
    f.write(str(rc03["FACILIDAD_CREDITICIA"].value_counts().head(20)) + "\n\n")

    f.write("=== RC03 - Muestra TIPO_OPERACION = primeros distintos ===\n")
    for tipo in rc03["TIPO_OPERACION"].dropna().unique()[:5]:
        f.write(f"\n--- TIPO_OPERACION = {tipo} ---\n")
        f.write(str(rc03[rc03["TIPO_OPERACION"] == tipo][["IDENTIFICACION","CODIGO_CREDITO","TIPO_OPERACION","FACILIDAD_CREDITICIA"]].head(3)) + "\n")

print("Listo")
