import pandas as pd
from pathlib import Path
import re

carpeta = Path(r"C:\Users\desarrollo10\Desktop\DATA - Locadores PRONIED\19-06-2026")

archivo = carpeta / "RELACIÓN DE LOCADORES DE SERVICIOS - PRONIED 2026.xlsx"
salida = carpeta / "Consolidado_Locadores_PRONIED_2026.xlsx"

xls = pd.ExcelFile(archivo)

def limpiar(valor):
    if pd.isna(valor):
        return ""
    valor = str(valor).replace("\n", " ").strip()
    valor = re.sub(r"\s+", " ", valor)
    return valor

def hacer_columnas_unicas(columnas):
    contador = {}
    nuevas = []

    for col in columnas:
        col = limpiar(col)

        if col == "":
            col = "ColumnaSinNombre"

        if col not in contador:
            contador[col] = 0
            nuevas.append(col)
        else:
            contador[col] += 1
            nuevas.append(f"{col}_{contador[col]}")

    return nuevas

def es_registro_valido(valor):
    """
    Considera registros que tengan numeración.
    Ejemplo válido: 1, 2, 3, 10, 25, etc.
    Ignora textos, vacíos, títulos, notas, totales.
    """
    if pd.isna(valor):
        return False

    texto = str(valor).strip()

    if texto == "":
        return False

    return bool(re.fullmatch(r"\d+", texto))

# =====================================================
# 1. Tomar encabezados desde la primera hoja
# =====================================================

primera_hoja = xls.sheet_names[0]

df_header = pd.read_excel(
    archivo,
    sheet_name=primera_hoja,
    header=None
)

# Fila 2 y 3 de Excel => índices 1 y 2 en Python
encabezado1 = df_header.iloc[1].ffill()
encabezado2 = df_header.iloc[2]

columnas = []

for h1, h2 in zip(encabezado1, encabezado2):
    h1 = limpiar(h1)
    h2 = limpiar(h2)

    if h2 != "":
        nombre = f"{h1}_{h2}" if h1 != h2 else h1
    else:
        nombre = h1

    columnas.append(nombre)

columnas = hacer_columnas_unicas(columnas)

# =====================================================
# 2. Procesar todas las hojas desde fila 4
# =====================================================

consolidados = []

for hoja in xls.sheet_names:
    print(f"Procesando: {hoja}")

    df_raw = pd.read_excel(
        archivo,
        sheet_name=hoja,
        header=None
    )

    # Desde fila 4 de Excel => índice 3 en Python
    datos = df_raw.iloc[3:].copy()

    # Ajustar cantidad de columnas al encabezado de referencia
    datos = datos.iloc[:, :len(columnas)]
    datos.columns = columnas

    col_num = columnas[0]

    # Solo registros con numeración
    datos = datos[datos[col_num].apply(es_registro_valido)].copy()

    if datos.empty:
        print("   -> Sin registros válidos.")
        continue

    datos[col_num] = datos[col_num].astype(int)

    # Agregar nombre de pestaña
    datos.insert(0, "Hoja", hoja)

    consolidados.append(datos)

# =====================================================
# 3. Consolidar y exportar
# =====================================================

if not consolidados:
    print("No se encontraron registros válidos.")
else:
    consolidado = pd.concat(consolidados, ignore_index=True, sort=False)

    consolidado.to_excel(salida, index=False)

    print("\n==============================")
    print("Proceso terminado")
    print("==============================")
    print(f"Primera hoja usada como encabezado : {primera_hoja}")
    print(f"Total hojas procesadas            : {len(consolidados)}")
    print(f"Total registros procesados        : {len(consolidado):,}")
    print(f"Archivo generado                  : {salida}")