from openpyxl import load_workbook
import pandas as pd
import win32com.client
import os
import sys

archivo_origen = sys.argv[1]

def identificar_valores_matriz(wb, hoja_matriz):
    sheet = wb[hoja_matriz]

    # Extraer nombres de analitos desde la primera fila, columnas desde B en adelante
    analitos = [cell.value for cell in sheet[1] if cell.column > 1 and cell.value is not None]

    # Leer valores desde fila 2 hacia abajo, solo columna A (Analistas)
    data = list(sheet.values)
    df = pd.DataFrame([row[0] for row in data[1:]], columns=["Analista"])

    # Filtrar posibles celdas vacías
    df = df.dropna()

    # Contar analistas únicos y obtener el máximo número de lecturas realizadas
    cantidad_analistas = df["Analista"].nunique()
    cantidad_lecturas = df["Analista"].value_counts().max()

    print(f"Cantidad de analistas: {cantidad_analistas}")
    print(f"Lecturas máximas por analista: {cantidad_lecturas}")
    print(f"Analitos detectados: {analitos}")

    return cantidad_analistas, cantidad_lecturas, analitos

def transportar_datos_a_ingreso(excel_path, hoja_matriz, hoja_ingreso):
    wb = load_workbook(excel_path, keep_vba=True)
    sheet_ingreso = wb[hoja_ingreso]

    cantidad_analistas, cantidad_lecturas, analitos = identificar_valores_matriz(wb, hoja_matriz)

    # Actualizar los parámetros en la hoja correspondiente
    sheet_ingreso["D8"] = cantidad_analistas
    sheet_ingreso["D9"] = cantidad_lecturas
    wb.save(excel_path)
    print("Parámetros actualizados en D8 y D9.")

    # Ejecutar macro que prepara la estructura
    ejecutar_macro(excel_path, "Rectángulo10_Haga_clic_en")

    return analitos

def ejecutar_macro(excel_path, macro_name):
    xl = win32com.client.Dispatch("Excel.Application")
    xl.Visible = False
    wb = xl.Workbooks.Open(excel_path)
    xl.Application.Run(f"{wb.Name}!{macro_name}")
    wb.Save()
    wb.Close()
    xl.Quit()
    print(f"Macro '{macro_name}' ejecutada correctamente.")

# === Uso del script ===
excel_path = os.path.abspath(archivo_origen)
hoja_matriz = "MATRIZ_INGRESO_MULTIANALITO"
hoja_parametros = "TRATAMIENTO_RESULTADOS"

analitos = transportar_datos_a_ingreso(excel_path, hoja_matriz, hoja_parametros)


