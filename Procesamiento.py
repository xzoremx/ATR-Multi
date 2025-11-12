from openpyxl import load_workbook
import pandas as pd
import os
import subprocess
import sys
import os
import win32com.client as win32
import time


archivo_origen = sys.argv[1]  # Obtener el archivo de Excel como argumento

def identificar_valores_matriz(wb, hoja_matriz):
    sheet = wb[hoja_matriz]
    data = list(sheet.values)
    
    # Encabezados: columna A = "Analista", columnas B+ = analitos
    encabezados = ["Analista"] + list(data[0][1:])
    df = pd.DataFrame(data[1:], columns=encabezados)

    df = df.dropna(subset=["Analista"])

    analitos = encabezados[1:]  # Excluir "Analista"
    cantidad_analistas = df["Analista"].nunique()
    cantidad_lecturas = df["Analista"].value_counts().max()

    return cantidad_analistas, cantidad_lecturas, analitos


def copiar_resultados_normalidad(wb, hoja_resultados, hoja_destino, fila_base, fila_fin, _, __, ___, ____, analito_nombre):
    """
    Inserta resultados de normalidad en tabla continua:
    Analito | Analista | Prueba | P-value | Distribución
    """
    sheet_resultados = wb[hoja_resultados]
    sheet_destino = wb[hoja_destino]

    encabezado_esperado = ["Analito", "Analista", "Prueba", "P-value", "Distribución"]

    # Verificar si el encabezado ya existe en cualquier fila
    encabezado_presente = any(
        all(sheet_destino.cell(row=r, column=c).value == encabezado_esperado[c - 1] for c in range(1, 6))
        for r in range(1, sheet_destino.max_row + 1)
    )
    if not encabezado_presente:
        for col, header in enumerate(encabezado_esperado, start=1):
            sheet_destino.cell(row=1, column=col, value=header)

    # Recorrer filas de resultados (saltando encabezado de TRATAMIENTO_RESULTADOS)
    for fila_origen in range(fila_base + 1, fila_fin + 1):
        analista = sheet_resultados.cell(row=fila_origen, column=2).value
        prueba = sheet_resultados.cell(row=fila_origen, column=3).value
        p_value = sheet_resultados.cell(row=fila_origen, column=4).value
        distrib = sheet_resultados.cell(row=fila_origen, column=5).value

        # Omitir si se trata de un encabezado repetido o fila vacía
        if [analista, prueba, p_value, distrib] == ["Analista", "Prueba", "P-value", "Distribución"]:
            continue

        if any([analista, prueba, p_value, distrib]):
            if isinstance(p_value, (float, int)):
                p_value = round(p_value, 4)
            sheet_destino.append([analito_nombre, analista, prueba, p_value, distrib])


def copiar_resultados_dispersion(wb, hoja_resultados, hoja_destino, fila_base, analito_index, analito_nombre): 
    """
    Copia los resultados de dispersión en tabla continua con encabezado en la fila 1:
    # | Prueba | Analito | P-value | ¿Cumple? | Conclusión
    """
    sheet_resultados = wb[hoja_resultados]
    sheet_destino = wb[hoja_destino]

    encabezado_esperado = ["#", "Prueba", "Analito", "P-value", "¿Cumple?", "Conclusión"]

    # Insertar encabezado si aún no existe en ninguna fila
    encabezado_presente = any(
        all(sheet_destino.cell(row=r, column=c).value == encabezado_esperado[c - 1] for c in range(1, 7))
        for r in range(1, sheet_destino.max_row + 1)
    )
    if not encabezado_presente:
        for col, header in enumerate(encabezado_esperado, start=1):
            sheet_destino.cell(row=1, column=col, value=header)

    # Extraer datos desde TRATAMIENTO_RESULTADOS
    metodo = sheet_resultados.cell(row=fila_base + 2, column=10).value  # J
    pvalue = sheet_resultados.cell(row=fila_base + 3, column=11).value  # K
    conclusion = sheet_resultados.cell(row=fila_base + 4, column=11).value  # K

    cumple = "SI" if isinstance(pvalue, (float, int)) and float(pvalue) > 0.05 else "NO"

    # Insertar en la siguiente fila vacía
    next_row = sheet_destino.max_row + 1
    sheet_destino.cell(row=next_row, column=1, value=analito_index + 1)
    sheet_destino.cell(row=next_row, column=2, value=metodo)
    sheet_destino.cell(row=next_row, column=3, value=analito_nombre)
    sheet_destino.cell(row=next_row, column=4, value=pvalue)
    sheet_destino.cell(row=next_row, column=5, value=cumple)
    sheet_destino.cell(row=next_row, column=6, value=conclusion)


def copiar_resultados_tendencia(wb, hoja_resultados, hoja_destino, fila_base, analito_index, analito_nombre):
    """
    Copia los resultados de tendencia central en tabla continua con encabezado:
    # | Prueba | Analito | P-value | ¿Cumple? | Conclusión
    """
    sheet_resultados = wb[hoja_resultados]
    sheet_destino = wb[hoja_destino]

    encabezado_esperado = ["#", "Prueba", "Analito", "P-value", "¿Cumple?", "Conclusión"]

    # Insertar encabezado si aún no existe en ninguna fila
    encabezado_presente = any(
        all(sheet_destino.cell(row=r, column=c).value == encabezado_esperado[c - 1] for c in range(1, 7))
        for r in range(1, sheet_destino.max_row + 1)
    )
    if not encabezado_presente:
        for col, header in enumerate(encabezado_esperado, start=1):
            sheet_destino.cell(row=1, column=col, value=header)

    # Extraer datos desde hoja de resultados
    metodo = sheet_resultados.cell(row=fila_base + 2, column=17).value  # Q
    pvalue = sheet_resultados.cell(row=fila_base + 3, column=18).value  # R
    conclusion = sheet_resultados.cell(row=fila_base + 4, column=18).value  # R

    cumple = "SI" if isinstance(pvalue, (float, int)) and float(pvalue) > 0.05 else "NO"

    # Insertar fila en tabla final
    next_row = sheet_destino.max_row + 1
    sheet_destino.cell(row=next_row, column=1, value=analito_index + 1)
    sheet_destino.cell(row=next_row, column=2, value=metodo)
    sheet_destino.cell(row=next_row, column=3, value=analito_nombre)
    sheet_destino.cell(row=next_row, column=4, value=pvalue)
    sheet_destino.cell(row=next_row, column=5, value=cumple)
    sheet_destino.cell(row=next_row, column=6, value=conclusion)


def procesar_analitos(excel_path, hoja_matriz, hoja_ingreso, hoja_resultados, script_analisis):
    wb = load_workbook(excel_path, keep_vba=True)
    cantidad_analistas, cantidad_lecturas, analitos = identificar_valores_matriz(wb, hoja_matriz)

    for col_idx, analito in enumerate(analitos, start=2):
        print(f"Procesando analito: {analito}")

        wb = load_workbook(excel_path, keep_vba=True)
        sheet_matriz, sheet_ingreso = wb[hoja_matriz], wb[hoja_ingreso]

        # === Transferir datos de MATRIZ_INGRESO_MULTIANALITO a INGRESO_DATOS ===

        # 1. Leer todos los datos de la hoja como lista de tuplas
        data = list(sheet_matriz.values)

        # 2. Definir encabezados: columna A es 'Analista', columnas B+ son nombres de analitos
        encabezados = ["Analista"] + list(data[0][1:])

        # 3. Crear DataFrame excluyendo la fila de encabezados (data[1:])
        df = pd.DataFrame(data[1:], columns=encabezados)

        # 4. Validar que el analito existe en los encabezados
        if analito not in df.columns:
            print(f"El analito '{analito}' no se encontró en la hoja.")
            continue  # Saltar al siguiente analito

        # 5. Eliminar filas donde falte el nombre del analista o el dato del analito
        df = df.dropna(subset=["Analista", analito])

        # 6. Agrupar por analista
        grupos = df.groupby("Analista")

        # 7. Copiar valores del analito al área INGRESO_DATOS
        for col_destino, (nombre_analista, grupo) in enumerate(grupos, start=1):
            for fila_destino, valor in enumerate(grupo[analito], start=2):  # Fila 2 en adelante
                sheet_ingreso.cell(row=fila_destino, column=col_destino, value=valor)

        # 8. Guardar cambios y ejecutar el script de tratamiento estadístico
        wb.save(excel_path)
        subprocess.run(["python", script_analisis])

        time.sleep(0.5)

        # Cargar nuevamente el Excel después de ejecutar el script
        wb_resultados = load_workbook(excel_path, keep_vba=True)

        fila_base = 53 + 2 * cantidad_analistas
        fila_fin = fila_base + 2 * cantidad_analistas

        # Tabla limpia para resultados de normalidad
        copiar_resultados_normalidad(
            wb_resultados,
            hoja_resultados,
            "RESULTADOS_NORMALIDAD",
            fila_base,
            fila_fin,
            None, None,
            col_idx - 2,
            None,
            analito
        )

        # Tabla limpia para resultados de dispersión
        copiar_resultados_dispersion(
            wb_resultados,
            hoja_resultados,
            "RESULTADOS_DISPERSION",
            fila_base,
            col_idx - 2,
            analito
        )

        # Tabla limpia para resultados de tendencia central
        copiar_resultados_tendencia(
            wb_resultados,
            hoja_resultados,
            "RESULTADOS_TENDENCIACENTRAL",
            fila_base,
            col_idx - 2,
            analito
        )



        wb_resultados.save(excel_path)
        print(f"Análisis de {analito} completado y resultados copiados.")


        #Nuevo: ejecutar Graficos_Estadisticos.py SOLO para este analito
        try:
            subprocess.run([sys.executable, "Graficos_Estadisticos.py", excel_path, analito.strip(), str(col_idx - 2)], check=True)
            print(f"Gráficos de {analito} generados e insertados en Excel.")
        except Exception as e:
            print(f"Error al generar gráficos de {analito}: {e}")




def ejecutar_macro_formato(excel_path, nombre_macro):
    """
    Ejecuta una macro VBA guardada en el archivo Excel (.xlsm)
    """
    excel = win32.Dispatch("Excel.Application")
    excel.Visible = False  # True si quieres ver el proceso
    wb = excel.Workbooks.Open(os.path.abspath(excel_path))

    try:
        excel.Application.Run(f"'{wb.Name}'!{nombre_macro}")
        wb.Save()
        print(f"Macro '{nombre_macro}' ejecutada correctamente.")
    except Exception as e:
        print(f"Error al ejecutar macro: {e}")
    finally:
        wb.Close()
        excel.Quit()



# Uso del script
excel_path = os.path.abspath(archivo_origen)
procesar_analitos(excel_path, "MATRIZ_INGRESO_MULTIANALITO", "INGRESO_DATOS", "TRATAMIENTO_RESULTADOS", "Tratamiento_Estadistico.py")

excel_path = os.path.abspath(archivo_origen)

# Ejecutar macro que prepara la estructura
ejecutar_macro_formato(excel_path, "FormatearTablasResultados")


# Al final del script, eliminar config.txt si existe
if os.path.exists("config.txt"):
    os.remove("config.txt")
    print("Archivo config.txt eliminado correctamente.")