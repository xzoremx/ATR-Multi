import pandas as pd
import numpy as np
from scipy.stats import shapiro
from statsmodels.stats.diagnostic import normal_ad
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
import sys
import os

def calcular_zscores_excel(ruta_excel, hoja_entrada="MATRIZ_INGRESO_MULTIANALITO", hoja_salida="DETECCION_ATIPICOS"):
    # === 1. Leer datos desde MATRIZ_INGRESO_MULTIANALITO ===
    df = pd.read_excel(ruta_excel, sheet_name=hoja_entrada)

    analistas = df.iloc[:, 0]
    analitos = df.columns[1:]
    datos = df.iloc[:, 1:].astype(float)

    zscores_df = pd.DataFrame(index=datos.index, columns=analitos)

    # === 2. Calcular Z-scores ===
    for analito in analitos:
        valores = datos[analito].dropna()
        if len(valores) > 7:
            stat, p = normal_ad(valores)
        else:
            stat, p = shapiro(valores)
        normal = p > 0.05
        if normal:
            media = valores.mean()
            std = valores.std(ddof=1)
            z = (valores - media) / std if std > 0 else np.zeros_like(valores)
        else:
            mediana = valores.median()
            mad = np.median(np.abs(valores - mediana))
            z = 0.6745 * (valores - mediana) / mad if mad > 0 else np.zeros_like(valores)
        zscores_df.loc[valores.index, analito] = z

    # === 3. Escribir en hoja Excel ===
    wb = openpyxl.load_workbook(ruta_excel, keep_vba=True)
    if hoja_salida not in wb.sheetnames:
        wb.create_sheet(hoja_salida)
    ws = wb[hoja_salida]

    # Limpiar desde fila 29 hacia abajo
    for row in ws.iter_rows(min_row=29, max_row=ws.max_row, min_col=1, max_col=len(analitos)+1):
        for cell in row:
            cell.value = None
            cell.fill = PatternFill(fill_type=None)

    # Encabezados
    ws.cell(row=29, column=1, value="Analista")
    for j, analito in enumerate(analitos, start=2):
        ws.cell(row=29, column=j, value=analito)

    # Estilo encabezados
    for cell in ws[29]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # Analistas + Z-scores
    for i, analista in enumerate(analistas, start=30):
        ws.cell(row=i, column=1, value=analista)
        for j, analito in enumerate(analitos, start=2):
            val = zscores_df.at[i-30, analito]
            if pd.notna(val):
                ws.cell(row=i, column=j, value=float(val))

    # === 4. Estilos: centrar y bordes ===
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin")
    )

    for row in ws.iter_rows(min_row=29, max_row=29+len(analistas), min_col=1, max_col=len(analitos)+1):
        for cell in row:
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border

    # === 5. Colorear según regla |z| ===
    for row in ws.iter_rows(min_row=30, max_row=29+len(analistas), min_col=2, max_col=len(analitos)+1):
        for cell in row:
            try:
                val = float(cell.value)
            except (TypeError, ValueError):
                continue
            if abs(val) >= 3:
                cell.fill = PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid")
            elif abs(val) > 2:
                cell.fill = PatternFill(start_color="ADD8E6", end_color="ADD8E6", fill_type="solid")

    wb.save(ruta_excel)
    print(f"Z-scores insertados en '{hoja_salida}' con encabezados en negrita, todo centrado y bordes aplicados.")


# ==========================
# Uso como script principal
# ==========================
if __name__ == "__main__":
    try:
        if os.path.exists("config.txt"):
            with open("config.txt", "r") as f:
                ruta = f.read().strip()
        else:
            ruta = sys.argv[1]
        calcular_zscores_excel(ruta)
    except Exception as e:
        print(f"Error en Detección_atipicos: {e}")
