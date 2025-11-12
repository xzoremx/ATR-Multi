import pandas as pd
import xlwings as xw
import scipy.stats as stats
import numpy as np
from scipy.stats import f
from statsmodels.stats.diagnostic import normal_ad
import sys



# Tratamiento_Estadistico.py
try:
    with open("config.txt", "r") as h:
        archivo_origen = h.read().strip()
    print(f"Archivo origen recibido: {archivo_origen}")
except FileNotFoundError:
    print("No se encontró config.txt, usando valor por defecto.")


# Cargar las hojas especificadas
df_ingreso = pd.read_excel(archivo_origen, sheet_name="INGRESO_DATOS", engine="openpyxl")

# Obtener la cantidad de analistas (cantidad de columnas en INGRESO_DATOS)
cantidad_analistas = df_ingreso.shape[1]

# Seleccionar solo las columnas numéricas (para evitar errores con texto)
df_ingreso = df_ingreso.select_dtypes(include='number')

# Calcular la media y desviación estándar por analista (DESVESTA())
medias_analistas = df_ingreso.mean()
desviaciones_analistas = df_ingreso.std(ddof=1)  # ddof=1 => DESVESTA()

# Calcular la media y desviación estándar global (también con DESVESTA())
media_global = np.nanmean(df_ingreso.values)
desviacion_global = np.nanstd(df_ingreso.values, ddof=1)  # ddof=1 => DESVESTA()

# Abrir el archivo Excel con xlwings
app = xw.App(visible=False)
wb = xw.Book(archivo_origen)
sheet_tratamiento = wb.sheets["TRATAMIENTO_RESULTADOS"]

# Definir las filas base para colocar los datos
fila_base_1 = 42 + cantidad_analistas + 1
fila_base_2 = 53 + 2 * cantidad_analistas + 1


# Verificar normalidad de los analistas
es_normal_todos = True
normalidad_resultados = {}

for i, analista in enumerate(df_ingreso.columns):
    datos = df_ingreso[analista].dropna()
    n = len(datos)

    # Seleccionar prueba de normalidad según el tamaño de la muestra
    if n > 7:
        statistic, p_value = normal_ad(datos)   #  devuelve el p-value directamente
        es_normal = p_value>= 0.05
        prueba = "Anderson-Darling"
        p_value = f"{p_value:.4f}"
    else:
        resultado = stats.shapiro(datos)
        es_normal = resultado.pvalue >= 0.05  # p-valor mayor a 0.05 indica normalidad
        prueba = "Shapiro-Wilk"
        p_value = f"{resultado.pvalue:.4f}"  # Formatear p-value

    # Guardar resultados de normalidad
    normalidad_resultados[analista] = es_normal
    if not es_normal:
        es_normal_todos = False

    # Insertar los datos en la primera tabla de TRATAMIENTO_RESULTADOS sin perder macros
    fila = fila_base_1 + i
    sheet_tratamiento.range(f"C{fila}").value = medias_analistas.get(analista, "N/A")
    sheet_tratamiento.range(f"D{fila}").value = desviaciones_analistas.get(analista, "N/A")
    sheet_tratamiento.range(f"E{fila}").value = media_global
    sheet_tratamiento.range(f"F{fila}").value = desviacion_global

    # Insertar los datos en la segunda tabla de TRATAMIENTO_RESULTADOS sin perder macros
    fila_prueba = fila_base_2 + i
    sheet_tratamiento.range(f"C{fila_prueba}").value = prueba
    sheet_tratamiento.range(f"D{fila_prueba}").value = p_value
    sheet_tratamiento.range(f"E{fila_prueba}").value = "NORMAL" if es_normal else "NO NORMAL"


# Aplicar pruebas de dispersión y tendencia central
if es_normal_todos:
    # Pruebas paramétricas

    #DISPERSIÓN:

    sheet_tratamiento.range(f"I{fila_base_2}").value = "Prueba de Dispersión"
    if cantidad_analistas >= 3:
        prueba_dispersion = stats.bartlett(*[df_ingreso[analista].dropna() for analista in df_ingreso.columns])
        metodo = "Prueba de Bartlett"
        p_value = prueba_dispersion.pvalue  # Acceder como atributo

    elif cantidad_analistas == 2:

        # Calcular las varianzas muestrales de ambos grupos
        var1 = df_ingreso.iloc[:, 0].dropna().var()
        var2 = df_ingreso.iloc[:, 1].dropna().var()

        # Calcular el estadístico F
        F_stat = var1 / var2  # Siempre mayor varianza arriba

        # Obtener los grados de libertad
        n1 = df_ingreso.iloc[:, 0].dropna().shape[0]
        n2 = df_ingreso.iloc[:, 1].dropna().shape[0]

        # Calcular el p-value para la prueba F bilateral
        p_value = 2 * min(f.cdf(F_stat, n1 - 1, n2 - 1), 1 - f.cdf(F_stat, n1 - 1, n2 - 1))
        prueba_dispersion = {"statistic": F_stat, "pvalue": p_value}
        metodo = "Prueba F"
    
    sheet_tratamiento.range(f"I{fila_base_2 + 1}").value = "Método:"
    sheet_tratamiento.range(f"J{fila_base_2 + 1}").value = metodo
    sheet_tratamiento.range(f"J{fila_base_2 + 2}").value = "p-value:  "
    sheet_tratamiento.range(f"K{fila_base_2 + 2}").value = f"{p_value:.4f}"
    sheet_tratamiento.range(f"K{fila_base_2 + 3}").value = "Varianzas iguales" if p_value > 0.05 else "Existen diferencias significativas entre las varianzas"
    sheet_tratamiento.range(f"I{fila_base_2}:K{fila_base_2 + 3}").api.Font.Bold = True


    #TENDENCIA CENTRAL:

    sheet_tratamiento.range(f"P{fila_base_2}").value = "Prueba de Tendencia Central"

    if cantidad_analistas >= 3:
        prueba_tendencia = stats.f_oneway(*[df_ingreso[analista].dropna() for analista in df_ingreso.columns])
        metodo_tendencia = "Prueba ANOVA"
    elif cantidad_analistas == 2:
        prueba_tendencia = stats.ttest_ind(df_ingreso.iloc[:, 0].dropna(), df_ingreso.iloc[:, 1].dropna())
        metodo_tendencia = "Prueba T-Student"
    
    sheet_tratamiento.range(f"P{fila_base_2 + 1}").value = "Método:"
    sheet_tratamiento.range(f"Q{fila_base_2 + 1}").value = metodo_tendencia
    sheet_tratamiento.range(f"Q{fila_base_2 + 2}").value = f"p-value: "
    sheet_tratamiento.range(f"R{fila_base_2 + 2}").value = f"{prueba_tendencia.pvalue:.4f}"
    sheet_tratamiento.range(f"R{fila_base_2 + 3}").value = "Diferencias significativas" if prueba_tendencia.pvalue < 0.05 else "No hay diferencias significativas"
    sheet_tratamiento.range(f"P{fila_base_2}:R{fila_base_2 + 3}").api.Font.Bold = True


else:


    # Pruebas no paramétricas
    
    sheet_tratamiento.range(f"I{fila_base_2}").value = "Prueba de Dispersión"
    
    prueba_dispersion = stats.levene(*[df_ingreso[analista].dropna() for analista in df_ingreso.columns])
    p_value = prueba_dispersion.pvalue
    sheet_tratamiento.range(f"I{fila_base_2 + 1}").value = "Método:"
    sheet_tratamiento.range(f"J{fila_base_2 + 1}").value = "Prueba de Levene"
    sheet_tratamiento.range(f"J{fila_base_2 + 2}").value = f"p-value: "
    sheet_tratamiento.range(f"K{fila_base_2 + 2}").value = f"{prueba_dispersion.pvalue:.4f}"
    sheet_tratamiento.range(f"K{fila_base_2 + 3}").value = "Varianzas iguales" if p_value > 0.05 else "Existen diferencias significativas entre las varianzas"
    sheet_tratamiento.range(f"I{fila_base_2}:K{fila_base_2 + 2}").api.Font.Bold = True

    sheet_tratamiento.range(f"P{fila_base_2}").value = "Prueba de Tendencia Central"
    if cantidad_analistas >= 3:
        prueba_tendencia = stats.kruskal(*[df_ingreso[analista].dropna() for analista in df_ingreso.columns])
        metodo_tendencia = "Prueba de Kruskal-Wallis"
    elif cantidad_analistas == 2:
        prueba_tendencia = stats.mannwhitneyu(df_ingreso.iloc[:, 0].dropna(), df_ingreso.iloc[:, 1].dropna(), alternative="two-sided")
        metodo_tendencia = "Prueba de Mann-Whitney"
    
    sheet_tratamiento.range(f"P{fila_base_2 + 1}").value = "Método:"
    sheet_tratamiento.range(f"Q{fila_base_2 + 1}").value = metodo_tendencia
    sheet_tratamiento.range(f"Q{fila_base_2 + 2}").value = f"p-value: "
    sheet_tratamiento.range(f"R{fila_base_2 + 2}").value = f"{prueba_tendencia.pvalue:.4f}"
    sheet_tratamiento.range(f"R{fila_base_2 + 3}").value = "Diferencias significativas" if prueba_tendencia.pvalue < 0.05 else "No hay diferencias significativas"
    sheet_tratamiento.range(f"P{fila_base_2}:R{fila_base_2 + 2}").api.Font.Bold = True

# Conclusión de la prueba de dispersión
fila_conclusion_dispersion = fila_base_2 + 6
conclusion_dispersion = f"El valor de P-Value = {p_value:.4f} es {'mayor' if p_value > 0.05 else 'menor'} que el alfa = 0.05, por lo que se puede concluir al 95% de confianza que {'las varianzas son iguales' if p_value > 0.05 else 'existen diferencias significativas entre las varianzas'}."
sheet_tratamiento.range(f"I{fila_conclusion_dispersion}").value = conclusion_dispersion
sheet_tratamiento.range(f"I{fila_conclusion_dispersion}:K{fila_conclusion_dispersion}").api.Font.Bold = True
sheet_tratamiento.range(f"I{fila_conclusion_dispersion}:K{fila_conclusion_dispersion}").api.Font.Size = 12

# Conclusión de la prueba de tendencia central
fila_conclusion_tendencia = fila_base_2 + 6

if metodo_tendencia in ["Prueba ANOVA", "Prueba T-Student"]:
    conclusion_tendencia = f"El valor de P-Value = {prueba_tendencia.pvalue:.4f} es {'menor' if prueba_tendencia.pvalue < 0.05 else 'mayor'} que el alfa = 0.05, por lo que se puede concluir al 95% de confianza que {'existen diferencias significativas' if prueba_tendencia.pvalue < 0.05 else 'no existen diferencias significativas'} entre las medias."
else:
    conclusion_tendencia = f"El valor de P-Value = {prueba_tendencia.pvalue:.4f} es {'menor' if prueba_tendencia.pvalue < 0.05 else 'mayor'} que el alfa = 0.05, por lo que se puede concluir al 95% de confianza que {'existen diferencias significativas' if prueba_tendencia.pvalue < 0.05 else 'no existen diferencias significativas'} entre las medianas."

sheet_tratamiento.range(f"P{fila_conclusion_tendencia}").value = conclusion_tendencia
sheet_tratamiento.range(f"P{fila_conclusion_tendencia}:R{fila_conclusion_tendencia}").api.Font.Bold = True
sheet_tratamiento.range(f"P{fila_conclusion_tendencia}:R{fila_conclusion_tendencia}").api.Font.Size = 12

# Conclusión de Normalidad
fila_conclusion_normalidad = 30 + cantidad_analistas + 1
if es_normal_todos:
    conclusion_normalidad = (f"Debido a que todos los analistas presentan una distribución normal, "
                             f"se aplicarán pruebas paramétricas. Como la cantidad de analistas es {cantidad_analistas}, "
                             f"se utilizará {metodo} para la dispersión y {metodo_tendencia} para la tendencia central.")
else:
    conclusion_normalidad = (f"Dado que al menos un analista no presenta una distribución normal, "
                             f"se aplicarán pruebas no paramétricas. Como la cantidad de analistas es {cantidad_analistas}, "
                             f"se utilizará la Prueba de Levene para la dispersión y {metodo_tendencia} para la tendencia central.")

sheet_tratamiento.range(f"A{fila_conclusion_normalidad}").value = conclusion_normalidad
sheet_tratamiento.range(f"A{fila_conclusion_normalidad}:G{fila_conclusion_normalidad}").api.Font.Size = 10

# Definir las filas base para referenciar las conclusiones
fila_base_conclusion_2 = 32 + cantidad_analistas + 1
fila_base_conclusion_3 = 34 + cantidad_analistas + 1

sheet_tratamiento.range(f"A{fila_base_conclusion_2}").value = conclusion_dispersion
sheet_tratamiento.range(f"A{fila_base_conclusion_3}").value = conclusion_tendencia


# Guardar y cerrar el archivo
wb.save()
wb.close()
app.quit()

print("Tratamiento Estadístico Realizado.")



