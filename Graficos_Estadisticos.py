import pandas as pd
import xlwings as xw
import scipy.stats as stats
import numpy as np
import matplotlib.pyplot as plt
from statsmodels.stats.diagnostic import normal_ad
import matplotlib.patches as mpatches
from itertools import cycle
import sys
import os

# ===============================
# 1. Obtener archivo Excel, analito y analito_index
# ===============================
try:
    if os.path.exists("config.txt"):
        with open("config.txt", "r") as h:
            archivo_origen = h.read().strip()
    else:
        archivo_origen = sys.argv[1]

    analito_objetivo = sys.argv[2] if len(sys.argv) > 2 else None
    analito_index = int(sys.argv[3]) if len(sys.argv) > 3 else 0

    print(f"Archivo recibido: {archivo_origen}")
    if analito_objetivo:
        print(f"Generando graficos para el analito: {analito_objetivo} (index={analito_index})")
except Exception as e:
    print(f"Error al leer parametros: {e}")
    sys.exit(1)

# ===============================
# 2. Cargar datos de INGRESO_DATOS
# ===============================
df_ingreso = pd.read_excel(archivo_origen, sheet_name="INGRESO_DATOS", engine="openpyxl")
df_ingreso = df_ingreso.select_dtypes(include='number')
cantidad_analistas = df_ingreso.shape[1]

print("Columnas detectadas en INGRESO_DATOS:", list(df_ingreso.columns))
print("Primeras filas de datos:\n", df_ingreso.head())

# ===============================
# 3. Abrir Excel con xlwings
# ===============================
app = xw.App(visible=False)
wb = xw.Book(archivo_origen)

sheets = ["GRAFICOS_NORMALIDAD", "GRAFICOS_DISPERSION", "GRAFICOS_TENDENCIACENTRAL"]
for sheet in sheets:
    if sheet not in [s.name for s in wb.sheets]:
        wb.sheets.add(sheet, after=wb.sheets[-1])

grafico_normalidad = wb.sheets["GRAFICOS_NORMALIDAD"]
grafico_dispersion = wb.sheets["GRAFICOS_DISPERSION"]
grafico_tendencia = wb.sheets["GRAFICOS_TENDENCIACENTRAL"]

output_dir = os.path.dirname(os.path.abspath(__file__))

# ===============================
# 4. Graficos de Normalidad (filas=analistas, columnas=analitos)
# ===============================
for i_analista, col in enumerate(df_ingreso.columns):
    datos = df_ingreso[col].dropna()

    fila_base = i_analista * 25 + 1     # cada analista ocupa 25 filas
    col_base = analito_index * 14 + 1   # cada analito ocupa 14 columnas

    # --- Histograma ---
    fig, ax = plt.subplots(figsize=(5, 4))
    ax.hist(datos, bins=10, alpha=0.7, color='b', edgecolor='black', density=True, label='Histograma')
    xmin, xmax = ax.get_xlim()
    x = np.linspace(xmin, xmax, 100)
    p = stats.norm.pdf(x, datos.mean(), datos.std())
    ax.plot(x, p, 'k', linewidth=2, label='Ajuste normal')
    ax.set_title(f"Histograma - {analito_objetivo} ({col})")
    ax.set_xlabel("Valor")
    ax.set_ylabel("Densidad")
    ax.legend(fontsize='small', loc='best')
    hist_path = os.path.join(output_dir, f"hist_{analito_objetivo}_{col}.png")
    fig.savefig(hist_path, dpi=300)
    plt.close(fig)

    # --- QQ-Plot ---
    fig, ax = plt.subplots(figsize=(5, 4))
    stats.probplot(datos, dist="norm", plot=ax)
    # Etiquetas y leyenda
    ax.set_title(f"QQ Plot - {analito_objetivo} ({col})")
    ax.set_xlabel("Cuantiles teoricos")
    ax.set_ylabel("Cuantiles de la muestra")
    lines = ax.get_lines()
    if len(lines) >= 2:
        lines[0].set_label('Datos')
        lines[1].set_label('Linea de referencia')
        ax.legend(fontsize='small', loc='best')
    qq_path = os.path.join(output_dir, f"qq_{analito_objetivo}_{col}.png")
    fig.savefig(qq_path, dpi=300)
    plt.close(fig)

    # Insertar en Excel
    grafico_normalidad.range((fila_base, col_base)).value = f"Analito: {analito_objetivo} - {col}"
    grafico_normalidad.range((fila_base, col_base)).api.Font.Bold = True
    grafico_normalidad.range((fila_base, col_base)).api.HorizontalAlignment = -4108

    grafico_normalidad.pictures.add(
        hist_path,
        name=f"Hist_{analito_objetivo}_{col}",
        anchor=grafico_normalidad.range((fila_base + 1, col_base)),
        width=400,
        height=300,
    )

    grafico_normalidad.pictures.add(
        qq_path,
        name=f"QQ_{analito_objetivo}_{col}",
        anchor=grafico_normalidad.range((fila_base + 1, col_base + 7)),
        width=450,
        height=350,
    )

    os.remove(hist_path)
    os.remove(qq_path)

print("Graficos de normalidad insertados con layout filas=analistas, columnas=analitos.")

# ===============================
# 5. Graficos de Dispersion (una fila por analito)
# ===============================
fig, ax = plt.subplots(figsize=(8, 5))
for i, analista in enumerate(df_ingreso.columns):
    datos = df_ingreso[analista].dropna()
    n = len(datos)
    std = np.std(datos, ddof=1)
    alpha = 0.05 / cantidad_analistas
    chi2_lower = stats.chi2.ppf(1 - alpha / 2, df=n-1)
    chi2_upper = stats.chi2.ppf(alpha / 2, df=n-1)
    lower_bound = np.sqrt((n-1) * std**2 / chi2_lower)
    upper_bound = np.sqrt((n-1) * std**2 / chi2_upper)
    ax.errorbar(std, i + 1, xerr=[[std - lower_bound], [upper_bound - std]], fmt='o', label=analista)

ax.set_yticks(range(1, cantidad_analistas + 1))
ax.set_yticklabels(df_ingreso.columns)
ax.set_title(f"IC Bonferroni - Analito: {analito_objetivo}")
ax.set_xlabel("Desviacion estandar")
ax.set_ylabel("Analistas")
# Leyenda fuera del grafico (a la derecha)
ax.legend(title='Analistas', fontsize='small', loc='upper left', bbox_to_anchor=(1.02, 1), borderaxespad=0.)
# Dejar espacio a la derecha para la leyenda
fig.subplots_adjust(right=0.75)

disp_path = os.path.join(output_dir, f"disp_{analito_objetivo}.png")
fig.savefig(disp_path, dpi=300)
plt.close(fig)

fila = analito_index * 25 + 1
grafico_dispersion.range(f"A{fila}").value = f"Analito: {analito_objetivo}"
grafico_dispersion.range(f"A{fila}").api.Font.Bold = True
grafico_dispersion.range(f"A{fila}").api.HorizontalAlignment = -4108
grafico_dispersion.pictures.add(
    disp_path,
    name=f"Disp_{analito_objetivo}_{analito_index}",
    anchor=grafico_dispersion.range(f"A{fila+1}"),
    width=400,
    height=300,
)

os.remove(disp_path)

print("Graficos de dispersion insertados.")

# ===============================
# 6. Graficos de Tendencia Central (una fila por analito)
# ===============================
fig, ax = plt.subplots(figsize=(8, 5))
es_normal_todos = True

for analista in df_ingreso.columns:
    datos = df_ingreso[analista].dropna()
    n = len(datos)

    try:
        if n > 7:
            stat, p_value = normal_ad(datos)
            es_normal = p_value >= 0.05
        else:
            resultado = stats.shapiro(datos)
            es_normal = resultado.pvalue >= 0.05
    except:
        es_normal = False

    if not es_normal:
        es_normal_todos = False

# === Grafico segun normalidad global ===
if es_normal_todos:
    # Intervalos de confianza de la media
    for i, analista in enumerate(df_ingreso.columns):
        datos = df_ingreso[analista].dropna()
        n = len(datos)
        mean = np.mean(datos)
        std_err = stats.sem(datos)
        conf_interval = stats.t.interval(0.95, df=n-1, loc=mean, scale=std_err)
        ax.errorbar(
            i + 1,
            mean,
            yerr=[[mean - conf_interval[0]], [conf_interval[1] - mean]],
            fmt='o',
            label=analista,
        )
    ax.set_title(f"IC Media (95%) - Analito: {analito_objetivo}")
    ax.set_ylabel("Media")
    ax.set_xlabel("Analistas")
    ax.set_xticks(range(1, len(df_ingreso.columns) + 1))
    ax.set_xticklabels(df_ingreso.columns)
    # Leyenda fuera del grafico
    ax.legend(title='Analistas', fontsize='small', loc='upper left', bbox_to_anchor=(1.02, 1), borderaxespad=0.)
    fig.subplots_adjust(right=0.75)
else:
    # Boxplot global con colores y leyenda por analista
    bp = ax.boxplot(
        [df_ingreso[a].dropna() for a in df_ingreso.columns],
        labels=df_ingreso.columns,
        patch_artist=True,
    )
    color_cycle = cycle(plt.cm.tab20.colors)
    box_colors = []
    for b in bp['boxes']:
        c = next(color_cycle)
        b.set_facecolor(c)
        box_colors.append(c)
    legend_handles = [mpatches.Patch(facecolor=box_colors[i], label=str(lbl))
                      for i, lbl in enumerate(df_ingreso.columns)]
    # Leyenda fuera del grafico
    ax.legend(handles=legend_handles, title='Analistas', fontsize='small', loc='upper left', bbox_to_anchor=(1.02, 1), borderaxespad=0.)
    fig.subplots_adjust(right=0.75)
    ax.set_title(f"Boxplot - Analito: {analito_objetivo}")
    ax.set_ylabel("Valor")
    ax.set_xlabel("Analistas")

tend_path = os.path.join(output_dir, f"tend_{analito_objetivo}.png")
fig.savefig(tend_path, dpi=300)
plt.close(fig)

fila = analito_index * 25 + 1
grafico_tendencia.range(f"A{fila}").value = f"Analito: {analito_objetivo}"
grafico_tendencia.range(f"A{fila}").api.Font.Bold = True
grafico_tendencia.range(f"A{fila}").api.HorizontalAlignment = -4108
grafico_tendencia.pictures.add(
    tend_path,
    name=f"Tend_{analito_objetivo}_{analito_index}",
    anchor=grafico_tendencia.range(f"A{fila+1}"),
    width=400,
    height=300,
)

os.remove(tend_path)

print("Graficos de tendencia central insertados.")

# ===============================
# 7. Histograma combinado (todos los analistas)
# ===============================
datos_todos = df_ingreso.values.flatten()
datos_todos = datos_todos[~np.isnan(datos_todos)] if isinstance(datos_todos, np.ndarray) else pd.Series(datos_todos).dropna().values

fig, ax = plt.subplots(figsize=(8, 5))
ax.hist(datos_todos, bins=12, alpha=0.7, color='steelblue', edgecolor='black', density=True, label='Histograma')
if len(datos_todos) > 1:
    xmin, xmax = ax.get_xlim()
    x = np.linspace(xmin, xmax, 200)
    mu, sigma = np.mean(datos_todos), np.std(datos_todos)
    p = stats.norm.pdf(x, mu, sigma if sigma > 0 else 1)
    ax.plot(x, p, 'k', linewidth=2, label='Ajuste normal')
ax.set_title(f"Histograma - Analito: {analito_objetivo}")
ax.set_xlabel("Valor")
ax.set_ylabel("Densidad")
ax.legend(fontsize='small', loc='best')

comb_path = os.path.join(output_dir, f"hist_comb_{analito_objetivo}.png")
fig.savefig(comb_path, dpi=300)
plt.close(fig)

# Insertar debajo de los graficos de normalidad existentes
fila_comb = cantidad_analistas * 25 + 1
col_base = analito_index * 14 + 1
grafico_normalidad.range((fila_comb, col_base)).value = f"Analito: {analito_objetivo} - Todos los analistas"
grafico_normalidad.range((fila_comb, col_base)).api.Font.Bold = True
grafico_normalidad.range((fila_comb, col_base)).api.HorizontalAlignment = -4108
grafico_normalidad.pictures.add(
    comb_path,
    name=f"HistComb_{analito_objetivo}_{analito_index}",
    anchor=grafico_normalidad.range((fila_comb + 1, col_base)),
    width=500,
    height=400,
)
os.remove(comb_path)

print("Histograma combinado insertado.")

# ===============================
# 8. Guardar y cerrar
# ===============================
wb.save(archivo_origen)
wb.close()
app.quit()

print("Todos los graficos insertados en el Excel.")
