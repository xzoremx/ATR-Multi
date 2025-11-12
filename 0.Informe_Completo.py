import subprocess
import sys
import os

archivo_origen = "test.xlsm"  # Definir el archivo origen

script1 = "Párametros.py"
script2 = "Procesamiento.py"
script3 = "Detección_atipicos.py"

# Guardar archivo_origen en un archivo de texto
config_path = "config.txt"  # Ruta del archivo
with open(config_path, "w") as f:
    f.write(archivo_origen)

try:
    # Ejecutar script1
    subprocess.run([sys.executable, script1, archivo_origen], check=True)

    # Ejecutar script2 y esperar a que termine
    subprocess.run([sys.executable, script2, archivo_origen], check=True)

    # Ejecutar script3 (detección de atípicos con z-scores)
    subprocess.run([sys.executable, script3, archivo_origen], check=True)

except subprocess.CalledProcessError as e:
    print(f"Error al ejecutar el script: {e}")
except FileNotFoundError:
    print("Uno de los archivos de script no se encontró.")
except Exception as e:
    print(f"Ocurrió un error inesperado: {e}")





 