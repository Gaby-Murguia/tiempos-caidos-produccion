# copiar_tabla_filtrada.py

import pandas as pd
import os

"""Lee el archivo origen, filtra las columnas y las guarda
    en una hoja específica del archivo destino.
"""
def copiar_tabla_filtrada(ruta_origen, ruta_destino, mes):
  
    # Verificar que el archivo origen exista
    if not os.path.exists(ruta_origen): 
        raise FileNotFoundError(f"El archivo de origen no existe en la ruta: {ruta_origen}")
    
    # Leer el archivo de origen con Pandas# 
    df_origen = pd.read_excel(ruta_origen, engine="openpyxl")

    # Convertir la columna al formato datetime de Pandas
    df_origen['desde'] = pd.to_datetime(df_origen['desde'], dayfirst=True, errors='coerce')

    # Filtrar por mes
    df_filtrado = df_origen[df_origen['desde'].dt.month == 5]
