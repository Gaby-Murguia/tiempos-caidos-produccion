# copiar_tabla_filtrada.py

"""# Requiere pip install xlsxwriter
(para dar estilos de manera mas sencilla)"""

import pandas as pd
from filtrar_dias import filtrar_dias

def copiar_tabla_filtrada(ruta_origen, ruta_destino, mes_filtrado):
    """
    Filtra datos de una tabla de Excel por mes, selecciona columnas específicas
    y las copia a una nueva hoja llamada 'BD' en el archivo de destino.

    Args:
        ruta_origen (str): Ruta al archivo Excel de origen.
        ruta_destino (str): Ruta al archivo Excel de destino.
        mes_filtrado (int): Número del mes para filtrar (1-12).
    """
    try:
        # Leer el archivo de origen
        df_origen = pd.read_excel(ruta_origen)

        # Asegurarse de que la columna 'Desde' esté en formato de fecha
        # Intentar convertir múltiples formatos de fecha si 'Desde' no es directamente reconocible
        df_origen["Desde"] = pd.to_datetime(df_origen["Desde"], errors="coerce")

        # Eliminar filas donde la conversión de fecha falló (NaT)
        df_origen.dropna(subset=["Desde"], inplace=True)

        # Filtrar por el mes seleccionado
        df_filtrado = df_origen[df_origen["Desde"].dt.month == mes_filtrado]

        # Comprobar si se encontraron registros con el mes seleccionado
        if df_filtrado.empty:
            raise Exception(
                f"No se encontraron registros de interrupciones para el mes {mes_filtrado} en el archivo de origen."
            )

        # Definir las columnas base a copiar
        columnas_base_a_copiar = [
            "Orden",
            "Descripción",
            "Desde",
            "Personal",
            "Personal Nombre",
            "A",
            "Motivo",
            "Motivo Descripción",
            "Duración",
        ]

        # Identificar todas las columnas en df_filtrado que coinciden con las columnas base
        # Esto maneja columnas duplicadas que pandas podría haber renombrado (ej. 'Personal.1')
        columnas_a_seleccionar = []
        for col_df in df_filtrado.columns:
            # Extraer el nombre base de la columna (ej. 'Personal' de 'Personal.1')
            base_name = (
                col_df.split(".")[0]
                if "." in col_df and col_df.split(".")[1].isdigit()
                else col_df
            )
            if base_name in columnas_base_a_copiar:
                columnas_a_seleccionar.append(col_df)

        # Crear el DataFrame final con las columnas seleccionadas
        df_final = df_filtrado[columnas_a_seleccionar].copy()

        # Calcular los anchos máximos de cada columna
        anchos = {
            col: max(df_final[col].astype(str).str.len().max() + 3, 12)
            for col in df_final.columns
        }

        # Cargar el archivo de destino para verificar las hojas existentes
        # Intentar escribir en el archivo de Excel
        with pd.ExcelWriter(
            ruta_destino, engine="openpyxl", mode="a", if_sheet_exists="replace"
        ) as writer:
            df_final.to_excel(writer, sheet_name="BD", index=False)

            # Se aplica el diccionario directo a la hoja
            for i, col in enumerate(df_final.columns, start=1):
                letra = writer.sheets["BD"].cell(row=1, column=i).column_letter
                writer.sheets["BD"].column_dimensions[letra].width = anchos[col]

            #Se cambia a string
            mes_numero_str = str(mes_filtrado)

            # Llamar a la funcion filtrar por dia
            filtrar_dias(writer=writer, df_bd=df_final, fila_encabezados=1, mes_num=mes_numero_str)
    
    except PermissionError:
        # Si el archivo está abierto por el usuario u otro programa, forzamos este aviso
        raise Exception(
            "No se pudo escribir en el archivo de destino. Puede que el archivo esté abierto en Excel."
        )
    except FileNotFoundError:
        raise FileNotFoundError(
            f"El archivo no fue encontrado: {ruta_origen} o {ruta_destino}"
        )
    except KeyError as e:
        raise KeyError(
            f"Una de las columnas requeridas no se encontró en el archivo de origen: {e}"
        )
    except Exception as e:
        raise Exception(f"Error al procesar el archivo: {e}")
