"""
Módulo para la copia y filtrado de tablas de interrupciones diarias.
Requiere: pip install pandas openpyxl xlwings
"""

import pandas as pd
from filtrar_dias import filtrar_dias
from filtrar_total_mes import procesar_total_mensual


def copiar_tabla_filtrada(ruta_origen, ruta_destino, mes_filtrado):
    """Filtra datos de una tabla de Excel por mes, selecciona columnas específicas,

    las copia a una nueva hoja llamada 'BD' en el archivo de destino, genera la segmentación
    diaria y actualiza el libro abierto con el concentrado anual.

    Args:
        ruta_origen (str): Ruta al archivo Excel de origen.
        ruta_destino (str): Ruta al archivo Excel de destino.
        mes_filtrado (int): Número del mes para filtrar (1-12).
    """
    try:
        # Diccionario para convertir el número de mes a la abreviatura de tu tabla anual
        map_meses_abreviados = {
            1: "ENE",
            2: "FEB",
            3: "MAR",
            4: "ABR",
            5: "MAY",
            6: "JUN",
            7: "JUL",
            8: "AGO",
            9: "SEP",
            10: "OCT",
            11: "NOV",
            12: "DIC",
        }

        # Leer el archivo de origen
        df_origen = pd.read_excel(ruta_origen)

        # Asegurarse de que la columna 'Desde' esté en formato de fecha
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
        columnas_a_seleccionar = []
        for col_df in df_filtrado.columns:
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

        # Intentar escribir en el archivo de Excel destino para reportes diarios
        with pd.ExcelWriter(
            ruta_destino, engine="openpyxl", mode="a", if_sheet_exists="replace"
        ) as writer:
            df_final.to_excel(writer, sheet_name="BD", index=False)

            # Aplicar los anchos de columna dinámicos calculados
            for i, col in enumerate(df_final.columns, start=1):
                letra = writer.sheets["BD"].cell(row=1, column=i).column_letter
                writer.sheets["BD"].column_dimensions[letra].width = anchos[col]

            mes_numero_str = str(mes_filtrado)

            # Llamar a la función para segmentar reportes diarios por pestañas
            filtrar_dias(
                writer=writer,
                df_bd=df_final,
                fila_encabezados=1,
                mes_num=mes_numero_str,
            )
        # 3. LLAMADO DE CONSOLIDACIÓN: Actualiza el Excel Abierto con el resumen del mes
        if mes_filtrado in map_meses_abreviados:
            mes_abrev_str = map_meses_abreviados[mes_filtrado]
            print(f"Iniciando consolidación para la pestaña anual en el mes: {mes_abrev_str}")
            
            numero_eventos_real = int(len(df_final))

            # Se procesa la sumatoria mensual directamente sobre el archivo de destino que se acaba de generar
            procesar_total_mensual(
                ruta_mes_xlsx=ruta_destino, 
                mes_abreviado=mes_abrev_str, 
                conteo_eventos=numero_eventos_real
            )

    except PermissionError:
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
        # SOLUCIÓN: Extraemos el texto del error de forma limpia sin volver a envolverlo en formato crudo
        mensaje_limpio = str(e)
        raise Exception(mensaje_limpio)

