# filtrar_dias.py

"""
Modulo para la separación de datos diarios en base a una plantilla de Excel.
Requiere: pip install pandas openpyxl
"""

import pandas as pd


def filtrar_dias(writer, df_bd, fila_encabezados=1):
    """
    Toma el DataFrame de la BD, duplica la hoja 'plantilla_dia' para cada día único
    y escribe los datos mapeando dinámicamente los nombres de las columnas.

    Args:
        writer (pd.ExcelWriter): Instancia activa de ExcelWriter (motor openpyxl).
        df_bd (pd.DataFrame): DataFrame con los datos ya filtrados de la hoja BD.
        fila_encabezados (int): Número de fila donde están los títulos en la 'plantilla_dia'.
    """
    try:
        # 1. Asegurar formato de fecha en la columna 'Desde' y obtener días únicos
        df_bd["Desde"] = pd.to_datetime(df_bd["Desde"], errors="coerce")
        dias_unicos = sorted(df_bd["Desde"].dt.day.unique())

        # 2. Acceder al libro de trabajo de openpyxl que ya tiene abierto el writer
        wb = writer.book

        if "plantilla_dia" not in wb.sheetnames:
            raise KeyError(
                "No se encontró la hoja 'plantilla_dia' en el archivo de destino. "
                "Asegúrate de que la pestaña exista y se llame exactamente así."
            )

        ws_plantilla_dia = wb["plantilla_dia"]

        # 3. Mapear dinámicamente las columnas de la plantilla_dia (Nombre -> Número de columna)
        mapeo_columnas = {}
        for col_idx in range(1, ws_plantilla_dia.max_column + 1):
            valor_celda = ws_plantilla_dia.cell(
                row=fila_encabezados, column=col_idx
            ).value
            if valor_celda is not None:
                # Guardamos el nombre en minúsculas y sin espacios para evitar errores de tipeo
                mapeo_columnas[str(valor_celda).strip().lower()] = col_idx

        # 4. Iterar por cada día para crear o reemplazar su hoja correspondiente
        for dia in dias_unicos:
            nombre_hoja_dia = f"Día {str(dia).zfill(2)}"

            # Si la hoja diaria ya existe en el archivo, se elimina para sobreescribirla limpia
            if nombre_hoja_dia in wb.sheetnames:
                del wb[nombre_hoja_dia]

            # Clonar la pestaña plantilla_dia con todos sus formatos y estilos
            ws_nuevo_dia = wb.copy_worksheet(ws_plantilla_dia)
            ws_nuevo_dia.title = nombre_hoja_dia

            # Filtrar el DataFrame para obtener solo las filas de este día específico
            df_dia = df_bd[df_bd["Desde"].dt.day == dia]

            # Los datos comienzan justo en la fila siguiente a los encabezados
            fila_escritura = fila_encabezados + 1

            # 5. Escribir los datos en las celdas correspondientes
            for _, fila_datos in df_dia.iterrows():
                for nombre_col in df_dia.columns:
                    # Buscamos la coincidencia ignorando mayúsculas/minúsculas y espacios
                    nombre_col_limpio = str(nombre_col).strip().lower()

                    if nombre_col_limpio in mapeo_columnas:
                        col_destino_idx = mapeo_columnas[nombre_col_limpio]
                        valor = fila_datos[nombre_col]

                        # Evitar problemas visuales con las fechas formateándolas a string corto
                        if pd.api.types.is_datetime64_any_dtype(df_dia[nombre_col]):
                            valor = (
                                valor.strftime("%Y-%m-%d %H:%M:%S")
                                if pd.notnull(valor)
                                else ""
                            )

                        # Si el valor es nulo o NaN de pandas, lo guardamos vacío en Excel
                        elif pd.isna(valor):
                            valor = ""

                        ws_nuevo_dia.cell(
                            row=fila_escritura, column=col_destino_idx, value=valor
                        )

                fila_escritura += 1

    except Exception as e:
        raise Exception(f"Error en la segmentación diaria por plantilla_dia: {e}")
