"""
Modulo para la separación de datos diarios en base a una plantilla de Excel.
Requiere: pip install pandas openpyxl
"""

import pandas as pd


def normalizar_texto(texto):
    """Función auxiliar para quitar acentos, espacios y minúsculas."""
    if texto is None:
        return ""
    return (
        str(texto)
        .strip()
        .lower()
        .replace("ó", "o")
        .replace("á", "a")
        .replace("é", "e")
        .replace("í", "i")
        .replace("ú", "u")
    )


def filtrar_dias(writer, df_bd, fila_encabezados=1, mes_num=""):
    """Toma el DataFrame de la BD, duplica la hoja 'plantilla_dia' para cada día único,

    vuelca los registros y calcula dinámicamente las tablas de resumen de
    Motivos y Máquinas.
    """
    try:
        print("filtrar dias")
        # 1. Asegurar formato de fecha en la columna 'Desde' y obtener días únicos
        df_bd["Desde"] = pd.to_datetime(df_bd["Desde"], errors="coerce")
        dias_unicos = sorted(df_bd["Desde"].dt.day.unique())

        wb = writer.book

        if "plantilla_dia" not in wb.sheetnames:
            raise KeyError(
                "No se encontró la hoja 'plantilla_dia' en el archivo de destino."
            )

        ws_plantilla_dia = wb["plantilla_dia"]

        # 3. Mapear dinámicamente las columnas de la plantilla_dia (Nombre -> Número de columna)
        mapeo_columnas = {}
        for col_idx in range(1, ws_plantilla_dia.max_column + 1):
            valor_celda = ws_plantilla_dia.cell(
                row=fila_encabezados, column=col_idx
            ).value
            if valor_celda is not None:
                mapeo_columnas[normalizar_texto(valor_celda)] = col_idx

        # --- CORRECCIÓN: DETECTAR LA COLUMNA DE DESCRIPCIÓN ---
        col_maquina_df = None
        for col_df in df_bd.columns:
            col_df_norm = normalizar_texto(col_df)
            # Buscamos "descripcion" de forma estricta para extraer el nombre de la máquina
            if "descripcion" in col_df_norm and "motivo" not in col_df_norm:
                col_maquina_df = col_df
                break

        # 4. Iterar por cada día para crear o reemplazar su hoja correspondiente
        for dia in dias_unicos:
            dia_str = str(dia).zfill(2)

            if mes_num:
                mes_str = str(mes_num).zfill(2)
                nombre_hoja_dia = f"{dia_str}-{mes_str}"
            else:
                nombre_hoja_dia = f"Día {dia_str}"

            if nombre_hoja_dia in wb.sheetnames:
                del wb[nombre_hoja_dia]

            ws_nuevo_dia = wb.copy_worksheet(ws_plantilla_dia)
            ws_nuevo_dia.title = nombre_hoja_dia

            # Filtrar el DataFrame para obtener solo las filas de este día específico
            df_dia = df_bd[df_bd["Desde"].dt.day == dia].copy()

            # Aseguramos que la columna Duración sea numérica
            df_dia["Duración"] = pd.to_numeric(
                df_dia["Duración"], errors="coerce"
            ).fillna(0)

            # --- CÁLCULO DE SUMAS: MOTIVOS ---
            resumen_motivos = (
                df_dia.groupby("Motivo")["Duración"].sum().to_dict()
            )
            resumen_motivos_limpio = {
                normalizar_texto(k): float(v) for k, v in resumen_motivos.items()
            }

            # --- CÁLCULO DE SUMAS: MÁQUINAS (DESCRIPCIÓN) ---
            resumen_maquinas_limpio = {}
            if col_maquina_df:
                resumen_maquinas = (
                    df_dia.groupby(col_maquina_df)["Duración"].sum().to_dict()
                )
                resumen_maquinas_limpio = {
                    normalizar_texto(k): float(v)
                    for k, v in resumen_maquinas.items()
                }

            # Los datos comienzan justo en la fila siguiente a los encabezados
            fila_escritura = fila_encabezados + 1

            # 5. Escribir los datos en las celdas correspondientes (Tabla Izquierda)
            for _, fila_datos in df_dia.iterrows():
                for nombre_col in df_dia.columns:
                    nombre_col_limpio = normalizar_texto(nombre_col)

                    if nombre_col_limpio in mapeo_columnas:
                        col_destino_idx = mapeo_columnas[nombre_col_limpio]
                        valor = fila_datos[nombre_col]

                        if pd.api.types.is_datetime64_any_dtype(
                            df_dia[nombre_col]
                        ):
                            valor = (
                                valor.strftime("%Y-%m-%d %H:%M:%S")
                                if pd.notnull(valor)
                                else ""
                            )
                        elif pd.isna(valor):
                            valor = ""

                        ws_nuevo_dia.cell(
                            row=fila_escritura,
                            column=col_destino_idx,
                            value=valor,
                        )

                fila_escritura += 1

            # --- PROCESAMIENTO DE REPORTES DE RESUMEN ---
            col_resumen_motivo = None
            col_resumen_maquina = None

            # 1. Identificar las coordenadas de las columnas de resumen en la plantilla
            for c in range(1, ws_nuevo_dia.max_column + 1):
                val_encabezado = ws_nuevo_dia.cell(
                    row=fila_encabezados, column=c
                ).value
                texto_encabezado = normalizar_texto(val_encabezado)

                if texto_encabezado == "resumen motivo":
                    col_resumen_motivo = c
                elif texto_encabezado == "maquina":
                    col_resumen_maquina = c

            # 2. Rellenar Resumen de Motivos
            if col_resumen_motivo is not None:
                for r in range(fila_encabezados + 1, ws_nuevo_dia.max_row + 1):
                    val_celda = ws_nuevo_dia.cell(
                        row=r, column=col_resumen_motivo
                    ).value
                    if val_celda is None or str(val_celda).strip() == "":
                        continue

                    texto_motivo = normalizar_texto(val_celda)
                    total_horas = resumen_motivos_limpio.get(texto_motivo, 0.0)
                    ws_nuevo_dia.cell(
                        row=r, column=col_resumen_motivo + 1, value=total_horas
                    )

            # 3. Rellenar Resumen de Máquinas (Buscando lo acumulado de la columna 'Descripción')
            if col_resumen_maquina is not None:
                for r in range(fila_encabezados + 1, ws_nuevo_dia.max_row + 1):
                    val_celda = ws_nuevo_dia.cell(
                        row=r, column=col_resumen_maquina
                    ).value
                    if val_celda is None or str(val_celda).strip() == "":
                        continue

                    texto_maquina = normalizar_texto(val_celda)
                    texto_maquina_limpio = texto_maquina.replace("-", " ")

                    total_horas = 0.0
                    for k_pandas, v_horas in resumen_maquinas_limpio.items():
                        k_pandas_limpio = k_pandas.replace("-", " ")
                        if (
                            texto_maquina_limpio in k_pandas_limpio
                            or k_pandas_limpio in texto_maquina_limpio
                        ):
                            total_horas = v_horas
                            break

                    ws_nuevo_dia.cell(
                        row=r, column=col_resumen_maquina + 1, value=total_horas
                    )

    except Exception as e:
        raise Exception(
            f"Error en la segmentación diaria por plantilla_dia: {e}"
        )
