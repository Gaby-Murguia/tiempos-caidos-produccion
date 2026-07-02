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

    vuelca los registros, calcula los resúmenes y genera una matriz dinámica de
    Máquinas vs Motivos Activos.
    """
    try:
        df_bd["Desde"] = pd.to_datetime(df_bd["Desde"], errors="coerce")
        dias_unicos = sorted(df_bd["Desde"].dt.day.unique())

        wb = writer.book

        if "plantilla_dia" not in wb.sheetnames:
            raise KeyError(
                "No se encontró la hoja 'plantilla_dia' en el archivo de destino. "
                "Asegúrate de que la pestaña exista y se llame exactamente así."
            )

        ws_plantilla_dia = wb["plantilla_dia"]

        mapeo_columnas = {}
        for col_idx in range(1, ws_plantilla_dia.max_column + 1):
            valor_celda = ws_plantilla_dia.cell(
                row=fila_encabezados, column=col_idx
            ).value
            if valor_celda is not None:
                mapeo_columnas[normalizar_texto(valor_celda)] = col_idx

        col_maquina_df = None
        for col_df in df_bd.columns:
            col_df_norm = normalizar_texto(col_df)
            if "descripcion" in col_df_norm and "motivo" not in col_df_norm:
                col_maquina_df = col_df
                break

        map_abreviaturas = {
            "programacion": "PROG",
            "mantenimiento": "MTTO",
            "grabados": "GRAB",
            "manufactura": "MNF",
            "tintas": "TIN",
            "material": "MAT",
        }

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

            df_dia = df_bd[df_bd["Desde"].dt.day == dia].copy()

            df_dia["Duración"] = pd.to_numeric(
                df_dia["Duración"], errors="coerce"
            ).fillna(0)

            suma_tiempo_total = float(df_dia["Duración"].sum())
            conteo_total_eventos = int(len(df_dia))

            resumen_motivos = (
                df_dia.groupby("Motivo")["Duración"].sum().to_dict()
            )
            resumen_motivos_limpio = {
                normalizar_texto(k): float(v) for k, v in resumen_motivos.items()
            }

            resumen_maquinas_limpio = {}
            if col_maquina_df:
                resumen_maquinas = (
                    df_dia.groupby(col_maquina_df)["Duración"].sum().to_dict()
                )
                resumen_maquinas_limpio = {
                    normalizar_texto(k): float(v)
                    for k, v in resumen_maquinas.items()
                }

            fila_escritura = fila_encabezados + 1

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

            col_resumen_motivo = None
            col_resumen_maquina = None

            for c in range(1, ws_nuevo_dia.max_column + 1):
                val_encabezado = ws_nuevo_dia.cell(
                    row=fila_encabezados, column=c
                ).value
                texto_encabezado = normalizar_texto(val_encabezado)

                if texto_encabezado == "resumen motivo":
                    col_resumen_motivo = c
                elif texto_encabezado == "maquina":
                    col_resumen_maquina = c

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

            if col_resumen_maquina is not None:
                for r in range(fila_encabezados + 1, ws_nuevo_dia.max_row + 1):
                    val_celda = ws_nuevo_dia.cell(
                        row=r, column=col_resumen_maquina
                    ).value
                    if val_celda is None or str(val_celda).strip() == "":
                        continue
                    texto_maquina = normalizar_texto(val_celda)
                    total_horas = resumen_maquinas_limpio.get(
                        texto_maquina, 0.0
                    )
                    ws_nuevo_dia.cell(
                        row=r, column=col_resumen_maquina + 1, value=total_horas
                    )

            # --- NUEVA ESTRATEGIA: MATRIZ DE MOTIVOS Y MÁQUINAS 100% DINÁMICAS ---
            if col_maquina_df and not df_dia.empty:
                df_matriz = (
                    df_dia.groupby([col_maquina_df, "Motivo"])["Duración"]
                    .sum()
                    .unstack(fill_value=0)
                )

                matriz_fila_inicio = None
                matriz_col_inicio = None

                for r in range(1, ws_nuevo_dia.max_row + 1):
                    for c in range(1, ws_nuevo_dia.max_column + 1):
                        val = ws_nuevo_dia.cell(row=r, column=c).value
                        if val and normalizar_texto(val) == "matriz":
                            matriz_fila_inicio = r
                            matriz_col_inicio = c
                            break
                    if matriz_fila_inicio is not None:
                        break

                if (
                    matriz_fila_inicio is not None
                    and matriz_col_inicio is not None
                ):
                    # 1. LIMPIAR TODO EL BLOQUE COMPLETO DE LA MATRIZ ANTERIOR
                    # Limpiamos cabeceras viejas a la derecha de "Matriz"
                    for c in range(
                        matriz_col_inicio + 1, ws_nuevo_dia.max_column + 1
                    ):
                        ws_nuevo_dia.cell(
                            row=matriz_fila_inicio, column=c, value=""
                        )

                    # Limpiamos el cuerpo completo de las filas inferiores
                    for r in range(
                        matriz_fila_inicio + 1, ws_nuevo_dia.max_row + 1
                    ):
                        val_izq = ws_nuevo_dia.cell(
                            row=r, column=matriz_col_inicio
                        ).value
                        if val_izq and normalizar_texto(val_izq) == "total":
                            # Limpiamos también la fila de TOTAL viejos antes de reescribirla
                            for c in range(
                                matriz_col_inicio, ws_nuevo_dia.max_column + 1
                            ):
                                ws_nuevo_dia.cell(row=r, column=c, value="")
                            break
                        for c in range(
                            matriz_col_inicio, ws_nuevo_dia.max_column + 1
                        ):
                            ws_nuevo_dia.cell(row=r, column=c, value="")

                    # 2. ESCRIBIR CABECERAS HORIZONTALES CON MOTIVOS DEL DÍA
                    lista_motivos_activos = df_matriz.columns.tolist()
                    columnas_matriz_motivos = {}

                    for idx_mot, mot in enumerate(lista_motivos_activos):
                        col_destino = matriz_col_inicio + 1 + idx_mot
                        mot_norm = normalizar_texto(mot)
                        abrev = map_abreviaturas.get(
                            mot_norm, str(mot).upper()[:4]
                        )

                        ws_nuevo_dia.cell(
                            row=matriz_fila_inicio,
                            column=col_destino,
                            value=abrev,
                        )
                        columnas_matriz_motivos[mot_norm] = col_destino

                    col_total_horizontal = (
                        matriz_col_inicio + 1 + len(lista_motivos_activos)
                    )

                    ws_nuevo_dia.cell(row=matriz_fila_inicio,column=col_total_horizontal,value="TOTAL",)

                    # 3. ESCRIBIR FILAS DE MÁQUINAS Y CRUCE DE DATOS
                    from openpyxl.styles import Border, PatternFill, Side

                    relleno_gris = PatternFill(
                        start_color="D9D9D9",
                        end_color="D9D9D9",
                        fill_type="solid",
                    )
                    relleno_azul_gris = PatternFill(
                        start_color="D6DCE4",
                        end_color="D6DCE4",
                        fill_type="solid",
                    )

                    relleno_gran_total = PatternFill(
                        start_color="F8CBA9",
                        end_color="F8CBA9",
                        fill_type="solid",
                    )

                    borde_delgado = Side(border_style="thin", color="000000")
                    estilo_borde = Border(
                        left=borde_delgado,
                        right=borde_delgado,
                        top=borde_delgado,
                        bottom=borde_delgado,
                    )

                    lista_motivos_activos = df_matriz.columns.tolist()
                    columnas_matriz_motivos = {}

                    for idx_mot, mot in enumerate(lista_motivos_activos):
                        col_destino = matriz_col_inicio + 1 + idx_mot
                        mot_norm = normalizar_texto(mot)
                        abrev = map_abreviaturas.get(
                            mot_norm, str(mot).upper()[:4]
                        )

                        celda_h = ws_nuevo_dia.cell(
                            row=matriz_fila_inicio,
                            column=col_destino,
                            value=abrev,
                        )
                        celda_h.fill = relleno_azul_gris
                        celda_h.border = estilo_borde
                        columnas_matriz_motivos[mot_norm] = col_destino

                    col_total_horizontal = (
                        matriz_col_inicio + 1 + len(lista_motivos_activos)
                    )
                    celda_encabezado_total = ws_nuevo_dia.cell(
                        row=matriz_fila_inicio,
                        column=col_total_horizontal,
                        value="TOTAL",
                    )
                    celda_encabezado_total.fill = relleno_gris
                    celda_encabezado_total.border = estilo_borde

                    fila_actual = matriz_fila_inicio + 1
                    for maquina_nom, fila_series in df_matriz.iterrows():
                        celda_maq = ws_nuevo_dia.cell(
                            row=fila_actual,
                            column=matriz_col_inicio,
                            value=maquina_nom,
                        )
                        celda_maq.fill = relleno_azul_gris
                        celda_maq.border = estilo_borde

                        # UBICACIÓN CORRECTA: Se inicializa aquí para evitar el NameError
                        suma_horizontal = 0.0

                        for mot_df in df_matriz.columns:
                            horas_celda = float(fila_series[mot_df])
                            suma_horizontal += horas_celda
                            mot_df_norm = normalizar_texto(mot_df)

                            if mot_df_norm in columnas_matriz_motivos:
                                col_destino = columnas_matriz_motivos[
                                    mot_df_norm
                                ]
                                celda_data = ws_nuevo_dia.cell(
                                    row=fila_actual,
                                    column=col_destino,
                                    value=(
                                        horas_celda if horas_celda > 0 else ""
                                    ),
                                )
                                celda_data.border = estilo_borde

                        celda_tot_horiz = ws_nuevo_dia.cell(
                            row=fila_actual,
                            column=col_total_horizontal,
                            value=suma_horizontal,
                        )
                        celda_tot_horiz.fill = relleno_gris
                        celda_tot_horiz.border = estilo_borde
                        fila_actual += 1

                    # 4. CREAR Y RELLENAR LA FILA FINAL DE TOTALES EN SU NUEVA POSICIÓN
                    celda_tot_vert_titulo = ws_nuevo_dia.cell(
                        row=fila_actual, column=matriz_col_inicio, value="TOTAL"
                    )
                    celda_tot_vert_titulo.fill = relleno_gris
                    celda_tot_vert_titulo.border = estilo_borde

                    for mot_df_norm, col_destino in columnas_matriz_motivos.items():
                        total_vert = resumen_motivos_limpio.get(
                            mot_df_norm, 0.0
                        )
                        celda_tot_vert = ws_nuevo_dia.cell(
                            row=fila_actual,
                            column=col_destino,
                            value=total_vert,
                        )
                        celda_tot_vert.fill = relleno_gris
                        celda_tot_vert.border = estilo_borde

                    celda_gran_total = ws_nuevo_dia.cell(
                        row=fila_actual,
                        column=col_total_horizontal,
                        value=suma_tiempo_total,
                    )
                    celda_gran_total.fill = relleno_gran_total
                    celda_gran_total.border = estilo_borde


            # --- BUSCAR Y RELLENAR TIEMPO TOTAL Y TOTAL DE EVENTOS INDEPENDIENTES ---
            for r in range(1, ws_nuevo_dia.max_row + 1):
                for c in range(1, ws_nuevo_dia.max_column + 1):
                    val_celda = ws_nuevo_dia.cell(row=r, column=c).value
                    texto_celda = normalizar_texto(val_celda)

                    if texto_celda == "tiempo total":
                        ws_nuevo_dia.cell(
                            row=r, column=c + 1, value=suma_tiempo_total
                        )
                    elif texto_celda == "total de eventos":
                        ws_nuevo_dia.cell(
                            row=r, column=c + 1, value=conteo_total_eventos
                        )

    except Exception as e:
        raise Exception(
            f"Error en la segmentación diaria por plantilla_dia: {e}"
        )

