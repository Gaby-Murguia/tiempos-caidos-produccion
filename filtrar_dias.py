"""
Módulo para la separación de datos diarios en base a una plantilla de Excel.
Requiere: pip install pandas openpyxl
"""

import unicodedata
import pandas as pd
from openpyxl.styles import Border, PatternFill, Side


def normalizar_texto(texto):
    """Quita acentos, eñes, espacios extras y homologa a minúsculas de forma robusta."""
    if texto is None:
        return ""
    texto_limpio = (
        unicodedata.normalize("NFKD", str(texto))
        .encode("ASCII", "ignore")
        .decode("utf-8")
    )
    return texto_limpio.strip().lower()


def filtrar_dias(writer, df_bd, fila_encabezados=1, mes_num=""):
    """Toma el DataFrame de la BD, duplica la hoja 'plantilla_dia' para cada día único,

    vuelca los registros, calcula los resúmenes dinámicos ordenados de mayor a menor
    y genera una matriz dinámica de Máquinas vs Motivos Activos.
    """
    try:
        # Asegurar formato de fecha y extraer días
        df_bd["Desde"] = pd.to_datetime(df_bd["Desde"], errors="coerce")
        df_bd = df_bd.dropna(subset=["Desde"])
        dias_unicos = sorted(df_bd["Desde"].dt.day.unique())

        wb = writer.book

        if "plantilla_dia" not in wb.sheetnames:
            raise KeyError(
                "No se encontró la hoja 'plantilla_dia' en el archivo de destino. "
                "Asegúrate de que la pestaña exista y se llame exactamente así."
            )

        ws_plantilla_dia = wb["plantilla_dia"]

        # Mapeo de columnas de la plantilla original
        mapeo_columnas = {}
        for col_idx in range(1, ws_plantilla_dia.max_column + 1):
            valor_celda = ws_plantilla_dia.cell(
                row=fila_encabezados, column=col_idx
            ).value
            if valor_celda is not None:
                mapeo_columnas[normalizar_texto(valor_celda)] = col_idx

        # Identificar columna de Máquina de manera flexible en el DataFrame
        col_maquina_df = None
        for col_df in df_bd.columns:
            col_df_norm = normalizar_texto(col_df)
            if "descripcion" in col_df_norm and "motivo" not in col_df_norm:
                col_maquina_df = col_df
                break
        if not col_maquina_df:
            for col_df in df_bd.columns:
                if normalizar_texto(col_df) == "maquina":
                    col_maquina_df = col_df
                    break

        # Diccionario de abreviaturas para la matriz inferior
        map_abreviaturas = {
            "programacion": "PROG",
            "mantenimiento": "MTTO",
            "grabados": "GRAB",
            "manufactura": "MNF",
            "tintas": "TIN",
            "material": "MAT",
        }

        # DEFINICIÓN GLOBAL DE ESTILOS
        relleno_gris = PatternFill(
            start_color="D9D9D9", end_color="D9D9D9", fill_type="solid"
        )
        relleno_azul_gris = PatternFill(
            start_color="D6DCE4", end_color="D6DCE4", fill_type="solid"
        )
        relleno_gran_total = PatternFill(
            start_color="F8CBA9", end_color="F8CBA9", fill_type="solid"
        )

        borde_delgado = Side(border_style="thin", color="000000")
        estilo_borde = Border(
            left=borde_delgado,
            right=borde_delgado,
            top=borde_delgado,
            bottom=borde_delgado,
        )

        # Procesar cada día único detectado
        for dia in dias_unicos:
            dia_str = str(dia).zfill(2)

            if mes_num:
                nombre_hoja_dia = f"{dia_str}-{str(mes_num).zfill(2)}"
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

            # Cálculos de control global
            suma_tiempo_total = float(df_dia["Duración"].sum())
            conteo_total_eventos = int(len(df_dia))

            if df_dia.empty:
                continue

            # 1. Volcar los registros individuales del día actual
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

            # 2. Localizar dónde están ubicados los encabezados de resumen y matriz
            col_resumen_motivo = None
            col_resumen_maquina = None
            matriz_fila_inicio = None
            matriz_col_inicio = None

            for r in range(1, ws_nuevo_dia.max_row + 1):
                for c in range(1, ws_nuevo_dia.max_column + 1):
                    val = ws_nuevo_dia.cell(row=r, column=c).value
                    if val is not None:
                        texto_val = normalizar_texto(val)
                        if texto_val == "resumen motivo":
                            col_resumen_motivo = c
                        elif texto_val == "maquina":
                            col_resumen_maquina = c
                        elif texto_val == "matriz":
                            matriz_fila_inicio = r
                            matriz_col_inicio = c
            # =========================================================================
            # 3. TABLA DINÁMICA: RESUMEN DE MOTIVOS (CON LIMPIEZA PROFUNDA Y ORDENADO)
            # =========================================================================
            if col_resumen_motivo is not None:
                for r_del in range(fila_encabezados + 1, ws_nuevo_dia.max_row + 1):
                    val_check = ws_nuevo_dia.cell(row=r_del, column=col_resumen_motivo).value
                    if val_check and normalizar_texto(val_check) == "matriz":
                        break
                    ws_nuevo_dia.cell(row=r_del, column=col_resumen_motivo, value="")
                    ws_nuevo_dia.cell(row=r_del, column=col_resumen_motivo + 1, value="")
                    ws_nuevo_dia.cell(row=r_del, column=col_resumen_motivo).fill = PatternFill(fill_type=None)
                    ws_nuevo_dia.cell(row=r_del, column=col_resumen_motivo).border = Border()
                    ws_nuevo_dia.cell(row=r_del, column=col_resumen_motivo + 1).fill = PatternFill(fill_type=None)
                    ws_nuevo_dia.cell(row=r_del, column=col_resumen_motivo + 1).border = Border()

                fila_actual_mot = fila_encabezados + 1
                suma_resumen_motivos = 0.0

                df_resumen_motivos = df_dia.groupby("Motivo")["Duración"].sum().reset_index()
                df_resumen_motivos = df_resumen_motivos.sort_values(by="Duración", ascending=False)

                for _, sub_row in df_resumen_motivos.iterrows():
                    motivo_act = sub_row["Motivo"]
                    horas_mot = float(sub_row["Duración"])
                    if horas_mot > 0:
                        celda_m_nom = ws_nuevo_dia.cell(row=fila_actual_mot, column=col_resumen_motivo, value=str(motivo_act))
                        celda_m_val = ws_nuevo_dia.cell(row=fila_actual_mot, column=col_resumen_motivo + 1, value=horas_mot)
                        celda_m_nom.border = estilo_borde
                        celda_m_val.border = estilo_borde
                        suma_resumen_motivos += horas_mot
                        fila_actual_mot += 1

                celda_lbl_mot = ws_nuevo_dia.cell(row=fila_actual_mot, column=col_resumen_motivo, value="TOTAL")
                celda_val_mot = ws_nuevo_dia.cell(row=fila_actual_mot, column=col_resumen_motivo + 1, value=suma_resumen_motivos)
                celda_lbl_mot.fill = relleno_gris
                celda_lbl_mot.border = estilo_borde
                celda_val_mot.fill = relleno_gran_total
                celda_val_mot.border = estilo_borde

            # =========================================================================
            # 4. TABLA DINÁMICA: RESUMEN DE MÁQUINAS (CON LIMPIEZA PROFUNDA Y ORDENADO)
            # =========================================================================
            if col_resumen_maquina is not None and col_maquina_df:
                for r_del in range(fila_encabezados + 1, ws_nuevo_dia.max_row + 1):
                    val_check = ws_nuevo_dia.cell(row=r_del, column=col_resumen_maquina).value
                    if val_check and normalizar_texto(val_check) == "totales":
                        break
                    ws_nuevo_dia.cell(row=r_del, column=col_resumen_maquina, value="")
                    ws_nuevo_dia.cell(row=r_del, column=col_resumen_maquina + 1, value="")
                    ws_nuevo_dia.cell(row=r_del, column=col_resumen_maquina).fill = PatternFill(fill_type=None)
                    ws_nuevo_dia.cell(row=r_del, column=col_resumen_maquina).border = Border()
                    ws_nuevo_dia.cell(row=r_del, column=col_resumen_maquina + 1).fill = PatternFill(fill_type=None)
                    ws_nuevo_dia.cell(row=r_del, column=col_resumen_maquina + 1).border = Border()

                fila_actual_maq = fila_encabezados + 1
                suma_resumen_maquinas = 0.0

                df_resumen_maquinas = df_dia.groupby(col_maquina_df)["Duración"].sum().reset_index()
                df_resumen_maquinas = df_resumen_maquinas.sort_values(by="Duración", ascending=False)

                for _, sub_row in df_resumen_maquinas.iterrows():
                    maq_act = sub_row[col_maquina_df]
                    horas_maq = float(sub_row["Duración"])
                    if horas_maq > 0:
                        celda_q_nom = ws_nuevo_dia.cell(row=fila_actual_maq, column=col_resumen_maquina, value=str(maq_act))
                        celda_q_val = ws_nuevo_dia.cell(row=fila_actual_maq, column=col_resumen_maquina + 1, value=horas_maq)
                        celda_q_nom.border = estilo_borde
                        celda_q_val.border = estilo_borde
                        suma_resumen_maquinas += horas_maq
                        fila_actual_maq += 1

                celda_lbl_maq = ws_nuevo_dia.cell(row=fila_actual_maq, column=col_resumen_maquina, value="TOTAL")
                celda_val_maq = ws_nuevo_dia.cell(row=fila_actual_maq, column=col_resumen_maquina + 1, value=suma_resumen_maquinas)
                celda_lbl_maq.fill = relleno_gris
                celda_lbl_maq.border = estilo_borde
                celda_val_maq.fill = relleno_gran_total
                celda_val_maq.border = estilo_borde

                        # =========================================================================
            # 5. MATRIZ DE MOTIVOS Y MÁQUINAS 100% DINÁMICAS (ORDENADO POR FILAS Y COLUMNAS)
            # =========================================================================
            if col_maquina_df and not df_dia.empty:
                df_matriz = (
                    df_dia.groupby([col_maquina_df, "Motivo"])["Duración"]
                    .sum()
                    .unstack(fill_value=0)
                )

                # NUEVO: Ordenar las columnas (Motivos) de mayor a menor impacto global en el día
                suma_columnas = df_matriz.sum(axis=0).sort_values(ascending=False)
                df_matriz = df_matriz[suma_columnas.index]

                # NUEVO: Ordenar las filas (Máquinas) de mayor a menor impacto global en el día
                suma_filas = df_matriz.sum(axis=1).sort_values(ascending=False)
                df_matriz = df_matriz.reindex(suma_filas.index)

                if (
                    matriz_fila_inicio is not None
                    and matriz_col_inicio is not None
                ):
                    lista_motivos_activos = df_matriz.columns.tolist()
                    columnas_matriz_motivos = {}
                    ancho_matriz_total = len(lista_motivos_activos) + 2

                    # RESTAURACIÓN: Limpieza original del archivo base con freno seguro al detectar "total"
                    for r_del in range(matriz_fila_inicio + 1, ws_nuevo_dia.max_row + 1):
                        val_izq = ws_nuevo_dia.cell(row=r_del, column=matriz_col_inicio).value
                        if val_izq and normalizar_texto(val_izq) == "total":
                            for c_del in range(matriz_col_inicio, matriz_col_inicio + ancho_matriz_total):
                                ws_nuevo_dia.cell(row=r_del, column=c_del, value="")
                            break
                        for c_del in range(matriz_col_inicio, matriz_col_inicio + ancho_matriz_total):
                            ws_nuevo_dia.cell(row=r_del, column=c_del, value="")

                    # Escribir cabeceras horizontales con los motivos del día ordenados
                    for idx_mot, mot in enumerate(lista_motivos_activos):
                        col_destino = matriz_col_inicio + 1 + idx_mot
                        mot_norm = normalizar_texto(mot)
                        abrev = map_abreviaturas.get(mot_norm, str(mot).upper()[:4])

                        celda_h = ws_nuevo_dia.cell(row=matriz_fila_inicio, column=col_destino, value=abrev)
                        celda_h.fill = relleno_azul_gris
                        celda_h.border = estilo_borde
                        columnas_matriz_motivos[mot_norm] = col_destino

                    col_total_horizontal = (matriz_col_inicio + 1 + len(lista_motivos_activos))
                    celda_encabezado_total = ws_nuevo_dia.cell(row=matriz_fila_inicio, column=col_total_horizontal, value="TOTAL")
                    celda_encabezado_total.fill = relleno_gris
                    celda_encabezado_total.border = estilo_borde

                    # Escribir filas de máquinas ordenadas y cruce de datos
                    fila_actual = matriz_fila_inicio + 1
                    for maquina_nom, fila_series in df_matriz.iterrows():
                        celda_maq = ws_nuevo_dia.cell(row=fila_actual, column=matriz_col_inicio, value=maquina_nom)
                        celda_maq.fill = relleno_azul_gris
                        celda_maq.border = estilo_borde

                        suma_horizontal = 0.0

                        for mot_df in df_matriz.columns:
                            horas_celda = float(fila_series[mot_df])
                            suma_horizontal += horas_celda
                            mot_df_norm = normalizar_texto(mot_df)

                            if mot_df_norm in columnas_matriz_motivos:
                                col_destino = columnas_matriz_motivos[mot_df_norm]
                                celda_data = ws_nuevo_dia.cell(row=fila_actual, column=col_destino, value=(horas_celda if horas_celda > 0 else ""))
                                celda_data.border = estilo_borde

                        celda_tot_horiz = ws_nuevo_dia.cell(row=fila_actual, column=col_total_horizontal, value=suma_horizontal)
                        celda_tot_horiz.fill = relleno_gris
                        celda_tot_horiz.border = estilo_borde
                        fila_actual += 1

                    # Crear y rellenar la fila final de Totales Verticales de la Matriz ordenados
                    celda_tot_vert_titulo = ws_nuevo_dia.cell(row=fila_actual, column=matriz_col_inicio, value="TOTAL")
                    celda_tot_vert_titulo.fill = relleno_gris
                    celda_tot_vert_titulo.border = estilo_borde

                    resumen_motivos_limpio = {}
                    for motivo_act, df_sub in df_dia.groupby("Motivo"):
                        resumen_motivos_limpio[normalizar_texto(motivo_act)] = float(df_sub["Duración"].sum())

                    for (mot_df_norm, col_destino) in columnas_matriz_motivos.items():
                        total_vert = resumen_motivos_limpio.get(mot_df_norm, 0.0)
                        celda_tot_vert = ws_nuevo_dia.cell(row=fila_actual, column=col_destino, value=total_vert)
                        celda_tot_vert.fill = relleno_gris
                        celda_tot_vert.border = estilo_borde

                    celda_gran_total = ws_nuevo_dia.cell(row=fila_actual, column=col_total_horizontal, value=suma_tiempo_total)
                    celda_gran_total.fill = relleno_gran_total
                    celda_gran_total.border = estilo_borde


            # =========================================================================
            # 6. INCRUSTADO DE DATOS: Tabla Totales Global (Tiempo vs Eventos)
            # =========================================================================
            
            for r in range(1, ws_nuevo_dia.max_row + 1):
                for c in range(1, ws_nuevo_dia.max_column + 1):
                    val_celda = ws_nuevo_dia.cell(row=r, column=c).value
                    if val_celda is not None:
                        texto_celda = normalizar_texto(val_celda)
                        if texto_celda == "tiempo":
                            celda_tot_t = ws_nuevo_dia.cell(row=r, column=c + 1, value=suma_tiempo_total)
                            celda_tot_t.border = estilo_borde
                        elif texto_celda == "eventos":
                            celda_tot_e = ws_nuevo_dia.cell(row=r, column=c + 1, value=conteo_total_eventos)
                            celda_tot_e.border = estilo_borde

        print("Separación por días procesada correctamente sin errores.")

    except Exception as e:
        print(f"Error crítico en el proceso: {str(e)}")
        raise e
