"""
Módulo para consolidar sumatorias mensuales y eventos desglosados en el libro abierto 'TOTAL ANUAL'
utilizando xlwings para interactuar con la sesión activa de Excel.
Garantiza que la sumatoria final corresponda únicamente a los elementos listados en la tabla de Excel.
Requiere: pip install pandas xlwings
"""

import unicodedata
import pandas as pd
import xlwings as xw


def normalizar_texto(texto):
    """Quita acentos, eñes, espacios extras y homologa a minúsculas."""
    if texto is None:
        return ""
    texto_limpio = (
        unicodedata.normalize("NFKD", str(texto))
        .encode("ASCII", "ignore")
        .decode("utf-8")
    )
    return texto_limpio.strip().lower()


def procesar_total_mensual(ruta_mes_xlsx, mes_abreviado, conteo_eventos):
    """Lee la BD del mes seleccionado, valida las columnas en Excel y actualiza

    en tiempo real calculando las sumatorias estrictas de la tabla física.
    """
    try:
        print(f"Leyendo origen de datos: {ruta_mes_xlsx}")

        # 1. Cargar el archivo de origen (ej. INTERRUPCIONES-MAYO-2026)
        df_origen = pd.read_excel(ruta_mes_xlsx, sheet_name="BD")

        df_origen["Duración"] = pd.to_numeric(
            df_origen["Duración"], errors="coerce"
        ).fillna(0)

        # Detectar la columna de máquinas de forma flexible
        col_maquina_df = None
        for col_df in df_origen.columns:
            if col_df == "Descripción":
                col_maquina_df = col_df
                break

        if not col_maquina_df:
            for col_df in df_origen.columns:
                col_df_norm = normalizar_texto(col_df)
                if "descripcion" in col_df_norm and "motivo" not in col_df_norm:
                    col_maquina_df = col_df
                    break

        if not col_maquina_df:
            for col_df in df_origen.columns:
                if normalizar_texto(col_df) == "maquina":
                    col_maquina_df = col_df
                    break

        if not col_maquina_df:
            raise KeyError(
                "No se localizó la columna de Máquinas en la BD de origen."
            )

        # 2. Calcular sumatorias (sum) Y conteos (count) detallados usando Pandas
        g_maq = df_origen.groupby(col_maquina_df)["Duración"].agg(["sum", "count"])
        dict_maq_horas = {normalizar_texto(k): float(v) for k, v in g_maq["sum"].to_dict().items()}
        dict_maq_eventos = {normalizar_texto(k): int(v) for k, v in g_maq["count"].to_dict().items()}

        g_mot = df_origen.groupby("Motivo")["Duración"].agg(["sum", "count"])
        dict_mot_horas = {normalizar_texto(k): float(v) for k, v in g_mot["sum"].to_dict().items()}
        dict_mot_eventos = {normalizar_texto(k): int(v) for k, v in g_mot["count"].to_dict().items()}

        # 3. Conectarse a la instancia de Excel abierta en tu pantalla con protección de errores
        print("Conectando con el libro de Excel abierto en pantalla...")
        try:
            wb_anual = xw.books.active
        except Exception:
            raise Exception(
                "No se detecto ningun libro de Excel abierto en pantalla. " +
                "\n\nPara consolidar los datos mensuales en la tabla anual, asegurate de " +
                "abrir primero tu archivo central 'Interrupciones 2026' antes de ejecutar el procesamiento."
            )

        if "TOTAL ANUAL" not in [sheet.name for sheet in wb_anual.sheets]:
            raise KeyError(
                "El libro de Excel activo en tu pantalla no contiene la pestaña 'TOTAL ANUAL'. " +
                "\n\nAsegurate de que estas posicionado sobre el archivo correcto de Interrupciones Anuales."
            )

        ws_anual = wb_anual.sheets["TOTAL ANUAL"]

        fila_inicio_maquinas = None
        fila_inicio_motivos = None
        columna_mes_destino = None

        col_maquinas_eje = None
        col_motivos_eje = None

        mes_buscado = normalizar_texto(mes_abreviado)
        # 4. Escanear la hoja para identificar las posiciones exactas de las tablas y el mes
        matriz_valores = ws_anual.range((1, 1), (100, 20)).value

        for r_idx, fila in enumerate(matriz_valores, start=1):
            for c_idx, val in enumerate(fila, start=1):
                if val is not None:
                    txt_norm = normalizar_texto(val)

                    if txt_norm == "maquina" and col_maquinas_eje is None:
                        fila_inicio_maquinas = r_idx
                        col_maquinas_eje = c_idx
                    elif txt_norm == "motivo" and col_motivos_eje is None:
                        fila_inicio_motivos = r_idx
                        col_motivos_eje = c_idx
                    elif txt_norm == "maq." or txt_norm == "mot.":
                        continue
                    elif mes_buscado in txt_norm and ("hrs" in txt_norm or "tiempo" in txt_norm):
                        columna_mes_destino = c_idx

        # Respaldo: Si las cabeceras no tienen "Hrs.", busca la columna simple por el nombre del mes
        if not columna_mes_destino:
            for r_idx, fila in enumerate(matriz_valores, start=1):
                for c_idx, val in enumerate(fila, start=1):
                    if val is not None:
                        txt_norm = normalizar_texto(val)
                        if txt_norm == "maq." or txt_norm == "mot.":
                            continue
                        if txt_norm == mes_buscado:
                            columna_mes_destino = c_idx
                            break

        if not columna_mes_destino:
            raise ValueError(
                f"No se encontró la columna de horas para el mes '{mes_abreviado}' en la cabecera."
            )

        # VALIDACIÓN ESTRICTA: Verificar que la columna de eventos exista al lado derecho
        celda_cabecera_eventos = ws_anual.cells(fila_inicio_maquinas - 1 if fila_inicio_maquinas > 1 else 1, columna_mes_destino + 1).value
        if not celda_cabecera_eventos:
            for r_check in range(1, 10):
                val_check = ws_anual.cells(r_check, columna_mes_destino + 1).value
                if val_check and ("ev" in normalizar_texto(val_check) or "eventos" in normalizar_texto(val_check)):
                    celda_cabecera_eventos = val_check
                    break

        txt_ev_norm = normalizar_texto(celda_cabecera_eventos)
        if "ev" not in txt_ev_norm and "eventos" not in txt_ev_norm:
            raise ValueError(
                f"ERROR ESTRUCTURAL: No se localizó la columna de eventos (Ev.) al lado derecho "
                f"de la columna de horas del mes '{mes_abreviado}'. El proceso se detuvo para proteger tu archivo."
            )

        # 5. VOLCAR HORAS Y EVENTOS DESGLOSADOS EN LA TABLA MÁQUINAS (SUMA ESTRICTA DE LISTADO)
        if fila_inicio_maquinas and col_maquinas_eje:
            r = fila_inicio_maquinas + 1
            acumulador_horas_maq = 0.0
            
            while True:
                val_maq = ws_anual.cells(r, col_maquinas_eje).value
                txt_maq_norm = normalizar_texto(val_maq)

                if (
                    val_maq is None
                    or txt_maq_norm == "totales"
                    or txt_maq_norm == "total de hrs."
                ):
                    # Guardar la sumatoria estricta acumulada solo de los elementos listados en la tabla
                    ws_anual.cells(r, columna_mes_destino).value = acumulador_horas_maq
                    ws_anual.cells(r, columna_mes_destino + 1).value = int(conteo_eventos)
                    break

                if txt_maq_norm in dict_maq_horas:
                    horas_valor = dict_maq_horas[txt_maq_norm]
                    ws_anual.cells(r, columna_mes_destino).value = horas_valor
                    ws_anual.cells(r, columna_mes_destino + 1).value = dict_maq_eventos[txt_maq_norm]
                    # Acumular quirúrgicamente solo si la máquina existe en tu formato físico
                    acumulador_horas_maq += horas_valor
                else:
                    ws_anual.cells(r, columna_mes_destino).value = 0
                    ws_anual.cells(r, columna_mes_destino + 1).value = 0
                r += 1

        # 6. VOLCAR HORAS Y EVENTOS DESGLOSADOS EN LA TABLA MOTIVOS (SUMA ESTRICTA DE LISTADO)
        if fila_inicio_motivos and col_motivos_eje:
            r = fila_inicio_motivos + 1
            acumulador_horas_mot = 0.0
            
            while True:
                val_mot = ws_anual.cells(r, col_motivos_eje).value
                txt_mot_norm = normalizar_texto(val_mot)

                if (
                    val_mot is None
                    or txt_mot_norm == "totales"
                    or txt_mot_norm == "total de hrs."
                ):
                    # Guardar la sumatoria estricta acumulada solo de los elementos listados en la tabla
                    ws_anual.cells(r, columna_mes_destino).value = acumulador_horas_mot
                    ws_anual.cells(r, columna_mes_destino + 1).value = int(conteo_eventos)
                    break

                if txt_mot_norm in dict_mot_horas:
                    horas_valor = dict_mot_horas[txt_mot_norm]
                    ws_anual.cells(r, columna_mes_destino).value = horas_valor
                    ws_anual.cells(r, columna_mes_destino + 1).value = dict_mot_eventos[txt_mot_norm]
                    # Acumular quirúrgicamente solo si el motivo existe en tu formato físico
                    acumulador_horas_mot += horas_valor
                else:
                    ws_anual.cells(r, columna_mes_destino).value = 0
                    ws_anual.cells(r, columna_mes_destino + 1).value = 0
                r += 1

        # Guardar automáticamente los cambios en el servidor
        print("Guardando los cambios consolidados en el servidor...")
        wb_anual.save()
        print(
            f"Consolidación detallada de Horas y Eventos para {mes_abreviado} completada con éxito."
        )

    except Exception as e:
        print(f"Error en la consolidación mensual detallada: {e}")
        raise Exception(str(e))
