"""
Módulo para consolidar sumatorias mensuales y conteo de eventos en el libro abierto 'TOTAL ANUAL'
utilizando xlwings para interactuar con la sesión activa de Excel.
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
    """Lee la BD del mes seleccionado, realiza las sumatorias grupales

    y actualiza en tiempo real las horas y el total de eventos en el libro abierto.
    """
    try:
        print(f"Leyendo origen de datos: {ruta_mes_xlsx}")

        # 1. Cargar el archivo de origen (ej. INTERRUPCIONES-MAYO-2026)
        df_origen = pd.read_excel(ruta_mes_xlsx, sheet_name="BD")

        df_origen["Duración"] = pd.to_numeric(
            df_origen["Duración"], errors="coerce"
        ).fillna(0)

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

        # 2. Calcular las sumatorias del mes usando Pandas
        sumas_maquinas = (
            df_origen.groupby(col_maquina_df)["Duración"].sum().to_dict()
        )
        sumas_motivos = df_origen.groupby("Motivo")["Duración"].sum().to_dict()

        sumas_maquinas_limpio = {
            normalizar_texto(k): float(v) for k, v in sumas_maquinas.items()
        }
        sumas_motivos_limpio = {
            normalizar_texto(k): float(v) for k, v in sumas_motivos.items()
        }

        # 3. Conectarse a la instancia de Excel abierta en tu pantalla
        print("Conectando con el libro de Excel abierto en pantalla...")
        wb_anual = xw.books.active

        if "TOTAL ANUAL" not in [sheet.name for sheet in wb_anual.sheets]:
            raise KeyError(
                "No se encontró la hoja 'TOTAL ANUAL' en el libro activo."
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
                    elif txt_norm == mes_buscado:
                        columna_mes_destino = c_idx

        if not columna_mes_destino:
            raise ValueError(
                f"No se encontró la columna para el mes '{mes_abreviado}' en la cabecera."
            )

        # 5. VOLCAR DATOS EN LA TABLA MÁQUINAS Y TOTAL DE EVENTOS
        if fila_inicio_maquinas and col_maquinas_eje:
            r = fila_inicio_maquinas + 1
            while True:
                val_maq = ws_anual.cells(r, col_maquinas_eje).value
                
                # Al llegar al fin de los registros individuales, estampamos las horas y los eventos abajo
                if val_maq is None or normalizar_texto(val_maq) == "total de hrs.":
                    # Estampar la suma total de horas calculada por Pandas
                    ws_anual.cells(r, columna_mes_destino).value = sum(sumas_maquinas_limpio.values())
                    
                    # Avanzar dinámicamente a la siguiente fila ("Total de eventos") e inyectar el valor
                    ws_anual.cells(r + 1, columna_mes_destino).value = int(conteo_eventos)
                    break

                maq_norm = normalizar_texto(val_maq)
                if maq_norm in sumas_maquinas_limpio:
                    ws_anual.cells(r, columna_mes_destino).value = sumas_maquinas_limpio[maq_norm]
                else:
                    ws_anual.cells(r, columna_mes_destino).value = 0
                r += 1

        # 6. VOLCAR DATOS EN LA TABLA MOTIVOS Y TOTAL DE EVENTOS
        if fila_inicio_motivos and col_motivos_eje:
            r = fila_inicio_motivos + 1
            while True:
                val_mot = ws_anual.cells(r, col_motivos_eje).value
                
                # Al llegar al fin de los registros individuales, estampamos las horas y los eventos abajo
                if val_mot is None or normalizar_texto(val_mot) == "total de hrs.":
                    # Estampar la suma total de horas calculada por Pandas
                    ws_anual.cells(r, columna_mes_destino).value = sum(sumas_motivos_limpio.values())
                    
                    # Avanzar dinámicamente a la siguiente fila ("Total de eventos") e inyectar el valor
                    ws_anual.cells(r + 1, columna_mes_destino).value = int(conteo_eventos)
                    break

                mot_norm = normalizar_texto(val_mot)
                if mot_norm in sumas_motivos_limpio:
                    ws_anual.cells(r, columna_mes_destino).value = sumas_motivos_limpio[mot_norm]
                else:
                    ws_anual.cells(r, columna_mes_destino).value = 0
                r += 1

        # Guardar automáticamente los cambios en el libro activo sin cerrarlo
        print("Guardando los cambios consolidados en el archivo de control...")
        wb_anual.save()

        print(
            f"Consolidación completa: Horas y Eventos del mes {mes_abreviado} guardados en TOTAL ANUAL."
        )

    except Exception as e:
        print(f"Error en la consolidación mensual: {e}")
        raise e
