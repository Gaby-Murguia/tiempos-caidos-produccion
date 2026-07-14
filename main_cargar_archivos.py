import customtkinter as ctk
from tkinter import filedialog
from tkinter import messagebox
import re
import os
import sys

from copiar_tabla_filtrada import copiar_tabla_filtrada

# Configuración del tema visual (Estilo moderno)
ctk.set_appearance_mode("System")  # Detecta si usas modo oscuro o claro en tu PC
ctk.set_default_color_theme("blue")  # Color de los botones y acentos

#--- Metodo para la ubicacion de los recursos en produccion---
def resolver_ruta_recurso(ruta_relativa):
    """Obtiene la ruta absoluta del recurso, compatible con desarrollo y con el ejecutable .exe de PyInstaller."""
    try:
        # PyInstaller crea una carpeta temporal en _MEIPASS al ejecutarse
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, ruta_relativa)



class ControlSeleccionarArchivos(ctk.CTk):
    # Metodo inicializador y conexión con customtkinter para dibujar la ventana
    def __init__(self):
        super().__init__()

        """ CONFIGURACION DE LA VENTANA Y LOS FRAMES """

        # Configuración de la ventana
        self.title("Tiempos Caídos de Producción")
        self.geometry("600x300")
        self.resizable(False, False)

        # Para que encuentre el recurso en produccion
        self.iconbitmap(resolver_ruta_recurso("resources/reloj.ico"))

        # Variables para almacenar las rutas de los archivos y el número de mes
        self.ruta_origen = ctk.StringVar()
        self.ruta_destino = ctk.StringVar()
        self.mes_numero_var = ctk.StringVar(
            value="-"
        )  # Variable para la caja del número del mes
        self.mes_texto_var = ctk.StringVar(
            value="-"
        )  # Variable para la caja del string del mes

        # Diccionario global para la conversión de meses
        self.meses_a_numeros = {
            "enero": 1,
            "febrero": 2,
            "marzo": 3,
            "abril": 4,
            "mayo": 5,
            "junio": 6,
            "julio": 7,
            "agosto": 8,
            "septiembre": 9,
            "setiembre": 9,
            "octubre": 10,
            "noviembre": 11,
            "diciembre": 12,
        }

        # --- TÍTULO ---
        self.titulo = ctk.CTkLabel(
            self,
            text="Selección de Archivos de Interrupciones:",
            font=ctk.CTkFont(size=20, weight="bold"),
        )
        self.titulo.pack(pady=20)

        # --- ARCHIVO ORIGEN ---
        self.frame_origen = ctk.CTkFrame(self, fg_color="transparent")
        self.frame_origen.pack(fill="x", padx=30, pady=10)

        self.entry_origen = ctk.CTkEntry(
            self.frame_origen,
            placeholder_text="Selecciona el archivo de origen...",
            textvariable=self.ruta_origen,
            width=320,
        )
        self.entry_origen.pack(side="left", padx=(0, 10))

        self.btn_origen = ctk.CTkButton(
            self.frame_origen,
            text="📂 Seleccionar Origen de Datos  ",
            command=self.seleccionar_origen,
        )
        self.btn_origen.pack(side="right")

        # --- ARCHIVO DESTINO ---
        self.frame_destino = ctk.CTkFrame(self, fg_color="transparent")
        self.frame_destino.pack(fill="x", padx=30, pady=10)

        self.entry_destino = ctk.CTkEntry(
            self.frame_destino,
            placeholder_text="Selecciona el archivo de destino...",
            textvariable=self.ruta_destino,
            width=320,
        )
        self.entry_destino.pack(side="left", padx=(0, 10))

        self.btn_destino = ctk.CTkButton(
            self.frame_destino,
            text="📂 Seleccionar Destino de Datos",
            command=self.seleccionar_destino,
        )
        self.btn_destino.pack(side="right")

        # --- Mostrar el mes a actualizar segun el nombre del archivo ---
        self.frame_mes = ctk.CTkFrame(self, fg_color="transparent")
        self.frame_mes.pack(fill="x", padx=10, pady=10)

        # Icono de calendario
        self.lbl_cal = ctk.CTkLabel(self.frame_mes, text="🗓️", font=ctk.CTkFont(size=25))
        # Al usar side="left" dentro de un frame centrado, todos los elementos se forman horizontalmente uno tras otro
        self.lbl_cal.pack(side="left", padx=(20, 0))

        # Numero (Etiqueta)
        self.lbl_mes = ctk.CTkLabel(
            self.frame_mes,
            text="Mes detectado para actualizar:",
            font=ctk.CTkFont(size=17),
        )
        # Al usar side="left" dentro de un frame centrado, todos los elementos se forman horizontalmente uno tras otro
        self.lbl_mes.pack(side="left", padx=(0, 9))

        # Caja de Número
        self.entry_mes_numero = ctk.CTkEntry(
            self.frame_mes,
            textvariable=self.mes_numero_var,
            width=45,
            justify="center",
            state="readonly",
        )
        self.entry_mes_numero.pack(padx=(39, 25), side="left")

        # Caja de Texto
        self.entry_mes_texto = ctk.CTkEntry(
            self.frame_mes,
            textvariable=self.mes_texto_var,
            width=120,
            justify="center",
            state="readonly",
        )
        self.entry_mes_texto.pack(side="left")

        # --- BOTÓN PRINCIPAL: PROCESAR ---
        self.btn_procesar = ctk.CTkButton(
            self,
            text="▶ Iniciar Transferencia y Filtrado de Datos",
            fg_color="#2ecc71",
            hover_color="#27ae60",
            text_color="white",
            font=ctk.CTkFont(weight="bold"),
            command=self.procesar_datos,
        )
        self.btn_procesar.pack(pady=25, ipadx=20, ipady=5)

        # --- BARRA DE AVANCE COMPACTA (INICIALIZADA PERO EN SEGUNDO PLANO) ---
        self.barra_progreso = ctk.CTkProgressBar(
            self,
            width=540,
            mode="indeterminate",
            determinate_speed=1.5,
        )

    """ Metodos para seleccionar LA RUTA el origen y el destino """

    # ORIGEN
    def seleccionar_origen(self):
        archivo = filedialog.askopenfilename(
            title="Seleccionar archivo de origen",
            filetypes=[("Archivos de Excel", "*.xls")],
        )
        if archivo:
            meses = "enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|setiembre|octubre|noviembre|diciembre"
            nombre_archivo = os.path.basename(archivo)

            patron = r".*\.(xls)$"
            patron_error = rf"^INTERRUPCIONES-(?:{meses})-\d{{2,4}}\.(xlsx)$"

            if re.match(patron, nombre_archivo, flags=re.IGNORECASE) and not re.match(
                patron_error, nombre_archivo, flags=re.IGNORECASE
            ):
                self.ruta_origen.set(archivo)
            else:
                messagebox.showerror(
                    "Error: Archivo no admitido",
                    "El archivo seleccionado debe ser obligatoriamente un formato de Excel (.xls).",
                )
                self.ruta_origen.set("")

    # DESTINO
    def seleccionar_destino(self):
        archivo = filedialog.askopenfilename(
            title="Seleccionar archivo de destino",
            filetypes=[("Archivos de Excel", "*.xlsx")],
        )

        if archivo:
            meses = "enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|setiembre|octubre|noviembre|diciembre"
            nombre_archivo = os.path.basename(archivo)

            patron = rf"^INTERRUPCIONES-(?:{meses})-\d{{2,4}}\.(xlsx)$"

            if re.match(patron, nombre_archivo, flags=re.IGNORECASE):
                self.ruta_destino.set(archivo)

                # --- EXTRACCIÓN INMEDIATA AL SELECCIONAR EL ARCHIVO ---
                partes = nombre_archivo.split("-")
                mes_texto = partes[1].lower()
                numero_mes = self.meses_a_numeros[mes_texto]

                # Seteamos el número directamente en la caja de texto
                self.mes_numero_var.set(str(numero_mes))
                self.mes_texto_var.set(str(mes_texto).upper())

            else:
                messagebox.showerror(
                    "Error: Archivo no admitido",
                    "El archivo debe seguir estrictamente la estructura:\n"
                    "INTERRUPCIONES-MES(completo)-AÑO.xlsx\n\n"
                    "Ejemplo 1: INTERRUPCIONES-MAYO-2026.xlsx\n"
                    "Ejemplo 2: INTERRUPCIONES-Junio-26.xlsx",
                )
                self.ruta_destino.set("")
                self.mes_numero_var.set("-")  # Resetea el indicador si hay error
                self.mes_texto_var.set("-")  # Resetea el indicador si hay error

        """ PROCESAR LOS DATOS DEL FRAME """

    def procesar_datos(self):
        origen = self.ruta_origen.get()
        destino = self.ruta_destino.get()

        if not origen or not destino:
            messagebox.showerror(
                "Error: campos vacíos", "Por favor selecciona ambos archivos."
            )
            return

        # 1. Recuperamos el número del mes que ya calculó automáticamente el Destino
        mes_destino_num = int(self.mes_numero_var.get())

        # 2. ESCUDO DE VALIDACIÓN: Detectar el mes del archivo de ORIGEN (Soporta nombres completos y abreviaturas)
        nombre_origen_min = os.path.basename(origen).lower()
        mes_origen_num = None

        # Diccionario extendido con patrones de búsqueda (Expresiones Regulares) para nombres completos y abreviaturas
        patrones_meses = {
            1: r"(enero|ene|january|jan)",
            2: r"(febrero|feb|february)",
            3: r"(marzo|mar|march)",
            4: r"(abril|abr|april|apr)",
            5: r"(mayo|may|mathematics)",
            6: r"(junio|jun|june)",
            7: r"(julio|jul|july)",
            8: r"(agosto|ago|august|aug)",
            9: r"(septiembre|setiembre|sep|september)",
            10: r"(octubre|oct|october)",
            11: r"(noviembre|nov|november)",
            12: r"(diciembre|dic|december|dec)"
        }

        # Escanear el nombre del archivo de origen usando expresiones regulares
        for mes_num, patron in patrones_meses.items():
            if re.search(patron, nombre_origen_min):
                mes_origen_num = mes_num
                break

        # 3. COMPARACIÓN CRUZADA: Validar coincidencia matemática estricta
        if mes_origen_num is not None:
            if mes_origen_num != mes_destino_num:
                messagebox.showerror(
                    "Error: Incoherencia de meses",
                    f"ERROR DE SEGURIDAD: El archivo de origen no corresponde al mes de destino.\n\n"
                    f"Archivo Origen: '{os.path.basename(origen)}'\n"
                    f"Archivo Destino: '{os.path.basename(destino)}'\n\n"
                    f"¡El proceso fue cancelado!",
                )
                # Borrar estrictamente los textboxes y regresar los indicadores a "-"
                self.ruta_origen.set("")
                self.ruta_destino.set("")
                self.mes_numero_var.set("-")
                self.mes_texto_var.set("-")
                return
        else:
            # Si de plano el archivo no contiene ninguna palabra asociada a un mes
            messagebox.showwarning(
                "Advertencia de nombre",
                f"No se pudo identificar el mes en el nombre del archivo de origen:\n'{os.path.basename(origen)}'\n\n"
                f"Asegúrate manualmente de que corresponda a {self.mes_texto_var.get()} antes de continuar."
            )

        # 4. COMPORTAMIENTO DINÁMICA: Mostrar la barra de progreso al final
        self.geometry("600x365")  # Agrandamos la ventana para que quepa la barra
        self.barra_progreso.pack(pady=10)  # Se inyecta abajo del botón
        self.btn_procesar.configure(state="disabled", text="⌛ Procesando Datos en Red...")
        self.barra_progreso.configure(mode="indeterminate")
        self.barra_progreso.start()

        # 5. LANZAR EL HILO DE TRABAJO EN SEGUNDO PLANO
        import threading
        hilo_trabajo = threading.Thread(
            target=self._ejecutar_transferencia_hilo, 
            args=(origen, destino, mes_destino_num)
        )
        hilo_trabajo.daemon = True
        hilo_trabajo.start()

    def _ejecutar_transferencia_hilo(self, origen, destino, mes_destino_num):
        """Rutina interna que corre por detrás para no congelar los controles."""
        try:
            # --- FUNCION FILTRADO: para iniciar las transferencia de datos
            copiar_tabla_filtrada(origen, destino, mes_destino_num)

            # Detener el vaivén y llenar la barra visualmente al 100%
            self.barra_progreso.stop()
            self.barra_progreso.configure(mode="determinate")
            self.barra_progreso.set(1.0)
            
            # Forzado inmediato de renderizado gráfico de la barra llena
            self.update_idletasks()

            nombre_destino_limpio = os.path.basename(destino) # Nombre del archivo destino sin ruta

            # INTERRUPTOR INTERACTIVO: Preguntar al usuario si desea abrir el reporte generado
            respuesta = messagebox.askyesno(
                "Proceso Completado",
                "¡Los datos han sido procesados exitosamente!\n\n"
                f"¿Deseas abrir el archivo de Excel: {nombre_destino_limpio} para revisar los reportes diarios?"
            )
            
            # Si presiona "Sí", abrimos el archivo utilizando la aplicación predeterminada de Windows (Excel)
            if respuesta:
                print(f"Abriendo archivo generado: {nombre_destino_limpio}")
                os.startfile(destino)

            # Limpieza y restauración de controles tras ejecución correcta
            self.ruta_origen.set("")
            self.ruta_destino.set("")
            self.mes_numero_var.set("-")
            self.mes_texto_var.set("-")

        except Exception as e:
            # Detener la barra si ocurre un fallo en el servidor o permisos
            self.barra_progreso.stop()
            self.barra_progreso.set(0)

            # Extraemos el texto puro del error y removemos comillas residuales
            mensaje_limpio = str(e).strip("'\"")
            
            # Convertimos los caracteres de texto "\\n" en saltos de línea físicos reales
            mensaje_limpio = mensaje_limpio.replace("\\n", "\n")
            
            # Desplegar la ventana de diálogo procesada correctamente
            messagebox.showerror("Error al procesar datos", mensaje_limpio)
            
            # Restauración de controles tras capturar el error
            self.ruta_origen.set("")
            self.ruta_destino.set("")
            self.mes_numero_var.set("-")
            self.mes_texto_var.set("-")
            
        finally:
            # Ocultar la barra y compactar la ventana original de forma segura
            self.barra_progreso.pack_forget()  # Borra la barra de la pantalla
            self.geometry("600x300")  # Contrae la ventana a su dimensión original de 600x300
            
            # Reactivar el botón principal
            self.barra_progreso.set(0)
            self.btn_procesar.configure(state="normal", text="▶ Iniciar Transferencia y Filtrado de Datos")


# --- Ejecución de la aplicación ---
if __name__ == "__main__":
    app = ControlSeleccionarArchivos()
    app.mainloop()
