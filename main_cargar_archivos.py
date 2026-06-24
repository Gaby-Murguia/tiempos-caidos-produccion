# main_cargar_archivos.py

import customtkinter as ctk
from tkinter import filedialog
from tkinter import messagebox
import re
import os

from copiar_tabla_filtrada import copiar_tabla_filtrada

# Configuración del tema visual (Estilo moderno)
ctk.set_appearance_mode("System")  # Detecta si usas modo oscuro o claro en tu PC
ctk.set_default_color_theme("blue")  # Color de los botones y acentos


class ControlSeleccionarArchivos(ctk.CTk):
    # Metodo inicializador y conexión con customtkinter para dibujar la ventana
    def __init__(self):
        super().__init__()

        """ CONFIGURACION DE LA VENTANA Y LOS FRAMES """

        # Configuración de la ventana
        self.title("Tiempos Caídos de Producción")
        self.geometry("600x320")
        self.resizable(False, False)

        # Variables para almacenar las rutas de los archivos
        self.ruta_origen = ctk.StringVar()
        self.ruta_destino = ctk.StringVar()

        # --- TÍTULO ---
        self.titulo = ctk.CTkLabel(
            self, text="Selección de Archivos de Interrupciones:", font=ctk.CTkFont(size=20, weight="bold")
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

        # --- SELECCIÓN DE MES (1 al 12) ---
        self.frame_mes = ctk.CTkFrame(self, fg_color="transparent")
        self.frame_mes.pack(fill="x", padx=30, pady=10)

        self.label_mes = ctk.CTkLabel(
            self.frame_mes,
            text="Selecciona el mes que deseas filtrar:",
            font=ctk.CTkFont(size=14, weight="normal"),
        )
        self.label_mes.pack(side="left", padx=(0, 15))

        lista_meses = [str(i) for i in range(1, 13)]

        self.select_mes = ctk.CTkOptionMenu(
            self.frame_mes, values=lista_meses, width=80, anchor="center"
        )
        self.select_mes.pack(side="left")
        self.select_mes.set("Mes")  # Muestra "Mes" al iniciar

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
        self.btn_procesar.pack(pady=30, ipadx=20, ipady=5)

    """ Metodos para seleccionar LA RUTA el origen y el destino """

    # ORIGEN
    def seleccionar_origen(self):
        # Abre el explorador para buscar archivos de Excel
        archivo = filedialog.askopenfilename(
            title="Seleccionar archivo de origen",
            filetypes=[("Archivos de Excel", "*.xls")],
        )
        if archivo:
            # Extraer solo el nombre del archivo (sin la ruta de carpetas)
            nombre_archivo = os.path.basename(archivo)
            # Especificar formatos del nombre del archivo
            patron = r".*\.(xls)$"
            patron_error = r"^INTERRUPCIONES-[a-zA-Z]+-\d{2,4}\.(xls)$"

            # Validar si coincide con el formato y es diferente al formato de archivo de destino
            if re.match(patron, nombre_archivo, flags=re.IGNORECASE) and not re.match(patron_error, nombre_archivo, flags=re.IGNORECASE) :
                self.ruta_origen.set(archivo)
                
            else:
                # Mostrar error si no cumple la regla
                messagebox.showerror(
                    "Error: Archivo no admitido",
                    "\n\nEl archivo seleccionado debe ser obligatoriamente un formato de Excel (.xls)."
                )
                self.entry_origen.delete(0, "end")

    # DESTINO
    def seleccionar_destino(self):
        # Abre el explorador para buscar archivos de Excel
        archivo = filedialog.askopenfilename(
            title="Seleccionar archivo de destino",
            filetypes=[("Archivos de Excel", "*.xlsx")],
        )

        # Comprobar que el archivo de destino sea el correcto
        if archivo:
            # Extraer solo el nombre del archivo (sin la ruta de carpetas)
            nombre_archivo = os.path.basename(archivo)
            
            # Especificar formato del nombre del archivo
            patron = r"^INTERRUPCIONES-[a-zA-Z]+-\d{2,4}\.(xlsx)$"

            # Validar si coincide con el formato
            if re.match(patron, nombre_archivo, flags=re.IGNORECASE):
                self.ruta_destino.set(archivo)
            else:
                # Mostrar error si no cumple la regla
                messagebox.showerror(
                    "Error: Archivo no admitido",
                    "El archivo debe seguir estrictamente la estructura:\n"
                    "INTERRUPCIONES-MES-AÑO.xlsx\n\n"
                    "Ejemplo 1: INTERRUPCIONES-MAYO-2026.xlsx\n"
                    "Ejemplo 2: INTERRUPCIONES-MAY-26.xlsx",
                )
                self.entry_destino.delete(0, "end")

    """ PROCESAR LOS DATOS DEL FRAME """

    def procesar_datos(self):
        origen = self.ruta_origen.get()
        destino = self.ruta_destino.get()

        # Validación básica de campos vacíos de los archivos
        if not origen or not destino:
            messagebox.showerror(
                "Error: campos vacíos", "Por favor selecciona ambos archivos."
            )
            return

        # Validación del mes indicativo
        mes_seleccionado = self.select_mes.get()

        if mes_seleccionado == "Mes":
            messagebox.showerror(
                "Error: Mes no seleccionado",
                "Por favor, selecciona un número de mes válido (1 al 12) antes de continuar.",
            )
            return

        mes_seleccionado = int(mes_seleccionado)

        # Lógica para llamar a la función de filtrado
        try:
            copiar_tabla_filtrada(origen, destino, mes_seleccionado)
            messagebox.showinfo(
                "Proceso Completado", "Los datos han sido procesados y transferidos exitosamente."
            )
            self.select_mes.set("Mes")  # Muestra "Mes" al iniciar
            self.entry_origen.delete(0, "end")
            self.entry_destino.delete(0, "end")
        except Exception as e:
            messagebox.showerror("Error al procesar datos", f"Ocurrió un error: {e} ")
            self.select_mes.set("Mes")
            self.entry_origen.delete(0, "end")
            self.entry_destino.delete(0, "end")


# --- Ejecución de la aplicación ---
if __name__ == "__main__":
    app = ControlSeleccionarArchivos()
    app.mainloop()
