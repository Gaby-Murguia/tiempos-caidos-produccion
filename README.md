# Procesador de Interrupciones de Producción v1.0

## 📝 Descripción
Aplicación independiente desarrollada en Python para la automatización, filtrado y consolidación de Tiempos Caídos de Producción. El sistema toma los registros brutos mensuales, genera reportes individuales con segmentación por días en pestañas dinámicas (con ordenamiento de mayor a menor impacto) y consolida las sumatorias del mes directamente en el archivo anual de control.

---

## 💻 Requisitos del Sistema
Para que la aplicación interactúe correctamente con las macros y bases de datos, el equipo del usuario debe cumplir con:
* **Sistema Operativo:** Windows 10 o Windows 11 (64 bits).
* **Software Obligatorio:** Microsoft Excel instalado localmente (se requiere licencia activa para la comunicación de macros).
* **Permisos:** Acceso de lectura y escritura en la carpeta donde se alojen los archivos.

---
## 🚀 Instrucciones de Instalación
1. Descargue el archivo comprimido **`Procesador_Interrupciones.zip`**.
2. Descomprima la carpeta completa en una ruta local segura de su computadora (Se recomienda: `C:\Procesador_Interrupciones`).
3. Ingrese a la carpeta extraída, busque el archivo **`Procesador_Interrupciones.exe`**, haga clic derecho sobre él y seleccione **Enviar a > Escritorio (crear acceso directo)** para su comodidad.

*⚠️ NOTA CRÍTICA:* No mueva el archivo `.exe` fuera de su carpeta original, ya que necesita de las librerías internas contenidas en ella para abrir.

---

---

## ⚙️ Operación del Sistema
1. Abra el archivo de control anual **`Interrupciones 2026`** en su pantalla de Excel.
2. Ejecute la aplicación mediante el acceso directo o el disparo de la macro.
3. En la interfaz gráfica de la aplicación, seleccione el archivo mensual de origen y destino (ej. `INTERRUPCIONES-MAYO-2026.xlsx`) y defina el mes a procesar.
4. Presione **Procesar**. El sistema inyectará las sumatorias del mes en la pestaña `TOTAL ANUAL` de su libro abierto y guardará los cambios de forma automática.


---

## 🌐 Configuración de Red y Servidor Local

Dado que la aplicación interactúa con archivos alojados en el servidor local de la empresa, se deben cumplir estrictamente las siguientes directrices para garantizar la estabilidad de los datos:

### 1. Uso Obligatorio de Rutas UNC (Recomendado)
Para evitar que el programa falle si diferentes computadoras tienen asignadas letras de red distintas (por ejemplo, una PC lee el servidor como `Z:\` y otra como `Y:\`), asegúrese de configurar e ingresar las rutas en formato UNC estándar:
* **Formato correcto:** `\\NOMBRE_SERVIDOR\CarpetaCompartida\tiempos-caidos-produccion\Interrupciones 2026.xlsm`

### 2. Prevención de Conflictos de Red (Multi-usuario)
* **Archivo de Control Anual:** El archivo central `Interrupciones 2026` debe ser abierto **únicamente por el usuario que va a disparar el procesamiento** en ese momento. Si otro operador en la planta lo tiene abierto simultáneamente en modo "Lectura", la librería `xlwings` inyectará los datos en pantalla, pero al intentar guardar los cambios en el servidor, Excel bloqueará la acción por conflicto de escritura compartida.

### 3. Tolerancia por Latencia de Red
La transferencia de datos dinámicos a través del servidor local depende de la velocidad de la red de la planta. Al presionar "Procesar", evite hacer clics adicionales en la pantalla de Excel mientras la terminal trabaja, ya que `xlwings` requiere comunicación directa con la memoria activa de tu sesión de Excel en red.
