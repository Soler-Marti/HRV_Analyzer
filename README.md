# HRV WIMU Analyzer

Analizador HRV en Python para archivos `.qul` (WIMU).

Herramienta para analizar directamente archivos originales `.qul` generados por dispositivos **WIMU (RealTrack Systems)** y extraer métricas de **frecuencia cardíaca (FC)** y **variabilidad de la frecuencia cardíaca (VFC / HRV)** en ventanas de **3 minutos PRE y POST sesión**, sin necesidad de exportar tablas manualmente.

El programa detecta automáticamente los periodos de reposo inicial (PRE) y recuperación final (POST), aplica márgenes de seguridad configurables y genera informes en **Excel (`.xlsx`)**, **CSV (`.csv`)** y **gráficas de verificación (`.png`)**.

---

## Archivos incluidos en esta carpeta

Todos los archivos deben mantenerse **juntos dentro de la misma carpeta** para que la herramienta funcione correctamente:

| Archivo | Función |
|---|---|
| `ejecutar_analisis_HRV.bat` | Lanzador principal para abrir el programa con doble clic (Windows). |
| `instalar_dependencias.bat` | Instalador automático de las librerías necesarias (solo la primera vez, Windows). |
| `hrv_pipeline.py` | Programa principal: menú interactivo, detección PRE/POST, cálculo HRV y exportación. |
| `qul_parser.py` | Módulo lector del formato XML y binario de los archivos `.qul`. |
| `requirements.txt` | Lista de librerías de Python requeridas (`numpy`, `scipy`, `openpyxl`, `matplotlib`). |
| `LICENSE` | Términos de la licencia MIT. |
| `CITATION.cff` | Metadatos estándar (CFF 1.2.0) para citar este software. |
| `README.md` | Esta guía de instalación y uso. |

---

## Guía de inicio rápido (paso a paso)

### Paso 1 — Instalar Python *(solo si no está instalado)*
1. Descarga **Python 3.9 o superior** desde [python.org/downloads](https://www.python.org/downloads/).
2. Durante la instalación en Windows, **marca la casilla *"Add Python to PATH"*** antes de pulsar *Install Now*.

### Paso 2 — Instalar las dependencias *(solo la primera vez)*
- **En Windows**: haz doble clic en **`instalar_dependencias.bat`** y espera a que muestre *"Instalación completada"*.
- **En macOS / Linux** (o de forma manual en terminal):
  ```bash
  pip install -r requirements.txt
  ```

### Paso 3 — Ejecutar el analizador
- **En Windows**: haz doble clic en **`ejecutar_analisis_HRV.bat`**.
- **En macOS / Linux** (o desde terminal):
  ```bash
  python hrv_pipeline.py
  ```

---

## Cómo usar el menú interactivo

Al abrir el programa aparecerá este menú:

```text
========================================================================
   ANALIZADOR HRV (.qul / WIMU) - Formato SPRO (PRE -15s / POST +15s)
========================================================================
  [1] Analizar una carpeta de sesiones (.qul)
  [2] Analizar un archivo .qul individual (automático o minutos manuales)
  [3] Cambiar margen de seguridad (actual: 15 s)
  [0] Salir
========================================================================
```

### Opción `[1]` — Analizar una carpeta completa de sesiones
1. Selecciona la **carpeta que contiene los archivos `.qul`**.
   - Si no hay archivos `.qul` en la raíz pero sí dentro de subcarpetas, el programa te preguntará si deseas incluir todas las subcarpetas (`s/n`).
2. Selecciona la **carpeta de salida** donde quieres guardar los archivos Excel, CSV y gráficas.
3. Espera a que finalice el procesamiento. Al terminar, verás en pantalla la ruta exacta donde se han guardado los resultados.

### Opción `[2]` — Analizar un archivo `.qul` individual
1. Selecciona el **archivo `.qul`** que quieres analizar.
2. Selecciona la **carpeta de salida** para sus resultados.
3. Si deseas usar la detección automática, pulsa **Enter** en las preguntas de inicio manual. Si prefieres fijar las ventanas de 3 minutos a mano, introduce el tiempo de inicio en formato `MM:SS` (por ejemplo, `07:10` para PRE y `70:50` para POST).

### Opción `[3]` — Cambiar el margen de seguridad
Por defecto, el programa aplica un **margen de 15 segundos** para evitar zonas de transición entre el reposo y el ejercicio:
- **PRE**: toma los 3 minutos que terminan **15 segundos antes** del inicio de la subida de FC (`[t_subida - 15 s - 180 s, t_subida - 15 s]`).
- **POST**: toma los 3 minutos que comienzan **15 segundos después** de estabilizarse la bajada de FC (`[t_bajada + 15 s, t_bajada + 15 s + 180 s]`).

Desde la opción **`[3]`** puedes ajustar este valor entre `0` y `60` segundos.

> **Nota sobre selección de carpetas/archivos**: si el sistema tiene interfaz gráfica, se abrirá una ventana de selección. Si cancelas la ventana o ejecutas el programa sin interfaz gráfica, puedes escribir o arrastrar directamente la ruta en la consola (si dejas la carpeta de salida en blanco, se creará automáticamente `resultados_hrv` dentro de la carpeta elegida o se guardará junto al archivo `.qul`).

---

## Resultados generados

### 1. Archivo Excel (`.xlsx`)
Contiene **4 hojas**:
1. **`Tabla SPRO (PRE y POST)`**: 2 filas por archivo (`PRE` y `POST`) con las columnas en el mismo orden que SPRO (HRV 2).
2. **`Comparativa PRE vs POST`**: resumen de 1 fila por archivo con valores `PRE`, `POST`, diferencia absoluta (`Δ = POST - PRE`) y cambio porcentual (`%`).
3. **`Diferencias (POST - PRE)`**: diferencias absolutas y porcentuales de todas las métricas.
4. **`Calidad e Incidencias`**: instantes exactos de subida/bajada detectados, ventanas con margen, porcentaje de latidos normales/PVC y avisos de calidad.

### 2. Archivo CSV (`.csv`)
Tabla en formato `Tabla SPRO (PRE y POST)` codificada en UTF-8 con separador `;`, lista para importar en hojas de cálculo o programas estadísticos.

### 3. Gráficas de verificación (`.png`)
Se genera una imagen por cada archivo `.qul` analizado con la curva completa de frecuencia cardíaca:
- **Zona verde**: ventana **PRE** de 3 minutos.
- **Zona azul**: ventana **POST** de 3 minutos.
- **Línea discontinua roja**: instante detectado de inicio de la subida PRE.
- **Línea discontinua morada**: instante detectado de fin de la bajada POST.

---

## Métricas calculadas

El cálculo filtra previamente los intervalos RR fuera de rango fisiológico (300–2000 ms) y los artefactos que superan una variación del 20 % respecto a la mediana móvil local (±5 latidos).

| Categoría | Variables |
|---|---|
| **FC y calidad** | `Duration`, `HR max`, `HR min`, `HR avg`, `STD HR (bpm)`, `Normal %`, `Unknow %`, `PVC %` |
| **Dominio temporal** | `AvRR(ms)`, `SDNN(ms)`, `RMSSD(ms)`, `SDSD(ms)`, `pNN50 %`, `pNN20 %` |
| **No lineales / Poincaré** | `SD1 (ms)`, `SD2 (ms)`, `SS` (`1000 / SD2`), `R-S\|Ps` (`SS / SD1`), `Ln (RMSSD)` |
| **Dominio frecuencial** | `VLF Peak`, `LF Peak`, `HF Peak`, `VLF Power`, `LF Power`, `HF Power`, `LF/HF` (spline cúbica 4 Hz + Welch `NFFT=1024`) |

> **Recomendación**: revisa siempre las gráficas `*_verificacion_PRE_POST.png` para confirmar visualmente que las ventanas de 3 minutos coinciden con los periodos de reposo, especialmente si un registro tuvo pausas, desconexiones de banda o ruido al inicio o al final.

---

## Preguntas frecuentes y solución de problemas

- ***"No se ha encontrado Python en este ordenador"***  
  Instala Python 3.9+ desde [python.org/downloads](https://www.python.org/downloads/) y asegúrate de marcar la casilla *"Add Python to PATH"*. Después cierra y vuelve a abrir el lanzador.
- ***"Faltan librerías de Python necesarias"***  
  Ejecuta `instalar_dependencias.bat` (Windows) o `pip install -r requirements.txt` (macOS/Linux).
- ***El archivo Excel estaba abierto al volver a ejecutar el análisis***  
  El programa no se bloquea ni pierde datos: guarda automáticamente una copia con el sufijo `_nuevo.xlsx` en la misma carpeta de salida.
- ***Un archivo muestra avisos de pocos datos o calidad baja (`NaN`)***  
  Comprueba en el archivo original si el sensor cardíaco (HRM) estuvo activo y enviando intervalos RR durante ese periodo, y revisa la gráfica `.png` correspondiente y la hoja `Calidad e Incidencias`.

---

## Uso avanzado por línea de comandos (CLI)

### Procesar una carpeta completa
```bash
python hrv_pipeline.py batch-sessions "ruta/carpeta_qul" --output "ruta/resultados"
```
Opciones:
- `--buffer 15` — Margen de seguridad en segundos antes de la subida PRE y tras la bajada POST (por defecto `15`).
- `--recursive` o `-r` — Buscar también archivos `.qul` dentro de subcarpetas.
- `--no-plot` — No generar las gráficas PNG.

### Procesar un archivo `.qul` individual
```bash
python hrv_pipeline.py session "ruta/archivo.qul" --output "ruta/resultados"
```
Opciones:
- `--pre-start 07:10` — Fijar manualmente el inicio de la ventana PRE (`MM:SS`).
- `--post-start 70:50` — Fijar manualmente el inicio de la ventana POST (`MM:SS`).
- `--buffer 15` — Ajustar el margen de seguridad en segundos.
- `--no-plot` — No generar la gráfica PNG.

### Analizar un archivo completo sin segmentar PRE/POST
```bash
python hrv_pipeline.py single "ruta/archivo.qul"
```

---

## Autoría y cómo citar

- **Autor**: Sergio Soler-Martí
- **Afiliación**: Universidad de Murcia
- **ORCID**: [0009-0002-6954-5343](https://orcid.org/0009-0002-6954-5343)

### Cita recomendada (APA 7)
```text
Soler-Martí, S. (2026). HRV WIMU Analyzer (Versión 1.0.0) [Software].
```

> Una vez publicado el repositorio en GitHub o Zenodo, puedes añadir la URL o DOI al final de la referencia. El archivo [`CITATION.cff`](CITATION.cff) sigue el estándar **CFF 1.2.0**, lo que permite generar e importar la cita automáticamente desde plataformas compatibles como GitHub.

---

## Licencia

Este proyecto se distribuye bajo la licencia **MIT**. Consulta el archivo [`LICENSE`](LICENSE) para más detalles.
