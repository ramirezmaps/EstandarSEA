# Manual de Uso — Herramienta de Revisión y Estandarización SEIA (ArcGIS Pro)

Esta guía explica cómo instalar, configurar, ejecutar e interpretar los resultados de la caja de herramientas **`Estandar_SEIA.pyt`** para revisar, estandarizar y autocompletar File Geodatabases (`.gdb`) de acuerdo con el **Diccionario de términos de geoinformación en el SEIA** del Servicio de Evaluación Ambiental (SEA).

---

## Tabla de contenidos

1. [Requisitos e instalación](#1-requisitos-e-instalación)
2. [Estructura de archivos del aplicativo](#2-estructura-de-archivos-del-aplicativo)
3. [Flujo de trabajo recomendado](#3-flujo-de-trabajo-recomendado)
4. [Herramienta 1: Pre-analizar y Generar Mapeo de Capas SEIA](#4-herramienta-1-pre-analizar-y-generar-mapeo-de-capas-seia)
5. [Cómo revisar y editar la planilla de mapeo](#5-cómo-revisar-y-editar-la-planilla-de-mapeo)
6. [Herramienta 2: Revisar, Estandarizar y Autocompletar GDB SEIA](#6-herramienta-2-revisar-estandarizar-y-autocompletar-gdb-seia)
7. [Reglas de estandarización y autocompletado](#7-reglas-de-estandarización-y-autocompletado)
8. [Interpretación del Reporte Excel de Auditoría](#8-interpretación-del-reporte-excel-de-auditoría)
9. [Personalización del diccionario de equivalencias](#9-personalización-del-diccionario-de-equivalencias)
10. [Ejecución por línea de comandos (CLI)](#10-ejecución-por-línea-de-comandos-cli)
11. [Solución de problemas frecuentes](#11-solución-de-problemas-frecuentes)

---

## 1. Requisitos e instalación

### Requisitos
- **ArcGIS Pro** instalado (entorno `arcgispro-py3` con `arcpy` y `openpyxl`).
  - *Nota:* Si al ejecutar apareciera un error indicando que falta `openpyxl`, abre **Project → Package Manager** en ArcGIS Pro, clona el entorno por defecto si es de solo lectura, instala `openpyxl` y reinicia ArcGIS Pro.
- Carpeta del proyecto descomprimida en una ruta local accesible (por ejemplo `C:\SIG\EstandarSEA\`). Si trabajas sobre una carpeta sincronizada con OneDrive, asegúrate de marcarla como **"Mantener siempre en este dispositivo"**.

### Agregar la caja de herramientas en ArcGIS Pro
1. Abre tu proyecto en **ArcGIS Pro**.
2. En el panel **Catalog**, haz clic derecho sobre **Toolboxes** → **Add Toolbox**.
3. Busca y selecciona el archivo **`Estandar_SEIA.pyt`** dentro de la carpeta del proyecto.
4. Al desplegar `Estandar_SEIA.pyt` verás dos herramientas:
   - `1. Pre-analizar y Generar Mapeo de Capas SEIA`
   - `2. Revisar, Estandarizar y Autocompletar GDB SEIA`

> **Importante:** No muevas `Estandar_SEIA.pyt` fuera de su carpeta sin llevar contigo las subcarpetas `seia_core/`, `estandares/` y `config/`.

---

## 2. Estructura de archivos del aplicativo

```text
EstandarSEA/
├── Estandar_SEIA.pyt                 # Caja de herramientas para ArcGIS Pro
├── MANUAL_USUARIO.md                 # Este manual
├── README.md                         # Resumen técnico rápido
├── run_cli.py                        # Ejecución por línea de comandos (propy.bat)
├── config/
│   └── equivalencias_capas.json      # Diccionario editable de alias de capas
├── estandares/
│   └── Diccionario_SEIA.xlsx         # Estándar oficial SEIA precargado
├── seia_core/                        # Módulos Python internos
└── tests/                            # Pruebas automatizadas
```

---

## 3. Flujo de trabajo recomendado

El flujo completo se compone de dos etapas (la primera es opcional, pero muy recomendable cuando la GDB tiene nombres abreviados o poco estándar):

```text
[GDB Original]
      │
      ▼
(1) 1. Pre-analizar y Generar Mapeo ──► [Planilla Mapeo_SEIA.xlsx]
                                              │  (revisión humana y corrección
                                              ▼   con lista desplegable oficial)
(2) 2. Revisar, Estandarizar y Autocompletar ◄┘
      │
      ├──► [GDB Estandarizada de Salida (.gdb)]  (no modifica la GDB original)
      └──► [Reporte de Auditoría (.xlsx)]       (4 hojas con hallazgos y logs)
```

---

## 4. Herramienta 1: Pre-analizar y Generar Mapeo de Capas SEIA

Utiliza esta herramienta cuando quieras **verificar antes de transformar** a qué `Elemento cartografiable` oficial se asignará cada Feature Class de tu GDB.

### Parámetros
| Parámetro | Obligatorio | Descripción |
|---|---|---|
| **Geodatabase (.gdb) de entrada** | Sí | Archivo `.gdb` que contiene las capas a revisar (incluye capas en raíz y dentro de *Feature Datasets*). |
| **Excel Diccionario SEIA** | Sí | Por defecto viene cargado `estandares/Diccionario_SEIA.xlsx`. Puedes reemplazarlo si el SEA publica una versión más reciente. |
| **Planilla Excel de mapeo de salida (.xlsx)** | Sí | Se sugiere automáticamente `<NombreGDB>_Mapeo_SEIA.xlsx` junto a la GDB de entrada. |
| **Diccionario JSON de equivalencias** | No | Por defecto `config/equivalencias_capas.json`. |
| **Texto complementario / sufijo opcional** | No | Ej.: `v0`. Si se indica, se propone anexado al nombre de salida (evitando duplicarlo si la capa ya lo incluye). |
| **Proponer nombres normalizados según estándar SEIA** | No | Activado (`true`): propone nombres ASCII limpios basados en el estándar (ej. `Receptores_de_ruido`). Desactivado (`false`): conserva el nombre original de entrada. |
| **Umbral mínimo de similitud (0.0 a 1.0)** | No | Por defecto `0.58`. Capas con puntaje inferior se clasifican como `No_Mapeado_Otros` (`Otras capas`). |
| **Filtrar solo capas cuyo nombre termine en** | No | Opcional (ej. `_v0` o `_v0, _final`, sin distinguir mayúsculas). Si se completa, ignora el resto de las capas de la GDB. Déjalo vacío para procesar todas. |

---

## 5. Cómo revisar y editar la planilla de mapeo

Al abrir el archivo `<NombreGDB>_Mapeo_SEIA.xlsx`, encontrarás dos hojas:

### Hoja `Mapeo_Capas`
| Columna | Qué significa | ¿Se edita? |
|---|---|---|
| `Capa_GDB` | Nombre original de la Feature Class en la GDB. | No |
| `Dataset_Entrada` | Nombre del *Feature Dataset* de origen (vacío si está en la raíz). | No |
| `Geometria_Entrada` | `Point`, `Polyline` o `Polygon`. | No |
| **`Elemento_SEIA_Asignado`** | Elemento oficial del Diccionario SEIA asignado. **Tiene lista desplegable** conectada a `Catalogo_SEIA`. | **Sí** |
| `Metodo_Emparejamiento` | `Equivalencia`, `Exacto`, `Alias`, `Similitud` o `Fallback_Otros`. | No |
| `Similitud` | Índice de coincidencia entre `0.0` y `1.0`. | No |
| `Estado` | `Auto` (verde), `Revisar` (amarillo: baja similitud o geometría distinta) o `No_Mapeado_Otros` (naranja: sin coincidencia). | No |
| `Geometria_Compatible` | `Sí` o `No` respecto al tipo de entidad del estándar. | No |
| **`Nombre_Salida_Propuesto`** | Nombre que tendrá la Feature Class en la GDB estandarizada. | **Sí** |
| `Notas` | Observaciones del emparejamiento automático. | No |

### Qué revisar manualmente
1. Filtra o revisa las filas con estado **`Revisar`** (amarillo) o **`No_Mapeado_Otros`** (naranja).
2. Si una capa corresponde a un elemento oficial, haz clic en la celda de **`Elemento_SEIA_Asignado`** y selecciona el elemento correcto desde la lista desplegable.
3. Si realmente es una capa fuera del estándar, déjala como **`Otras capas`** (aplicará el esquema mínimo `NOMBRE`, `COMUNA`, `REGION` más sus campos adicionales).
4. Guarda y cierra el archivo Excel antes de ejecutar la Herramienta 2.

---

## 6. Herramienta 2: Revisar, Estandarizar y Autocompletar GDB SEIA

Esta herramienta genera una **copia nueva** de la GDB estandarizada (nunca sobrescribe tu `.gdb` de entrada) y produce el reporte Excel final.

### Parámetros principales
- **Geodatabase (.gdb) de entrada:** GDB original a auditar y estandarizar.
- **Excel Diccionario SEIA:** Libro oficial (`estandares/Diccionario_SEIA.xlsx` por defecto).
- **Geodatabase estandarizada de salida (.gdb):** Ruta de la nueva `.gdb` que se creará (por defecto `<NombreGDB>_SEIA_Estandar.gdb`). *Si ya existe, se reemplaza.*
- **Reporte Excel de auditoría (.xlsx):** Ruta del informe final (por defecto `<NombreGDB>_Reporte_SEIA.xlsx`).
- **Sistema de coordenadas UTM para cálculos:** Selecciona el sistema proyectado para calcular áreas, perímetros, longitudes y coordenadas UTM (`COOR_X`, `COOR_Y`, `HUSO`), por ejemplo **`WGS 1984 UTM Zone 19S`** (EPSG:32719) o **`WGS 1984 UTM Zone 18S`** (EPSG:32718).
- **Planilla de mapeo revisada (.xlsx, opcional):** Adjunta aquí el Excel editado en la Herramienta 1. Si lo dejas vacío, la herramienta ejecutará el emparejamiento automático directo usando el diccionario de equivalencias y similitud.
- **Diccionario JSON de equivalencias (opcional):** Ruta a `config/equivalencias_capas.json`.

### Categoría: *Autocompletado Espacial*
- **Feature Class de referencia (Comuna / Región / Localidad):** Capa poligonal base con la división político-administrativa y localidades.
- **Campo de COMUNA / REGION / LOCALIDAD en capa de referencia:** Al elegir la capa de referencia, la herramienta intenta autodetectar estos tres campos (por ejemplo `COMUNA`/`NOM_COMUNA`, `REGION`/`NOM_REGION`, `LOCALIDAD`/`ENTIDAD`); verifica o ajusta los desplegables si tienen otro nombre.
- **Recalcular siempre campos geométricos y coordenadas:**
  - Activado (`true`, recomendado): recalcula áreas, longitudes, perímetros, `COOR_X`, `COOR_Y` y `HUSO` en todos los registros.
  - Desactivado (`false`): solo rellena registros que estén vacíos o `NULL`.
- **Sobrescribir COMUNA/REGION/LOCALIDAD aunque ya tengan valores:**
  - Desactivado (`false`, recomendado): respeta valores ya digitados y solo completa los vacíos/`NULL`.
  - Activado (`true`): sobrescribe todas las filas según la intersección espacial.
- **Texto cuando no intersecta capa de referencia:** Por defecto vacío (deja `NULL`). Puedes escribir por ejemplo `Sin cobertura` o `Fuera de límite`.

### Categoría: *Opciones de Estandarización*
- **Texto complementario / sufijo opcional en nombres de salida:** Ej. `v0` (generará nombres como `Areas_de_influencia_v0`).
- **Renombrar Feature Classes al nombre normalizado del estándar SEIA:**
  - Activado (`true`): usa nombres normalizados del estándar (sin tildes ni espacios; si hay varias capas de `Áreas de influencia`, las desambigua automáticamente).
  - Desactivado (`false`): mantiene el nombre original de la capa de entrada (más el sufijo si se indicó).
- **Modo estricto: eliminar campos extra en capas estándar:**
  - Desactivado (`false`, recomendado): conserva los campos no estándar al final de la tabla de atributos y los registra en el reporte.
  - Activado (`true`): elimina los campos extra en las capas que coinciden con un elemento del estándar SEIA. *(Nota: en capas asignadas a `Otras capas`, los campos adicionales siempre se conservan).*
- **Filtrar solo capas cuyo nombre termine en (ej. `_v0`; vacío = todas):** Si escribes por ejemplo `_v0` (o varios separados por coma, ej. `_v0, _v1`), la herramienta procesará, estandarizará y reportará **únicamente** las Feature Classes cuyo nombre termine en esa cadena (sin distinguir mayúsculas/minúsculas). Si se deja vacío, procesa toda la GDB.

---

## 7. Reglas de estandarización y autocompletado

### Prioridad de emparejamiento de capas
1. **Manual:** coincidencia definida en la planilla Excel del Paso 1.
2. **Equivalencia:** coincidencia en `config/equivalencias_capas.json` (ignorando sufijos de versión como `_v0`, `_v1`, `_final`).
3. **Exacto:** nombre normalizado idéntico a un `Elemento cartografiable` de `Diccionario de terminos`.
4. **Alias:** coincidencia con los 69 nombres específicos de la hoja `Áreas de influencia` (por ejemplo `"Área de influencia de calidad del aire"` → `"Áreas de influencia"`).
5. **Similitud:** coincidencia aproximada por texto y tipo de geometría sobre el umbral configurado.
6. **Respaldo `Otras capas`:** si no supera el umbral, se aplica el estándar mínimo `Otros → Otras capas` (`NOMBRE`, `COMUNA`, `REGION`) conservando todos los campos adicionales originales.

### Esquema, orden y tipos de datos
- Los campos del estándar se crean en el **orden exacto** del Diccionario SEIA y con sus propiedades oficiales:
  - `STRING` → `TEXT` (longitud `254` por defecto)
  - `DOUBLE` → `DOUBLE` (precisión `24`, decimales `3`)
  - `INTERGER` / `INTEGER` → `LONG` (precisión `18`, escala `0`)
  - `DATE` → `DATE`
- Si un campo ya existía con otro tipo o longitud (por ejemplo texto largo `50` en vez de `254`, o número guardado como texto), la herramienta intenta **convertir el valor** al tipo estándar (aceptando coma o punto decimal y formatos de fecha `dd/mm/aaaa` o `yyyy-mm-dd`) y registra cualquier truncamiento o falla en el reporte.
- Se conserva la estructura original de ***Feature Datasets*** dentro de la GDB de salida.

### Campos autocompletados automáticamente
- **Polígonos:** `AREA_HA` (hectáreas), `SU_M2` (m²), `SU_KM2` (km²), `PERI_M` (perímetro en m), redondeados según los decimales del estándar (`3` por defecto).
- **Líneas:** `EXT_M` / `LONG_M` (metros), `EXT_KM` / `LONG_KM` (km).
- **Coordenadas UTM (cuando el estándar de la capa incluye estos campos):** `COOR_X`, `COOR_Y` (en el sistema UTM elegido, usando punto / `trueCentroid` / `centroid`) y `HUSO` (extraído del código EPSG o nombre del sistema UTM, ej. `18` o `19`).
- **División político-administrativa (`COMUNA`, `REGION`, `LOCALIDAD`):** mediante intersección espacial (`SpatialJoin` `JOIN_ONE_TO_MANY`) contra la capa de referencia. Si un polígono o línea cruza más de una entidad, concatena los valores únicos separados por `, ` (ej. `"Santiago, Providencia"`).

---

## 8. Interpretación del Reporte Excel de Auditoría

El informe generado contiene 4 hojas:

1. **`Resumen_Ejecutivo`**: parámetros de ejecución y contadores globales (capas procesadas, mapeadas, enviadas a `Otras capas`, campos faltantes creados, campos extra, orden distinto, tipos normalizados y registros autocompletados).
2. **`Mapeo_de_Capas`**: detalle fila por fila de cada Feature Class (nombre de entrada, dataset, nombre de salida, elemento SEIA asignado, método, similitud, conteo de entidades, discrepancias y estado).
3. **`Discrepancias_Campos`**: inventario detallado de cada diferencia de esquema (`Faltante`, `Extra_Conservado`, `Extra_Eliminado`, `Orden_Distinto`, `Tipo_Distinto`, `Longitud_Distinta`), con severidad (`Error`, `Advertencia`, `Info`) y acción realizada.
4. **`Autocompletado_y_Conv`**: resumen estadístico por capa y campo de los cálculos geométricos, coordenadas, cruces espaciales (incluyendo cantidad de registros que intersectan múltiples comunas/regiones/localidades o sin cobertura) y advertencias de conversión de datos.

---

## 9. Personalización del diccionario de equivalencias

Si en tu organización utilizan abreviaturas frecuentes que no coinciden automáticamente con el Diccionario SEIA, puedes editar [config/equivalencias_capas.json](config/equivalencias_capas.json) con cualquier editor de texto:

```json
{
  "equivalencias": {
    "partes_obras_punto": "Parte, obra y acciones tipo punto",
    "mi_abreviatura_ruido": "Receptores de ruido",
    "linea_transmision": "Parte, obra y acciones tipo línea"
  }
}
```

- La **clave** (izquierda) puede ir en minúsculas y con guiones bajos; el sistema la normaliza automáticamente.
- El **valor** (derecha) debe coincidir exactamente con el texto de la columna `Elemento cartografiable` de la hoja `Diccionario de terminos` (puedes copiarlo desde la hoja `Catalogo_SEIA` de cualquier planilla de mapeo).

---

## 10. Ejecución por línea de comandos (CLI)

Para automatizaciones por lotes fuera de la interfaz gráfica de ArcGIS Pro, puedes usar `run_cli.py` con el Python de ArcGIS Pro (`propy.bat`):

```bat
"C:\Program Files\ArcGIS\Pro\bin\Python\Scripts\propy.bat" run_cli.py preanalizar ^
  --input-gdb "C:\datos\Proyecto.gdb" ^
  --output-mapping "C:\datos\Mapeo_SEIA.xlsx" ^
  --suffix v0

"C:\Program Files\ArcGIS\Pro\bin\Python\Scripts\propy.bat" run_cli.py estandarizar ^
  --input-gdb "C:\datos\Proyecto.gdb" ^
  --output-gdb "C:\datos\Proyecto_SEIA_Estandar.gdb" ^
  --output-report "C:\datos\Reporte_SEIA.xlsx" ^
  --utm-wkid 32719 ^
  --mapping-xlsx "C:\datos\Mapeo_SEIA.xlsx" ^
  --ref-admin-fc "C:\datos\Base.gdb\Comunas_Localidades" ^
  --suffix v0
```

Usa `--help` después de `preanalizar` o `estandarizar` para ver todas las banderas disponibles (`--filter-suffix _v0`, `--strict`, `--keep-names`, `--no-overwrite-geo`, `--overwrite-admin`, etc.).

---

## 11. Solución de problemas frecuentes

- **Símbolo `!` (*Repair project item*) al agregar el `.pyt`:**
  - Verifica con **clic derecho → Check Syntax** en Catalog.
  - Asegúrate de haber descomprimido todo el repositorio (incluyendo `seia_core/`, `estandares/` y `config/`) y no abrir el `.pyt` desde dentro de un `.zip`.
  - Si faltara `openpyxl`, instálalo desde **Package Manager** en ArcGIS Pro.
- **No se completan `COMUNA`, `REGION` o `LOCALIDAD`:**
  - Verifica que hayas seleccionado la *Feature Class de referencia* y que los desplegables de campos (`ref_comuna_field`, `ref_region_field`, `ref_localidad_field`) tengan asignados los campos correctos.
  - Recuerda que en el Diccionario SEIA oficial no todas las capas incluyen los tres campos (por ejemplo, `Parte, obra y acciones tipo polígono` solo define campos geométricos en `Diccionario de terminos`, mientras que `Áreas de influencia` sí incluye `LOCALIDAD`, `COMUNA` y `REGION`).
- **Actualizaste archivos del repositorio pero ArcGIS Pro sigue usando la versión anterior:**
  - Haz clic derecho sobre `Estandar_SEIA.pyt` en Catalog → **Refresh**, o reinicia ArcGIS Pro para recargar `seia_core` en memoria.
