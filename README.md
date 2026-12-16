# Automatización de Revisión y Estandarización Geoinformación SEIA (ArcGIS Pro)

Solución en Python Toolbox (`.pyt`) y CLI para auditar, corregir esquemas y autocompletar atributos de Feature Classes en una File Geodatabase (`.gdb`) respecto al **Diccionario de términos de geoinformación en el SEIA** oficial del SEA.

> Consulta la guía completa paso a paso en [MANUAL_USUARIO.md](MANUAL_USUARIO.md).

## Estructura del Proyecto

- `Estandar_SEIA.pyt` — Caja de herramientas Python para ArcGIS Pro con 2 herramientas.
- `MANUAL_USUARIO.md` — Manual detallado de instalación, parámetros, reglas y solución de problemas.
- `estandares/Diccionario_SEIA.xlsx` — Copia local del Diccionario oficial SEIA (136 elementos cartografiables + 69 alias de Áreas de influencia + respaldo `Otras capas`).
- `config/equivalencias_capas.json` — Diccionario editable de equivalencias habituales entre nombres de GDB y el estándar.
- `seia_core/` — Módulos reutilizables (`standard_loader.py`, `fc_matcher.py`, `schema_processor.py`, `spatial_autocomplete.py`, `report_generator.py`, `pipeline.py`).
- `run_cli.py` — Ejecución desde línea de comandos con el Python de ArcGIS Pro (`propy.bat`).
- `tests/test_estandar_seia.py` — Pruebas unitarias y de integración.

## Uso en ArcGIS Pro

1. En el panel **Catalog** de ArcGIS Pro, haga clic derecho en **Toolboxes** > **Add Toolbox** y seleccione `Estandar_SEIA.pyt`.
2. **Paso 1 (Opcional / Recomendado): `1. Pre-analizar y Generar Mapeo de Capas SEIA`**
   - Analiza la `.gdb` de entrada, aplica equivalencias + similitud de texto/geometría y genera un Excel editable con lista desplegable oficial (`Catalogo_SEIA`) para corregir cualquier emparejamiento dudoso.
3. **Paso 2: `2. Revisar, Estandarizar y Autocompletar GDB SEIA`**
   - Seleccione la `.gdb` de entrada, la `.gdb` de salida y el sistema de coordenadas UTM de cálculo (ej. `WGS 1984 UTM Zone 19S` o `18S`).
   - Opcionalmente adjunte la planilla de mapeo revisada del Paso 1 y la Feature Class de referencia con `COMUNA`, `REGION` y `LOCALIDAD`.
   - Configure si desea agregar un texto complementario (ej. `v0`), renombrar capas al estándar o activar el modo estricto (eliminar campos extra en capas estándar).

## Reglas Implementadas

- **Capas no presentes en el diccionario**: se reportan y reciben el esquema mínimo de **`Otros -> Otras capas`** (`NOMBRE`, `COMUNA`, `REGION`) conservando sus campos adicionales.
- **Esquema y orden**: crea la copia estandarizada con los campos del estándar en orden exacto, tipos (`TEXT`, `DOUBLE`, `LONG`, `DATE`), longitudes y decimales oficiales, convirtiendo valores existentes y conservando (o eliminando en modo estricto) los campos extra al final.
- **Autocompletado geométrico**: calcula `AREA_HA`, `SU_M2`, `SU_KM2`, `PERI_M`, `EXT_M` (y `EXT_KM`/`LONG_KM`), `COOR_X`, `COOR_Y`, `HUSO` proyectando al sistema UTM seleccionado.
- **Autocompletado espacial**: intersecta contra la Feature Class de referencia para rellenar `COMUNA`, `REGION`, `LOCALIDAD` (concatenando valores únicos separados por `, ` cuando cruza más de una entidad).
- **Reporte Excel multi-hoja**: `Resumen_Ejecutivo`, `Mapeo_de_Capas`, `Discrepancias_Campos` y `Autocompletado_y_Conv`.

## Ejecución por Consola (opcional)

```bat
"C:\Program Files\ArcGIS\Pro\bin\Python\Scripts\propy.bat" run_cli.py preanalizar --input-gdb C:\datos\Proyecto.gdb --output-mapping C:\datos\Mapeo.xlsx
"C:\Program Files\ArcGIS\Pro\bin\Python\Scripts\propy.bat" run_cli.py estandarizar --input-gdb C:\datos\Proyecto.gdb --output-gdb C:\datos\Proyecto_SEIA.gdb --output-report C:\datos\Reporte_SEIA.xlsx --utm-wkid 32719 --ref-admin-fc C:\datos\Base.gdb\Comunas_Localidades --suffix v0
```
