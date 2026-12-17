# -*- coding: utf-8 -*-
"""ArcGIS Pro Python Toolbox para revisión, estandarización y autocompletado según estándar SEIA."""

import os
import sys

import arcpy

TOOLBOX_DIR = os.path.dirname(os.path.abspath(__file__))


def _load_local_seia_core(force_reload=False):
    """Ensure seia_core is loaded from THIS toolbox's directory (evicting stale sys.modules)."""
    if TOOLBOX_DIR in sys.path:
        sys.path.remove(TOOLBOX_DIR)
    sys.path.insert(0, TOOLBOX_DIR)

    expected_pkg_dir = os.path.normcase(os.path.abspath(os.path.join(TOOLBOX_DIR, "seia_core")))
    loaded_pkg = sys.modules.get("seia_core")
    loaded_file = getattr(loaded_pkg, "__file__", "") if loaded_pkg is not None else ""
    loaded_dir = os.path.normcase(os.path.dirname(os.path.abspath(loaded_file))) if loaded_file else ""

    if force_reload or loaded_pkg is None or loaded_dir != expected_pkg_dir:
        for mod_name in [k for k in list(sys.modules) if k == "seia_core" or k.startswith("seia_core.")]:
            del sys.modules[mod_name]

    from seia_core.pipeline import run_preanalysis, run_standardization
    from seia_core.spatial_autocomplete import detect_admin_ref_fields
    return run_preanalysis, run_standardization, detect_admin_ref_fields


run_preanalysis, run_standardization, detect_admin_ref_fields = _load_local_seia_core(force_reload=True)


DEFAULT_EXCEL = os.path.join(TOOLBOX_DIR, "estandares", "Diccionario_SEIA.xlsx")
DEFAULT_EQUIV = os.path.join(TOOLBOX_DIR, "config", "equivalencias_capas.json")


class Toolbox(object):
    def __init__(self):
        self.label = "Estandarizacion Geoinformacion SEIA"
        self.alias = "EstandarSEIA"
        self.tools = [PreanalizarMapeoSEIA, EstandarizarGDBSEIA]


class PreanalizarMapeoSEIA(object):
    """Herramienta 1: Pre-análisis de nombres y generación de Excel de mapeo editable."""

    def __init__(self):
        self.label = "1. Pre-analizar y Generar Mapeo de Capas SEIA"
        self.description = (
            "Compara los Feature Classes de la GDB de entrada contra el Diccionario SEIA "
            "y genera una planilla Excel editable con sugerencias automáticas y lista desplegable."
        )
        self.canRunInBackground = False

    def getParameterInfo(self):
        p_gdb = arcpy.Parameter(
            displayName="Geodatabase (.gdb) de entrada",
            name="input_gdb",
            datatype="DEWorkspace",
            parameterType="Required",
            direction="Input",
        )
        p_gdb.filter.list = ["Local Database"]

        p_excel = arcpy.Parameter(
            displayName="Excel Diccionario SEIA (estándar oficial)",
            name="standard_excel",
            datatype="DEFile",
            parameterType="Required",
            direction="Input",
        )
        p_excel.filter.list = ["xlsx", "xls"]
        if os.path.isfile(DEFAULT_EXCEL):
            p_excel.value = DEFAULT_EXCEL

        p_out_xlsx = arcpy.Parameter(
            displayName="Planilla Excel de mapeo de salida (.xlsx)",
            name="output_mapping_xlsx",
            datatype="DEFile",
            parameterType="Required",
            direction="Output",
        )
        p_out_xlsx.filter.list = ["xlsx"]

        p_equiv = arcpy.Parameter(
            displayName="Diccionario JSON de equivalencias (opcional)",
            name="equivalences_json",
            datatype="DEFile",
            parameterType="Optional",
            direction="Input",
        )
        p_equiv.filter.list = ["json"]
        if os.path.isfile(DEFAULT_EQUIV):
            p_equiv.value = DEFAULT_EQUIV

        p_suffix = arcpy.Parameter(
            displayName="Texto complementario / sufijo opcional (ej. v0)",
            name="complementary_suffix",
            datatype="GPString",
            parameterType="Optional",
            direction="Input",
        )

        p_rename = arcpy.Parameter(
            displayName="Proponer nombres normalizados según estándar SEIA",
            name="rename_to_standard",
            datatype="GPBoolean",
            parameterType="Optional",
            direction="Input",
        )
        p_rename.value = True

        p_sim = arcpy.Parameter(
            displayName="Umbral mínimo de similitud (0.0 a 1.0)",
            name="min_similarity",
            datatype="GPDouble",
            parameterType="Optional",
            direction="Input",
        )
        p_sim.value = 0.58

        p_filter = arcpy.Parameter(
            displayName="Filtrar solo capas cuyo nombre termine en (ej. _v0; vacío = todas)",
            name="name_filter_suffix",
            datatype="GPString",
            parameterType="Optional",
            direction="Input",
        )

        return [p_gdb, p_excel, p_out_xlsx, p_equiv, p_suffix, p_rename, p_sim, p_filter]

    def updateParameters(self, parameters):
        p_gdb, _, p_out_xlsx = parameters[0], parameters[1], parameters[2]
        if p_gdb.value and not p_out_xlsx.altered:
            gdb_path = p_gdb.valueAsText
            parent = os.path.dirname(gdb_path)
            base = os.path.splitext(os.path.basename(gdb_path))[0]
            p_out_xlsx.value = os.path.join(parent, f"{base}_Mapeo_SEIA.xlsx")

    def execute(self, parameters, messages):
        run_pre, _, _ = _load_local_seia_core()
        run_pre(
            arcpy_mod=arcpy,
            input_gdb=parameters[0].valueAsText,
            standard_excel_path=parameters[1].valueAsText,
            output_mapping_xlsx=parameters[2].valueAsText,
            equivalences_json=parameters[3].valueAsText,
            complementary_suffix=parameters[4].valueAsText or "",
            rename_to_standard=bool(parameters[5].value),
            min_similarity=float(parameters[6].value or 0.58),
            name_filter_suffix=parameters[7].valueAsText or "",
            log=arcpy.AddMessage,
        )


class EstandarizarGDBSEIA(object):
    """Herramienta 2: Auditoría, creación de GDB estandarizada, autocompletado y reporte."""

    def __init__(self):
        self.label = "2. Revisar, Estandarizar y Autocompletar GDB SEIA"
        self.description = (
            "Genera una copia estandarizada de la GDB según el estándar SEIA (orden, tipos, "
            "longitudes, respaldo 'Otras capas'), autocompleta geometrías, coordenadas UTM y "
            "Comuna/Región/Localidad, y genera un reporte Excel multi-hoja."
        )
        self.canRunInBackground = False

    def getParameterInfo(self):
        p_gdb = arcpy.Parameter(
            displayName="Geodatabase (.gdb) de entrada",
            name="input_gdb",
            datatype="DEWorkspace",
            parameterType="Required",
            direction="Input",
        )
        p_gdb.filter.list = ["Local Database"]

        p_excel = arcpy.Parameter(
            displayName="Excel Diccionario SEIA (estándar oficial)",
            name="standard_excel",
            datatype="DEFile",
            parameterType="Required",
            direction="Input",
        )
        p_excel.filter.list = ["xlsx", "xls"]
        if os.path.isfile(DEFAULT_EXCEL):
            p_excel.value = DEFAULT_EXCEL

        p_out_gdb = arcpy.Parameter(
            displayName="Geodatabase estandarizada de salida (.gdb)",
            name="output_gdb",
            datatype="DEWorkspace",
            parameterType="Required",
            direction="Output",
        )

        p_out_rep = arcpy.Parameter(
            displayName="Reporte Excel de auditoría (.xlsx)",
            name="output_report_xlsx",
            datatype="DEFile",
            parameterType="Required",
            direction="Output",
        )
        p_out_rep.filter.list = ["xlsx"]

        p_sr = arcpy.Parameter(
            displayName="Sistema de coordenadas UTM para cálculos (ej. WGS 1984 UTM Zone 19S / 18S)",
            name="target_sr",
            datatype="GPSpatialReference",
            parameterType="Required",
            direction="Input",
        )
        try:
            p_sr.value = arcpy.SpatialReference(32719)
        except Exception:
            pass

        p_map_xlsx = arcpy.Parameter(
            displayName="Planilla de mapeo revisada (.xlsx, opcional)",
            name="mapping_xlsx",
            datatype="DEFile",
            parameterType="Optional",
            direction="Input",
        )
        p_map_xlsx.filter.list = ["xlsx"]

        p_equiv = arcpy.Parameter(
            displayName="Diccionario JSON de equivalencias (opcional)",
            name="equivalences_json",
            datatype="DEFile",
            parameterType="Optional",
            direction="Input",
        )
        p_equiv.filter.list = ["json"]
        if os.path.isfile(DEFAULT_EQUIV):
            p_equiv.value = DEFAULT_EQUIV

        p_ref_fc = arcpy.Parameter(
            displayName="Feature Class de referencia (Comuna / Región / Localidad)",
            name="ref_admin_fc",
            datatype="DEFeatureClass",
            parameterType="Optional",
            direction="Input",
            category="Autocompletado Espacial",
        )

        p_col_com = arcpy.Parameter(
            displayName="Campo de COMUNA en capa de referencia",
            name="ref_comuna_field",
            datatype="Field",
            parameterType="Optional",
            direction="Input",
            category="Autocompletado Espacial",
        )
        p_col_com.parameterDependencies = [p_ref_fc.name]

        p_col_reg = arcpy.Parameter(
            displayName="Campo de REGION en capa de referencia",
            name="ref_region_field",
            datatype="Field",
            parameterType="Optional",
            direction="Input",
            category="Autocompletado Espacial",
        )
        p_col_reg.parameterDependencies = [p_ref_fc.name]

        p_col_loc = arcpy.Parameter(
            displayName="Campo de LOCALIDAD en capa de referencia",
            name="ref_localidad_field",
            datatype="Field",
            parameterType="Optional",
            direction="Input",
            category="Autocompletado Espacial",
        )
        p_col_loc.parameterDependencies = [p_ref_fc.name]

        p_suffix = arcpy.Parameter(
            displayName="Texto complementario / sufijo opcional en nombres de salida (ej. v0)",
            name="complementary_suffix",
            datatype="GPString",
            parameterType="Optional",
            direction="Input",
            category="Opciones de Estandarización",
        )

        p_rename = arcpy.Parameter(
            displayName="Renombrar Feature Classes al nombre normalizado del estándar SEIA",
            name="rename_to_standard",
            datatype="GPBoolean",
            parameterType="Optional",
            direction="Input",
            category="Opciones de Estandarización",
        )
        p_rename.value = True

        p_strict = arcpy.Parameter(
            displayName="Modo estricto: eliminar campos extra en capas estándar (no afecta 'Otras capas')",
            name="strict_remove_extra",
            datatype="GPBoolean",
            parameterType="Optional",
            direction="Input",
            category="Opciones de Estandarización",
        )
        p_strict.value = False

        p_ow_geo = arcpy.Parameter(
            displayName="Recalcular siempre campos geométricos y coordenadas (áreas, longitudes, COOR_X/Y, HUSO)",
            name="overwrite_geometric",
            datatype="GPBoolean",
            parameterType="Optional",
            direction="Input",
            category="Autocompletado Espacial",
        )
        p_ow_geo.value = True

        p_ow_adm = arcpy.Parameter(
            displayName="Sobrescribir COMUNA/REGION/LOCALIDAD aunque ya tengan valores",
            name="overwrite_admin",
            datatype="GPBoolean",
            parameterType="Optional",
            direction="Input",
            category="Autocompletado Espacial",
        )
        p_ow_adm.value = False

        p_nocov = arcpy.Parameter(
            displayName="Texto cuando no intersecta capa de referencia (dejar vacío para NULL)",
            name="no_coverage_text",
            datatype="GPString",
            parameterType="Optional",
            direction="Input",
            category="Autocompletado Espacial",
        )

        p_filter = arcpy.Parameter(
            displayName="Filtrar solo capas cuyo nombre termine en (ej. _v0; vacío = todas)",
            name="name_filter_suffix",
            datatype="GPString",
            parameterType="Optional",
            direction="Input",
            category="Opciones de Estandarización",
        )

        return [
            p_gdb,        # 0
            p_excel,      # 1
            p_out_gdb,    # 2
            p_out_rep,    # 3
            p_sr,         # 4
            p_map_xlsx,   # 5
            p_equiv,      # 6
            p_ref_fc,     # 7
            p_col_com,    # 8
            p_col_reg,    # 9
            p_col_loc,    # 10
            p_suffix,     # 11
            p_rename,     # 12
            p_strict,     # 13
            p_ow_geo,     # 14
            p_ow_adm,     # 15
            p_nocov,      # 16
            p_filter,     # 17
        ]

    def updateParameters(self, parameters):
        p_gdb = parameters[0]
        p_out_gdb = parameters[2]
        p_out_rep = parameters[3]
        if p_gdb.value:
            gdb_path = p_gdb.valueAsText
            parent = os.path.dirname(gdb_path)
            base = os.path.splitext(os.path.basename(gdb_path))[0]
            if not p_out_gdb.altered:
                p_out_gdb.value = os.path.join(parent, f"{base}_SEIA_Estandar.gdb")
            if not p_out_rep.altered:
                p_out_rep.value = os.path.join(parent, f"{base}_Reporte_SEIA.xlsx")

        p_ref = parameters[7]
        if p_ref.value and p_ref.altered:
            try:
                if arcpy.Exists(p_ref.valueAsText):
                    names = [f.name for f in arcpy.ListFields(p_ref.valueAsText)]
                    detected = detect_admin_ref_fields(names)
                    if not parameters[8].altered and detected.get("COMUNA"):
                        parameters[8].value = detected["COMUNA"]
                    if not parameters[9].altered and detected.get("REGION"):
                        parameters[9].value = detected["REGION"]
                    if not parameters[10].altered and detected.get("LOCALIDAD"):
                        parameters[10].value = detected["LOCALIDAD"]
            except Exception:
                pass

    def execute(self, parameters, messages):
        _, run_std, _ = _load_local_seia_core()
        ref_field_map = {
            "COMUNA": parameters[8].valueAsText,
            "REGION": parameters[9].valueAsText,
            "LOCALIDAD": parameters[10].valueAsText,
        }
        run_std(
            arcpy_mod=arcpy,
            input_gdb=parameters[0].valueAsText,
            standard_excel_path=parameters[1].valueAsText,
            output_gdb=parameters[2].valueAsText,
            output_report_xlsx=parameters[3].valueAsText,
            target_sr=parameters[4].value,
            mapping_xlsx=parameters[5].valueAsText,
            equivalences_json=parameters[6].valueAsText,
            ref_admin_fc=parameters[7].valueAsText,
            ref_field_map=ref_field_map,
            complementary_suffix=parameters[11].valueAsText or "",
            rename_to_standard=bool(parameters[12].value),
            strict_remove_extra=bool(parameters[13].value),
            overwrite_geometric=bool(parameters[14].value),
            overwrite_admin=bool(parameters[15].value),
            no_coverage_text=parameters[16].valueAsText or "",
            name_filter_suffix=parameters[17].valueAsText or "",
            log=arcpy.AddMessage,
            warn=arcpy.AddWarning,
        )
