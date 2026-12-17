"""Unit and mocked-arcpy integration tests for the SEIA GDB standardization suite."""
from __future__ import annotations

import os
import sys
import tempfile
import types
import unittest
from dataclasses import dataclass, field as dc_field
from typing import Any, Dict, List

import openpyxl

ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)

from seia_core.fc_matcher import (
    build_output_name,
    load_equivalences,
    match_layer,
    normalize_layer_name,
)
from seia_core.models import FieldSpec, InputLayerInfo
from seia_core.pipeline import filter_layers_by_suffix, run_preanalysis, run_standardization
from seia_core.report_generator import read_mapping_workbook, write_mapping_workbook
from seia_core.schema_processor import analyze_schema, convert_value
from seia_core.spatial_autocomplete import detect_admin_ref_fields, extract_utm_zone
from seia_core.standard_loader import load_seia_standard


EXCEL_PATH = os.path.join(ROOT_DIR, "estandares", "Diccionario_SEIA.xlsx")
EQUIV_PATH = os.path.join(ROOT_DIR, "config", "equivalencias_capas.json")


# ---------------------------------------------------------------------------
# Lightweight in-memory mock of arcpy for end-to-end testing without Pro
# ---------------------------------------------------------------------------
@dataclass
class _MockSR:
    name: str = "WGS_1984_UTM_Zone_19S"
    factoryCode: int = 32719


@dataclass
class _MockPoint:
    X: float
    Y: float


@dataclass
class _MockGeom:
    shape_type: str
    area_m2: float = 0.0
    length_m: float = 0.0
    x: float = 350000.1234
    y: float = 6300000.5678
    intersections: List[Dict[str, str]] = dc_field(default_factory=list)
    raise_on_label_point: bool = False

    @property
    def firstPoint(self) -> _MockPoint:
        return _MockPoint(self.x, self.y)

    @property
    def labelPoint(self) -> _MockPoint:
        if self.raise_on_label_point:
            raise SystemError("error return without exception set")
        return _MockPoint(self.x, self.y)

    @property
    def trueCentroid(self) -> _MockPoint:
        return _MockPoint(self.x, self.y)

    @property
    def centroid(self) -> _MockPoint:
        return _MockPoint(self.x, self.y)

    @property
    def length(self) -> float:
        return self.length_m

    def projectAs(self, target_sr: Any) -> "_MockGeom":
        return self

    def getArea(self, method: str, units: str) -> float:
        if units == "SQUAREMETERS":
            return self.area_m2
        if units == "HECTARES":
            return self.area_m2 / 10000.0
        return self.area_m2


@dataclass
class _MockField:
    name: str
    type: str
    length: int = 254
    aliasName: str = ""
    precision: int = 0
    scale: int = 0


@dataclass
class _MockFC:
    path: str
    shape_type: str
    sr: _MockSR
    fields: List[_MockField]
    rows: List[Dict[str, Any]]


class _MockCursor:
    def __init__(self, fc: _MockFC, field_names: List[str], update: bool = False):
        self.fc = fc
        self.field_names = field_names
        self.update = update
        self.idx = -1

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc, tb):
        return False

    def __iter__(self):
        for i, r in enumerate(self.fc.rows):
            self.idx = i
            yield [r.get(fn) for fn in self.field_names]

    def updateRow(self, values: List[Any]) -> None:
        row_dict = self.fc.rows[self.idx]
        for fn, val in zip(self.field_names, values):
            row_dict[fn] = val


class _MockInsertCursor:
    def __init__(self, fc: _MockFC, field_names: List[str]):
        self.fc = fc
        self.field_names = field_names

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc, tb):
        return False

    def insertRow(self, values: List[Any]) -> None:
        oid = len(self.fc.rows) + 1
        row_dict: Dict[str, Any] = {"OBJECTID": oid}
        for fn, val in zip(self.field_names, values):
            row_dict[fn] = val
        self.fc.rows.append(row_dict)


def build_mock_arcpy(fcs: Dict[str, _MockFC], datasets: Dict[str, List[str]]):
    mod = types.ModuleType("arcpy")
    mod.env = types.SimpleNamespace(workspace="")
    mod.SpatialReference = lambda code: _MockSR(f"WGS_1984_UTM_Zone_{code - 32700}S", code)

    def exists(path: str) -> bool:
        return path in fcs or path.endswith(".gdb") or any(
            path == f"{gdb}\\{ds}" for gdb in [os.path.dirname(p) for p in fcs if p.endswith(".gdb")] for ds in datasets
        ) or path in datasets

    mod.Exists = exists

    def list_fcs(feature_dataset: str = "") -> List[str]:
        ws = mod.env.workspace
        if feature_dataset:
            prefix = f"{ws}\\{feature_dataset}\\"
            return [p[len(prefix):] for p in fcs if p.startswith(prefix) and "\\" not in p[len(prefix):]]
        prefix = f"{ws}\\"
        return [p[len(prefix):] for p in fcs if p.startswith(prefix) and "\\" not in p[len(prefix):]]

    def list_datasets(feature_type: str = "") -> List[str]:
        ws = mod.env.workspace
        return list(datasets.get(ws, []))

    mod.ListFeatureClasses = list_fcs
    mod.ListDatasets = list_datasets
    mod.ListFields = lambda path: list(fcs[path].fields)
    mod.Describe = lambda path: types.SimpleNamespace(
        shapeType=fcs[path].shape_type,
        spatialReference=fcs[path].sr,
        hasM=False,
        hasZ=False,
        OIDFieldName="OBJECTID",
    )

    def create_fgdb(parent: str, name: str):
        gdb_path = os.path.join(parent, name)
        datasets.setdefault(gdb_path, [])

    def create_fd(gdb_path: str, ds_name: str, sr: Any):
        datasets.setdefault(gdb_path, [])
        if ds_name not in datasets[gdb_path]:
            datasets[gdb_path].append(ds_name)
        datasets[f"{gdb_path}\\{ds_name}"] = []

    def create_fc(out_path: str, out_name: str, geometry_type: str, has_m="DISABLED", has_z="DISABLED", spatial_reference=None):
        geom_rev = {"POINT": "Point", "POLYLINE": "Polyline", "POLYGON": "Polygon"}
        fc_path = f"{out_path}\\{out_name}"
        fcs[fc_path] = _MockFC(
            path=fc_path,
            shape_type=geom_rev.get(geometry_type, "Polygon"),
            sr=spatial_reference or _MockSR(),
            fields=[_MockField("OBJECTID", "OID"), _MockField("SHAPE", "Geometry")],
            rows=[],
        )

    def add_field(in_table: str, field_name: str, field_type: str, field_precision=None, field_scale=None, field_length=None, field_alias="", field_is_nullable="NULLABLE"):
        fcs[in_table].fields.append(
            _MockField(
                name=field_name,
                type=field_type,
                length=field_length or 254,
                aliasName=field_alias or field_name,
                precision=field_precision or 0,
                scale=field_scale or 0,
            )
        )

    def delete_item(path: str):
        for k in [p for p in list(fcs.keys()) if p == path or p.startswith(path + "\\")]:
            del fcs[k]

    mod.management = types.SimpleNamespace(
        GetCount=lambda path: [len(fcs[path].rows)],
        CreateFileGDB=create_fgdb,
        CreateFeatureDataset=create_fd,
        CreateFeatureclass=create_fc,
        AddField=add_field,
        Delete=delete_item,
    )

    class _FieldMap:
        def __init__(self):
            self.fields = []

        def addInputField(self, fc_path: str, field_name: str):
            self.fields.append(field_name)

    class _FieldMappings:
        def __init__(self):
            self.maps: List[_FieldMap] = []

        def addFieldMap(self, fm: _FieldMap):
            self.maps.append(fm)

    mod.FieldMap = _FieldMap
    mod.FieldMappings = _FieldMappings

    def spatial_join(target_features: str, join_features: str, out_feature_class: str, join_operation: str, join_type: str, field_mapping: Any, match_option: str):
        target_fc = fcs[target_features]
        sj_rows = []
        for idx, row in enumerate(target_fc.rows):
            oid = row.get("OBJECTID", idx + 1)
            geom = row.get("SHAPE@")
            inters = getattr(geom, "intersections", []) if geom else []
            if not inters:
                sj_rows.append({"TARGET_FID": oid})
            else:
                for hit in inters:
                    rec = {"TARGET_FID": oid}
                    rec.update(hit)
                    sj_rows.append(rec)
        fcs[out_feature_class] = _MockFC(
            path=out_feature_class,
            shape_type=target_fc.shape_type,
            sr=target_fc.sr,
            fields=[_MockField("TARGET_FID", "LONG")],
            rows=sj_rows,
        )

    mod.analysis = types.SimpleNamespace(SpatialJoin=spatial_join)
    mod.da = types.SimpleNamespace(
        SearchCursor=lambda path, fields: _MockCursor(fcs[path], fields, update=False),
        UpdateCursor=lambda path, fields: _MockCursor(fcs[path], fields, update=True),
        InsertCursor=lambda path, fields: _MockInsertCursor(fcs[path], fields),
    )
    return mod


# ---------------------------------------------------------------------------
# Unit & Integration Tests
# ---------------------------------------------------------------------------
class TestStandardLoader(unittest.TestCase):
    def test_load_official_seia_excel(self):
        catalog = load_seia_standard(EXCEL_PATH)
        self.assertEqual(len(catalog.layers), 136)
        self.assertIn("Parte, obra y acciones tipo punto", catalog.layers)
        self.assertIn("Áreas de influencia", catalog.layers)
        self.assertIn("Otras capas", catalog.layers)

        poa_pto = catalog.layers["Parte, obra y acciones tipo punto"]
        self.assertEqual(poa_pto.geometry_type, "Point")
        field_map = {f.name: f for f in poa_pto.fields}
        self.assertEqual(field_map["NOM_PYO"].arcgis_type, "TEXT")
        self.assertEqual(field_map["NOM_PYO"].length, 254)
        self.assertEqual(field_map["COOR_X"].arcgis_type, "DOUBLE")
        self.assertEqual(field_map["COOR_X"].scale, 3)
        self.assertEqual(field_map["HUSO"].arcgis_type, "LONG")

        # Check specific AI aliases from 'Áreas de influencia' sheet
        self.assertEqual(
            catalog.alias_to_element.get("Área de influencia de calidad del aire"),
            "Áreas de influencia",
        )

        # Fallback standard adapts to requested geometry
        fb_line = catalog.get_fallback("Polyline")
        self.assertTrue(fb_line.is_fallback)
        self.assertEqual(fb_line.geometry_type, "Polyline")
        self.assertEqual([f.name for f in fb_line.fields], ["NOMBRE", "COMUNA", "REGION"])


class TestLayerMatcher(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.catalog = load_seia_standard(EXCEL_PATH)
        cls.equiv = load_equivalences(EQUIV_PATH)

    def test_normalize_strips_version_suffix(self):
        self.assertEqual(normalize_layer_name("Receptores_Ruido_v0"), "receptores ruido")
        self.assertEqual(normalize_layer_name("Glaciares_v2_final"), "glaciares")

    def test_match_equivalence_and_poa_geometry_resolution(self):
        layer = InputLayerInfo(
            name="Partes_Obras_Pto_v0",
            dataset="",
            catalog_path="in.gdb\\Partes_Obras_Pto_v0",
            geometry_type="Point",
            spatial_reference_name="WGS_1984_UTM_Zone_19S",
            wkid=32719,
        )
        m = match_layer(layer, self.catalog, self.equiv, complementary_suffix="v0")
        self.assertEqual(m.matched_element, "Parte, obra y acciones tipo punto")
        self.assertEqual(m.match_method, "Equivalencia")
        self.assertTrue(m.geometry_compatible)
        self.assertTrue(m.output_name.endswith("_v0"))

    def test_match_alias_disambiguates_multiple_ai_layers(self):
        used = set()
        ai_1 = InputLayerInfo("Area_Influencia_de_Calidad_del_Aire", "", "x", "Polygon", "", 32719)
        ai_2 = InputLayerInfo("Area_de_influencia_de_flora", "", "y", "Polygon", "", 32719)
        m1 = match_layer(ai_1, self.catalog, self.equiv, used_output_names=used)
        m2 = match_layer(ai_2, self.catalog, self.equiv, used_output_names=used)
        self.assertEqual(m1.matched_element, "Áreas de influencia")
        self.assertEqual(m2.matched_element, "Áreas de influencia")
        self.assertNotEqual(m1.output_name.lower(), m2.output_name.lower())

    def test_unknown_layer_uses_fallback_otros(self):
        layer = InputLayerInfo("Infraestructura_Privada_XYZ_v0", "", "z", "Polyline", "", 32719)
        m = match_layer(layer, self.catalog, self.equiv, complementary_suffix="v0")
        self.assertEqual(m.matched_element, "Otras capas")
        self.assertEqual(m.status, "No_Mapeado_Otros")
        self.assertEqual(m.output_name, "Infraestructura_Privada_XYZ_v0")

    def test_mapping_workbook_roundtrip(self):
        layer = InputLayerInfo("Capa_Rara", "", "c", "Point", "", 32719)
        m = match_layer(layer, self.catalog, self.equiv)
        with tempfile.TemporaryDirectory() as tmp:
            import io
            xlsx = os.path.join(tmp, "mapeo.xlsx")
            write_mapping_workbook(xlsx, [m], self.catalog)
            with open(xlsx, "rb") as fh:
                buf = io.BytesIO(fh.read())
            wb = openpyxl.load_workbook(buf)
            try:
                ws = wb["Mapeo_Capas"]
                ws["D2"] = "Sitios astronómicos"
                ws["I2"] = "Sitios_Astronomicos_v0"
                wb.save(xlsx)
            finally:
                wb.close()

            overrides = read_mapping_workbook(xlsx)
            m2 = match_layer(layer, self.catalog, self.equiv, manual_overrides=overrides)
            self.assertEqual(m2.matched_element, "Sitios astronómicos")
            self.assertEqual(m2.match_method, "Manual")
            self.assertEqual(m2.output_name, "Sitios_Astronomicos_v0")


class TestSchemaAndConversions(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.catalog = load_seia_standard(EXCEL_PATH)

    def test_analyze_schema_order_missing_extra_type_and_strict(self):
        std = self.catalog.layers["Parte, obra y acciones tipo línea"]
        # Standard order: NOM_PYO, NOM_ABRE, TEMPO, FASE_PROY, EXT_M, COMUNA, REGION
        layer = InputLayerInfo(
            name="Obras_Lin",
            dataset="",
            catalog_path="x",
            geometry_type="Polyline",
            spatial_reference_name="",
            wkid=32719,
            fields=[
                {"name": "OBJECTID", "type": "OID", "length": None},
                {"name": "SHAPE", "type": "Geometry", "length": None},
                {"name": "EXT_M", "type": "String", "length": 30},     # Wrong type + out of order
                {"name": "NOM_PYO", "type": "String", "length": 100},  # Wrong length
                {"name": "MI_EXTRA", "type": "String", "length": 50},  # Extra field
            ],
        )
        disc, retained, order_mismatch = analyze_schema(layer, std, strict_remove_extra=False)
        issue_types = {d.issue_type for d in disc}
        self.assertIn("Faltante", issue_types)
        self.assertIn("Tipo_Distinto", issue_types)
        self.assertIn("Longitud_Distinta", issue_types)
        self.assertIn("Orden_Distinto", issue_types)
        self.assertIn("Extra_Conservado", issue_types)
        self.assertTrue(order_mismatch)
        self.assertEqual([f["name"] for f in retained], ["MI_EXTRA"])

        # Strict mode removes extra for standard layers, but keeps extra for 'Otras capas'
        disc_strict, retained_strict, _ = analyze_schema(layer, std, strict_remove_extra=True)
        self.assertEqual(retained_strict, [])
        self.assertTrue(any(d.issue_type == "Extra_Eliminado" for d in disc_strict))

        fb = self.catalog.get_fallback("Polyline")
        _, retained_fb, _ = analyze_schema(layer, fb, strict_remove_extra=True)
        self.assertGreater(len(retained_fb), 0)

    def test_convert_value_cases(self):
        dbl_spec = FieldSpec("EXT_M", "DOUBLE", "DOUBLE", None, 24, 3)
        int_spec = FieldSpec("HUSO", "LONG", "INTERGER", None, 18, 0)
        txt_spec = FieldSpec("NOMBRE", "TEXT", "STRING", 5, None, None)
        dt_spec = FieldSpec("FECHA_INI", "DATE", "DATE", None, None, None)

        self.assertEqual(convert_value("123,45", dbl_spec), (123.45, False))
        self.assertEqual(convert_value("abc", dbl_spec), (None, True))
        self.assertEqual(convert_value("19", int_spec), (19, False))
        self.assertEqual(convert_value("ABCDEFG", txt_spec), ("ABCDE", True))
        dt_val, dt_warn = convert_value("16/12/2026", dt_spec)
        self.assertFalse(dt_warn)
        self.assertEqual((dt_val.year, dt_val.month, dt_val.day), (2026, 12, 16))


class TestEndToEndMockedArcpy(unittest.TestCase):
    def test_preanalysis_and_standardization_pipeline(self):
        with tempfile.TemporaryDirectory() as tmp:
            in_gdb = os.path.join(tmp, "Proyecto.gdb")
            out_gdb = os.path.join(tmp, "Proyecto_SEIA.gdb")
            map_xlsx = os.path.join(tmp, "Mapeo.xlsx")
            rep_xlsx = os.path.join(tmp, "Reporte_SEIA.xlsx")
            ref_fc = os.path.join(tmp, "Base.gdb", "Division_Admin")

            sr19 = _MockSR("WGS_1984_UTM_Zone_19S", 32719)
            fcs = {
                f"{in_gdb}\\AI_Calidad_Aire_v0": _MockFC(
                    path=f"{in_gdb}\\AI_Calidad_Aire_v0",
                    shape_type="Polygon",
                    sr=sr19,
                    fields=[
                        _MockField("OBJECTID", "OID"),
                        _MockField("SHAPE", "Geometry"),
                        _MockField("COMUNA", "String", 50),  # out of order + short length
                        _MockField("NOMBRE", "String", 254),
                        _MockField("ID_INTERNO", "Integer"),
                    ],
                    rows=[
                        {
                            "OBJECTID": 1,
                            "SHAPE@": _MockGeom(
                                "Polygon",
                                area_m2=25000.0,
                                length_m=700.0,
                                raise_on_label_point=True,
                                intersections=[
                                    {"NOM_COM": "Santiago", "NOM_REG": "Metropolitana"},
                                    {"NOM_COM": "Providencia", "NOM_REG": "Metropolitana"},
                                ],
                            ),
                            "COMUNA": "",
                            "NOMBRE": "AI Calidad del Aire",
                            "ID_INTERNO": 101,
                        },
                        {
                            "OBJECTID": 2,
                            "SHAPE@": _MockGeom(
                                "Polygon",
                                area_m2=10000.0,
                                length_m=400.0,
                                intersections=[],  # No coverage
                            ),
                            "COMUNA": "Las Condes",  # Already populated -> preserved when overwrite_admin=False
                            "NOMBRE": "AI Calidad del Aire 2",
                            "ID_INTERNO": 102,
                        },
                    ],
                ),
                f"{in_gdb}\\Medio_Fisico\\Mi_Capa_Especial_v0": _MockFC(
                    path=f"{in_gdb}\\Medio_Fisico\\Mi_Capa_Especial_v0",
                    shape_type="Polyline",
                    sr=sr19,
                    fields=[
                        _MockField("OBJECTID", "OID"),
                        _MockField("SHAPE", "Geometry"),
                        _MockField("OBSERVACION", "String", 120),
                    ],
                    rows=[
                        {
                            "OBJECTID": 1,
                            "SHAPE@": _MockGeom(
                                "Polyline",
                                length_m=1520.5,
                                intersections=[{"NOM_COM": "Colina", "NOM_REG": "Metropolitana"}],
                            ),
                            "OBSERVACION": "Traza auxiliar",
                        }
                    ],
                ),
                ref_fc: _MockFC(
                    path=ref_fc,
                    shape_type="Polygon",
                    sr=sr19,
                    fields=[
                        _MockField("OBJECTID", "OID"),
                        _MockField("SHAPE", "Geometry"),
                        _MockField("NOM_COM", "String", 100),
                        _MockField("NOM_REG", "String", 100),
                    ],
                    rows=[],
                ),
            }
            datasets = {
                in_gdb: ["Medio_Fisico"],
                f"{in_gdb}\\Medio_Fisico": [],
            }
            mock_arcpy = build_mock_arcpy(fcs, datasets)

            # 1. Preanalysis
            matches = run_preanalysis(
                arcpy_mod=mock_arcpy,
                input_gdb=in_gdb,
                standard_excel_path=EXCEL_PATH,
                output_mapping_xlsx=map_xlsx,
                equivalences_json=EQUIV_PATH,
                complementary_suffix="v0",
                log=lambda _: None,
            )
            self.assertEqual(len(matches), 2)
            self.assertTrue(os.path.isfile(map_xlsx))

            # 2. Standardization
            _, _, summaries = run_standardization(
                arcpy_mod=mock_arcpy,
                input_gdb=in_gdb,
                standard_excel_path=EXCEL_PATH,
                output_gdb=out_gdb,
                output_report_xlsx=rep_xlsx,
                target_sr=sr19,
                mapping_xlsx=map_xlsx,
                equivalences_json=EQUIV_PATH,
                ref_admin_fc=ref_fc,
                complementary_suffix="v0",
                log=lambda _: None,
                warn=lambda _: None,
            )
            self.assertEqual(len(summaries), 2)
            self.assertTrue(os.path.isfile(rep_xlsx))

            # Verify standardized polygon FC schema order, metrics, and admin autocompletion
            out_pol = fcs[f"{out_gdb}\\Areas_de_influencia_v0"]
            non_sys_names = [f.name for f in out_pol.fields if f.name not in {"OBJECTID", "SHAPE"}]
            self.assertEqual(
                non_sys_names,
                ["NOMBRE", "COMP_AMB", "FASE_PROY", "LOCALIDAD", "AREA_HA", "SU_M2", "COMUNA", "REGION", "ID_INTERNO"],
            )
            self.assertEqual(out_pol.rows[0]["AREA_HA"], 2.5)
            self.assertEqual(out_pol.rows[0]["SU_M2"], 25000.0)
            self.assertEqual(out_pol.rows[0]["COMUNA"], "Santiago, Providencia")
            self.assertEqual(out_pol.rows[0]["REGION"], "Metropolitana")
            # Row 2 already had COMUNA='Las Condes' -> preserved
            self.assertEqual(out_pol.rows[1]["COMUNA"], "Las Condes")

            # Verify fallback 'Otras capas' in preserved Feature Dataset
            out_fb = fcs[f"{out_gdb}\\Medio_Fisico\\Mi_Capa_Especial_v0"]
            fb_fields = [f.name for f in out_fb.fields if f.name not in {"OBJECTID", "SHAPE"}]
            self.assertEqual(fb_fields, ["NOMBRE", "COMUNA", "REGION", "OBSERVACION"])
            self.assertEqual(out_fb.rows[0]["COMUNA"], "Colina")
            self.assertEqual(out_fb.rows[0]["OBSERVACION"], "Traza auxiliar")

            # Verify multi-sheet audit report
            with open(rep_xlsx, "rb") as fh:
                wb_rep = openpyxl.load_workbook(fh, read_only=True)
                try:
                    self.assertEqual(
                        wb_rep.sheetnames,
                        ["Resumen_Ejecutivo", "Mapeo_de_Capas", "Discrepancias_Campos", "Autocompletado_y_Conv"],
                    )
                finally:
                    wb_rep.close()

    def test_point_and_line_geometry_autocompletion(self):
        with tempfile.TemporaryDirectory() as tmp:
            in_gdb = os.path.join(tmp, "Proyecto2.gdb")
            out_gdb = os.path.join(tmp, "Proyecto2_SEIA.gdb")
            rep_xlsx = os.path.join(tmp, "Reporte2.xlsx")
            sr18 = _MockSR("WGS_1984_UTM_Zone_18S", 32718)
            fcs = {
                f"{in_gdb}\\Receptores_de_ruido_v0": _MockFC(
                    path=f"{in_gdb}\\Receptores_de_ruido_v0",
                    shape_type="Point",
                    sr=sr18,
                    fields=[
                        _MockField("OBJECTID", "OID"),
                        _MockField("SHAPE", "Geometry"),
                        _MockField("NOMBRE", "String", 254),
                    ],
                    rows=[
                        {
                            "OBJECTID": 1,
                            "SHAPE@": _MockGeom("Point", x=678901.23456, y=5890123.98765),
                            "NOMBRE": "R1",
                        }
                    ],
                ),
                f"{in_gdb}\\Partes_Obras_Lin": _MockFC(
                    path=f"{in_gdb}\\Partes_Obras_Lin",
                    shape_type="Polyline",
                    sr=sr18,
                    fields=[
                        _MockField("OBJECTID", "OID"),
                        _MockField("SHAPE", "Geometry"),
                        _MockField("NOM_PYO", "String", 254),
                    ],
                    rows=[
                        {
                            "OBJECTID": 1,
                            "SHAPE@": _MockGeom("Polyline", length_m=2345.6789),
                            "NOM_PYO": "Línea Eléctrica",
                        }
                    ],
                ),
            }
            datasets = {in_gdb: []}
            mock_arcpy = build_mock_arcpy(fcs, datasets)
            run_standardization(
                arcpy_mod=mock_arcpy,
                input_gdb=in_gdb,
                standard_excel_path=EXCEL_PATH,
                output_gdb=out_gdb,
                output_report_xlsx=rep_xlsx,
                target_sr=sr18,
                equivalences_json=EQUIV_PATH,
                log=lambda _: None,
                warn=lambda _: None,
            )
            out_pt = fcs[f"{out_gdb}\\Receptores_de_ruido"]
            self.assertEqual(out_pt.rows[0]["COOR_X"], 678901.235)
            self.assertEqual(out_pt.rows[0]["COOR_Y"], 5890123.988)
            self.assertEqual(out_pt.rows[0]["HUSO"], 18)

            out_ln = fcs[f"{out_gdb}\\Parte_obra_y_acciones_tipo_linea"]
            self.assertEqual(out_ln.rows[0]["EXT_M"], 2345.679)

    def test_suffix_filter_excludes_non_matching_layers(self):
        layers = [
            InputLayerInfo("Receptores_de_ruido_v0", "", "a", "Point", "", 32718),
            InputLayerInfo("Receptores_de_ruido_BORRADOR", "", "b", "Point", "", 32718),
            InputLayerInfo("Partes_Obras_Lin_V0", "", "c", "Polyline", "", 32718),
        ]
        sel, skip = filter_layers_by_suffix(layers, "_v0")
        self.assertEqual([l.name for l in sel], ["Receptores_de_ruido_v0", "Partes_Obras_Lin_V0"])
        self.assertEqual([l.name for l in skip], ["Receptores_de_ruido_BORRADOR"])

        with tempfile.TemporaryDirectory() as tmp:
            in_gdb = os.path.join(tmp, "ProyectoFiltro.gdb")
            out_gdb = os.path.join(tmp, "ProyectoFiltro_SEIA.gdb")
            map_xlsx = os.path.join(tmp, "MapeoFiltro.xlsx")
            rep_xlsx = os.path.join(tmp, "ReporteFiltro.xlsx")
            sr18 = _MockSR("WGS_1984_UTM_Zone_18S", 32718)
            fcs = {
                f"{in_gdb}\\Receptores_de_ruido_v0": _MockFC(
                    path=f"{in_gdb}\\Receptores_de_ruido_v0",
                    shape_type="Point",
                    sr=sr18,
                    fields=[_MockField("OBJECTID", "OID"), _MockField("SHAPE", "Geometry"), _MockField("NOMBRE", "String", 254)],
                    rows=[{"OBJECTID": 1, "SHAPE@": _MockGeom("Point", x=678900.0, y=5890120.0), "NOMBRE": "R1"}],
                ),
                f"{in_gdb}\\Capa_Antigua_bak": _MockFC(
                    path=f"{in_gdb}\\Capa_Antigua_bak",
                    shape_type="Point",
                    sr=sr18,
                    fields=[_MockField("OBJECTID", "OID"), _MockField("SHAPE", "Geometry"), _MockField("NOMBRE", "String", 254)],
                    rows=[{"OBJECTID": 1, "SHAPE@": _MockGeom("Point", x=678900.0, y=5890120.0), "NOMBRE": "Old"}],
                ),
            }
            datasets = {in_gdb: []}
            mock_arcpy = build_mock_arcpy(fcs, datasets)

            matches = run_preanalysis(
                arcpy_mod=mock_arcpy,
                input_gdb=in_gdb,
                standard_excel_path=EXCEL_PATH,
                output_mapping_xlsx=map_xlsx,
                equivalences_json=EQUIV_PATH,
                name_filter_suffix="_v0",
                log=lambda _: None,
            )
            self.assertEqual([m.input_name for m in matches], ["Receptores_de_ruido_v0"])

            _, _, summaries = run_standardization(
                arcpy_mod=mock_arcpy,
                input_gdb=in_gdb,
                standard_excel_path=EXCEL_PATH,
                output_gdb=out_gdb,
                output_report_xlsx=rep_xlsx,
                target_sr=sr18,
                equivalences_json=EQUIV_PATH,
                name_filter_suffix="_v0",
                log=lambda _: None,
                warn=lambda _: None,
            )
            self.assertEqual([s.input_name for s in summaries], ["Receptores_de_ruido_v0"])
            self.assertIn(f"{out_gdb}\\Receptores_de_ruido", fcs)
            self.assertNotIn(f"{out_gdb}\\Capa_Antigua_bak", fcs)

    def test_helpers(self):
        self.assertEqual(extract_utm_zone("WGS_1984_UTM_Zone_18S", 32718), 18)
        self.assertEqual(extract_utm_zone("WGS_1984_UTM_Zone_19S", 32719), 19)
        self.assertEqual(
            detect_admin_ref_fields(["OBJECTID", "NOM_COMUNA", "NOM_REGION", "ENTIDAD"]),
            {"COMUNA": "NOM_COMUNA", "REGION": "NOM_REGION", "LOCALIDAD": "ENTIDAD"},
        )
        used = set()
        self.assertEqual(build_output_name("Capa_v0", "Glaciares", used, True, "v0"), "Glaciares_v0")


if __name__ == "__main__":
    unittest.main(verbosity=2)
