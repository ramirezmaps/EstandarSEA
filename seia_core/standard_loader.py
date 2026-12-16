"""Parser for the official SEA 'Diccionario de términos de geoinformación en el SEIA' Excel workbook."""
from __future__ import annotations

import os
import unicodedata
from dataclasses import dataclass
from typing import Dict, List, Optional

import openpyxl

from .models import FieldSpec, LayerStandard


DEFAULT_STANDARD_REL_PATH = os.path.join("estandares", "Diccionario_SEIA.xlsx")

GEOMETRY_MAP = {
    "punto": "Point",
    "linea": "Polyline",
    "poligono": "Polygon",
}


def strip_accents(text: str) -> str:
    """Return lowercase ASCII-folded text without diacritics."""
    nfkd = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch))


def _clean_str(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _parse_int(value: object) -> Optional[int]:
    if value is None:
        return None
    s = str(value).strip()
    if not s or s == "-":
        return None
    try:
        return int(float(s))
    except (ValueError, TypeError):
        return None


def map_seia_datatype(raw_type: str) -> str:
    """Map SEIA Excel 'Tipo de dato' text to ArcGIS AddField field_type."""
    upper = raw_type.upper()
    if "STRING" in upper or "TEXTO" in upper or "CADENA" in upper:
        return "TEXT"
    if "DOUBLE" in upper or "DECIMAL" in upper or "FLOAT" in upper:
        return "DOUBLE"
    # Note: the official SEIA Excel contains the typo 'INTERGER'
    if "INTERGER" in upper or "INTEGER" in upper or "ENTERO" in upper:
        return "LONG"
    if "DATE" in upper or "FECHA" in upper:
        return "DATE"
    return "TEXT"


def map_seia_geometry(raw_geometry: str) -> str:
    """Map Spanish geometry label ('Punto', 'Línea', 'Polígono') to ArcGIS geometry type."""
    key = strip_accents(raw_geometry).lower().strip()
    return GEOMETRY_MAP.get(key, raw_geometry.strip())


@dataclass
class SeiaStandardCatalog:
    """In-memory catalog of all SEIA layer standards and aliases."""

    source_path: str
    layers: Dict[str, LayerStandard]  # Key: exact Elemento cartografiable
    alias_to_element: Dict[str, str]  # Key: exact alias phrase -> Elemento cartografiable
    fallback_element_name: str = "Otras capas"

    def get_standard(self, element_name: str, input_geometry: Optional[str] = None) -> LayerStandard:
        """Return LayerStandard for element_name, falling back to 'Otras capas' if unknown."""
        std = self.layers.get(element_name)
        if std is None:
            return self.get_fallback(input_geometry or "Polygon")
        return std

    def get_fallback(self, input_geometry: str) -> LayerStandard:
        """Return 'Otras capas' minimum standard adapted to the layer's geometry type."""
        base = self.layers.get(self.fallback_element_name)
        if base is None:
            fields = [
                FieldSpec("NOMBRE", "TEXT", "Cadena de texto (STRING)", 254, None, None),
                FieldSpec("COMUNA", "TEXT", "Cadena de texto (STRING)", 254, None, None),
                FieldSpec("REGION", "TEXT", "Cadena de texto (STRING)", 254, None, None),
            ]
            return LayerStandard(
                element_name=self.fallback_element_name,
                geometry_type=input_geometry,
                raw_geometry=input_geometry,
                component_path="Otros",
                fields=fields,
                is_fallback=True,
            )
        return LayerStandard(
            element_name=base.element_name,
            geometry_type=input_geometry or base.geometry_type,
            raw_geometry=base.raw_geometry,
            component_path=base.component_path,
            fields=list(base.fields),
            aliases=list(base.aliases),
            is_fallback=True,
        )


def _find_sheet(wb: openpyxl.Workbook, candidates: List[str]) -> Optional[openpyxl.worksheet.worksheet.Worksheet]:
    norm_sheets = {strip_accents(name).lower().strip(): name for name in wb.sheetnames}
    for cand in candidates:
        key = strip_accents(cand).lower().strip()
        if key in norm_sheets:
            return wb[norm_sheets[key]]
    return None


def load_seia_standard(excel_path: str) -> SeiaStandardCatalog:
    """Load the SEIA standard from the official Excel workbook."""
    if not os.path.isfile(excel_path):
        raise FileNotFoundError(f"No se encontró el archivo Excel del estándar SEIA: {excel_path}")

    with open(excel_path, "rb") as fh:
        wb = openpyxl.load_workbook(fh, read_only=True, data_only=True)
        try:
            return _parse_workbook(wb, excel_path)
        finally:
            wb.close()


def _parse_workbook(wb: openpyxl.Workbook, excel_path: str) -> SeiaStandardCatalog:
    ws = _find_sheet(wb, ["Diccionario de terminos", "Diccionario de términos"])
    if ws is None:
        raise ValueError(
            f"El libro '{excel_path}' no contiene la hoja 'Diccionario de terminos'. "
            f"Hojas disponibles: {wb.sheetnames}"
        )

    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        raise ValueError("La hoja 'Diccionario de terminos' está vacía.")

    # Locate column indices dynamically from header row
    header = [strip_accents(_clean_str(c)).lower() for c in rows[0]]
    col_elem = _find_col(header, ["elemento cartografiable"], default=4)
    col_nom = _find_col(header, ["nomenclatura", "campo"], default=5)
    col_desc = _find_col(header, ["descripcion"], default=6)
    col_ent = _find_col(header, ["tipo de entidad", "geometria"], default=7)
    col_tipo = _find_col(header, ["tipo de dato"], default=8)
    col_lon = _find_col(header, ["longitud"], default=9)
    col_dec = _find_col(header, ["decimales", "precision"], default=10)

    layers: Dict[str, LayerStandard] = {}
    comp_levels = ["", "", "", ""]
    current_elem = ""

    for row in rows[1:]:
        if not row or len(row) <= col_nom:
            continue
        for lvl in range(min(4, col_elem)):
            val = _clean_str(row[lvl])
            if val:
                comp_levels[lvl] = val
                for sub in range(lvl + 1, 4):
                    comp_levels[sub] = ""

        elem_raw = _clean_str(row[col_elem])
        if elem_raw:
            current_elem = elem_raw
        elem = current_elem

        field_name = _clean_str(row[col_nom])
        if not elem or not field_name:
            continue

        raw_geom = _clean_str(row[col_ent]) if len(row) > col_ent else ""
        raw_type = _clean_str(row[col_tipo]) if len(row) > col_tipo else "Cadena de texto (STRING)"
        length = _parse_int(row[col_lon]) if len(row) > col_lon else None
        dec = _parse_int(row[col_dec]) if len(row) > col_dec else None
        desc = _clean_str(row[col_desc]) if len(row) > col_desc else ""

        arcgis_type = map_seia_datatype(raw_type)
        if arcgis_type == "TEXT":
            precision, scale = None, None
            length = length or 254
        elif arcgis_type == "DATE":
            length, precision, scale = None, None, None
        else:
            precision = length
            scale = dec if dec is not None else 0
            length = None

        spec = FieldSpec(
            name=field_name,
            arcgis_type=arcgis_type,
            raw_type=raw_type,
            length=length,
            precision=precision,
            scale=scale,
            description=desc,
        )

        if elem not in layers:
            comp_path = " > ".join(c for c in comp_levels if c)
            is_fb = strip_accents(elem).lower() == "otras capas"
            layers[elem] = LayerStandard(
                element_name=elem,
                geometry_type=map_seia_geometry(raw_geom),
                raw_geometry=raw_geom,
                component_path=comp_path,
                fields=[],
                is_fallback=is_fb,
            )

        # Avoid accidental duplicate field definitions within an element
        existing_names = {f.name.upper() for f in layers[elem].fields}
        if spec.name.upper() not in existing_names:
            layers[elem].fields.append(spec)

    alias_to_element: Dict[str, str] = {}
    # Register specific 'Áreas de influencia' names from the summary sheet
    ai_ws = _find_sheet(wb, ["Áreas de influencia", "Areas de influencia"])
    ai_target = next(
        (k for k in layers if strip_accents(k).lower() == "areas de influencia"),
        None,
    )
    if ai_ws is not None and ai_target is not None:
        for row in list(ai_ws.iter_rows(values_only=True))[1:]:
            if row and len(row) > 4:
                specific_name = _clean_str(row[4])
                if specific_name and specific_name not in layers:
                    alias_to_element[specific_name] = ai_target
                    layers[ai_target].aliases.append(specific_name)

    return SeiaStandardCatalog(
        source_path=excel_path,
        layers=layers,
        alias_to_element=alias_to_element,
    )


def _find_col(header: List[str], keywords: List[str], default: int) -> int:
    for idx, col in enumerate(header):
        for kw in keywords:
            if kw in col:
                return idx
    return default
