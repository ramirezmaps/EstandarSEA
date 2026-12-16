"""Data models for SEIA Geoinformation standard, layer matching, and audit reporting."""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Dict, List, Optional


@dataclass(frozen=True)
class FieldSpec:
    """Definition of a single standardized attribute field from the SEIA dictionary."""

    name: str
    arcgis_type: str  # TEXT, DOUBLE, LONG, DATE
    raw_type: str
    length: Optional[int]
    precision: Optional[int]
    scale: Optional[int]
    description: str = ""


@dataclass
class LayerStandard:
    """Definition of a mappable SEIA layer ('Elemento cartografiable')."""

    element_name: str
    geometry_type: str  # Point, Polyline, Polygon (ArcGIS names)
    raw_geometry: str   # Punto, Línea, Polígono
    component_path: str = ""
    fields: List[FieldSpec] = field(default_factory=list)
    aliases: List[str] = field(default_factory=list)
    is_fallback: bool = False


@dataclass
class InputLayerInfo:
    """Metadata of an input Feature Class discovered in the source GDB."""

    name: str
    dataset: str  # Empty string if at GDB root
    catalog_path: str
    geometry_type: str  # Point, Polyline, Polygon
    spatial_reference_name: str
    wkid: Optional[int]
    fields: List[Dict[str, object]] = field(default_factory=list)
    feature_count: int = 0


@dataclass
class MatchResult:
    """Result of matching an input Feature Class against the SEIA standard."""

    input_name: str
    input_dataset: str
    input_geometry: str
    matched_element: str
    match_method: str  # Manual, Equivalencia, Exacto, Alias, Similitud, Fallback_Otros
    similarity_score: float
    status: str  # Confirmado, Auto, Revisar, No_Mapeado_Otros
    geometry_compatible: bool
    output_name: str
    notes: str = ""


@dataclass
class FieldDiscrepancy:
    """Single schema discrepancy detected when comparing input FC fields to the SEIA standard."""

    layer_name: str
    matched_element: str
    field_name: str
    issue_type: str  # Faltante, Extra_Conservado, Extra_Eliminado, Orden_Distinto, Tipo_Distinto, Longitud_Distinta
    expected: str
    found: str
    action_taken: str
    severity: str = "Advertencia"  # Info, Advertencia, Error


@dataclass
class AutocompleteLogEntry:
    """Log entry for geometric/spatial autocompletion or type conversion events."""

    layer_name: str
    field_name: str
    category: str  # Geometrico, Coordenadas, Espacial_Admin, Conversion_Dato
    processed_rows: int
    updated_rows: int
    skipped_existing: int
    empty_or_no_coverage: int
    multi_intersection_rows: int
    conversion_warnings: int
    detail: str = ""


@dataclass
class LayerSummary:
    """Per-layer execution summary for the final audit report."""

    input_name: str
    input_dataset: str
    output_name: str
    matched_element: str
    match_method: str
    similarity_score: float
    geometry_type: str
    feature_count: int
    missing_fields_count: int
    extra_fields_count: int
    type_or_length_mismatches: int
    order_mismatch: bool
    used_fallback_otros: bool
    status: str
    notes: str = ""
