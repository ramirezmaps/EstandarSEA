"""Schema comparison, type conversion, and Feature Class materialization."""
from __future__ import annotations

import datetime
import re
from typing import Any, Dict, List, Optional, Sequence, Tuple

from .models import FieldDiscrepancy, FieldSpec, InputLayerInfo, LayerStandard


SYSTEM_FIELD_TYPES = {"OID", "Geometry", "GlobalID"}
SYSTEM_FIELD_NAMES = {"OBJECTID", "FID", "SHAPE", "SHAPE_LENGTH", "SHAPE_AREA", "GLOBALID"}

ARCGIS_TYPE_NORMALIZATION = {
    "STRING": "TEXT",
    "TEXT": "TEXT",
    "DOUBLE": "DOUBLE",
    "SINGLE": "FLOAT",
    "FLOAT": "FLOAT",
    "INTEGER": "LONG",
    "LONG": "LONG",
    "SMALLINTEGER": "SHORT",
    "SHORT": "SHORT",
    "BIGINTEGER": "LONG",
    "DATE": "DATE",
    "DATEONLY": "DATE",
    "TIMESTAMP": "DATE",
}


def normalize_arcgis_type(raw_type: str) -> str:
    """Normalize ArcGIS ListFields / Describe field types to standard type tokens."""
    return ARCGIS_TYPE_NORMALIZATION.get(raw_type.strip().upper(), raw_type.strip().upper())


def is_system_field(field_info: Dict[str, Any]) -> bool:
    """Return True for ArcGIS-managed system fields (OID, Shape, Shape_Area, etc.)."""
    ftype = str(field_info.get("type", ""))
    fname = str(field_info.get("name", "")).upper()
    return ftype in SYSTEM_FIELD_TYPES or fname in SYSTEM_FIELD_NAMES


def analyze_schema(
    input_layer: InputLayerInfo,
    standard: LayerStandard,
    strict_remove_extra: bool = False,
) -> Tuple[List[FieldDiscrepancy], List[Dict[str, Any]], bool]:
    """Compare input FC fields against the SEIA standard without touching disk.

    Returns:
        (discrepancies, retained_extra_fields, order_mismatch)
    """
    discrepancies: List[FieldDiscrepancy] = []
    non_system_fields = [f for f in input_layer.fields if not is_system_field(f)]
    input_by_upper = {str(f["name"]).upper(): f for f in non_system_fields}
    std_by_upper = {spec.name.upper(): spec for spec in standard.fields}

    # 1. Missing fields and type/length mismatches
    matched_positions: List[int] = []
    input_order_upper = [str(f["name"]).upper() for f in non_system_fields]

    for spec in standard.fields:
        key = spec.name.upper()
        found = input_by_upper.get(key)
        if found is None:
            discrepancies.append(
                FieldDiscrepancy(
                    layer_name=input_layer.name,
                    matched_element=standard.element_name,
                    field_name=spec.name,
                    issue_type="Faltante",
                    expected=f"{spec.arcgis_type}({spec.length or spec.precision or '-'})",
                    found="No existe",
                    action_taken="Campo agregado según estándar",
                    severity="Error",
                )
            )
            continue

        matched_positions.append(input_order_upper.index(key))
        found_type = normalize_arcgis_type(str(found.get("type", "")))
        found_len = found.get("length")

        if found_type != spec.arcgis_type:
            discrepancies.append(
                FieldDiscrepancy(
                    layer_name=input_layer.name,
                    matched_element=standard.element_name,
                    field_name=spec.name,
                    issue_type="Tipo_Distinto",
                    expected=spec.arcgis_type,
                    found=str(found.get("type", "")),
                    action_taken="Creado con tipo estándar y migración de valores",
                    severity="Advertencia",
                )
            )
        elif spec.arcgis_type == "TEXT" and spec.length and found_len != spec.length:
            discrepancies.append(
                FieldDiscrepancy(
                    layer_name=input_layer.name,
                    matched_element=standard.element_name,
                    field_name=spec.name,
                    issue_type="Longitud_Distinta",
                    expected=str(spec.length),
                    found=str(found_len),
                    action_taken=f"Ajustado a longitud {spec.length}",
                    severity="Advertencia",
                )
            )

    # 2. Check relative field ordering
    order_mismatch = False
    if len(matched_positions) > 1:
        # Order mismatch if matched standard fields are not strictly increasing or not contiguous at start
        is_sorted = matched_positions == sorted(matched_positions)
        is_contiguous_at_start = matched_positions == list(range(len(matched_positions)))
        if not is_sorted or not is_contiguous_at_start:
            order_mismatch = True
            discrepancies.append(
                FieldDiscrepancy(
                    layer_name=input_layer.name,
                    matched_element=standard.element_name,
                    field_name="*ORDEN_CAMPOS*",
                    issue_type="Orden_Distinto",
                    expected=", ".join(s.name for s in standard.fields),
                    found=", ".join(str(f["name"]) for f in non_system_fields),
                    action_taken="Reordenado según estándar SEIA",
                    severity="Advertencia",
                )
            )

    # 3. Extra fields (for fallback 'Otras capas', extra fields are always kept)
    retained_extra: List[Dict[str, Any]] = []
    remove_extras = strict_remove_extra and (not standard.is_fallback)
    for f in non_system_fields:
        fname = str(f["name"])
        if fname.upper() not in std_by_upper:
            if remove_extras:
                discrepancies.append(
                    FieldDiscrepancy(
                        layer_name=input_layer.name,
                        matched_element=standard.element_name,
                        field_name=fname,
                        issue_type="Extra_Eliminado",
                        expected="No definido en estándar",
                        found=f"{f.get('type')}({f.get('length', '-')})",
                        action_taken="Eliminado (modo estricto activado)",
                        severity="Info",
                    )
                )
            else:
                retained_extra.append(f)
                discrepancies.append(
                    FieldDiscrepancy(
                        layer_name=input_layer.name,
                        matched_element=standard.element_name,
                        field_name=fname,
                        issue_type="Extra_Conservado",
                        expected="No definido en estándar",
                        found=f"{f.get('type')}({f.get('length', '-')})",
                        action_taken="Conservado al final de la tabla",
                        severity="Info",
                    )
                )

    return discrepancies, retained_extra, order_mismatch


def convert_value(value: Any, target_spec: FieldSpec) -> Tuple[Any, bool]:
    """Convert an attribute value to match target_spec. Returns (converted_value, had_warning)."""
    if value is None:
        return None, False

    t = target_spec.arcgis_type
    if t == "TEXT":
        text = str(value).strip()
        if not text:
            return None, False
        max_len = target_spec.length or 254
        if len(text) > max_len:
            return text[:max_len], True
        return text, False

    if t == "DOUBLE":
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            return float(value), False
        s = str(value).strip().replace(",", ".")
        if not s:
            return None, False
        try:
            return float(s), False
        except ValueError:
            return None, True

    if t == "LONG":
        if isinstance(value, int) and not isinstance(value, bool):
            return value, False
        if isinstance(value, float):
            return int(round(value)), (not value.is_integer())
        s = str(value).strip().replace(",", ".")
        if not s:
            return None, False
        try:
            fval = float(s)
            return int(round(fval)), (not fval.is_integer())
        except ValueError:
            return None, True

    if t == "DATE":
        if isinstance(value, (datetime.datetime, datetime.date)):
            return value, False
        s = str(value).strip()
        if not s:
            return None, False
        for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%Y/%m/%d", "%Y-%m-%d %H:%M:%S"):
            try:
                return datetime.datetime.strptime(s, fmt), False
            except ValueError:
                continue
        return None, True

    return value, False


def sanitize_field_name(name: str, existing_upper: set) -> str:
    """Ensure extra field name is valid in FGDB and does not collide with standard fields."""
    cleaned = re.sub(r"[^A-Za-z0-9_]", "_", name).strip("_") or "CAMPO_EXTRA"
    if cleaned[0].isdigit():
        cleaned = f"F_{cleaned}"
    cleaned = cleaned[:64]
    candidate = cleaned
    idx = 2
    while candidate.upper() in existing_upper:
        suffix = f"_{idx}"
        candidate = f"{cleaned[: 64 - len(suffix)]}{suffix}"
        idx += 1
    return candidate


def materialize_standardized_fc(
    arcpy_mod: Any,
    input_fc_path: str,
    output_gdb: str,
    output_dataset: str,
    output_fc_name: str,
    standard: LayerStandard,
    retained_extra_fields: Sequence[Dict[str, Any]],
) -> Tuple[str, Dict[str, int]]:
    """Create the standardized Feature Class in output_gdb and migrate geometries & attributes.

    Returns:
        (output_fc_path, conversion_warnings_by_field)
    """
    desc = arcpy_mod.Describe(input_fc_path)
    sr = desc.spatialReference
    has_m = "ENABLED" if getattr(desc, "hasM", False) else "DISABLED"
    has_z = "ENABLED" if getattr(desc, "hasZ", False) else "DISABLED"

    geom_map = {
        "Point": "POINT",
        "Polyline": "POLYLINE",
        "Polygon": "POLYGON",
        "Multipoint": "MULTIPOINT",
    }
    fc_geom = geom_map.get(desc.shapeType, "POLYGON")

    target_container = output_gdb
    if output_dataset:
        ds_path = f"{output_gdb}\\{output_dataset}"
        if not arcpy_mod.Exists(ds_path):
            arcpy_mod.management.CreateFeatureDataset(output_gdb, output_dataset, sr)
        target_container = ds_path

    out_fc_path = f"{target_container}\\{output_fc_name}"
    if arcpy_mod.Exists(out_fc_path):
        arcpy_mod.management.Delete(out_fc_path)

    arcpy_mod.management.CreateFeatureclass(
        out_path=target_container,
        out_name=output_fc_name,
        geometry_type=fc_geom,
        has_m=has_m,
        has_z=has_z,
        spatial_reference=sr,
    )

    used_upper = {"OBJECTID", "FID", "SHAPE", "SHAPE_LENGTH", "SHAPE_AREA", "GLOBALID"}
    # Add standard fields in exact order
    for spec in standard.fields:
        arcpy_mod.management.AddField(
            in_table=out_fc_path,
            field_name=spec.name,
            field_type=spec.arcgis_type,
            field_precision=spec.precision,
            field_scale=spec.scale,
            field_length=spec.length,
            field_alias=spec.name,
            field_is_nullable="NULLABLE",
        )
        used_upper.add(spec.name.upper())

    # Add retained extra fields at the end
    extra_name_map: List[Tuple[str, str]] = []  # (source_name, target_name)
    for extra in retained_extra_fields:
        src_name = str(extra["name"])
        dst_name = sanitize_field_name(src_name, used_upper)
        used_upper.add(dst_name.upper())
        ftype = normalize_arcgis_type(str(extra.get("type", "TEXT")))
        if ftype not in {"TEXT", "DOUBLE", "FLOAT", "LONG", "SHORT", "DATE"}:
            ftype = "TEXT"
        flen = extra.get("length") if ftype == "TEXT" else None
        arcpy_mod.management.AddField(
            in_table=out_fc_path,
            field_name=dst_name,
            field_type=ftype,
            field_length=flen,
            field_alias=str(extra.get("alias") or dst_name),
            field_is_nullable="NULLABLE",
        )
        extra_name_map.append((src_name, dst_name))

    # Build source -> target field mapping for cursor copy
    input_fields_upper = {f.name.upper(): f.name for f in arcpy_mod.ListFields(input_fc_path)}
    src_copy_fields: List[str] = ["SHAPE@"]
    dst_copy_fields: List[str] = ["SHAPE@"]
    spec_per_dst_idx: List[Optional[FieldSpec]] = [None]

    for spec in standard.fields:
        src_match = input_fields_upper.get(spec.name.upper())
        if src_match is not None:
            src_copy_fields.append(src_match)
            dst_copy_fields.append(spec.name)
            spec_per_dst_idx.append(spec)

    for src_name, dst_name in extra_name_map:
        src_copy_fields.append(src_name)
        dst_copy_fields.append(dst_name)
        spec_per_dst_idx.append(None)

    conversion_warnings: Dict[str, int] = {}
    with arcpy_mod.da.SearchCursor(input_fc_path, src_copy_fields) as s_cur, \
         arcpy_mod.da.InsertCursor(out_fc_path, dst_copy_fields) as i_cur:
        for row in s_cur:
            out_row = [row[0]]  # SHAPE@
            for idx in range(1, len(row)):
                val = row[idx]
                spec = spec_per_dst_idx[idx]
                if spec is not None:
                    conv_val, warned = convert_value(val, spec)
                    if warned:
                        conversion_warnings[spec.name] = conversion_warnings.get(spec.name, 0) + 1
                    out_row.append(conv_val)
                else:
                    out_row.append(val)
            i_cur.insertRow(out_row)

    return out_fc_path, conversion_warnings
