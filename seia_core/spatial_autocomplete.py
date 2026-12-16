"""Geometric, coordinate, and spatial administrative autocompletion."""
from __future__ import annotations

import os
import re
from typing import Any, Dict, List, Optional, Tuple

from .models import AutocompleteLogEntry, FieldSpec


# Supported geometric metric fields (case-insensitive)
AREA_HA_FIELDS = {"AREA_HA"}
AREA_M2_FIELDS = {"SU_M2"}
AREA_KM2_FIELDS = {"SU_KM2"}
PERIM_M_FIELDS = {"PERI_M"}
LENGTH_M_FIELDS = {"EXT_M", "LONG_M"}
LENGTH_KM_FIELDS = {"EXT_KM", "LONG_KM"}
COORD_X_FIELDS = {"COOR_X"}
COORD_Y_FIELDS = {"COOR_Y"}
HUSO_FIELDS = {"HUSO"}

ADMIN_FIELDS = ("COMUNA", "REGION", "LOCALIDAD")


def extract_utm_zone(sr_name: str, wkid: Optional[int] = None) -> Optional[int]:
    """Extract UTM zone number (e.g. 18 or 19) from EPSG WKID or spatial reference name."""
    if wkid:
        # WGS 84 UTM South: 32701..32760, North: 32601..32660
        if 32701 <= wkid <= 32760:
            return wkid - 32700
        if 32601 <= wkid <= 32660:
            return wkid - 32600
        # SIRGAS / PSAD56 Chile 18S/19S common WKIDs
        wkid_map = {32718: 18, 32719: 19, 24878: 18, 24879: 19, 5361: 19, 5360: 18}
        if wkid in wkid_map:
            return wkid_map[wkid]
    m = re.search(r"(?:Zone|Zona|Huso)[_\s-]*(\d{1,2})", sr_name or "", re.IGNORECASE)
    if m:
        return int(m.group(1))
    return None


def is_empty_value(val: Any) -> bool:
    """Return True if an attribute value is considered blank/null."""
    if val is None:
        return True
    if isinstance(val, str) and not val.strip():
        return True
    return False


def _extract_representative_point(proj_geom: Any, shape_type: str) -> Any:
    """Safely obtain a representative Point from an ArcPy/mock Geometry without crashing."""
    if shape_type == "Point":
        candidates = ("firstPoint", "centroid")
    else:
        candidates = ("trueCentroid", "centroid", "labelPoint", "firstPoint")

    for attr in candidates:
        try:
            pt = getattr(proj_geom, attr)
            if pt is not None and getattr(pt, "X", None) is not None:
                return pt
        except Exception:
            continue
    return None


def autocomplete_geometry_and_coords(
    arcpy_mod: Any,
    fc_path: str,
    target_sr: Any,
    standard_specs: Dict[str, FieldSpec],
    overwrite_geometric: bool = True,
) -> List[AutocompleteLogEntry]:
    """Populate area, length, perimeter, and UTM coordinate fields using target_sr."""
    logs: List[AutocompleteLogEntry] = []
    desc = arcpy_mod.Describe(fc_path)
    shape_type = desc.shapeType  # Point, Polyline, Polygon
    fc_fields = {f.name.upper(): f.name for f in arcpy_mod.ListFields(fc_path)}

    target_fields: List[Tuple[str, str]] = []  # (actual_name, role)
    for upper_name, actual_name in fc_fields.items():
        if shape_type == "Polygon":
            if upper_name in AREA_HA_FIELDS:
                target_fields.append((actual_name, "AREA_HA"))
            elif upper_name in AREA_M2_FIELDS:
                target_fields.append((actual_name, "SU_M2"))
            elif upper_name in AREA_KM2_FIELDS:
                target_fields.append((actual_name, "SU_KM2"))
            elif upper_name in PERIM_M_FIELDS:
                target_fields.append((actual_name, "PERI_M"))
        if shape_type == "Polyline":
            if upper_name in LENGTH_M_FIELDS:
                target_fields.append((actual_name, "EXT_M"))
            elif upper_name in LENGTH_KM_FIELDS:
                target_fields.append((actual_name, "EXT_KM"))
        if upper_name in COORD_X_FIELDS:
            target_fields.append((actual_name, "COOR_X"))
        elif upper_name in COORD_Y_FIELDS:
            target_fields.append((actual_name, "COOR_Y"))
        elif upper_name in HUSO_FIELDS:
            target_fields.append((actual_name, "HUSO"))

    if not target_fields:
        return logs

    roles_present = {role for _, role in target_fields}
    need_area = bool(roles_present & {"AREA_HA", "SU_M2", "SU_KM2"})
    need_length = bool(roles_present & {"PERI_M", "EXT_M", "EXT_KM"})
    need_coords = bool(roles_present & {"COOR_X", "COOR_Y"})

    target_wkid = getattr(target_sr, "factoryCode", None) if target_sr is not None else None
    utm_zone = extract_utm_zone(getattr(target_sr, "name", ""), target_wkid)
    cursor_fields = ["SHAPE@"] + [fname for fname, _ in target_fields]

    stats: Dict[str, Dict[str, int]] = {
        fname: {"processed": 0, "updated": 0, "skipped": 0, "empty": 0}
        for fname, _ in target_fields
    }

    with arcpy_mod.da.UpdateCursor(fc_path, cursor_fields) as cur:
        for row in cur:
            geom = row[0]
            if geom is None or getattr(geom, "pointCount", 1) == 0:
                for fname, _ in target_fields:
                    stats[fname]["processed"] += 1
                    stats[fname]["empty"] += 1
                continue

            if target_sr is not None:
                geom_sr = getattr(geom, "spatialReference", None)
                geom_wkid = getattr(geom_sr, "factoryCode", None) if geom_sr else None
                if target_wkid and geom_wkid == target_wkid:
                    proj_geom = geom
                else:
                    try:
                        proj_geom = geom.projectAs(target_sr)
                    except Exception:
                        proj_geom = geom
            else:
                proj_geom = geom

            area_m2 = proj_geom.getArea("PLANAR", "SQUAREMETERS") if (need_area and shape_type == "Polygon") else 0.0
            perim_m = proj_geom.length if (need_length and shape_type in {"Polygon", "Polyline"}) else 0.0
            pt = _extract_representative_point(proj_geom, shape_type) if need_coords else None

            new_row = list(row)
            changed = False
            for idx, (fname, role) in enumerate(target_fields, start=1):
                stats[fname]["processed"] += 1
                current_val = row[idx]
                if not overwrite_geometric and not is_empty_value(current_val):
                    stats[fname]["skipped"] += 1
                    continue

                spec = standard_specs.get(fname.upper())
                decimals = spec.scale if (spec and spec.scale is not None) else 3

                val: Any = None
                if role == "AREA_HA":
                    val = round(area_m2 / 10000.0, decimals)
                elif role == "SU_M2":
                    val = round(area_m2, decimals)
                elif role == "SU_KM2":
                    val = round(area_m2 / 1_000_000.0, decimals)
                elif role == "PERI_M":
                    val = round(perim_m, decimals)
                elif role == "EXT_M":
                    val = round(perim_m, decimals)
                elif role == "EXT_KM":
                    val = round(perim_m / 1000.0, decimals)
                elif role == "COOR_X" and pt is not None:
                    val = round(pt.X, decimals)
                elif role == "COOR_Y" and pt is not None:
                    val = round(pt.Y, decimals)
                elif role == "HUSO":
                    val = utm_zone

                if val is not None:
                    new_row[idx] = val
                    stats[fname]["updated"] += 1
                    changed = True
                else:
                    stats[fname]["empty"] += 1

            if changed:
                cur.updateRow(new_row)

    sr_label = getattr(target_sr, "name", "Nativo") if target_sr else "Nativo"
    fc_short = os.path.basename(fc_path)
    for fname, role in target_fields:
        st = stats[fname]
        cat = "Coordenadas" if role in {"COOR_X", "COOR_Y", "HUSO"} else "Geometrico"
        logs.append(
            AutocompleteLogEntry(
                layer_name=fc_short,
                field_name=fname,
                category=cat,
                processed_rows=st["processed"],
                updated_rows=st["updated"],
                skipped_existing=st["skipped"],
                empty_or_no_coverage=st["empty"],
                multi_intersection_rows=0,
                conversion_warnings=0,
                detail=f"Sistema de cálculo: {sr_label}",
            )
        )
    return logs


def detect_admin_ref_fields(field_names: List[str]) -> Dict[str, Optional[str]]:
    """Auto-detect COMUNA, REGION, LOCALIDAD field names inside a reference Feature Class."""
    upper_map = {f.upper(): f for f in field_names}
    patterns = {
        "COMUNA": ["COMUNA", "NOM_COMUNA", "NOM_COM", "COM_NOM", "NOMBRE_COMUNA"],
        "REGION": ["REGION", "NOM_REGION", "NOM_REG", "REG_NOM", "NOMBRE_REGION"],
        "LOCALIDAD": ["LOCALIDAD", "NOM_LOCALIDAD", "NOM_LOC", "LOC_NOM", "NOMBRE_LOCALIDAD", "ENTIDAD"],
    }
    detected: Dict[str, Optional[str]] = {}
    for target, cands in patterns.items():
        match = next((upper_map[c] for c in cands if c in upper_map), None)
        if match is None:
            match = next((orig for u, orig in upper_map.items() if target in u), None)
        detected[target] = match
    return detected


def autocomplete_admin_fields(
    arcpy_mod: Any,
    fc_path: str,
    ref_fc_path: str,
    ref_field_map: Dict[str, Optional[str]],
    overwrite_admin: bool = False,
    no_coverage_text: str = "",
) -> List[AutocompleteLogEntry]:
    """Autocomplete COMUNA, REGION, and LOCALIDAD by spatial intersection with ref_fc_path."""
    logs: List[AutocompleteLogEntry] = []
    if not ref_fc_path or not arcpy_mod.Exists(ref_fc_path):
        return logs

    fc_fields_upper = {f.name.upper(): f.name for f in arcpy_mod.ListFields(fc_path)}
    ref_fields_upper = {f.name.upper(): f.name for f in arcpy_mod.ListFields(ref_fc_path)}

    # Active pairs: (fc_field_actual, ref_field_actual, canonical_role)
    active_roles: List[Tuple[str, str, str]] = []
    for role in ADMIN_FIELDS:
        if role not in fc_fields_upper:
            continue
        ref_col = ref_field_map.get(role)
        if ref_col and ref_col.upper() in ref_fields_upper:
            active_roles.append((fc_fields_upper[role], ref_fields_upper[ref_col.upper()], role))

    if not active_roles:
        return logs

    row_count = int(arcpy_mod.management.GetCount(fc_path)[0])
    fc_short = os.path.basename(fc_path)
    if row_count == 0:
        for fc_col, _, role in active_roles:
            logs.append(
                AutocompleteLogEntry(
                    layer_name=fc_short,
                    field_name=fc_col,
                    category="Espacial_Admin",
                    processed_rows=0,
                    updated_rows=0,
                    skipped_existing=0,
                    empty_or_no_coverage=0,
                    multi_intersection_rows=0,
                    conversion_warnings=0,
                    detail="Capa sin registros",
                )
            )
        return logs

    # Build FieldMappings so SpatialJoin only brings the needed reference fields
    fms = arcpy_mod.FieldMappings()
    for _, ref_col, _ in active_roles:
        fm = arcpy_mod.FieldMap()
        fm.addInputField(ref_fc_path, ref_col)
        fms.addFieldMap(fm)

    sj_temp = "in_memory\\seia_sj_admin"
    if arcpy_mod.Exists(sj_temp):
        arcpy_mod.management.Delete(sj_temp)

    arcpy_mod.analysis.SpatialJoin(
        target_features=fc_path,
        join_features=ref_fc_path,
        out_feature_class=sj_temp,
        join_operation="JOIN_ONE_TO_MANY",
        join_type="KEEP_ALL",
        field_mapping=fms,
        match_option="INTERSECT",
    )

    # Aggregate unique intersected values per TARGET_FID
    sj_fields = ["TARGET_FID"] + [ref_col for _, ref_col, _ in active_roles]
    # Ensure unique field names if ref_col happens to collide across roles (rare)
    by_fid: Dict[int, Dict[str, List[str]]] = {}
    with arcpy_mod.da.SearchCursor(sj_temp, sj_fields) as cur:
        for row in cur:
            fid = int(row[0])
            bucket = by_fid.setdefault(fid, {role: [] for _, _, role in active_roles})
            for idx, (_, _, role) in enumerate(active_roles, start=1):
                raw_val = row[idx]
                if raw_val is not None:
                    s = str(raw_val).strip()
                    if s and s not in bucket[role]:
                        bucket[role].append(s)

    if arcpy_mod.Exists(sj_temp):
        arcpy_mod.management.Delete(sj_temp)

    oid_field = arcpy_mod.Describe(fc_path).OIDFieldName
    upd_fields = [oid_field] + [fc_col for fc_col, _, _ in active_roles]
    stats: Dict[str, Dict[str, int]] = {
        fc_col: {"processed": 0, "updated": 0, "skipped": 0, "no_cov": 0, "multi": 0, "trunc": 0}
        for fc_col, _, _ in active_roles
    }

    with arcpy_mod.da.UpdateCursor(fc_path, upd_fields) as cur:
        for row in cur:
            oid = int(row[0])
            matches = by_fid.get(oid, {})
            new_row = list(row)
            changed = False

            for idx, (fc_col, _, role) in enumerate(active_roles, start=1):
                stats[fc_col]["processed"] += 1
                if not overwrite_admin and not is_empty_value(row[idx]):
                    stats[fc_col]["skipped"] += 1
                    continue

                vals = matches.get(role, [])
                if not vals:
                    stats[fc_col]["no_cov"] += 1
                    if no_coverage_text:
                        new_row[idx] = no_coverage_text[:254]
                        stats[fc_col]["updated"] += 1
                        changed = True
                    continue

                if len(vals) > 1:
                    stats[fc_col]["multi"] += 1
                joined = ", ".join(vals)
                if len(joined) > 254:
                    joined = joined[:251] + "..."
                    stats[fc_col]["trunc"] += 1
                new_row[idx] = joined
                stats[fc_col]["updated"] += 1
                changed = True

            if changed:
                cur.updateRow(new_row)

    ref_short = os.path.basename(ref_fc_path)
    for fc_col, ref_col, _ in active_roles:
        st = stats[fc_col]
        logs.append(
            AutocompleteLogEntry(
                layer_name=fc_short,
                field_name=fc_col,
                category="Espacial_Admin",
                processed_rows=st["processed"],
                updated_rows=st["updated"],
                skipped_existing=st["skipped"],
                empty_or_no_coverage=st["no_cov"],
                multi_intersection_rows=st["multi"],
                conversion_warnings=st["trunc"],
                detail=f"Fuente: {ref_short} ({ref_col})",
            )
        )
    return logs
