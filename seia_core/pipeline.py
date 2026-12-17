"""End-to-end orchestration pipelines for SEIA pre-analysis and GDB standardization."""
from __future__ import annotations

import os
from typing import Any, Callable, Dict, List, Optional, Set, Tuple

from .fc_matcher import load_equivalences, match_layer
from .models import (
    AutocompleteLogEntry,
    FieldDiscrepancy,
    InputLayerInfo,
    LayerSummary,
    MatchResult,
)
from .report_generator import (
    read_mapping_workbook,
    write_audit_report,
    write_mapping_workbook,
)
from .schema_processor import analyze_schema, materialize_standardized_fc
from .spatial_autocomplete import (
    autocomplete_admin_fields,
    autocomplete_geometry_and_coords,
    detect_admin_ref_fields,
)
from .standard_loader import SeiaStandardCatalog, load_seia_standard


LogFn = Callable[[str], None]


def _default_log(msg: str) -> None:
    print(msg)


def discover_gdb_layers(arcpy_mod: Any, input_gdb: str) -> List[InputLayerInfo]:
    """List all Feature Classes in input_gdb (at root and inside Feature Datasets)."""
    if not arcpy_mod.Exists(input_gdb):
        raise FileNotFoundError(f"No existe la geodatabase de entrada: {input_gdb}")

    prev_ws = arcpy_mod.env.workspace
    layers: List[InputLayerInfo] = []
    try:
        arcpy_mod.env.workspace = input_gdb
        root_fcs = arcpy_mod.ListFeatureClasses() or []
        for fc_name in sorted(root_fcs):
            layers.append(_inspect_fc(arcpy_mod, f"{input_gdb}\\{fc_name}", fc_name, ""))

        datasets = arcpy_mod.ListDatasets(feature_type="Feature") or []
        for ds_name in sorted(datasets):
            ds_fcs = arcpy_mod.ListFeatureClasses(feature_dataset=ds_name) or []
            for fc_name in sorted(ds_fcs):
                layers.append(
                    _inspect_fc(arcpy_mod, f"{input_gdb}\\{ds_name}\\{fc_name}", fc_name, ds_name)
                )
    finally:
        arcpy_mod.env.workspace = prev_ws

    return layers


def _inspect_fc(arcpy_mod: Any, fc_path: str, fc_name: str, dataset_name: str) -> InputLayerInfo:
    desc = arcpy_mod.Describe(fc_path)
    sr = getattr(desc, "spatialReference", None)
    fields = [
        {
            "name": f.name,
            "type": f.type,
            "length": getattr(f, "length", None),
            "alias": getattr(f, "aliasName", f.name),
        }
        for f in arcpy_mod.ListFields(fc_path)
    ]
    count = int(arcpy_mod.management.GetCount(fc_path)[0])
    return InputLayerInfo(
        name=fc_name,
        dataset=dataset_name,
        catalog_path=fc_path,
        geometry_type=getattr(desc, "shapeType", "Polygon"),
        spatial_reference_name=getattr(sr, "name", "") if sr else "",
        wkid=getattr(sr, "factoryCode", None) if sr else None,
        fields=fields,
        feature_count=count,
    )


def filter_layers_by_suffix(
    layers: List[InputLayerInfo],
    filter_suffix: str,
) -> Tuple[List[InputLayerInfo], List[InputLayerInfo]]:
    """Filter Feature Classes keeping only those ending with filter_suffix (comma-separated, case-insensitive)."""
    raw = (filter_suffix or "").strip()
    if not raw:
        return list(layers), []
    suffixes = [s.strip().lower() for s in raw.split(",") if s.strip()]
    if not suffixes:
        return list(layers), []
    selected: List[InputLayerInfo] = []
    skipped: List[InputLayerInfo] = []
    for layer in layers:
        lname = layer.name.lower()
        if any(lname.endswith(suf) for suf in suffixes):
            selected.append(layer)
        else:
            skipped.append(layer)
    return selected, skipped


def run_preanalysis(
    arcpy_mod: Any,
    input_gdb: str,
    standard_excel_path: str,
    output_mapping_xlsx: str,
    equivalences_json: Optional[str] = None,
    complementary_suffix: str = "",
    rename_to_standard: bool = True,
    min_similarity: float = 0.58,
    name_filter_suffix: str = "",
    log: LogFn = _default_log,
) -> List[MatchResult]:
    """Discover GDB layers, compute hybrid matches, and write editable mapping Excel."""
    log(f"Cargando estándar SEIA desde: {standard_excel_path}")
    catalog = load_seia_standard(standard_excel_path)
    equivalences = load_equivalences(equivalences_json)
    log(f"Estándar cargado ({len(catalog.layers)} elementos cartografiables).")

    all_layers = discover_gdb_layers(arcpy_mod, input_gdb)
    layers, skipped = filter_layers_by_suffix(all_layers, name_filter_suffix)
    if skipped:
        log(
            f"Capas en GDB: {len(all_layers)} | Filtro '{name_filter_suffix}': "
            f"{len(layers)} seleccionadas, {len(skipped)} omitidas."
        )
    else:
        log(f"Capas encontradas en la GDB de entrada: {len(layers)}")

    used_names: Set[str] = set()
    matches: List[MatchResult] = []
    for layer in layers:
        m = match_layer(
            layer=layer,
            catalog=catalog,
            equivalences=equivalences,
            min_similarity=min_similarity,
            complementary_suffix=complementary_suffix,
            rename_to_standard=rename_to_standard,
            used_output_names=used_names,
        )
        matches.append(m)
        log(f"  - {layer.name} [{layer.geometry_type}] -> {m.matched_element} ({m.match_method}, {m.similarity_score:.2f})")

    out_dir = os.path.dirname(os.path.abspath(output_mapping_xlsx))
    if out_dir and not os.path.isdir(out_dir):
        os.makedirs(out_dir, exist_ok=True)
    write_mapping_workbook(output_mapping_xlsx, matches, catalog)
    log(f"Planilla de mapeo generada en: {output_mapping_xlsx}")
    return matches


def _ensure_output_gdb(arcpy_mod: Any, output_gdb: str, overwrite_gdb: bool = True) -> str:
    parent_dir = os.path.dirname(os.path.abspath(output_gdb))
    gdb_name = os.path.basename(os.path.abspath(output_gdb))
    if not gdb_name.lower().endswith(".gdb"):
        gdb_name += ".gdb"
        output_gdb = os.path.join(parent_dir, gdb_name)

    if parent_dir and not os.path.isdir(parent_dir):
        os.makedirs(parent_dir, exist_ok=True)

    if arcpy_mod.Exists(output_gdb):
        if overwrite_gdb:
            arcpy_mod.management.Delete(output_gdb)
        else:
            raise FileExistsError(f"La GDB de salida ya existe: {output_gdb}")

    arcpy_mod.management.CreateFileGDB(parent_dir, gdb_name)
    return output_gdb


def run_standardization(
    arcpy_mod: Any,
    input_gdb: str,
    standard_excel_path: str,
    output_gdb: str,
    output_report_xlsx: str,
    target_sr: Any,
    mapping_xlsx: Optional[str] = None,
    equivalences_json: Optional[str] = None,
    ref_admin_fc: Optional[str] = None,
    ref_field_map: Optional[Dict[str, Optional[str]]] = None,
    complementary_suffix: str = "",
    rename_to_standard: bool = True,
    strict_remove_extra: bool = False,
    overwrite_geometric: bool = True,
    overwrite_admin: bool = False,
    no_coverage_text: str = "",
    min_similarity: float = 0.58,
    overwrite_output: bool = True,
    name_filter_suffix: str = "",
    log: LogFn = _default_log,
    warn: Optional[LogFn] = None,
) -> Tuple[str, str, List[LayerSummary]]:
    """Run full SEIA audit, GDB standardization, autocompletion, and Excel reporting."""
    warn_fn = warn or log
    log(f"Cargando estándar SEIA desde: {standard_excel_path}")
    catalog: SeiaStandardCatalog = load_seia_standard(standard_excel_path)
    equivalences = load_equivalences(equivalences_json)
    manual_overrides = read_mapping_workbook(mapping_xlsx) if (mapping_xlsx and os.path.isfile(mapping_xlsx)) else None
    if manual_overrides:
        log(f"Mapeo manual cargado ({len(manual_overrides)} capas) desde: {mapping_xlsx}")

    all_layers = discover_gdb_layers(arcpy_mod, input_gdb)
    if not all_layers:
        raise ValueError(f"No se encontraron Feature Classes dentro de: {input_gdb}")

    layers, skipped = filter_layers_by_suffix(all_layers, name_filter_suffix)
    if skipped:
        log(
            f"Filtro por terminación '{name_filter_suffix}': "
            f"{len(layers)} de {len(all_layers)} capas seleccionadas ({len(skipped)} omitidas)."
        )
    if not layers:
        raise ValueError(
            f"Ninguna Feature Class de '{input_gdb}' termina en '{name_filter_suffix}'."
        )

    output_gdb = _ensure_output_gdb(arcpy_mod, output_gdb, overwrite_gdb=overwrite_output)
    log(f"GDB estandarizada creada: {output_gdb}")

    # Resolve reference admin fields if reference FC was provided
    resolved_ref_map: Dict[str, Optional[str]] = {}
    if ref_admin_fc and arcpy_mod.Exists(ref_admin_fc):
        ref_names = [f.name for f in arcpy_mod.ListFields(ref_admin_fc)]
        auto_detected = detect_admin_ref_fields(ref_names)
        if ref_field_map:
            for role in ("COMUNA", "REGION", "LOCALIDAD"):
                resolved_ref_map[role] = ref_field_map.get(role) or auto_detected.get(role)
        else:
            resolved_ref_map = auto_detected
        log(f"Capa administrativa de referencia: {ref_admin_fc} -> {resolved_ref_map}")
    elif ref_admin_fc:
        warn_fn(f"Advertencia: No se encontró la capa de referencia '{ref_admin_fc}'. Se omitirá autocompletado espacial.")

    used_names: Set[str] = set()
    summaries: List[LayerSummary] = []
    all_discrepancies: List[FieldDiscrepancy] = []
    all_auto_logs: List[AutocompleteLogEntry] = []

    for layer in layers:
        match = match_layer(
            layer=layer,
            catalog=catalog,
            equivalences=equivalences,
            manual_overrides=manual_overrides,
            min_similarity=min_similarity,
            complementary_suffix=complementary_suffix,
            rename_to_standard=rename_to_standard,
            used_output_names=used_names,
        )
        std = catalog.get_standard(match.matched_element, input_geometry=layer.geometry_type)
        discrepancies, retained_extra, order_mismatch = analyze_schema(
            input_layer=layer,
            standard=std,
            strict_remove_extra=strict_remove_extra,
        )
        all_discrepancies.extend(discrepancies)

        log(
            f"Procesando '{layer.name}' -> '{match.output_name}' "
            f"[{match.matched_element} | {match.match_method} | {match.status}]"
        )
        if std.is_fallback or match.status == "Revisar":
            warn_fn(f"  Atención en '{layer.name}': {match.notes or match.status}")

        out_fc_path, conv_warnings = materialize_standardized_fc(
            arcpy_mod=arcpy_mod,
            input_fc_path=layer.catalog_path,
            output_gdb=output_gdb,
            output_dataset=layer.dataset,
            output_fc_name=match.output_name,
            standard=std,
            retained_extra_fields=retained_extra,
        )

        for fname, warn_count in conv_warnings.items():
            all_auto_logs.append(
                AutocompleteLogEntry(
                    layer_name=match.output_name,
                    field_name=fname,
                    category="Conversion_Dato",
                    processed_rows=layer.feature_count,
                    updated_rows=0,
                    skipped_existing=0,
                    empty_or_no_coverage=0,
                    multi_intersection_rows=0,
                    conversion_warnings=warn_count,
                    detail="Valores truncados o incompatibles durante migración de tipo",
                )
            )

        specs_by_upper = {s.name.upper(): s for s in std.fields}
        geo_logs = autocomplete_geometry_and_coords(
            arcpy_mod=arcpy_mod,
            fc_path=out_fc_path,
            target_sr=target_sr,
            standard_specs=specs_by_upper,
            overwrite_geometric=overwrite_geometric,
        )
        all_auto_logs.extend(geo_logs)

        if ref_admin_fc and arcpy_mod.Exists(ref_admin_fc) and resolved_ref_map:
            adm_logs = autocomplete_admin_fields(
                arcpy_mod=arcpy_mod,
                fc_path=out_fc_path,
                ref_fc_path=ref_admin_fc,
                ref_field_map=resolved_ref_map,
                overwrite_admin=overwrite_admin,
                no_coverage_text=no_coverage_text,
            )
            all_auto_logs.extend(adm_logs)

        missing_cnt = sum(1 for d in discrepancies if d.issue_type == "Faltante")
        extra_cnt = sum(1 for d in discrepancies if d.issue_type in {"Extra_Conservado", "Extra_Eliminado"})
        type_len_cnt = sum(1 for d in discrepancies if d.issue_type in {"Tipo_Distinto", "Longitud_Distinta"})

        summaries.append(
            LayerSummary(
                input_name=layer.name,
                input_dataset=layer.dataset,
                output_name=match.output_name,
                matched_element=match.matched_element,
                match_method=match.match_method,
                similarity_score=match.similarity_score,
                geometry_type=layer.geometry_type,
                feature_count=layer.feature_count,
                missing_fields_count=missing_cnt,
                extra_fields_count=extra_cnt,
                type_or_length_mismatches=type_len_cnt,
                order_mismatch=order_mismatch,
                used_fallback_otros=std.is_fallback,
                status=match.status,
                notes=match.notes,
            )
        )

    rep_dir = os.path.dirname(os.path.abspath(output_report_xlsx))
    if rep_dir and not os.path.isdir(rep_dir):
        os.makedirs(rep_dir, exist_ok=True)

    metadata = {
        "input_gdb": input_gdb,
        "output_gdb": output_gdb,
        "standard_excel": standard_excel_path,
        "target_sr": getattr(target_sr, "name", "Nativo") if target_sr else "Nativo",
        "ref_fc": ref_admin_fc or "No especificada",
        "strict_mode": "Sí" if strict_remove_extra else "No",
        "rename_to_standard": "Sí" if rename_to_standard else "No",
        "complementary_suffix": complementary_suffix,
        "name_filter_suffix": name_filter_suffix or "(Todas las capas)",
    }
    write_audit_report(output_report_xlsx, summaries, all_discrepancies, all_auto_logs, metadata)
    log(f"Reporte de auditoría generado en: {output_report_xlsx}")
    return output_gdb, output_report_xlsx, summaries
