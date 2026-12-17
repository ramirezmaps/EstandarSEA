"""Excel generators for the editable layer-mapping workbook and the multi-sheet audit report."""
from __future__ import annotations

import datetime
from typing import Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from .models import (
    AutocompleteLogEntry,
    FieldDiscrepancy,
    LayerSummary,
    MatchResult,
)
from .standard_loader import SeiaStandardCatalog


HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=10)
SUBHEADER_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

STATUS_FILLS = {
    "Confirmado": PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid"),
    "Auto": PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid"),
    "Revisar": PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"),
    "No_Mapeado_Otros": PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid"),
    "Error": PatternFill(start_color="F8CBAD", end_color="F8CBAD", fill_type="solid"),
    "Advertencia": PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"),
    "Info": PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid"),
}


def _style_header(ws: openpyxl.worksheet.worksheet.Worksheet, row_idx: int = 1) -> None:
    for cell in ws[row_idx]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.freeze_panes = f"A{row_idx + 1}"


def _auto_fit_columns(ws: openpyxl.worksheet.worksheet.Worksheet, max_width: int = 55) -> None:
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        longest = 0
        for cell in col:
            val = "" if cell.value is None else str(cell.value)
            for line in val.splitlines() or [""]:
                if len(line) > longest:
                    longest = len(line)
        ws.column_dimensions[col_letter].width = min(max(longest + 3, 12), max_width)


def write_mapping_workbook(
    output_xlsx: str,
    matches: List[MatchResult],
    catalog: SeiaStandardCatalog,
) -> str:
    """Create an editable Excel workbook for reviewing/correcting Feature Class mappings."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Mapeo_Capas"

    headers = [
        "Capa_GDB",
        "Dataset_Entrada",
        "Geometria_Entrada",
        "Elemento_SEIA_Asignado",
        "Metodo_Emparejamiento",
        "Similitud",
        "Estado",
        "Geometria_Compatible",
        "Nombre_Salida_Propuesto",
        "Notas",
    ]
    ws.append(headers)
    _style_header(ws, 1)

    for m in matches:
        ws.append([
            m.input_name,
            m.input_dataset,
            m.input_geometry,
            m.matched_element,
            m.match_method,
            round(m.similarity_score, 3),
            m.status,
            "Sí" if m.geometry_compatible else "No",
            m.output_name,
            m.notes,
        ])
        row_idx = ws.max_row
        fill = STATUS_FILLS.get(m.status)
        if fill:
            ws.cell(row=row_idx, column=7).fill = fill

    # Reference catalog sheet for Excel dropdown validation
    ws_cat = wb.create_sheet("Catalogo_SEIA")
    ws_cat.append(["Elemento_Cartografiable", "Geometria_Estandar", "Componente_Ambiental", "Total_Campos"])
    _style_header(ws_cat, 1)
    sorted_elems = sorted(catalog.layers.values(), key=lambda x: x.element_name)
    for std in sorted_elems:
        ws_cat.append([std.element_name, std.raw_geometry, std.component_path, len(std.fields)])
    _auto_fit_columns(ws_cat)

    if matches:
        last_cat_row = len(sorted_elems) + 1
        dv = DataValidation(
            type="list",
            formula1=f"=Catalogo_SEIA!$A$2:$A${last_cat_row}",
            allow_blank=False,
        )
        dv.error = "Seleccione un Elemento cartografiable válido de la lista Catalogo_SEIA."
        dv.errorTitle = "Elemento no válido"
        ws.add_data_validation(dv)
        dv.add(f"D2:D{len(matches) + 1}")

    _auto_fit_columns(ws)
    wb.save(output_xlsx)
    return output_xlsx


def read_mapping_workbook(mapping_xlsx: str) -> Dict[str, Tuple[str, str]]:
    """Read confirmed/edited mappings from the pre-analysis Excel.

    Returns:
        Dict keyed by lower-cased input layer name -> (assigned_element, output_name)
    """
    with open(mapping_xlsx, "rb") as fh:
        wb = openpyxl.load_workbook(fh, read_only=True, data_only=True)
        try:
            sheet_name = "Mapeo_Capas" if "Mapeo_Capas" in wb.sheetnames else wb.sheetnames[0]
            ws = wb[sheet_name]
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                return {}
            overrides: Dict[str, Tuple[str, str]] = {}
            for row in rows[1:]:
                if not row or not row[0]:
                    continue
                input_name = str(row[0]).strip()
                assigned = str(row[3]).strip() if len(row) > 3 and row[3] else ""
                out_name = str(row[8]).strip() if len(row) > 8 and row[8] else ""
                if assigned:
                    overrides[input_name.lower()] = (assigned, out_name)
            return overrides
        finally:
            wb.close()


def write_audit_report(
    output_xlsx: str,
    summaries: List[LayerSummary],
    discrepancies: List[FieldDiscrepancy],
    autocomplete_logs: List[AutocompleteLogEntry],
    metadata: Dict[str, str],
) -> str:
    """Write the multi-sheet SEIA QA & standardization audit report."""
    wb = openpyxl.Workbook()

    # 1. Resumen Ejecutivo
    ws_res = wb.active
    ws_res.title = "Resumen_Ejecutivo"
    ws_res.append(["REPORTE DE REVISIÓN Y ESTANDARIZACIÓN SEIA", ""])
    ws_res["A1"].font = Font(bold=True, size=13, color="1F4E78")

    meta_rows = [
        ("Fecha de ejecución", datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("GDB de entrada", metadata.get("input_gdb", "")),
        ("GDB estandarizada de salida", metadata.get("output_gdb", "")),
        ("Estándar Excel utilizado", metadata.get("standard_excel", "")),
        ("Sistema de coordenadas de cálculo", metadata.get("target_sr", "")),
        ("Capa de referencia Comuna/Región/Localidad", metadata.get("ref_fc", "No especificada")),
        ("Modo estricto (eliminar campos extra)", metadata.get("strict_mode", "No")),
        ("Renombrar capas al estándar SEIA", metadata.get("rename_to_standard", "Sí")),
        ("Sufijo complementario", metadata.get("complementary_suffix", "") or "(Ninguno)"),
        ("Filtro por terminación de nombre", metadata.get("name_filter_suffix", "(Todas las capas)")),
    ]
    ws_res.append(["Parámetro", "Valor"])
    _style_header(ws_res, 2)
    for k, v in meta_rows:
        ws_res.append([k, v])

    ws_res.append([])
    kpi_header_row = ws_res.max_row + 1
    ws_res.append(["Indicador de Revisión", "Cantidad"])
    _style_header(ws_res, kpi_header_row)

    total_layers = len(summaries)
    mapped_std = sum(1 for s in summaries if not s.used_fallback_otros)
    fallback_layers = sum(1 for s in summaries if s.used_fallback_otros)
    review_layers = sum(1 for s in summaries if s.status == "Revisar")
    missing_total = sum(1 for d in discrepancies if d.issue_type == "Faltante")
    extra_kept = sum(1 for d in discrepancies if d.issue_type == "Extra_Conservado")
    extra_del = sum(1 for d in discrepancies if d.issue_type == "Extra_Eliminado")
    order_issues = sum(1 for d in discrepancies if d.issue_type == "Orden_Distinto")
    type_len_issues = sum(
        1 for d in discrepancies if d.issue_type in {"Tipo_Distinto", "Longitud_Distinta"}
    )
    total_updated = sum(a.updated_rows for a in autocomplete_logs)

    kpis = [
        ("Total Feature Classes procesadas", total_layers),
        ("Capas emparejadas con estándar específico SEIA", mapped_std),
        ("Capas no encontradas (esquema mínimo 'Otras capas' + adicionales)", fallback_layers),
        ("Capas marcadas para revisión (baja similitud o geometría distinta)", review_layers),
        ("Campos faltantes detectados y creados", missing_total),
        ("Campos extra conservados al final", extra_kept),
        ("Campos extra eliminados (modo estricto)", extra_del),
        ("Capas con orden de campos distinto al estándar (reordenadas)", order_issues),
        ("Campos con tipo o longitud distinta al estándar (normalizados)", type_len_issues),
        ("Total de valores de campo autocompletados", total_updated),
    ]
    for label, count in kpis:
        ws_res.append([label, count])
    _auto_fit_columns(ws_res, max_width=85)

    # 2. Mapeo de Capas
    ws_map = wb.create_sheet("Mapeo_de_Capas")
    ws_map.append([
        "Capa_Entrada",
        "Dataset",
        "Capa_Salida",
        "Elemento_SEIA",
        "Metodo",
        "Similitud",
        "Geometria",
        "Entidades",
        "Faltantes",
        "Extras",
        "Tipo_o_Long_Distinta",
        "Orden_Distinto",
        "Uso_Otras_Capas",
        "Estado",
        "Notas",
    ])
    _style_header(ws_map, 1)
    for s in summaries:
        ws_map.append([
            s.input_name,
            s.input_dataset,
            s.output_name,
            s.matched_element,
            s.match_method,
            round(s.similarity_score, 3),
            s.geometry_type,
            s.feature_count,
            s.missing_fields_count,
            s.extra_fields_count,
            s.type_or_length_mismatches,
            "Sí" if s.order_mismatch else "No",
            "Sí" if s.used_fallback_otros else "No",
            s.status,
            s.notes,
        ])
        r = ws_map.max_row
        fill = STATUS_FILLS.get(s.status)
        if fill:
            ws_map.cell(row=r, column=14).fill = fill
    _auto_fit_columns(ws_map)

    # 3. Discrepancias de Campos
    ws_disc = wb.create_sheet("Discrepancias_Campos")
    ws_disc.append([
        "Capa_Entrada",
        "Elemento_SEIA",
        "Campo",
        "Tipo_Discrepancia",
        "Esperado_Estandar",
        "Encontrado_GDB",
        "Accion_Realizada",
        "Severidad",
    ])
    _style_header(ws_disc, 1)
    for d in discrepancies:
        ws_disc.append([
            d.layer_name,
            d.matched_element,
            d.field_name,
            d.issue_type,
            d.expected,
            d.found,
            d.action_taken,
            d.severity,
        ])
        r = ws_disc.max_row
        fill = STATUS_FILLS.get(d.severity)
        if fill:
            ws_disc.cell(row=r, column=8).fill = fill
    _auto_fit_columns(ws_disc, max_width=65)

    # 4. Autocompletado y Conversiones
    ws_auto = wb.create_sheet("Autocompletado_y_Conv")
    ws_auto.append([
        "Capa_Salida",
        "Campo",
        "Categoria",
        "Registros_Procesados",
        "Registros_Actualizados",
        "Omitidos_Ya_Llenos",
        "Sin_Cobertura_o_Nulos",
        "Cruce_Multiple_Entidades",
        "Advertencias_Conversion",
        "Detalle",
    ])
    _style_header(ws_auto, 1)
    for a in autocomplete_logs:
        ws_auto.append([
            a.layer_name,
            a.field_name,
            a.category,
            a.processed_rows,
            a.updated_rows,
            a.skipped_existing,
            a.empty_or_no_coverage,
            a.multi_intersection_rows,
            a.conversion_warnings,
            a.detail,
        ])
    _auto_fit_columns(ws_auto)

    wb.save(output_xlsx)
    return output_xlsx
