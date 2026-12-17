"""Standalone CLI runner (execute with ArcGIS Pro Python: propy / arcgispro-py3)."""
from __future__ import annotations

import argparse
import os
import sys

ROOT_DIR = os.path.dirname(os.path.abspath(__file__))
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)

from seia_core.pipeline import run_preanalysis, run_standardization


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Revisión, estandarización y autocompletado de GDB según Diccionario SEIA."
    )
    sub = parser.add_subparsers(dest="command", required=True)

    default_excel = os.path.join(ROOT_DIR, "estandares", "Diccionario_SEIA.xlsx")
    default_equiv = os.path.join(ROOT_DIR, "config", "equivalencias_capas.json")

    # Subcommand: preanalizar
    p1 = sub.add_parser("preanalizar", help="Genera planilla Excel de mapeo editable.")
    p1.add_argument("--input-gdb", required=True, help="Ruta a la .gdb de entrada.")
    p1.add_argument("--output-mapping", required=True, help="Ruta al .xlsx de mapeo de salida.")
    p1.add_argument("--standard-excel", default=default_excel, help="Ruta al Diccionario SEIA .xlsx.")
    p1.add_argument("--equivalences", default=default_equiv, help="JSON de equivalencias.")
    p1.add_argument("--suffix", default="", help="Sufijo complementario opcional (ej. v0).")
    p1.add_argument("--filter-suffix", default="", help="Considerar solo capas cuyo nombre termine en este texto (ej. _v0).")
    p1.add_argument("--keep-names", action="store_true", help="Conservar nombres originales en vez de normalizar.")

    # Subcommand: estandarizar
    p2 = sub.add_parser("estandarizar", help="Audita, estandariza y autocompleta la GDB.")
    p2.add_argument("--input-gdb", required=True, help="Ruta a la .gdb de entrada.")
    p2.add_argument("--output-gdb", required=True, help="Ruta a la .gdb estandarizada de salida.")
    p2.add_argument("--output-report", required=True, help="Ruta al reporte Excel de auditoría.")
    p2.add_argument("--utm-wkid", type=int, default=32719, help="EPSG WKID UTM de cálculo (ej. 32719=19S, 32718=18S).")
    p2.add_argument("--standard-excel", default=default_excel, help="Ruta al Diccionario SEIA .xlsx.")
    p2.add_argument("--mapping-xlsx", default=None, help="Planilla Excel de mapeo revisada.")
    p2.add_argument("--equivalences", default=default_equiv, help="JSON de equivalencias.")
    p2.add_argument("--ref-admin-fc", default=None, help="Feature Class con Comuna, Región y Localidad.")
    p2.add_argument("--ref-comuna", default=None, help="Nombre del campo de Comuna en ref-admin-fc.")
    p2.add_argument("--ref-region", default=None, help="Nombre del campo de Región en ref-admin-fc.")
    p2.add_argument("--ref-localidad", default=None, help="Nombre del campo de Localidad en ref-admin-fc.")
    p2.add_argument("--suffix", default="", help="Sufijo complementario opcional (ej. v0).")
    p2.add_argument("--filter-suffix", default="", help="Considerar solo capas cuyo nombre termine en este texto (ej. _v0).")
    p2.add_argument("--keep-names", action="store_true", help="Conservar nombres originales de las capas.")
    p2.add_argument("--strict", action="store_true", help="Eliminar campos extra (excepto en 'Otras capas').")
    p2.add_argument("--no-overwrite-geo", action="store_true", help="Solo rellenar campos geométricos vacíos.")
    p2.add_argument("--overwrite-admin", action="store_true", help="Sobrescribir COMUNA/REGION/LOCALIDAD existentes.")
    p2.add_argument("--no-coverage-text", default="", help="Texto si no intersecta la capa administrativa.")

    args = parser.parse_args()

    try:
        import arcpy
    except ImportError as exc:
        print(
            "ERROR: No se pudo importar 'arcpy'. Ejecute este script usando el entorno Python de ArcGIS Pro "
            "(por ejemplo: C:\\Program Files\\ArcGIS\\Pro\\bin\\Python\\Scripts\\propy.bat run_cli.py ...).",
            file=sys.stderr,
        )
        print(f"Detalle: {exc}", file=sys.stderr)
        return 1

    if args.command == "preanalizar":
        run_preanalysis(
            arcpy_mod=arcpy,
            input_gdb=args.input_gdb,
            standard_excel_path=args.standard_excel,
            output_mapping_xlsx=args.output_mapping,
            equivalences_json=args.equivalences,
            complementary_suffix=args.suffix,
            rename_to_standard=not args.keep_names,
            name_filter_suffix=args.filter_suffix,
        )
        return 0

    if args.command == "estandarizar":
        target_sr = arcpy.SpatialReference(args.utm_wkid)
        ref_map = {
            "COMUNA": args.ref_comuna,
            "REGION": args.ref_region,
            "LOCALIDAD": args.ref_localidad,
        }
        run_standardization(
            arcpy_mod=arcpy,
            input_gdb=args.input_gdb,
            standard_excel_path=args.standard_excel,
            output_gdb=args.output_gdb,
            output_report_xlsx=args.output_report,
            target_sr=target_sr,
            mapping_xlsx=args.mapping_xlsx,
            equivalences_json=args.equivalences,
            ref_admin_fc=args.ref_admin_fc,
            ref_field_map=ref_map,
            complementary_suffix=args.suffix,
            rename_to_standard=not args.keep_names,
            strict_remove_extra=args.strict,
            overwrite_geometric=not args.no_overwrite_geo,
            overwrite_admin=args.overwrite_admin,
            no_coverage_text=args.no_coverage_text,
            name_filter_suffix=args.filter_suffix,
        )
        return 0

    return 1


if __name__ == "__main__":
    raise SystemExit(main())
