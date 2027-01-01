#!/usr/bin/env python3
"""Export dealer catalogs from Brazilian GM Forms and GM Front forms.

Usage:
    python extraer_dealers_brasil.py
    python extraer_dealers_brasil.py --source gm_front
    python extraer_dealers_brasil.py --source both --output dealers_brasil.xlsx
"""

from __future__ import annotations

import argparse
from pathlib import Path

from osocio.utils.brazil_dealer_extractor import (
    FORM_DEFINITIONS,
    GM_FORMS_BASE_URL,
    default_form_urls,
    extract_brazil_catalogs,
)


BASE_URL = GM_FORMS_BASE_URL
FORMS = tuple(
    {
        "slug": slug,
        "page": definition["legacy_page"],
        "sheet": definition["label"],
    }
    for slug, definition in FORM_DEFINITIONS.items()
)


def write_workbook(output: Path) -> dict[str, dict[str, int]]:
    """Keep the original legacy-only entry point available for callers."""
    return extract_brazil_catalogs(
        default_form_urls("gm_forms"),
        output,
        include_source_in_sheet=False,
    )


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Exporta regiones, ciudades y dealers de formularios GM de Brasil."
    )
    parser.add_argument(
        "--source",
        choices=("gm_forms", "gm_front", "both"),
        default="gm_forms",
        help="Versión del formulario a extraer (por defecto: gm_forms).",
    )
    parser.add_argument(
        "--output",
        type=Path,
        help="Ruta del Excel de salida.",
    )
    args = parser.parse_args()

    default_names = {
        "gm_forms": "dealers_brasil_formularios.xlsx",
        "gm_front": "dealers_brasil_gm_front.xlsx",
        "both": "dealers_brasil_todos.xlsx",
    }
    output = args.output or Path(__file__).with_name(default_names[args.source])
    summaries = extract_brazil_catalogs(
        default_form_urls(args.source),
        output,
        include_source_in_sheet=args.source != "gm_forms",
        log_cb=print,
    )
    print(f"Excel creado: {output.resolve()}")
    for sheet, summary in summaries.items():
        extra = ""
        if "empty_cities_excluded" in summary:
            extra = (
                f", {summary['empty_cities_excluded']} ciudades vacías excluidas, "
                f"{summary['empty_regions_excluded']} regiones vacías excluidas"
            )
        print(
            f"  {sheet}: {summary['dealers']} dealers, {summary['regions']} regiones, "
            f"{summary['cities']} ciudades, {summary['duplicates_removed']} duplicados quitados"
            f"{extra}"
        )


if __name__ == "__main__":
    main()
