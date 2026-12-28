import pytest
from openpyxl import load_workbook

from osocio.utils.brazil_dealer_extractor import (
    catalog_sheet_name,
    default_form_urls,
    find_catalog_sheet_for_url,
    parse_brazil_form_url,
    validated_front_rows,
    write_catalog_workbook,
)


def test_identifica_formularios_brasilenos_legacy_y_front():
    legacy = parse_brazil_form_url(
        "https://secure-developments.com/commonwealth/brasil/"
        "gm_forms/spark-euv-2026?model=spark%20euv"
    )
    front = parse_brazil_form_url(
        "https://secure-developments.com/commonwealth/brasil/"
        "gm_front/form/spark-euv-2026?model=spark%20euv"
    )

    assert legacy["source"] == "gm_forms"
    assert front["source"] == "gm_front"
    assert legacy["sheet_name"] == "Spark EUV - GM Forms"
    assert front["sheet_name"] == "Spark EUV - GM Front"


@pytest.mark.parametrize(
    "url",
    [
        "http://secure-developments.com/commonwealth/brasil/gm_forms/raq-eletricos",
        "https://example.com/commonwealth/brasil/gm_forms/raq-eletricos",
        "https://secure-developments.com/commonwealth/brasil/gm_forms/unknown",
        "https://secure-developments.com/commonwealth/argentina/gm_forms/raq-eletricos",
    ],
)
def test_rechaza_urls_fuera_de_las_formas_brasil_soportadas(url):
    with pytest.raises(ValueError):
        parse_brazil_form_url(url)


def test_asocia_dealers_front_a_region_y_ciudad_y_deduplica_bac():
    regions = [{"id": 14, "name": "SAO PAULO", "code": "SP"}]
    cities = [{"id": 45, "name": "SAO PAULO", "region_id": 14}]
    dealer = {
        "id": 455,
        "name": "ABSOLUTA (SANTANA)",
        "bac": "BAC-455",
        "city": "São Paulo",
        "state": "SP",
    }

    rows, summary = validated_front_rows(
        regions,
        cities,
        [dealer, dict(dealer)],
        "Spark EUV",
    )

    assert rows == [("14", "SP", "45", "SAO PAULO", "455", "ABSOLUTA (SANTANA)")]
    assert summary == {
        "dealers": 1,
        "regions": 1,
        "cities": 1,
        "duplicates_removed": 1,
        "empty_regions_excluded": 0,
        "empty_cities_excluded": 0,
    }


def test_rechaza_ciudad_no_asociada_a_la_region_del_dealer():
    with pytest.raises(RuntimeError, match="No se pudo asociar la ciudad"):
        validated_front_rows(
            [{"id": 14, "name": "SAO PAULO", "code": "SP"}],
            [{"id": 45, "name": "CAMPINAS", "region_id": 14}],
            [{
                "id": 455,
                "name": "ABSOLUTA",
                "bac": "BAC-455",
                "city": "SAO PAULO",
                "state": "SP",
            }],
            "Spark EUV",
        )


def test_resuelve_pestana_por_form_url_y_exporta_un_libro(tmp_path):
    url = default_form_urls("gm_front")[0]
    sheet = catalog_sheet_name("gm_front", "spark-euv-2026")
    assert find_catalog_sheet_for_url(url, [sheet]) == sheet
    assert find_catalog_sheet_for_url(url, ["Spark EUV"]) == "Spark EUV"

    output = tmp_path / "catalog.xlsx"
    write_catalog_workbook(
        [{
            "source": "gm_front",
            "slug": "spark-euv-2026",
            "label": "Spark EUV",
            "sheet_name": sheet,
            "rows": [("14", "SP", "45", "SAO PAULO", "455", "ABSOLUTA")],
            "summary": {"dealers": 1, "regions": 1, "cities": 1, "duplicates_removed": 0},
        }],
        output,
    )

    workbook = load_workbook(output, read_only=True, data_only=True)
    assert workbook.sheetnames == [sheet]
    assert list(workbook[sheet].values)[0] == (
        "ID región", "Región", "ID ciudad", "Ciudad", "ID dealer", "Dealer"
    )
    assert list(workbook[sheet].values)[1][5] == "ABSOLUTA"
    workbook.close()
