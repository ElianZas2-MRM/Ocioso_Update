from osocio.core import dealer_comparator_runner as runner
from openpyxl import load_workbook


class Option:
    def __init__(self, text):
        self.text = text

    def get_attribute(self, name):
        return "dealer-value" if name == "value" else None


class Select:
    def __init__(self, *options):
        self.options = [Option(text) for text in options]

    def find_elements(self, _by, _value):
        return self.options


def test_distancia_antepuesta_al_dealer_se_ignora_solo_en_brasil():
    matched, disclaimer = runner.match_dealer_names(
        "PROESTE (ADAMANTINA)",
        "2.39km | PROESTE (ADAMANTINA)",
        country_name="Brasil",
    )
    assert (matched, disclaimer) == (True, None)

    matched_elsewhere, _ = runner.match_dealer_names(
        "PROESTE (ADAMANTINA)",
        "2.39km | PROESTE (ADAMANTINA)",
        country_name="Chile",
    )
    assert matched_elsewhere is False


def test_prefijo_de_distancia_parentetico_de_brasil_se_ignora():
    matched, disclaimer = runner.match_dealer_names(
        "PROESTE (ADAMANTINA)",
        "(20.4932km) - PROESTE (ADAMANTINA)",
        country_name="Brasil",
    )
    assert (matched, disclaimer) == (True, None)


def test_seleccion_del_dealer_brasileno_encuentra_el_nombre_sin_distancia():
    select = Select("2.39km | PROESTE (ADAMANTINA)")

    option, disclaimer = runner._find_option_by_text(
        select, "PROESTE (ADAMANTINA)", country_name="Brasil"
    )

    assert option is select.options[0]
    assert disclaimer is None


def test_busqueda_de_extras_no_cuenta_como_extra_el_dealer_brasileno_con_distancia(
    monkeypatch,
):
    monkeypatch.setattr(
        runner,
        "_read_valid_option_texts",
        lambda *_args, **_kwargs: ["2.39km | PROESTE (ADAMANTINA)"],
    )
    rows = [{"dealer": "PROESTE (ADAMANTINA)"}]
    columns = {"region": None, "city": None, "dealer": "dealer"}

    brasil_results = runner.find_extra_dealers(
        None, rows, columns, has_region=False, has_city=False,
        has_dealer=True, country_name="Brasil",
    )
    chile_results = runner.find_extra_dealers(
        None, rows, columns, has_region=False, has_city=False,
        has_dealer=True, country_name="Chile",
    )

    assert brasil_results == []
    assert [result["status"] for result in chile_results] == ["EXTRA"]


def test_muestreo_brasil_conserva_hasta_tres_dealers_distintos_por_ciudad():
    rows = [
        {"region": "SP", "city": "Sao Paulo", "dealer": "Dealer A"},
        {"region": "SP", "city": "Sao Paulo", "dealer": "Dealer A"},
        {"region": "SP", "city": "Sao Paulo", "dealer": "Dealer B"},
        {"region": "SP", "city": "Sao Paulo", "dealer": "Dealer C"},
        {"region": "SP", "city": "Sao Paulo", "dealer": "Dealer D"},
        {"region": "SP", "city": "Campinas", "dealer": "Dealer E"},
    ]

    sampled = runner._sample_brazil_rows_by_city(rows, "region", "city", "dealer")

    assert [row["dealer"] for row in sampled] == [
        "Dealer A",
        "Dealer B",
        "Dealer C",
        "Dealer E",
    ]


def test_dealer_extra_en_brasil_es_nota_pero_dealer_duplicado_sigue_siendo_issue(
    monkeypatch,
):
    option_texts = {
        "city": ["Sao Paulo"],
        "dealer": ["Dealer del Excel", "Dealer por radio", "Dealer por radio"],
    }
    monkeypatch.setattr(
        runner,
        "_read_valid_option_texts",
        lambda _driver, select_id, **_kwargs: option_texts[select_id],
    )
    monkeypatch.setattr(
        runner,
        "_select_by_text_robust",
        lambda *_args, **_kwargs: (True, None, None),
    )
    monkeypatch.setattr(runner.time, "sleep", lambda *_args: None)

    results = runner.find_extra_dealers(
        None,
        [{"city": "Sao Paulo", "dealer": "Dealer del Excel"}],
        {"region": None, "city": "city", "dealer": "dealer"},
        has_region=False,
        has_city=True,
        has_dealer=True,
        country_name="Brasil",
    )

    assert [result["status"] for result in results].count("NOTA") == 2
    assert [result["status"] for result in results].count("DUPLICADO") == 1


def test_ciudad_brasil_sin_concesionarias_es_fallo(monkeypatch):
    option_texts = {"city": ["Sao Paulo"], "dealer": []}
    monkeypatch.setattr(
        runner,
        "_read_valid_option_texts",
        lambda _driver, select_id, **_kwargs: option_texts[select_id],
    )
    monkeypatch.setattr(
        runner,
        "_select_by_text_robust",
        lambda *_args, **_kwargs: (True, None, None),
    )
    monkeypatch.setattr(runner.time, "sleep", lambda *_args: None)

    results = runner.find_extra_dealers(
        None,
        [{"city": "Sao Paulo", "dealer": "Dealer del Excel"}],
        {"region": None, "city": "city", "dealer": "dealer"},
        has_region=False,
        has_city=True,
        has_dealer=True,
        country_name="Brasil",
    )

    assert len(results) == 1
    assert results[0]["status"] == "FAIL"
    assert "No hay concesionarias" in results[0]["fails"][0]


def test_ciudad_faltante_en_brasil_se_reporta_una_sola_vez(monkeypatch):
    monkeypatch.setattr(runner, "_page_shows_load_error", lambda _driver: False)
    monkeypatch.setattr(
        runner,
        "_select_level_with_retries",
        lambda *_args, **_kwargs: (False, None, None),
    )
    monkeypatch.setattr(runner.time, "sleep", lambda *_args: None)
    rows = [
        {"__row__": 2, "city": "Sao Paulo", "dealer": "Dealer A"},
        {"__row__": 3, "city": "Sao Paulo", "dealer": "Dealer B"},
        {"__row__": 4, "city": "Sao Paulo", "dealer": "Dealer C"},
    ]

    results = runner.compare_dealers(
        None,
        rows,
        {"city": "city", "dealer": "dealer"},
        has_region=False,
        has_city=True,
        has_dealer=True,
        country_name="Brasil",
    )

    assert len(results) == 1
    assert results[0]["status"] == "MISSING"
    assert "Ciudad 'Sao Paulo' no encontrada" in results[0]["fails"]


def test_dealer_de_muestra_faltante_en_brasil_es_nota(monkeypatch):
    monkeypatch.setattr(runner, "_page_shows_load_error", lambda _driver: False)
    monkeypatch.setattr(
        runner,
        "_select_level_with_retries",
        lambda _driver, _select_id, _text, _log, label, **_kwargs: (
            (True, None, None) if label == "Ciudad" else (False, None, None)
        ),
    )
    monkeypatch.setattr(runner.time, "sleep", lambda *_args: None)

    results = runner.compare_dealers(
        None,
        [{"__row__": 2, "city": "Sao Paulo", "dealer": "Dealer del Excel"}],
        {"city": "city", "dealer": "dealer"},
        has_region=False,
        has_city=True,
        has_dealer=True,
        country_name="Brasil",
    )

    assert len(results) == 1
    assert results[0]["status"] == "NOTA"
    assert "depende del radio/ubicación" in results[0]["detalle_info"]


def test_diferencias_de_acentos_y_espacios_se_anotan_sin_fallar():
    matched, comment = runner.match_dealer_names(
        "Sao  Paulo Motors",
        "São Paulo Motors",
        country_name="Brasil",
    )

    assert matched is True
    assert "acentos, espacios" in comment
    assert "Sao  Paulo Motors" in comment
    assert "São Paulo Motors" in comment


def test_comentario_de_nombre_se_exporta_resaltado_en_amarillo(tmp_path):
    output = tmp_path / "dealer_comparison.xlsx"
    runner.export_results_excel(
        [{
            "status": "PASS",
            "region": "SP",
            "city": "Sao Paulo",
            "dealer": "Sao Paulo Motors",
            "name_disclaimer": "Dealer coincidente; diferencias de texto.",
            "fails": [],
        }],
        output_path=output,
        pais="Brasil",
    )

    workbook = load_workbook(output, data_only=True)
    sheet = workbook["Resultados"]
    assert sheet.cell(1, 11).value == "Comentario"
    assert sheet.cell(2, 11).value == "Dealer coincidente; diferencias de texto."
    assert sheet.cell(2, 11).fill.fgColor.rgb.endswith("FFEB9C")
