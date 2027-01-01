from unittest.mock import MagicMock

from selenium.webdriver.common.by import By

from osocio.core.base_form_filler import BaseFormFiller


RAQ_URL = "https://secure-developments.com/commonwealth/brasil/gm_forms/raq"
LANDING_URL = "https://www.chevrolet.com.br/solicitar-contato"
ERROR_COPY = (
    "A bola bateu na trave, mas seguimos na estrada. "
    "Não conseguimos concluir seu envio neste momento. "
    "Tente novamente em alguns instantes."
)


def test_reconoce_solo_el_raq_gm_forms_de_brasil():
    assert BaseFormFiller._is_brazil_raq_form_url(RAQ_URL)
    assert BaseFormFiller._is_brazil_raq_form_url(RAQ_URL + "/?source=test")
    assert not BaseFormFiller._is_brazil_raq_form_url(
        "https://secure-developments.com/commonwealth/brasil/gm_forms/raq-eletricos"
    )
    assert not BaseFormFiller._is_brazil_raq_form_url(
        "https://example.com/commonwealth/brasil/gm_forms/raq"
    )


def test_reconoce_raq_estandar_y_excluye_variantes_no_objetivo():
    assert BaseFormFiller._is_raq_submission(
        "https://www.chevrolet.cl/solicitar-cotizacion",
        "https://secure-developments.com/commonwealth/chile/gm_front/form/raq-nuevo",
    )
    assert BaseFormFiller._is_raq_submission(
        "https://www.chevrolet.com.br/solicitar-contato",
        "https://secure-developments.com/commonwealth/brasil/gm_forms/raq",
    )
    assert not BaseFormFiller._is_raq_submission(
        "https://www.chevrolet.com.br/eletrico/solicitar-contato",
        "https://secure-developments.com/commonwealth/brasil/gm_forms/raq-eletricos",
    )
    assert not BaseFormFiller._is_raq_submission(
        "",
        "https://secure-developments.com/commonwealth/chile/gm_forms/camiones-raq",
    )
    assert not BaseFormFiller._is_raq_submission(
        "https://www.chevrolet.cl/solicitar-cotizacion",
        "https://secure-developments.com/commonwealth/chile/gm_forms/camiones-raq",
    )


def test_limite_de_intentos_raq_por_mercado():
    filler = BaseFormFiller.__new__(BaseFormFiller)
    filler.config = {"pais": "Chile"}
    assert filler._raq_total_attempts(
        "https://www.chevrolet.cl/solicitar-cotizacion",
        "https://secure-developments.com/commonwealth/chile/gm_front/form/raq-nuevo",
    ) == 2

    filler.config = {"pais": "Brasil"}
    assert filler._raq_total_attempts(
        LANDING_URL, RAQ_URL
    ) == 3


def test_detecta_el_copy_con_y_sin_tildes_solo_en_el_raq():
    filler = BaseFormFiller.__new__(BaseFormFiller)
    body = MagicMock()
    body.text = ERROR_COPY
    filler.driver = MagicMock()
    filler.driver.find_element.return_value = body
    filler.driver.find_elements.return_value = []

    assert filler._detect_brazil_raq_known_issue(RAQ_URL)
    assert not filler._detect_brazil_raq_known_issue(
        "https://secure-developments.com/commonwealth/brasil/gm_forms/raq-eletricos"
    )

    body.text = ERROR_COPY.replace("Não", "Nao")
    assert filler._detect_brazil_raq_known_issue(RAQ_URL)


def test_submit_devuelve_el_marcador_especifico_del_popup_raq(monkeypatch):
    import osocio.core.base_form_filler as module

    body = MagicMock()
    body.text = ERROR_COPY
    driver = MagicMock()

    def find_element(by, selector):
        if by == By.TAG_NAME and selector == "body":
            return body
        raise RuntimeError("elemento no presente")

    driver.find_element.side_effect = find_element
    driver.find_elements.return_value = []
    filler = BaseFormFiller.__new__(BaseFormFiller)
    filler.config = {"capturas": False}
    filler.driver = driver
    filler._resolve_submit_button = MagicMock(return_value=(MagicMock(), "submit"))
    filler._sync_tracked_with_dom_before_submit = MagicMock()
    filler._scroll_element_into_view = MagicMock()
    filler.frenar_si_pidieron_detener = MagicMock()

    class ImmediateWait:
        def __init__(self, _driver, _timeout):
            self.driver = _driver

        def until(self, predicate):
            assert predicate(self.driver)

    monkeypatch.setattr(module, "WebDriverWait", ImmediateWait)
    monkeypatch.setattr(module.time, "sleep", lambda _seconds: None)

    result, ty_page = filler.submit_and_verify_form(1, RAQ_URL)

    assert result.startswith("ERROR_BRAZIL_RAQ_KNOWN:")
    assert ERROR_COPY in result
    assert ty_page is None


def _retry_filler(submit_results):
    filler = BaseFormFiller.__new__(BaseFormFiller)
    filler.driver = MagicMock()
    filler.config = {"capturas": False}
    filler.screenshot_manager = None
    events = []
    filler.retry_events = events
    filler.process_landing_page = MagicMock(
        side_effect=lambda *args, **kwargs: events.append("landing") or "landing.png"
    )
    retry_iframe = MagicMock()
    retry_iframe.get_attribute.return_value = RAQ_URL
    filler.find_and_position_to_form = MagicMock(
        side_effect=lambda *_args: events.append("find_iframe") or retry_iframe
    )
    filler._entrar_al_iframe = MagicMock(
        side_effect=lambda *_args: events.append("enter_iframe")
    )
    filler._maybe_click_raq_cta = MagicMock(
        side_effect=lambda *_args: events.append("click_cta")
    )
    filler.wait_for_form_ready_in_iframe = MagicMock(
        side_effect=lambda: events.append("wait_form_ready")
    )
    filler.fill_form_fields = MagicMock(
        side_effect=lambda *_args: events.append("fill_form") or "completed.png"
    )
    filler._rellenar_si_form_se_reseteo = MagicMock(return_value=None)
    filler.submit_and_verify_form = MagicMock(
        side_effect=lambda *_args: events.append("submit") or submit_results.pop(0)
    )
    filler.frenar_si_pidieron_detener = MagicMock()
    return filler


def test_reintenta_dos_veces_mas_y_se_detiene_al_enviar():
    filler = _retry_filler([
        ("ERROR_BRAZIL_RAQ_KNOWN: popup", None),
        ("Lead enviado correctamente", "typage.png"),
    ])

    result, ty_page, _landing, last_error = filler._retry_raq_submission(
        {}, LANDING_URL, RAQ_URL, 1, True, False, 3
    )

    assert (result, ty_page, last_error) == ("Lead enviado correctamente", "typage.png", "")
    assert filler.submit_and_verify_form.call_count == 2
    assert filler.process_landing_page.call_count == 2
    assert filler.fill_form_fields.call_count == 2
    assert [call.args for call in filler._maybe_click_raq_cta.call_args_list] == [
        (LANDING_URL, RAQ_URL),
        (LANDING_URL, RAQ_URL),
    ]
    assert filler.retry_events == [
        "landing", "find_iframe", "enter_iframe", "click_cta",
        "wait_form_ready", "fill_form", "submit",
        "landing", "find_iframe", "enter_iframe", "click_cta",
        "wait_form_ready", "fill_form", "submit",
    ]


def test_reintento_sin_iframe_tambien_repite_el_cta_antes_de_llenar():
    filler = _retry_filler([("Lead enviado correctamente", "typage.png")])

    result, ty_page, _landing, last_error = filler._retry_raq_submission(
        {}, LANDING_URL, RAQ_URL, 1, False, False, 2
    )

    assert (result, ty_page, last_error) == ("Lead enviado correctamente", "typage.png", "")
    assert filler._maybe_click_raq_cta.call_args.args == (LANDING_URL, RAQ_URL)
    assert filler.retry_events == [
        "landing", "click_cta", "wait_form_ready", "fill_form", "submit",
    ]


def test_persistencia_del_issue_agota_los_dos_reintentos():
    filler = _retry_filler([
        ("ERROR_BRAZIL_RAQ_KNOWN: popup", None),
        ("ERROR_BRAZIL_RAQ_KNOWN: popup", None),
    ])

    result, ty_page, _landing, last_error = filler._retry_raq_submission(
        {}, LANDING_URL, RAQ_URL, 1, True, False, 3
    )

    assert result == ""
    assert ty_page is None
    assert last_error == "ERROR_BRAZIL_RAQ_KNOWN: popup"
    assert filler.submit_and_verify_form.call_count == 2
    assert filler.process_landing_page.call_count == 2


def test_mercados_fuera_de_brasil_hacen_un_solo_reintento_completo():
    filler = _retry_filler([
        ("sin confirmación", None),
    ])
    chile_landing = "https://www.chevrolet.cl/solicitar-cotizacion"
    chile_form = "https://secure-developments.com/commonwealth/chile/gm_front/form/raq-nuevo"

    result, ty_page, _landing, last_error = filler._retry_raq_submission(
        {}, chile_landing, chile_form, 1, True, False, 2
    )

    assert (result, ty_page, last_error) == ("", None, "sin confirmación")
    assert filler.submit_and_verify_form.call_count == 1
    assert filler.process_landing_page.call_count == 1


def test_falla_de_captura_no_impide_el_reintento_de_envio():
    filler = _retry_filler([("Lead enviado correctamente", "typage.png")])
    filler.config["capturas"] = True
    filler.screenshot_manager = MagicMock()
    filler.screenshot_manager.take_form_screenshot.side_effect = RuntimeError(
        "captura no disponible"
    )

    result, ty_page, _landing, last_error = filler._retry_raq_submission(
        {}, LANDING_URL, RAQ_URL, 1, True, False, 2
    )

    assert (result, ty_page, last_error) == ("Lead enviado correctamente", "typage.png", "")
    filler.submit_and_verify_form.assert_called_once()


def test_el_issue_final_se_incluye_en_el_detalle_del_email(tmp_path):
    from openpyxl import Workbook

    result = BaseFormFiller._brazil_raq_final_issue_result()
    assert ERROR_COPY in result
    assert "botón de envío" not in result.lower()
    assert "submit button" not in result.lower()
    reason = BaseFormFiller._short_fail_reason(result)
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["Estado", "Resultado", "Motivo", "URL", "Formulario"])
    sheet.append(["ERROR", result, f"ERROR: {reason}", LANDING_URL, RAQ_URL])
    output = tmp_path / "resultados_raq.xlsx"
    workbook.save(output)

    from osocio.interface.helpers_interface import analizar_errores_excel

    analysis = analizar_errores_excel(str(output))

    assert analysis["con_errores"] == 1
    assert "Brasil (RAQ)" in analysis["detalles"][0]["error"]
    assert ERROR_COPY in analysis["detalles"][0]["error"]
