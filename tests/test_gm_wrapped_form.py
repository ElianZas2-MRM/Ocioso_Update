from unittest.mock import Mock, patch

import pytest

from osocio.core.form_filler.gm_wrapped import GMWrappedMixin
from osocio.providers.browserstack.iphone_runner import FormFillerIphone
from osocio.providers.browserstack.ios_nativo import OMITIR


class BareGMWrapped(GMWrappedMixin):
    def __init__(self, dates=None):
        self.config = {"pais": "Colombia"}
        self._dates = dates or {}

    def _cargar_ids_dinamicos(self):
        return self._dates


def _form_data(**values):
    return {"__by_id": values}


def test_gm_wrapped_detection_is_country_independent_and_matches_either_route():
    filler = BareGMWrapped()
    filler._configure_gm_wrapped_row(
        "https://www.chevrolet.com.co/115-aniversario/tu-indice-chevrolet?utm=x",
        "https://secure-developments.com/commonwealth/colombia/gm_wrapped/?source=x",
        [],
        [],
    )
    assert filler._gm_wrapped_active

    filler.config["pais"] = "Ecuador"
    filler._configure_gm_wrapped_row(
        "https://www.chevrolet.com.ec/100-aniversario/inicio",
        "https://secure-developments.com/commonwealth/ecuador/gm_wrapped/",
        [],
        [],
    )
    assert filler._gm_wrapped_active

    filler._configure_gm_wrapped_row(
        "https://www.chevrolet.com.ec/100-aniversario/tu-indice-chevrolet",
        "https://secure-developments.com/commonwealth/ecuador/other/",
        [],
        [],
    )
    assert filler._gm_wrapped_active

    filler._configure_gm_wrapped_row(
        "https://example.com/100-aniversario/tu-indice-chevrolet",
        "https://secure-developments.com/commonwealth/ecuador/other/",
        [],
        [],
    )
    assert not filler._gm_wrapped_active


def test_excel_name_email_and_birth_date_take_priority():
    filler = BareGMWrapped({"wf-birth-date": ["01/01/1980"]})
    values = filler._gm_wrapped_values(_form_data(
        firstname="Ana", lastname="Pérez", email="ana@example.com",
        **{"wf-birth-date": "1988-07-14"},
    ))
    assert values == {
        "name": "Ana Pérez",
        "birth_date": "14/07/1988",
        "email": "ana@example.com",
    }


def test_birth_date_can_be_read_from_an_unmapped_excel_column():
    filler = BareGMWrapped()
    filler._gm_wrapped_excel_headers = ["Nombre", "Fecha de Nacimiento"]
    filler._gm_wrapped_excel_row = ["Ana", "01/02/1980"]
    assert filler._gm_wrapped_birth_date(_form_data()) == "01/02/1980"


def test_empty_excel_birth_date_uses_a_valid_configured_value():
    filler = BareGMWrapped({"wf-birth-date": ["01/01/1980", "31/02/1980"]})
    with patch("osocio.core.form_filler.gm_wrapped.random.choice", side_effect=lambda values: values[0]):
        assert filler._gm_wrapped_birth_date(_form_data()) == "01/01/1980"


def test_empty_excel_birth_date_accepts_compact_day_month_year_configured_values():
    filler = BareGMWrapped({"wf-birth-date": ["15081996", "12041992"]})
    with patch("osocio.core.form_filler.gm_wrapped.random.choice", side_effect=lambda values: values[0]):
        assert filler._gm_wrapped_birth_date(_form_data()) == "15/08/1996"


def test_empty_excel_birth_date_uses_defaults_when_no_values_are_configured():
    filler = BareGMWrapped()
    with patch("osocio.core.form_filler.gm_wrapped.random.choice", side_effect=lambda values: values[0]):
        assert filler._gm_wrapped_birth_date(_form_data()) == "15/05/1985"


def test_invalid_excel_birth_date_is_reported_instead_of_randomized():
    filler = BareGMWrapped({"wf-birth-date": ["01/01/1980"]})
    with pytest.raises(ValueError, match="fecha real"):
        filler._gm_wrapped_birth_date(_form_data(birthDate="31/02/1990"))


def test_invalid_configured_birth_dates_are_reported():
    filler = BareGMWrapped({"wf-birth-date": ["31/02/1980"]})
    with pytest.raises(ValueError, match="no contienen fechas válidas"):
        filler._gm_wrapped_birth_date(_form_data())


def test_gm_wrapped_success_is_the_visible_stories_view():
    class Stories:
        text = "Tu historia Chevrolet"

        def is_displayed(self):
            return True

    filler = BareGMWrapped()
    filler.driver = Mock()
    filler.driver.find_element.return_value = Stories()
    assert filler._gm_wrapped_success_visible()


def test_location_field_id_matches_the_market_specific_form():
    filler = BareGMWrapped()
    filler.config["pais"] = "Ecuador"
    filler.expected_form_url = "https://secure-developments.com/commonwealth/ecuador/gm_wrapped/"
    assert filler._gm_wrapped_location_field_id() == "wf-city"

    filler.config["pais"] = "Colombia"
    filler.expected_form_url = "https://secure-developments.com/commonwealth/colombia/gm_wrapped/"
    assert filler._gm_wrapped_location_field_id() == "wf-department"


def test_gm_wrapped_fill_clicks_first_and_marks_consent_after_requested_fields():
    filler = BareGMWrapped()
    filler._gm_wrapped_active = True
    filler._gm_wrapped_initial_validation_clicked = False
    filler.expected_form_url = "https://secure-developments.com/commonwealth/colombia/gm_wrapped/"
    filler.ss_counter = 4
    filler.screenshot_manager = Mock()
    filler.screenshot_manager.fname.return_value = "completado.png"
    events = []
    filler._gm_wrapped_values = Mock(return_value={
        "name": "Ana Pérez", "birth_date": "14/07/1988", "email": "ana@example.com",
    })
    filler._gm_wrapped_click_calculate = Mock(side_effect=lambda: events.append("calculate-empty"))
    filler._gm_wrapped_fill_input = Mock(
        side_effect=lambda field, _value: events.append(field)
    )
    filler._gm_wrapped_choose_location = Mock(
        side_effect=lambda: events.append("wf-department") or ("wf-department", "Bogotá D.C.")
    )
    filler._gm_wrapped_mark_consent = Mock(
        side_effect=lambda: events.append("wf-consent")
    )
    filler._record_field_value = Mock()
    filler._revalidar_campos_llenos = Mock()
    filler.reposition_to_form = Mock()

    assert filler._fill_gm_wrapped_dom({}) == "completado.png"
    assert events == [
        "calculate-empty", "wf-name", "wf-birth-date", "wf-department",
        "wf-email", "wf-consent",
    ]
    filler.screenshot_manager.take_form_screenshot.assert_called_once_with(
        4, "completado", full_page=True
    )


def test_location_selection_uses_only_visible_random_options():
    class Option:
        def __init__(self, driver, text, visible=True):
            self.driver = driver
            self.text = text
            self.visible = visible

        def is_displayed(self):
            return self.driver.open and self.visible

        def click(self):
            self.driver.trigger.text = self.text
            self.driver.open = False
            self.driver.events.append(("option", self.text))

    class Trigger:
        def __init__(self):
            self.id = "wf-city"
            self.text = "Lugar donde vives"
            self.driver = None

        def is_enabled(self):
            return True

        def is_displayed(self):
            return True

        def get_attribute(self, name):
            return self.id if name == "id" else None

        def click(self):
            self.driver.open = True
            self.driver.events.append(("open", self.id))

    class Driver:
        def __init__(self):
            self.open = False
            self.events = []
            self.trigger = Trigger()
            self.trigger.driver = self
            self.options = [
                Option(self, "Bogotá D.C."),
                Option(self, "Antioquia"),
                Option(self, "Hidden city", visible=False),
            ]

        def find_elements(self, by, selector):
            if by == "id" and selector == "wf-city":
                return [self.trigger]
            if "role='listbox'" in selector:
                return self.options
            return []

    class ImmediateWait:
        def __init__(self, driver, _timeout):
            self.driver = driver

        def until(self, condition):
            return condition(self.driver)

    filler = BareGMWrapped()
    filler.driver = Driver()
    with patch("osocio.core.form_filler.gm_wrapped.WebDriverWait", ImmediateWait), \
            patch("osocio.core.form_filler.gm_wrapped.random.choice", side_effect=lambda values: values[-1]):
        assert filler._gm_wrapped_choose_location() == ("wf-city", "Antioquia")
    assert filler.driver.trigger.text == "Antioquia"
    assert filler.driver.events == [("open", "wf-city"), ("option", "Antioquia")]


@pytest.mark.parametrize(
    "country,form_url,location_field_id,location_label",
    [
        (
            "Colombia",
            "https://secure-developments.com/commonwealth/colombia/gm_wrapped/",
            "wf-department",
            "Bogotá D.C.",
        ),
        (
            "Ecuador",
            "https://secure-developments.com/commonwealth/ecuador/gm_wrapped/",
            "wf-city",
            "Pichincha",
        ),
    ],
)
def test_iphone_uses_gm_wrapped_values_and_skips_website(
    country, form_url, location_field_id, location_label,
):
    events = []

    class NativeStub:
        preferencia_checkbox = None

        def tocar_texto(self, text):
            events.append(("tap", text))
            return True

        def llenar(self, value_for, al_llenar):
            controls = [
                ("texto", "Nombre", "Ana Pérez"),
                ("texto", "Fecha de Nacimiento", "14/07/1988"),
                ("select", "Lugar donde vives", "Bogotá D.C."),
                ("texto", "E-mail", "ana@example.com"),
                ("texto", "Website", ""),
            ]
            for kind, label, value in controls:
                requested = value_for(kind, label)
                events.append((label, requested))
                if label == "Website":
                    assert requested is OMITIR
                    continue
                if label == "Lugar donde vives":
                    assert requested is None
                record = {"tipo": kind, "etiqueta": label, "quedo": value}
                al_llenar(record)
            assert self.preferencia_checkbox({
                "etiqueta": "Acepto tratamiento de datos personales",
            }) is False
            return []

        def _nativo(self):
            events.append(("context", "native"))

        def _webview(self):
            events.append(("context", "webview"))

        def escanear(self):
            return {"controles": [{
                "tipo": "checkbox",
                "etiqueta": "Acepto tratamiento de datos personales",
                "valor": "0",
            }]}

        def marcar(self, _control):
            events.append(("consent", "marked"))
            return "marcado"

    filler = object.__new__(FormFillerIphone)
    filler.config = {"pais": country}
    filler.expected_form_url = form_url
    filler._gm_wrapped_active = True
    filler._gm_wrapped_initial_validation_clicked = False
    filler._nativo = NativeStub()
    filler._record_field_value = Mock(side_effect=lambda field, _value: events.append(("done", field)))
    filler.screenshot_manager = Mock()
    filler.screenshot_manager.fname.return_value = "completado.png"

    result = filler._fill_gm_wrapped_ios(_form_data(
        firstname="Ana", lastname="Pérez", email="ana@example.com",
        birthDate="1988-07-14",
    ))
    assert result == "completado.png"
    assert events[0] == ("tap", "CALCULAR")
    assert events[-1] == ("done", "wf-consent")
    assert events.index(("done", location_field_id)) < events.index(("consent", "marked"))
    assert ("done", location_field_id) in events
