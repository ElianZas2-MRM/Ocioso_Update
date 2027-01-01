from selenium.webdriver.common.by import By

from osocio.utils.brazil_raq_cta import click_brazil_raq_cta


RAQ_URL = "https://secure-developments.com/commonwealth/brasil/gm_front/form/raq"
RAQ_ELECTRICOS_URL = "https://secure-developments.com/commonwealth/brasil/gm_front/form/raq-eletricos"


class FakeElement:
    def __init__(self, text, href="#"):
        self.text = text
        self.href = href
        self.clicked = False

    def is_displayed(self):
        return True

    def is_enabled(self):
        return True

    def click(self):
        self.clicked = True


class FakeDriver:
    def __init__(self, elements):
        self.elements = elements
        self.find_elements_calls = []
        self.find_element_calls = []

    def find_elements(self, by, selector):
        self.find_elements_calls.append((by, selector))
        if selector == "a.contact-option__link[href='#']":
            return [element for element in self.elements if element.href == "#"]
        return []

    def find_element(self, by, selector):
        self.find_element_calls.append((by, selector))
        return self.elements[0]


def test_clicka_el_cta_de_combustion_y_no_el_de_electricos(monkeypatch):
    combustion = FakeElement("Solicitar Contato", href="#")
    electric = FakeElement(
        "Solicitar Contato",
        href="https://www.chevrolet.com.br/eletrico/solicitar-contato",
    )
    driver = FakeDriver([combustion, electric])
    monkeypatch.setattr("osocio.utils.brazil_raq_cta.time.sleep", lambda _seconds: None)

    opened = click_brazil_raq_cta(driver, "Brasil", (RAQ_URL,))

    assert opened is True
    assert combustion.clicked is True
    assert electric.clicked is False
    assert driver.find_elements_calls == [
        (By.CSS_SELECTOR, "a.contact-option__link[href='#']")
    ]


def test_no_aplica_a_otros_paises_ni_al_formulario_de_electricos():
    driver = FakeDriver([FakeElement("Solicitar Contato")])

    assert click_brazil_raq_cta(driver, "Argentina", (RAQ_URL,)) is False
    assert click_brazil_raq_cta(driver, "Brasil", (RAQ_ELECTRICOS_URL,)) is False
    assert click_brazil_raq_cta(
        driver, "Brasil", ("https://secure-developments.com/brasil/solicitar-contato",)
    ) is False
    assert driver.find_elements_calls == []


def test_conserva_el_cta_anterior_contact_by_form(monkeypatch):
    button = FakeElement("Solicitar Contato")
    driver = FakeDriver([button])
    monkeypatch.setattr("osocio.utils.brazil_raq_cta.time.sleep", lambda _seconds: None)

    opened = click_brazil_raq_cta(
        driver,
        "BR",
        (
            "https://secure-developments.com/commonwealth/brasil/solicitar-contato",
            "https://secure-developments.com/commonwealth/brasil/gm_forms/raq",
        ),
    )

    assert opened is True
    assert button.clicked is True
    assert driver.find_element_calls == [(By.ID, "contact-by-form")]
