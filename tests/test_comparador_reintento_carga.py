import pytest

from osocio.core import dealer_comparator_runner as runner


class FakeDriver:
    def __init__(self):
        self.loads = 0
        self.default_content_calls = 0

    def get(self, _url):
        self.loads += 1

    def switch_to_default_content(self):
        self.default_content_calls += 1


class FakeSwitchTo:
    def __init__(self, driver):
        self.driver = driver

    def default_content(self):
        self.driver.switch_to_default_content()


def test_open_target_sigue_recargando_hasta_que_el_error_desaparece(monkeypatch):
    driver = FakeDriver()
    driver.switch_to = FakeSwitchTo(driver)
    sleep_calls = []

    monkeypatch.setattr(runner, "_wait_document_ready", lambda *_args, **_kwargs: None)
    monkeypatch.setattr(runner, "handle_cookie_popups", lambda *_args, **_kwargs: None)
    monkeypatch.setattr(runner, "_page_shows_load_error", lambda current: current.loads < 5)
    monkeypatch.setattr(runner.time, "sleep", lambda delay: sleep_calls.append(delay))

    assert runner.open_target(driver, "solo_forms", form_url="https://example.test/form")
    assert driver.loads == 5
    assert sleep_calls == []
    assert driver.default_content_calls == 4


def test_open_target_activa_el_cta_especial_de_brasil(monkeypatch):
    driver = FakeDriver()
    clicked = []
    monkeypatch.setattr(runner, "_wait_document_ready", lambda *_args, **_kwargs: None)
    monkeypatch.setattr(runner, "handle_cookie_popups", lambda *_args, **_kwargs: None)
    monkeypatch.setattr(runner, "_page_shows_load_error", lambda _driver: False)
    monkeypatch.setattr(
        runner,
        "click_brazil_raq_cta",
        lambda current, country, urls, log_cb: clicked.append((current, country, urls)),
    )

    runner.open_target(
        driver,
        "solo_forms",
        form_url="https://secure-developments.com/commonwealth/brasil/gm_front/form/raq",
        country_name="Brasil",
    )

    assert clicked == [
        (driver, "Brasil", ("", "https://secure-developments.com/commonwealth/brasil/gm_front/form/raq"))
    ]


def test_detener_cancela_la_recuperacion_antes_de_recargar(monkeypatch):
    driver = FakeDriver()
    driver.switch_to = FakeSwitchTo(driver)

    class StopAfterFirstLoad:
        def is_set(self):
            return driver.loads > 0

    monkeypatch.setattr(runner, "_wait_document_ready", lambda *_args, **_kwargs: None)
    monkeypatch.setattr(runner, "handle_cookie_popups", lambda *_args, **_kwargs: None)
    monkeypatch.setattr(runner, "_page_shows_load_error", lambda current: current.loads > 0)

    with pytest.raises(runner.StopRequested):
        runner.open_target(
            driver,
            "solo_forms",
            form_url="https://example.test/form",
            stop_flag=StopAfterFirstLoad(),
        )

    assert driver.loads == 1


def test_comparison_recupera_error_intermedio_y_repite_la_misma_fila(monkeypatch):
    checks = 0
    reloads = []
    progress = []
    driver = FakeDriver()
    driver.switch_to = FakeSwitchTo(driver)

    def page_shows_error(_driver):
        nonlocal checks
        checks += 1
        return checks in (2, 3)

    monkeypatch.setattr(runner, "_page_shows_load_error", page_shows_error)

    results = runner.compare_dealers(
        driver,
        [{"__row__": 2}],
        {},
        has_region=False,
        has_city=False,
        has_dealer=False,
        reload_cb=lambda: reloads.append(True),
        progress_cb=lambda current, _total, _label: progress.append(current),
    )

    assert len(results) == 1
    assert results[0]["status"] == "PASS"
    assert reloads == [True]
    assert progress == [1, 1]


def test_raq_recuperado_vuelve_a_pulsar_cta_antes_de_reintentar_la_fila(monkeypatch):
    checks = 0
    cta_clicks = []
    progress = []
    driver = FakeDriver()
    driver.switch_to = FakeSwitchTo(driver)
    form_url = "https://secure-developments.com/commonwealth/brasil/gm_front/form/raq"

    def page_shows_error(_driver):
        nonlocal checks
        checks += 1
        return driver.loads == 0 and checks >= 2

    monkeypatch.setattr(runner, "_page_shows_load_error", page_shows_error)
    monkeypatch.setattr(runner, "_wait_document_ready", lambda *_args, **_kwargs: None)
    monkeypatch.setattr(runner, "handle_cookie_popups", lambda *_args, **_kwargs: None)
    monkeypatch.setattr(
        runner,
        "click_brazil_raq_cta",
        lambda current, country, urls, log_cb: cta_clicks.append((current, country, urls)),
    )

    def reload_raq():
        runner.open_target(
            driver, "solo_forms", form_url=form_url, country_name="Brasil",
        )

    results = runner.compare_dealers(
        driver,
        [{"__row__": 2}],
        {},
        has_region=False,
        has_city=False,
        has_dealer=False,
        reload_cb=reload_raq,
        progress_cb=lambda current, _total, _label: progress.append(current),
    )

    assert results[0]["status"] == "PASS"
    assert cta_clicks == [(driver, "Brasil", ("", form_url))]
    assert progress == [1, 1]
