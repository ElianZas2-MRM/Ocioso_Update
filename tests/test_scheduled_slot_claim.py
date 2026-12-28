from datetime import datetime

import pytest

from osocio.utils import scheduling


def test_un_slot_de_programacion_solo_se_reclama_una_vez(tmp_path, monkeypatch):
    monkeypatch.setattr(scheduling, "JSON_DIR", str(tmp_path))

    assert scheduling.reclamar_slot_programado(
        "leads", "Lunes", "09:00", datetime(2026, 12, 28).date()
    )
    assert not scheduling.reclamar_slot_programado(
        "leads", "Lunes", "09:00", datetime(2026, 12, 28).date()
    )
    assert scheduling.reclamar_slot_programado(
        "leads", "Lunes", "09:00", datetime(2027, 1, 4).date()
    )


def test_el_scheduler_de_windows_pasa_el_slot_a_la_ejecucion():
    from osocio.utils.win_task_scheduler import _launch_parts

    _, args = _launch_parts(schedule_slot="09:00")
    _, app_args = _launch_parts(abrir_app=True, schedule_slot="09:00")

    assert "--autonomous --once" in args
    assert "--schedule-slot 09:00" in args
    assert "--autostart-leads" in app_args
    assert "--schedule-slot 09:00" in app_args


def test_run_once_omite_slot_ya_reclamado(monkeypatch):
    from osocio import autonomous_runner

    monkeypatch.setattr(autonomous_runner, "acquire_autonomous_lock", lambda: True)
    monkeypatch.setattr(
        autonomous_runner,
        "_cargar_programacion_leads",
        lambda: {"paises": ["Chile"], "horarios": {"Lunes": ["09:00"]}},
    )
    monkeypatch.setattr(
        "osocio.utils.scheduling.reclamar_slot_actual",
        lambda *_args, **_kwargs: (False, "09:00"),
    )
    run_calls = []
    monkeypatch.setattr(
        autonomous_runner, "ejecutar_tests", lambda *_args: run_calls.append(True)
    )

    assert autonomous_runner.run_once("09:00") == 1
    assert not run_calls


def test_run_once_funciona_sin_el_scheduler_interno(monkeypatch):
    from osocio import autonomous_runner

    monkeypatch.setattr(autonomous_runner, "acquire_autonomous_lock", lambda: True)
    monkeypatch.setattr(
        autonomous_runner,
        "_cargar_programacion_leads",
        lambda: {"paises": ["Chile"], "horarios": {"Lunes": ["09:00"]}},
    )
    monkeypatch.setattr(
        "osocio.utils.scheduling.reclamar_slot_actual",
        lambda *_args, **_kwargs: (True, "09:00"),
    )
    run_calls = []
    monkeypatch.setattr(
        autonomous_runner,
        "ejecutar_tests",
        lambda *_args: run_calls.append(True) or [],
    )

    assert autonomous_runner.run_once("09:00") == 0
    assert run_calls == [True]


@pytest.mark.parametrize("frozen", [False, True])
def test_jobs_autonomos_no_envian_email_individual(monkeypatch, frozen):
    from osocio import autonomous_runner

    monkeypatch.setattr(autonomous_runner.sys, "frozen", frozen, raising=False)

    command = autonomous_runner._build_country_command("Chile", "chrome_desktop")

    assert "--no-email" in command


def test_run_once_envia_un_solo_resumen_consolidado(monkeypatch):
    from osocio import autonomous_runner

    monkeypatch.setattr(autonomous_runner, "acquire_autonomous_lock", lambda: True)
    monkeypatch.setattr(
        autonomous_runner,
        "_cargar_programacion_leads",
        lambda: {"paises": ["Chile"], "horarios": {"Lunes": ["09:00"]}},
    )
    monkeypatch.setattr(
        "osocio.utils.scheduling.reclamar_slot_actual",
        lambda *_args, **_kwargs: (True, "09:00"),
    )
    monkeypatch.setattr(
        autonomous_runner,
        "ejecutar_tests",
        lambda *_args: [{"pais": "Chile", "estado": "completado"}],
    )
    emails = []
    monkeypatch.setattr(
        autonomous_runner,
        "enviar_email_resultados_consolidados",
        lambda resultados: emails.append(resultados) or True,
    )
    monkeypatch.setattr(
        autonomous_runner, "esperar_envios_pendientes", lambda _timeout: True
    )
    monkeypatch.setattr(autonomous_runner, "log_mensaje", lambda *_args: None)

    assert autonomous_runner.run_once("09:00") == 0
    assert len(emails) == 1
