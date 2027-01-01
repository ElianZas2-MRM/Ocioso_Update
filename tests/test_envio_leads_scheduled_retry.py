from types import SimpleNamespace
from unittest.mock import Mock

from osocio.interface.envio_leads import (
    _leer_opciones,
    _restaurar_modal_programado_si_visible,
    _enviar_emails_de_corrida,
)


class _Var:
    def __init__(self, value):
        self.value = value

    def get(self):
        return self.value


def test_reintento_programado_fuerza_un_unico_email_consolidado():
    ctx = SimpleNamespace(
        var_modo=_Var("T1"),
        var_sched_t3=_Var(False),
        var_cdc_also=_Var(False),
        var_url_parallel=_Var(False),
        url_max_var=_Var(6),
        var_enviar_email=_Var(False),
        var_modo_email=_Var("por_pais"),
        email_entry=SimpleNamespace(get=lambda: "qa@example.com"),
        var_adjuntar_res=_Var(False),
        var_adjuntar_ss=_Var(False),
        var_ver_navegador=_Var(False),
    )

    opciones = _leer_opciones(ctx, scheduled=False, resend_email=True)

    assert opciones.enviar_mail is True
    assert opciones.modo_email == "consolidado"
    assert opciones.destinatario == "qa@example.com"


def test_email_de_resultados_se_puede_forzar_sin_habilitarlo_globalmente(
    monkeypatch, tmp_path
):
    from osocio.interface import helpers_interface

    resultado = tmp_path / "resultado.xlsx"
    resultado.touch()
    enviados = []
    monkeypatch.setattr(
        helpers_interface, "cargar_config_global", lambda: {"enviar_mail": False}
    )
    monkeypatch.setattr(
        helpers_interface,
        "analizar_errores_excel",
        lambda _path: {
            "exitosos": 1,
            "con_errores": 0,
            "con_avisos": 0,
            "detalles_ok": [],
            "detalles": [],
            "detalles_avisos": [],
        },
    )
    monkeypatch.setattr(helpers_interface, "problema_de_analisis", lambda _result: None)
    monkeypatch.setattr(
        helpers_interface, "obtener_email_destinatario", lambda: "qa@example.com"
    )
    monkeypatch.setattr(
        helpers_interface,
        "_encolar_email",
        lambda *args, **kwargs: enviados.append((args, kwargs)),
    )
    resultados = [{"pais": "Chile", "excel_path": str(resultado)}]

    assert helpers_interface.enviar_email_resultados_consolidados(resultados) is True
    assert enviados == []
    assert helpers_interface.enviar_email_resultados_consolidados(
        resultados, forzar=True
    ) is True
    assert len(enviados) == 1


def test_email_programado_usa_el_veredicto_real_de_la_corrida(monkeypatch, tmp_path):
    from osocio.interface import helpers_interface

    resultado = tmp_path / "resultado.xlsx"
    resultado.touch()
    enviados = []
    monkeypatch.setattr(
        helpers_interface, "cargar_config_global",
        lambda: {"enviar_mail": True, "adjuntar_resultados": False,
                 "adjuntar_screenshots": False},
    )
    monkeypatch.setattr(
        helpers_interface,
        "analizar_errores_excel",
        lambda _path: {
            "total": 1,
            "exitosos": 0,
            "con_errores": 1,
            "con_avisos": 0,
            "detalles_ok": [],
            "detalles": [{"linea": 2, "url": "https://example.com", "error": "parse error"}],
            "detalles_avisos": [],
        },
    )
    monkeypatch.setattr(helpers_interface, "problema_de_analisis", lambda _result: None)
    monkeypatch.setattr(
        helpers_interface, "obtener_email_destinatario", lambda: "qa@example.com"
    )
    monkeypatch.setattr(
        helpers_interface,
        "_encolar_email",
        lambda *args, **kwargs: enviados.append((args, kwargs)),
    )

    assert helpers_interface.enviar_email_resultados_consolidados(
        [{
            "pais": "Chile",
            "excel_path": str(resultado),
            "resumen_ejecucion": {
                "ok": 1,
                "fail": 0,
                "warn": 0,
                "total": 1,
                "ok_rows": [2],
                "fail_rows": [],
                "warn_rows": [],
            },
        }]
    ) is True

    assert len(enviados) == 1
    assert enviados[0][0][1].startswith("[PASS]")
    assert "PASSED (1): Chile" in enviados[0][0][2]
    assert "FAILED (1): Chile" not in enviados[0][0][2]


def test_corrida_cancelada_no_envia_email_parcial(monkeypatch):
    from osocio.interface import helpers_interface

    enviados = []
    monkeypatch.setattr(
        helpers_interface,
        "enviar_email_resultados",
        lambda *args, **kwargs: enviados.append((args, kwargs)),
    )
    monkeypatch.setattr(
        helpers_interface,
        "enviar_email_resultados_consolidados",
        lambda *args, **kwargs: enviados.append((args, kwargs)),
    )

    for modo in ("por_pais", "consolidado"):
        _enviar_emails_de_corrida(
            [{"pais": "Chile", "excel_path": "resultado.xlsx"}],
            modo=modo,
            detenido=True,
            resend_email=False,
            log_message=Mock(),
        )

    assert enviados == []


def test_email_por_pais_se_envia_al_final_si_la_corrida_completa(monkeypatch):
    from osocio.interface import helpers_interface

    enviados = []
    monkeypatch.setattr(
        helpers_interface,
        "enviar_email_resultados",
        lambda *args, **kwargs: enviados.append(("local", args, kwargs)),
    )
    monkeypatch.setattr(
        helpers_interface,
        "enviar_email_resultados_consolidados",
        lambda *args, **kwargs: enviados.append(("browserstack", args, kwargs)),
    )

    _enviar_emails_de_corrida(
        [
            {"pais": "Chile", "excel_path": "local.xlsx"},
            {"pais": "Brasil", "excel_path": "bs.xlsx", "_browserstack": True},
        ],
        modo="por_pais",
        detenido=False,
        resend_email=False,
        log_message=Mock(),
    )

    assert [envio[0] for envio in enviados] == ["local", "browserstack"]


def test_modal_programado_reaparece_al_volver_a_una_ventana_visible():
    root = Mock()
    root.state.return_value = "normal"
    root.winfo_viewable.return_value = True
    modal = Mock()
    modal.winfo_exists.return_value = True
    modal.state.return_value = "withdrawn"
    modal.winfo_viewable.return_value = False

    assert _restaurar_modal_programado_si_visible(root, modal) is True
    modal.deiconify.assert_called_once_with()
    modal.lift.assert_called_once_with()


def test_modal_programado_no_se_muestra_mientras_root_esta_minimizado():
    root = Mock()
    root.state.return_value = "iconic"
    modal = Mock()
    modal.winfo_exists.return_value = True

    assert _restaurar_modal_programado_si_visible(root, modal) is False
    modal.deiconify.assert_not_called()
