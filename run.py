"""
run.py — Punto de entrada principal de la aplicación.
Lanza la interfaz gráfica (por defecto), permite correr un país directo por línea de comandos
o iniciar el modo autónomo (ejecuta tests programados en background).
"""
import argparse
import importlib
import importlib.util
import os
import sys

# Fix de conexión LambdaTest en redes de oficina con proxy (Netskope, Zscaler, etc.):
# Windows ya confía en el certificado que pone ese proxy, pero Python trae su propia lista
# de certificados (certifi) que NO lo conoce, y rechaza la conexión con LambdaTest.
# truststore hace que Python use la MISMA lista de confianza que ya usa Windows (no
# desactiva ninguna verificación, solo iguala a Python con Windows). Tiene que ir acá,
# antes de cualquier otro import, para que aplique desde la primera conexión de red.
try:
    import truststore
    truststore.inject_into_ssl()
except Exception:
    pass

from osocio.interface.main_interface import iniciar_interfaz
from osocio.paths import BASE_DIR, FORMS_DIR


ENVIRONMENTS = {
    "chrome_desktop": {"browser": "chrome", "viewport": "fullscreen"},
    "chrome_mobile": {"browser": "chrome", "viewport": "600x738"},
    "firefox_desktop": {"browser": "firefox", "viewport": "fullscreen"},
    "firefox_mobile": {"browser": "firefox", "viewport": "600x738"},
    "edge_desktop": {"browser": "edge", "viewport": "fullscreen"},
    "edge_mobile": {"browser": "edge", "viewport": "600x738"},
}


def _load_country_run_function(country_name, excel_suffix=""):
    try:
        from osocio.forms._runner_common import get_runner
        return get_runner(country_name, excel_suffix)
    except (ImportError, AttributeError):
        # Camino legacy: los 9 Formulario_<Pais>_Main.py se eliminaron cuando get_runner()
        # pasó a resolver los países con GenericCountryBase. Se conserva por si alguien
        # todavía deja un script suelto en forms/, y solo ese caso necesita FORMS_DIR
        # en sys.path (el resto del proyecto ya importa por ruta absoluta).
        if FORMS_DIR not in sys.path:
            sys.path.insert(0, FORMS_DIR)

        module_name = f"Formulario_{country_name}_Main"
        script_path = os.path.join(FORMS_DIR, f"{module_name}.py")

        if os.path.exists(script_path):
            spec = importlib.util.spec_from_file_location(module_name, script_path)
            if spec is None or spec.loader is None:
                raise ImportError(f"No se pudo crear spec para {script_path}")
            module = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(module)
        else:
            module = importlib.import_module(module_name)

        run_func = getattr(module, f"run_formularios_{country_name}", None)
        if not callable(run_func):
            raise AttributeError(f"No se encontró run_formularios_{country_name} en {module_name}")

        return run_func


def _run_country(country_name, environment, headless=False, enviar_email=True, is_scheduled=False, excel_suffix=""):
    config = ENVIRONMENTS.get(environment)
    if config is None:
        raise ValueError(f"Entorno '{environment}' no reconocido")

    run_func = _load_country_run_function(country_name, excel_suffix)
    return run_func(
        browser=config["browser"],
        viewport=config["viewport"],
        headless=headless,
        enviar_email=enviar_email,
        is_scheduled=is_scheduled,
    )


def _run_autonomous(once=False, schedule_slot=None):
    if once:
        from osocio.autonomous_runner import run_once

        return run_once(schedule_slot=schedule_slot)

    from osocio.autonomous_runner import main as autonomous_main

    return autonomous_main()


def _run_browserstack(plataforma, pais, build_name="", variante="", programada=False):
    """Corre el Excel del país en un dispositivo de BrowserStack y muestra el resumen."""
    from osocio.providers.browserstack import runner
    summary = runner.run(pais=pais, plataforma=plataforma, variante=variante,
                         programada=programada, build_name=build_name)
    ok = summary.get("ok", 0)
    failed = summary.get("failed", 0)
    total = summary.get("total", 0)
    if summary.get("error"):
        print(f"BrowserStack {plataforma} - {pais}: ERROR {summary['error']}")
    print(f"BrowserStack {plataforma} - {pais}: {ok}/{total} OK, {failed} errores")
    if summary.get("results_excel"):
        print(f"Resultados: {summary['results_excel']}")
    return summary


def _parse_args():
    parser = argparse.ArgumentParser(add_help=True)
    parser.add_argument("--autonomous", action="store_true", help="Ejecuta el planificador autónomo")
    parser.add_argument("--once", action="store_true",
                        help="Con --autonomous: ejecuta la programación guardada una sola vez y termina "
                             "(pensado para el Programador de tareas de Windows)")
    parser.add_argument("--autostart-leads", action="store_true",
                        help="Abre la app y dispara solo el envío de leads programado "
                             "(lo usa el Programador de tareas de Windows)")
    parser.add_argument("--schedule-slot", default=None,
                        help="Horario HH:MM de la tarea programada que inició esta ejecución")
    parser.add_argument("--excel-suffix", dest="excel_suffix", default="",
                        help="Variante del Excel del mercado (ej. _T3 para formularios 2.0 de AEM)")
    parser.add_argument("--run-country", dest="country_name", help="Ejecuta un país puntual sin abrir la UI")
    parser.add_argument("--environment", default="chrome_desktop", choices=sorted(ENVIRONMENTS.keys()))
    parser.add_argument("--no-email", action="store_true", help="No envía email al finalizar")
    parser.add_argument("--scheduled", action="store_true", help="Indica que es una ejecución programada")
    parser.add_argument("--run-browserstack", dest="bs_type", choices=["iphone", "android", "mac"],
                        help="Corre el Excel del país (--pais) en BrowserStack: iphone, android o mac")
    # Compatibilidad: tareas viejas que llamaban a LambdaTest van a su equivalente.
    parser.add_argument("--run-lambdatest", dest="lt_type", choices=["mac", "android"],
                        help=argparse.SUPPRESS)
    parser.add_argument("--pais", dest="lt_pais", help="País para --run-browserstack")
    parser.add_argument("--build-name", dest="lt_build_name", default="",
                        help="Nombre del build en BrowserStack (opcional)")
    return parser.parse_args()


def _ensure_runtime_dirs():
    for folder_name in ("drivers", "resultados", "data", "json", "temporales"):
        os.makedirs(os.path.join(BASE_DIR, folder_name), exist_ok=True)


def _ensure_drivers(show_ui=True):
    """Verifica los drivers antes de que arranque nada que necesite un navegador.

    Chrome/Edge se autoactualizan solos, asi que el driver pineado queda desfasado cada pocas
    semanas y la corrida falla entera. Chequear aca sale gratis: la comparacion es local y solo
    se sale a internet si hay algo para bajar.

    show_ui=False para las ejecuciones sin interfaz (--autonomous del Programador de tareas,
    --run-country): ahi no hay nadie mirando, se actualiza en silencio y queda en runtime.log.
    Es justamente el caso que mas se rompia, porque nadie se enteraba hasta el dia siguiente.
    """
    try:
        if show_ui:
            from osocio.interface.driver_update_ui import ensure_drivers_with_ui
            ensure_drivers_with_ui()
        else:
            from osocio.utils.driver_updater import ensure_drivers_ready
            ensure_drivers_ready()
    except Exception as exc:
        # Un fallo actualizando drivers no puede impedir que la app abra ni que corra el
        # scheduler: si el driver que ya estaba sirve, la ejecucion sigue funcionando igual.
        try:
            from osocio.utils.popup_logger import log_runtime
            log_runtime(f"No se pudo verificar los drivers al iniciar: {exc}", level="ERROR")
        except Exception:
            print(f"[ERROR] No se pudo verificar los drivers al iniciar: {exc}")


if __name__ == "__main__":
    _ensure_runtime_dirs()
    args = _parse_args()
    # Marcar la corrida como desatendida ANTES de cualquier cosa que pueda avisar por popup:
    # con --autonomous no hay nadie que pueda cerrar un modal y la corrida quedaría colgada.
    if args.autonomous:
        try:
            from osocio.utils.popup_logger import set_unattended
            set_unattended(True)
        except Exception:
            pass
    bs_type = args.bs_type or args.lt_type
    # BrowserStack corre en la nube: no usa los drivers locales, no tiene sentido chequearlos.
    if not bs_type:
        _ensure_drivers(show_ui=not (args.autonomous or args.country_name))
    if args.autonomous:
        _run_autonomous(once=args.once, schedule_slot=args.schedule_slot)
    elif bs_type:
        if not args.lt_pais:
            print("Error: --run-browserstack requiere también --pais <nombre_país>")
            sys.exit(1)
        _run_browserstack(bs_type, args.lt_pais, build_name=args.lt_build_name,
                          variante=args.excel_suffix, programada=args.scheduled)
    elif args.country_name:
        _run_country(
            args.country_name,
            args.environment,
            headless=False,
            enviar_email=not args.no_email,
            is_scheduled=args.scheduled,
            excel_suffix=args.excel_suffix,
        )
    else:
        iniciar_interfaz(
            autostart_leads=args.autostart_leads,
            scheduled_slot=args.schedule_slot,
        )
    #python "E:\Ariel\Scripts\Form GDCP\Form_Automation_Project\run.py"
    
    # venv   cd "E:\Ariel\Scripts\Form GDCP\Form_Automation_Project"
    # # .\venv\Scripts\activate
    