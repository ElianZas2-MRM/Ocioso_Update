"""
autonomous_runner.py — Ejecutor programado en background (sin interfaz gráfica).
Revisa cada 60 segundos si hay tests programados y los lanza automáticamente.
Usa un mutex de Windows para evitar que se corran dos instancias al mismo tiempo.
"""
import glob
import os
import subprocess
import sys
import time
import atexit
import ctypes
import threading
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime

from osocio.interface.helpers_interface import (
    enviar_email_resultados_consolidados,
    esperar_envios_pendientes,
)
from osocio.core.variantes import basenames_de_corrida, es_t3, etiqueta_de_corrida
from osocio.utils.scheduling import cargar_programacion


# La raiz se resuelve en osocio/paths.py y en ningun otro lado.
from osocio.paths import (  # noqa: E402
    BASE_DIR as PROJECT_ROOT,
    JSON_DIR,
    results_dir_para,
)
LOG_FILE = os.path.join(JSON_DIR, "ejecutor_autonomo.log")
AUTONOMOUS_MUTEX_NAME = "Global\\OsocioFormAutomationAutonomous"
ERROR_ALREADY_EXISTS = 183
DETACHED_PROCESS = 0x00000008
CREATE_NEW_PROCESS_GROUP = 0x00000200

_mutex_handle = None


def _safe_console_print(message):
    """Imprime sin fallar cuando la consola no soporta algunos caracteres."""
    stream = sys.stdout
    encoding = getattr(stream, "encoding", None) or "utf-8"

    try:
        print(message)
        return
    except UnicodeEncodeError:
        pass

    safe_message = message.encode(encoding, errors="replace").decode(encoding, errors="replace")
    stream.write(safe_message + "\n")


def _close_mutex_handle():
    global _mutex_handle
    if _mutex_handle and os.name == "nt":
        ctypes.windll.kernel32.CloseHandle(_mutex_handle)
    _mutex_handle = None


def acquire_autonomous_lock():
    """Adquiere un lock global para evitar múltiples ejecutores autónomos."""
    global _mutex_handle

    if os.name != "nt":
        return True

    if _mutex_handle:
        return True

    handle = ctypes.windll.kernel32.CreateMutexW(None, False, AUTONOMOUS_MUTEX_NAME)
    if not handle:
        return True

    if ctypes.windll.kernel32.GetLastError() == ERROR_ALREADY_EXISTS:
        ctypes.windll.kernel32.CloseHandle(handle)
        return False

    _mutex_handle = handle
    atexit.register(_close_mutex_handle)
    return True


def is_autonomous_running():
    """Devuelve True si ya existe un ejecutor autónomo activo."""
    if os.name != "nt":
        return False

    handle = ctypes.windll.kernel32.OpenMutexW(0x00100000, False, AUTONOMOUS_MUTEX_NAME)
    if not handle:
        return False

    ctypes.windll.kernel32.CloseHandle(handle)
    return True


def build_autonomous_command():
    """Construye el comando para lanzar el ejecutor autónomo."""
    if getattr(sys, 'frozen', False):
        return [sys.executable, "--autonomous"]
    return [sys.executable, os.path.join(PROJECT_ROOT, "run.py"), "--autonomous"]


def _build_subprocess_env():
    """Aísla relanzamientos del .exe empaquetado para que no reutilicen el _MEI del padre."""
    env = os.environ.copy()
    if getattr(sys, 'frozen', False):
        env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
    # Los runners imprimen emojis. Con capture_output el hijo escribe a un pipe con
    # el encoding local (cp1252 en Windows) y muere con UnicodeEncodeError antes de
    # enviar el lead. Forzar UTF-8 evita ese fallo en toda la ruta headless.
    env["PYTHONIOENCODING"] = "utf-8"
    return env


def start_autonomous_background():
    """Lanza el ejecutor autónomo en segundo plano si no hay uno activo."""
    if is_autonomous_running():
        return False

    popen_kwargs = {
        "cwd": PROJECT_ROOT,
        "stdin": subprocess.DEVNULL,
        "stdout": subprocess.DEVNULL,
        "stderr": subprocess.DEVNULL,
        "close_fds": True,
        "env": _build_subprocess_env(),
    }

    if os.name == "nt":
        popen_kwargs["creationflags"] = DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP
    else:
        popen_kwargs["start_new_session"] = True

    subprocess.Popen(build_autonomous_command(), **popen_kwargs)
    return True


def log_mensaje(mensaje):
    """Registra un mensaje en archivo de log y en consola."""
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    msg_completo = f"[{timestamp}] {mensaje}"
    _safe_console_print(msg_completo)
    try:
        os.makedirs(JSON_DIR, exist_ok=True)
        with open(LOG_FILE, "a", encoding="utf-8") as file_handle:
            file_handle.write(msg_completo + "\n")
    except Exception:
        pass


def _basenames_resultados(pais, navegador, sufijo=""):
    """Prefijos reales de los archivos de una corrida PROGRAMADA.

    base_form_filler usa el prefijo "Automatizacion_" (no "resultados_") cuando
    is_scheduled=True, y agrega el dispositivo: Automatizacion_<Pais>_<Dev><N>.xlsx.
    Buscar con el prefijo equivocado hacía que el ejecutor nunca detectara los
    resultados y, por lo tanto, nunca enviara el email consolidado.
    """
    return basenames_de_corrida(pais, navegador, programada=True, sufijo=sufijo)


def obtener_numero_mayor_existente(pais, tipo="excel", basename=None, es_t3=False):
    """Obtiene el número de corrida más alto ya existente para ese prefijo.

    `es_t3` elige en qué carpeta mirar: T1 y T3 guardan sus resultados por separado, así
    que contar en la carpeta equivocada daría un número de corrida que no corresponde.
    """
    try:
        base = basename or (f"resultados_{pais}" if tipo == "excel" else f"screenshots_{pais}")
        carpeta = results_dir_para(es_t3)
        pattern = os.path.join(carpeta, f"{base}*.xlsx" if tipo == "excel" else f"{base}*/")

        matches = glob.glob(pattern)
        max_num = 0
        for match in matches:
            try:
                if tipo == "excel":
                    sufijo = os.path.basename(match).replace(base, "").replace(".xlsx", "")
                else:
                    sufijo = os.path.basename(match.rstrip("/\\")).replace(base, "")
                if sufijo.isdigit():
                    max_num = max(max_num, int(sufijo))
            except Exception:
                pass
        return max_num
    except Exception as exc:
        log_mensaje(f"Error obteniendo número máximo para {pais} ({tipo}): {exc}")
        return 0


def _build_country_command(pais_nombre, env_param, excel_suffix=""):
    extra = ["--excel-suffix", excel_suffix] if excel_suffix else []
    if getattr(sys, 'frozen', False):
        return [
            sys.executable, "--run-country", pais_nombre, "--environment", env_param,
            "--scheduled", "--no-email",
        ] + extra
    return [sys.executable, os.path.join(PROJECT_ROOT, "run.py"), "--run-country", pais_nombre,
            "--environment", env_param, "--scheduled", "--no-email"] + extra


def _etiqueta_t3(pais):
    """Nombre con el que aparece el formulario T3 de ese mercado en el email.

    Antes el T3 de Brasil se llamaba "CADILLAC BR". Cadillac dejo de ser el T3 de
    Brasil: es una variante propia (_CDC) y es T1. Ver core/variantes.py.
    """
    from osocio.core.variantes import T3
    return etiqueta_de_corrida(pais, T3)


def _t3_excel_existe(pais_nombre, navegador):
    """True si el mercado tiene Excel de formulario T3 2.0 (AEM) para ese browser."""
    dev = {"chrome": "Chrome", "firefox": "Firefox", "edge": "Edge"}.get(navegador, "Chrome")
    return os.path.isfile(os.path.join(
        PROJECT_ROOT, "data", f"Lead_information_Formulario_{pais_nombre}_{dev}_T3.xlsx"))


# Navegadores de la nube en una programación: los de BrowserStack y, por compatibilidad,
# los que se guardaban cuando existía LambdaTest (van a su equivalente).
_PROGRAMADO_LT_A_BS = {"lambdatest_mac": "mac", "lambdatest_android": "android"}


def _dispositivo_bs(navegador):
    from osocio.providers.browserstack.dispositivos import por_cualquier_nombre
    return por_cualquier_nombre(_PROGRAMADO_LT_A_BS.get(navegador, navegador))


def _build_browserstack_command(plataforma, pais_nombre, build_name=""):
    from osocio.providers.browserstack.runner import nombre_build
    args = ["--run-browserstack", plataforma, "--pais", pais_nombre, "--scheduled",
            "--build-name", build_name or nombre_build(pais_nombre, plataforma, programada=True)]
    if getattr(sys, 'frozen', False):
        return [sys.executable, *args]
    return [sys.executable, os.path.join(PROJECT_ROOT, "run.py"), *args]


def _timeout_browserstack(pais_nombre, plataforma):
    """En la nube cada lead tarda varios minutos: el timeout sale de las filas del Excel."""
    from osocio.providers.browserstack.runner import excel_por_defecto
    filas = 1
    try:
        from openpyxl import load_workbook
        wb = load_workbook(excel_por_defecto(pais_nombre, plataforma), read_only=True)
        filas = max(1, (wb.active.max_row or 2) - 1)
        wb.close()
    except Exception:
        pass
    return 600 + 900 * filas


def ejecutar_tests(programacion):
    """Ejecuta los tests según la programación y recopila resultados."""
    try:
        log_mensaje(" INICIANDO EJECUCIÓN PROGRAMADA AUTÓNOMA")
        log_mensaje(f" Países: {programacion['paises']}")
        log_mensaje(f" Navegadores: {programacion['navegadores']}")
        log_mensaje(f" Viewports: {programacion['viewports']}")

        resultados_ejecucion = []
        total_ejecutados = 0
        total_scripts = 0

        _corre_t3 = bool(programacion.get("t3_also"))

        for pais_nombre in programacion["paises"]:
            for navegador in programacion["navegadores"]:
                if _dispositivo_bs(navegador) is not None:
                    total_scripts += 1  # BrowserStack: una ejecución por país (sin loop de viewports)
                else:
                    for _ in programacion["viewports"]:
                        total_scripts += 1
                        if _corre_t3 and _t3_excel_existe(pais_nombre, navegador):
                            total_scripts += 1

        viewport_nombres = {
            "fullscreen": "desktop",
            "600x738": "mobile",
        }

        modo_mercados = programacion.get("modo_mercados", "consecutivo")
        _lock = threading.Lock()
        # BrowserStack: un build por mercado (con la hora de esta corrida) y tope de sesiones.
        from datetime import datetime as _dt
        from osocio.providers.browserstack.dispositivos import max_paralelo
        _inicio_corrida = _dt.now()
        _bs_sem = threading.Semaphore(max_paralelo())

        def _run_bs(pais_nombre, navegador, build_name=""):
            # ── BrowserStack: no usa viewports. Una ejecución por país ───────────
            with _bs_sem:  # tope de sesiones simultáneas en la nube (compartidas por el equipo)
                _run_bs_sin_tope(pais_nombre, navegador, build_name)

        def _run_bs_sin_tope(pais_nombre, navegador, build_name):
            nonlocal total_ejecutados
            disp = _dispositivo_bs(navegador)
            with _lock:
                total_ejecutados += 1
                _idx = total_ejecutados
            etiqueta = f"BrowserStack {disp.etiqueta[:-3]} - {pais_nombre}"
            log_mensaje(f" Ejecutando {_idx}/{total_scripts}: {etiqueta}")

            # Mismo motor que los navegadores: los resultados caen en t1/ con el nombre
            # Automatizacion_<Pais>_BS_<Disp><N>.xlsx (variantes.basenames_de_corrida).
            from osocio.paths import results_dir_para
            resultados_dir = results_dir_para(False)
            prefijo = _basenames_resultados(pais_nombre, disp.navegador)[0]
            archivos_antes = set(os.listdir(resultados_dir)) if os.path.isdir(resultados_dir) else set()

            try:
                result = subprocess.run(
                    _build_browserstack_command(disp.plataforma, pais_nombre, build_name),
                    check=False, capture_output=True, text=True, encoding="utf-8", errors="replace",
                    timeout=_timeout_browserstack(pais_nombre, disp.plataforma),
                    cwd=PROJECT_ROOT, env=_build_subprocess_env(),
                )
                if result.returncode == 0:
                    log_mensaje(f" Completado: {etiqueta}")
                else:
                    log_mensaje(f" Con errores: {etiqueta}")
                    if result.stderr:
                        log_mensaje(f"   Error: {result.stderr.strip()}")

                if os.path.isdir(resultados_dir):
                    nuevos = [f for f in set(os.listdir(resultados_dir)) - archivos_antes
                              if f.startswith(prefijo) and f.endswith(".xlsx")]
                    if nuevos:
                        excel_file = os.path.join(resultados_dir, sorted(nuevos)[-1])
                        resultado = {
                            "pais": pais_nombre, "navegador": disp.navegador, "viewport": disp.plataforma,
                            "estado": "completado" if result.returncode == 0 else "con_errores",
                            "excel_path": excel_file, "screenshots_dir": None,
                        }
                        with _lock:
                            resultados_ejecucion.append(resultado)
                        log_mensaje(f"    ✅ Resultado BrowserStack registrado: {os.path.basename(excel_file)}")
            except subprocess.TimeoutExpired:
                log_mensaje(f"⏰ Timeout: {etiqueta}")
            except Exception as exc:
                log_mensaje(f" Error en {etiqueta}: {exc}")
            time.sleep(2)

        def _run_browser_pais(pais_nombre):
            # Corre todos los browsers/viewports de UN país, secuencialmente.
            # La detección de Excel es por país (glob resultados_{pais}*), por lo
            # que distintos países pueden correr en paralelo sin colisionar.

            def _run_uno(navegador, viewport, excel_suffix=""):
                nonlocal total_ejecutados
                with _lock:
                    total_ejecutados += 1
                    _idx = total_ejecutados
                env_param = f"{navegador}_{'desktop' if viewport == 'fullscreen' else 'mobile'}"
                runner_name = f"Formulario_{pais_nombre}_Main{excel_suffix}"
                log_mensaje(f" Ejecutando {_idx}/{total_scripts}: {runner_name} ({env_param})")

                base_excel, base_ss = _basenames_resultados(pais_nombre, navegador, excel_suffix)
                _es_t3 = es_t3(excel_suffix)
                num_anterior_excel = obtener_numero_mayor_existente(pais_nombre, "excel", base_excel, es_t3=_es_t3)
                num_anterior_screenshots = obtener_numero_mayor_existente(pais_nombre, "screenshots", base_ss, es_t3=_es_t3)
                log_mensaje(f"    Números previos - Excel: {num_anterior_excel}, Screenshots: {num_anterior_screenshots}")

                try:
                    result = subprocess.run(
                        _build_country_command(pais_nombre, env_param, excel_suffix),
                        check=False, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=300,
                        cwd=PROJECT_ROOT, env=_build_subprocess_env(),
                    )
                    if result.returncode == 0:
                        log_mensaje(f" Completado: {runner_name}")
                    else:
                        log_mensaje(f" Script con errores: {runner_name}")
                        if result.stderr:
                            log_mensaje(f"   Error: {result.stderr.strip()}")

                    num_nuevo_excel = obtener_numero_mayor_existente(pais_nombre, "excel", base_excel, es_t3=_es_t3)
                    log_mensaje(f"    📊 Números después - Excel: {num_nuevo_excel}")

                    if num_nuevo_excel > num_anterior_excel:
                        _carpeta = results_dir_para(_es_t3)
                        excel_file = os.path.join(_carpeta, f"{base_excel}{num_nuevo_excel}.xlsx")
                        screenshots_dir = os.path.join(_carpeta, f"{base_ss}{num_nuevo_excel}")
                        resultado = {
                            "pais": etiqueta_de_corrida(pais_nombre, excel_suffix),
                            "navegador": navegador,
                            "viewport": viewport_nombres.get(viewport, viewport),
                            "estado": "completado" if result.returncode == 0 else "con_errores",
                            "excel_path": excel_file, "screenshots_dir": screenshots_dir,
                        }
                        with _lock:
                            resultados_ejecucion.append(resultado)
                        log_mensaje(f"    ✅ Resultado registrado: {os.path.basename(excel_file)}")
                    elif result.returncode == 0:
                        log_mensaje(f"    ⚠️ No se detectó nuevo Excel (anterior: {num_anterior_excel}, actual: {num_nuevo_excel})")
                except subprocess.TimeoutExpired:
                    log_mensaje(f"⏰ Timeout: {runner_name}")
                except Exception as exc:
                    log_mensaje(f" Error ejecutando {runner_name}: {exc}")
                time.sleep(2)

            for navegador in programacion["navegadores"]:
                if _dispositivo_bs(navegador) is not None:
                    continue
                for viewport in programacion["viewports"]:
                    _run_uno(navegador, viewport)
                    # "Correr también T3": segunda pasada con el Excel …_T3.xlsx del mercado.
                    if _corre_t3 and _t3_excel_existe(pais_nombre, navegador):
                        _run_uno(navegador, viewport, "_T3")

        def _run_mercado_completo(pais_nombre):
            """Corre BrowserStack + browsers locales para un país.
            Si modo paralelo, todos los dispositivos corren a la vez
            (la nube y local no compiten — máquinas distintas).
            Los de BrowserStack van todos al build del día."""
            from osocio.providers.browserstack.runner import nombre_build_del_dia
            build = nombre_build_del_dia(True, _inicio_corrida)
            _threads = []
            for navegador in programacion["navegadores"]:
                if _dispositivo_bs(navegador) is not None:
                    _threads.append(threading.Thread(
                        target=_run_bs, args=(pais_nombre, navegador, build), daemon=True))
            _has_local = any(_dispositivo_bs(n) is None for n in programacion["navegadores"])
            if _has_local:
                _threads.append(threading.Thread(
                    target=_run_browser_pais, args=(pais_nombre,), daemon=True))

            if modo_mercados == "paralelo" and len(_threads) > 1:
                for t in _threads:
                    t.start()
                for t in _threads:
                    t.join()
            else:
                # Secuencial: la nube primero, después locales
                for navegador in programacion["navegadores"]:
                    if _dispositivo_bs(navegador) is not None:
                        _run_bs(pais_nombre, navegador, build)
                _run_browser_pais(pais_nombre)

        # Ejecución por mercado (país): consecutivo o paralelo según configuración.
        if modo_mercados == "paralelo" and len(programacion["paises"]) > 1:
            log_mensaje(" ▶ Modo PARALELO: ejecutando mercados (países) en simultáneo")
            with ThreadPoolExecutor(max_workers=min(len(programacion["paises"]), 9)) as _ex:
                _futs = [_ex.submit(_run_mercado_completo, p) for p in programacion["paises"]]
                for _f in _futs:
                    try:
                        _f.result()
                    except Exception as _e:
                        log_mensaje(f" Error en mercado paralelo: {_e}")
        else:
            for pais_nombre in programacion["paises"]:
                _run_mercado_completo(pais_nombre)

        log_mensaje(f" EJECUCIÓN AUTÓNOMA COMPLETADA: {total_ejecutados}/{total_scripts} scripts")
        log_mensaje(f" Resultados recopilados: {len(resultados_ejecucion)} ejecuciones")
        for index, resultado in enumerate(resultados_ejecucion, 1):
            log_mensaje(f"   [{index}] {resultado['pais']} - {resultado['excel_path']}")
        return resultados_ejecucion

    except Exception as exc:
        log_mensaje(f" ERROR CRÍTICO en ejecución autónoma: {exc}")
        return []


def ejecutar_masivo_autonomo(programacion):
    """Ejecuta la revisión masiva de forms de forma autónoma."""
    try:
        from osocio.core.massive_check_runner import run_massive_check
        log_mensaje(" INICIANDO REVISIÓN MASIVA AUTÓNOMA")
        excel_path = programacion.get("var_excel_masivo") or os.path.join(PROJECT_ROOT, "data", "GM Forms - 2026.xlsx")
        custom_cols = {
            "segmento": programacion.get("var_col_segmento", "SEGMENTO"),
            "estado": programacion.get("var_col_estado", "ESTADO"),
            "url_live": programacion.get("var_col_url_live", "URL LIVE"),
            "url_secure": programacion.get("var_col_url_secure", "URL SECURE"),
        }
        paises = programacion.get("paises", [])
        log_mensaje(f" Mercados a revisar: {paises}")
        log_mensaje(f" Excel: {excel_path}")
        
        success, info = run_massive_check(
            excel_path, custom_cols,
            selected_markets=paises,
            borrar_comentarios=programacion.get("var_borrar_comentarios", False),
            tomar_capturas=programacion.get("var_tomar_capturas", True),
            solo_fails=programacion.get("var_solo_fails", False),
            browser="chrome", headless=False
        )
        msg = info.get("msg", "") if isinstance(info, dict) else str(info)
        log_mensaje(f" Revisión masiva completada ({'OK' if success else 'FAIL'}): {msg}")
        return success
    except Exception as exc:
        log_mensaje(f" Error en revisión masiva autónoma: {exc}")
        return False


def _cargar_programacion_leads():
    """Programación de Envío de Leads: la que escribe la app (programacion_leads.json).
    Cae al archivo legado programacion_test.json para instalaciones viejas."""
    prog = cargar_programacion("programacion_leads.json")
    if prog and prog.get("tipo") == "semanal":
        return prog
    prog = cargar_programacion("programacion_test.json")
    if prog and prog.get("tipo") == "semanal" and prog.get("modo_tarea", "leads") != "masivo":
        return prog
    return None


def run_once(schedule_slot=None):
    """Ejecuta la programación guardada UNA sola vez y termina.

    Pensado para el Programador de tareas de Windows: el disparo horario lo pone
    Windows, así que acá no hay loop de espera. Comparte el reclamo del horario
    con el monitor de la app para que no se ejecuten dos corridas del mismo slot.
    Devuelve 0 si ejecutó algo, 1 si no había nada que hacer.
    """
    if not acquire_autonomous_lock():
        log_mensaje("⚠️ Ya hay una ejecución autónoma en curso. Se cancela este disparo.")
        return 1

    programacion = _cargar_programacion_leads()
    if not programacion:
        log_mensaje("⚠️ No hay programación de leads guardada (json/programacion_leads.json). Nada que ejecutar.")
        return 1
    if not programacion.get("paises"):
        log_mensaje("⚠️ La programación no tiene mercados seleccionados. Nada que ejecutar.")
        return 1

    from osocio.utils.scheduling import reclamar_slot_actual
    slot = reclamar_slot_actual(programacion, "leads", schedule_slot)
    if slot and not slot[0]:
        log_mensaje(
            f"⚠️ El horario {slot[1]} ya fue reclamado por otro scheduler. "
            "Se cancela esta ejecución duplicada."
        )
        return 1

    log_mensaje("▶ Disparo del Programador de Windows — ejecución única de Envío de Leads")
    resultados = ejecutar_tests(programacion)

    if resultados:
        log_mensaje(f" ✅ {len(resultados)} ejecuciones completadas")
        log_mensaje(" 📧 INICIANDO ENVÍO DE EMAIL CONSOLIDADO...")
        try:
            if enviar_email_resultados_consolidados(resultados):
                # OJO: la función de arriba devuelve True al ENCOLAR el mail, no al
                # entregarlo. Como el worker de Outlook es daemon, si el proceso termina
                # acá el mail se pierde. Hay que esperar a que la cola se vacíe.
                if esperar_envios_pendientes(180):
                    log_mensaje(" ✅ Email entregado a Outlook")
                else:
                    log_mensaje(" ⚠️ Timeout esperando que Outlook envíe el email consolidado")
            else:
                log_mensaje(" ⚠️ Proceso de email devolvió False")
        except Exception as exc:
            import traceback
            log_mensaje(f" ❌ Excepción al enviar email: {exc}")
            log_mensaje(traceback.format_exc())
    else:
        log_mensaje(" ⚠️ La ejecución no produjo resultados.")

    log_mensaje(" Ejecución única finalizada.")
    return 0


def main():
    """Función principal del ejecutor autónomo."""
    if not acquire_autonomous_lock():
        log_mensaje("⚠️ Ya existe un ejecutor autónomo en ejecución. Se cancela este inicio duplicado.")
        return

    _safe_console_print("=" * 60)
    _safe_console_print(" EJECUTOR AUTÓNOMO GDCP - INICIADO")
    _safe_console_print("=" * 60)
    _safe_console_print(f" Ubicación: {JSON_DIR}")
    _safe_console_print(" Monitoreando: programacion_test.json")
    _safe_console_print("⏰ Verificando cada minuto tests programados")
    _safe_console_print(" Mantén esta ventana abierta para ejecuciones automáticas")
    _safe_console_print("⏹  Presiona Ctrl+C para salir")
    _safe_console_print("=" * 60)

    DIAS_ES = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]
    last_triggered = {}  # {(dia, hora): date} — evita doble disparo en el mismo slot

    try:
        while True:
            programacion = cargar_programacion()

            if programacion and programacion.get("tipo") == "semanal":
                ahora      = datetime.now()
                dia_actual  = DIAS_ES[ahora.weekday()]
                slot_min    = (ahora.minute // 15) * 15
                hora_actual = f"{ahora.hour:02d}:{slot_min:02d}"
                horarios_hoy = programacion.get("horarios", {}).get(dia_actual, [])

                if hora_actual in horarios_hoy:
                    key = (dia_actual, hora_actual)
                    if last_triggered.get(key) != ahora.date():
                        last_triggered[key] = ahora.date()
                        log_mensaje(f" ¡SLOT DETECTADO! {dia_actual} {hora_actual} — ejecutando...")
                        modo_t = programacion.get("modo_tarea", "leads")
                        if modo_t == "masivo":
                            log_mensaje(" ▶ Ejecutando Revisión Masiva programada...")
                            ejecutar_masivo_autonomo(programacion)
                        else:
                            resultados = ejecutar_tests(programacion)

                            log_mensaje(f"\n📊 RESULTADOS RECOPILADOS: {len(resultados)} ejecuciones")
                            for index, resultado in enumerate(resultados, 1):
                                log_mensaje(
                                    f"   [{index}] {resultado['pais']} ({resultado['navegador']}/{resultado['viewport']}) - {resultado['estado']}"
                                )

                            if resultados:
                                log_mensaje(f" ✅ {len(resultados)} ejecuciones completadas")
                                log_mensaje(" 📧 INICIANDO ENVÍO DE EMAIL CONSOLIDADO...")
                                try:
                                    envio_exitoso = enviar_email_resultados_consolidados(resultados)
                                    if envio_exitoso:
                                        # Esperar la entrega real en vez de dormir 10s a ciegas.
                                        if esperar_envios_pendientes(180):
                                            log_mensaje(" ✅ Email entregado a Outlook")
                                        else:
                                            log_mensaje(" ⚠️ Timeout esperando el envío del email")
                                    else:
                                        log_mensaje(" ⚠️ Proceso de email devolvió False")
                                except Exception as exc:
                                    import traceback
                                    log_mensaje(f" ❌ Excepción al enviar email: {exc}")
                                    log_mensaje(traceback.format_exc())
                        log_mensaje(" Slot completado. Próxima ejecución: semana siguiente.")

            time.sleep(60)

    except KeyboardInterrupt:
        log_mensaje(" Ejecutor autónomo finalizado por el usuario")
    except Exception as exc:
        log_mensaje(f" Error inesperado: {exc}")


if __name__ == "__main__":
    main()