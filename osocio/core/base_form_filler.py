"""
base_form_filler.py — Motor central de llenado de formularios (todos los países).
Maneja navegación multi-paso, dropdowns con dependencias, campos de texto, checkboxes,
generación de documentos brasileños, captura de screenshots y escritura de resultados a Excel.
"""
import os
import sys
import time
import re
import shutil
import unicodedata
import random
import threading
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import StaleElementReferenceException, TimeoutException
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font

# Parchear print global para evitar caídas por UnicodeEncodeError en consolas Windows (CP1252)
import builtins
_original_print = builtins.print
def _safe_global_print(*args, **kwargs):
    try:
        _original_print(*args, **kwargs)
    except UnicodeEncodeError:
        try:
            encoding = sys.stdout.encoding or "utf-8"
            safe_args = []
            for arg in args:
                s = str(arg)
                safe_args.append(s.encode(encoding, errors="replace").decode(encoding))
            _original_print(*safe_args, **kwargs)
        except Exception:
            pass
    except Exception:
        pass
builtins.print = _safe_global_print

# Importar directamente
from osocio.core.browser_manager import BrowserManager
from osocio.core.form_filler.casillas import CasillasYRadiosMixin
from osocio.core.form_filler.desplegables import DesplegablesMixin
from osocio.core.form_filler.ids_dinamicos import IdsDinamicosMixin
from osocio.core.form_filler.por_mercado import ReglasPorMercadoMixin
from osocio.core.form_filler.aem import FormulariosAEMMixin
from osocio.core.form_filler.gm_wrapped import GMWrappedMixin
from osocio.core.form_filler.navegacion import NavegacionDOMMixin
from osocio.core.screenshot_manager import ScreenshotManager, ScreenshotManagerNulo
from osocio.core.browser.browser_actions import BrowserActions

from osocio.utils.field_id_aliases import VISID_ID_ALIASES
from osocio.core.variantes import basenames_de_corrida, es_t3
from osocio.utils.omitir_campo import pide_omitir

try:
    from osocio.utils.popup_logger import popup_log, log_runtime
except Exception:
    def popup_log(title, message, level="ERROR"):
        print(f"[{level}] {title}: {message}")

    def log_runtime(message, level="INFO"):
        print(f"[{level}] {message}")

try:
    from osocio.utils.fixed_field_mapping_store import load_effective_country_form_config
except Exception:
    def load_effective_country_form_config(country_name, fallback_config=None):
        fallback_country_fields = dict((fallback_config or {}).get('country_fields', {}) or {})
        return {
            'pais': str(country_name or '').strip(),
            'excel_file': str((fallback_config or {}).get('excel_file') or '').strip(),
            'data_start_index': int((fallback_config or {}).get('data_start_index', 2)),
            'field_mapping': list((fallback_config or {}).get('field_mapping') or []),
            'country_fields': fallback_country_fields,
        }

# Callback global para input manual — se setea desde la UI antes de ejecutar
_global_manual_input_callback = None


def set_global_manual_input_callback(callback):
    global _global_manual_input_callback
    _global_manual_input_callback = callback


class DetenidoPorUsuario(Exception):
    """El usuario apretó Detener (o cerró la corrida): no se toca Enviar."""


MENSAJE_DETENIDO = "Detenido por el usuario: el lead NO se envió"


class BaseFormFiller(GMWrappedMixin, FormulariosAEMMixin, ReglasPorMercadoMixin, IdsDinamicosMixin, DesplegablesMixin, CasillasYRadiosMixin, NavegacionDOMMixin):
    """Clase base unificada para todos los formularios de países"""

    # Default de clase a proposito: hay codigo que lee esto antes de que empiece una
    # fila (y tests que arman el motor sin __init__). Vacio y de solo lectura = nadie
    # pidio omitir nada, que es la respuesta correcta en ese momento. La lista de
    # verdad la crea __init__ y la resetea begin_row_tracking en cada fila.
    _campos_omitidos = ()

    _EVENT_ID_PATTERNS = (
        "ocurrió un inconveniente al realizar el envío del formulario",
        "ocorreu um problema ao enviar o formulário neste momento",
        "ocorreu um problema ao enviar o formulario neste momento",
        "lo sentimos, ocurrió",
        "lo siento, ocurrió",
        # Cartel nuevo de Brasil (gm_forms): "A bola bateu na trave, mas seguimos na
        # estrada. Não conseguimos concluir seu envio neste momento..."
        "não conseguimos concluir seu envio",
        "nao conseguimos concluir seu envio",
    )
    _BRAZIL_RAQ_SEND_ERROR_PATTERNS = (
        "não conseguimos concluir seu envio",
        "nao conseguimos concluir seu envio",
    )
    _BRAZIL_RAQ_SEND_ERROR_COPY = (
        "A bola bateu na trave, mas seguimos na estrada. "
        "Não conseguimos concluir seu envio neste momento. "
        "Tente novamente em alguns instantes."
    )
    _BRAZIL_RAQ_KNOWN_ISSUE_RESULT = (
        "Envío fallido por un issue aleatorio conocido en Brasil (RAQ). "
        "El formulario mostró el mensaje de error indicado. No se confirmó el envío "
        "tras 3 intentos (1 inicial y 2 reintentos). Probá desde otro navegador o en "
        "una ventana de incógnito; si el problema persiste, reportá el issue."
    )

    # Marcadores de URL de los formularios GM hechos por DEV (NO los AEM): el iframe del
    # formulario SIEMPRE tiene un src que contiene uno de estos fragmentos. Cuando una landing
    # tiene varios iframes hay que priorizar SIEMPRE el que matchee estos marcadores, y recién
    # como último recurso caer a cualquier iframe visible.
    # "gm_front" cubre tambien "gm_frontend" (los forms nuevos
    # .../gm_frontend/chevrolet/t3/<pais>/form/<slug>), porque el match es por substring.
    GM_FORM_URL_MARKERS = ("gm_forms", "gm_formns", "gm_front", "gm_admin")

    @staticmethod
    def _iframe_src_of(iframe):
        """src del iframe, tolerante a stale/errores (devuelve "")."""
        try:
            return (iframe.get_attribute("src") or "")
        except Exception:
            return ""

    @staticmethod
    def _diferencia_url_form(encontrada, esperada):
        """(¿es el mismo form?, [diferencias]) entre la URL del iframe y la del Excel.

        Mismo form = misma dirección sin importar mayúsculas, tildes, codificación (%20),
        la "/" final ni los parámetros (?model=...). Si no son idénticas, las diferencias
        dicen en qué difieren: el lead cuenta como OK, pero la fila queda ámbar para que
        se corrija la URL esperada.
        """
        import unicodedata
        from urllib.parse import unquote
        a, b = (encontrada or "").strip(), (esperada or "").strip()
        if not a or not b:
            return False, []
        if a == b:
            return True, []
        # Form AEM embebido: se encontró la ruta interna del componente, no una URL.
        from osocio.core.form_filler.aem import rutas_aem_coinciden
        if rutas_aem_coinciden(a, b):
            return True, []

        def partes(u):
            base, _, query = u.split("#")[0].partition("?")
            return base, query

        def sin_tildes(u):
            u = unicodedata.normalize("NFKD", u)
            return "".join(c for c in u if not unicodedata.combining(c))

        (ba, qa), (bb, qb) = partes(a), partes(b)
        difs = []
        if ba.endswith("/") != bb.endswith("/"):
            difs.append("barra final")
        ba, bb = ba.rstrip("/"), bb.rstrip("/")
        if (ba, qa) != (bb, qb) and (unquote(ba), unquote(qa)) == (unquote(bb), unquote(qb)):
            difs.append("codificación (%20…)")
        ba, bb, qa, qb = unquote(ba), unquote(bb), unquote(qa), unquote(qb)
        if ba != bb and ba.lower() == bb.lower():
            difs.append("mayúsculas")
        elif ba.lower() != bb.lower() and sin_tildes(ba.lower()) == sin_tildes(bb.lower()):
            difs.append("tildes")
        mismo = sin_tildes(ba.lower()) == sin_tildes(bb.lower())
        # Parámetros: sólo cuentan los que pide el Excel. Los que agrega la landing por su
        # cuenta (utm_, gclid... que el iframe hereda) no son un error de la URL esperada.
        from urllib.parse import parse_qsl
        pedidos = dict(parse_qsl(qb, keep_blank_values=True))
        tiene = dict(parse_qsl(qa, keep_blank_values=True))
        if any(tiene.get(k) != v for k, v in pedidos.items()):
            iguales_sin_mayus = all(
                any(k2.lower() == k.lower() and v2.lower() == v.lower() for k2, v2 in tiene.items())
                for k, v in pedidos.items())
            difs.append("mayúsculas en los parámetros" if iguales_sin_mayus else "parámetros (?…)")
        return mismo, difs

    @classmethod
    def _mismas_urls_de_form(cls, encontrada, esperada):
        """¿Es el mismo form? (criterio de la columna "Form coincide")."""
        return cls._diferencia_url_form(encontrada, esperada)[0]

    def _is_gm_form_src(self, src):
        """¿El src es un form GM? Se mira solo el host y el path: los pixels de publicidad
        (ej. Floodlight de doubleclick) llevan la URL del form como parámetro
        (ref=…gm_forms…) y se tomaban por el form."""
        from urllib.parse import urlparse
        try:
            u = urlparse((src or "").strip())
            s = (u.netloc + u.path).lower()
        except Exception:
            s = (src or "").lower()
        return any(m in s for m in self.GM_FORM_URL_MARKERS)

    # src y "se ve" de todos los iframes en UN viaje al navegador. Uno por uno eran dos
    # comandos por iframe, y en BrowserStack is_displayed() (un script pesado) tarda ~4 s
    # en Safari: con los iframes de una landing (form, ads, trackers) eran ~20 s por lead.
    _JS_SRC_Y_VISIBILIDAD = """
        return arguments[0].map(function (f) {
            try {
                var r = f.getBoundingClientRect(), s = window.getComputedStyle(f);
                var ve = r.width > 0 && r.height > 0 && f.getClientRects().length > 0
                         && s.visibility !== 'hidden' && s.display !== 'none'
                         && parseFloat(s.opacity || '1') > 0;
                return [f.src || f.getAttribute('src') || '', ve];
            } catch (e) { return ['', false]; }
        });"""

    def _src_y_visibilidad_de_iframes(self, iframes):
        """[(src, visible)] de cada iframe, en un solo execute_script (con respaldo uno
        por uno si el script falla)."""
        if not iframes:
            return []
        try:
            datos = self.driver.execute_script(self._JS_SRC_Y_VISIBILIDAD, iframes)
            if isinstance(datos, list) and len(datos) == len(iframes):
                return [(str(d[0] or ""), bool(d[1])) for d in datos]
        except Exception:
            pass
        out = []
        for f in iframes:
            try:
                disp = f.is_displayed()
            except Exception:
                disp = False
            out.append((self._iframe_src_of(f), disp))
        return out

    def _esperar_iframe_esperado(self, expected_url, segundos=4.0):
        """Unos segundos más buscando el iframe cuyo src es el form esperado (o None)."""
        if not expected_url:
            return None
        fin = time.time() + segundos
        while time.time() < fin:
            try:
                self.driver.switch_to.default_content()
                iframes = self.driver.find_elements(By.TAG_NAME, "iframe")
                for f, (src, _vis) in zip(iframes, self._src_y_visibilidad_de_iframes(iframes)):
                    if src and self._diferencia_url_form(src, expected_url)[0]:
                        return f
            except Exception:
                pass
            time.sleep(0.5)
        return None

    @staticmethod
    def clasificar_fila(envio_ok, motivo_envio="", landing_caida=False, form_estado="inserto_ok",
                        campos_con_error=(), link_issue=False, dif_menor=(), url_problema="",
                        cta_eletricos=""):
        """Estado de una fila: ("ok" | "aviso" | "error", errores, avisos).

        - error (rojo): algo de los CAMPOS o del envío en el form correcto (campos sin
          completar, dropdown/opción no encontrada, datos distintos a los pedidos, el form
          rechazó el envío...).
        - aviso (naranja): problemas de URL / form / TYP: landing o form 404, form inserto
          distinto o no inserto, link con error en la TYP, TYP que no se ve, CTA eléctricos,
          URL del form escrita distinta.
        Si el form es otro (o no está), los problemas de campos son consecuencia de eso: van
        como parte del aviso, no como error.
        """
        errores, avisos = [], []
        form_correcto = form_estado == "inserto_ok" and not landing_caida
        if url_problema:
            avisos.append(f"URL con problema: {url_problema}")
        elif landing_caida:
            avisos.append("la landing no cargó")
        if form_estado == "no_inserto":
            avisos.append("form no inserto")
        elif form_estado == "inserto_otro":
            avisos.append("form inserto distinto al esperado")
        if link_issue:
            avisos.append("link con error en la TYP")
        if dif_menor:
            avisos.append("URL del form escrita distinta (" + ", ".join(dif_menor) + ")")
        if str(cta_eletricos or "").upper().startswith("FAIL"):
            avisos.append("CTA eléctricos con error")
        campos = [c for c in campos_con_error if c]
        if not envio_ok:
            if motivo_envio == "detenido por el usuario":
                avisos.append("detenido por el usuario (el lead no se envió)")
            elif motivo_envio == "sin TYP":
                avisos.append("la TYP no se ve")
            elif form_correcto:
                errores.append(motivo_envio or "error al enviar")
        if form_correcto:
            errores.extend(campos)
        elif campos:
            avisos.append("campos: " + "; ".join(campos))
        estado = "error" if errores else ("aviso" if avisos else "ok")
        return estado, errores, avisos

    def _pick_gm_iframe(self, iframes, expected_url=None):
        """
        Elige el iframe correcto entre varios candidatos.
        Prioridad:
          1. iframe GM (src contiene gm_forms/gm_front/gm_admin) que además matchee expected_url.
          2. cualquier iframe GM visible.
          3. cualquier iframe GM (aunque no esté 'displayed' todavía — lazy).
          4. último recurso: primer iframe visible (marca mismatch aguas arriba).
        Devuelve (iframe|None, es_gm: bool).
        """
        exp = (expected_url or "").strip().lower()
        gm_visible, gm_any, first_visible = [], [], None
        iframes = list(iframes or [])
        datos = self._src_y_visibilidad_de_iframes(iframes)
        for f, (src, disp) in zip(iframes, datos):
            if disp and first_visible is None:
                first_visible = f
            if self._is_gm_form_src(src):
                gm_any.append((f, src))
                if disp:
                    gm_visible.append((f, src))
        # 1. GM que matchea expected
        if exp:
            for bucket in (gm_visible, gm_any):
                for f, src in bucket:
                    if exp in src.lower():
                        return f, True
        # 2/3. cualquier GM (visible primero)
        if gm_visible:
            return gm_visible[0][0], True
        if gm_any:
            return gm_any[0][0], True
        # 4. último recurso
        return first_visible, False

    # Aliases ID para formularios del estándar visid (coexistencia con forms actuales)
    # Si el ID del mapping no se encuentra en el DOM, se prueba el alias visid.
    # La tabla vive en utils/field_id_aliases.py: la comparte la Validación de Campos.
    _VISID_ID_ALIASES: dict = VISID_ID_ALIASES

    # Adobe AEM Adaptive Form (Guide) — términos / checkbox
    _GUIDE_CHECKBOX_CONTAINER_ID = "guideContainer-rootPanel-guidecheckbox___guide-item"
    _GUIDE_CHECKBOX_INPUT_ID_PREFIX = "guideContainer-rootPanel-guidecheckbox___"
    # El id ...___guide-item es el contenedor; el <button type="submit"> usa ...___widget
    _GUIDE_SUBMIT_CONTAINER_ID = "guideContainer-rootPanel-guidebutton___guide-item"
    _GUIDE_SUBMIT_WIDGET_ID_PREFIX = "guideContainer-rootPanel-guidebutton___"

    DATA_COLUMNS = [
        "model", "firstname", "lastname", "document", "phone", "email",
        "region", "city", "dealer", "purchase_date", "doc_type",
        "patent", "mileage", "acquisition_year",
        "advisor_code", "event", "kit", "chassis", "color", "insurance", "comment"
    ]
    
    def __init__(self, config, browser_factory=None):
        """
        Configura el form filler base
        
        Args:
            config (dict): Configuración específica del país
            browser_factory (callable): con que crear el navegador. Por defecto
                BrowserManager.create_browser. Se puede inyectar un doble en los
                tests para ejercitar el motor sin abrir un navegador de verdad.
        """
        self.config = config
        self._browser_factory = browser_factory or BrowserManager.create_browser
        from osocio.paths import BASE_DIR, DATA_DIR, results_dir_para
        self.BASE_DIR = BASE_DIR
        self.DATA_DIR = DATA_DIR
        # T1 y T3 escriben en carpetas distintas: antes caian juntas y por el nombre del
        # archivo no se podia saber de que tipo de formulario era cada corrida.
        #
        # OJO: "es T3" NO es lo mismo que "tiene variante". Cadillac (_CDC) tiene sufijo
        # y es T1. Preguntarlo con bool() mandaba sus resultados a resultados/t3/ sin que
        # nadie se enterara. Ver core/variantes.py.
        self.VARIANTE = config.get('excel_suffix') or ""
        self.ES_T3 = es_t3(self.VARIANTE)
        self.RESULTADOS_DIR = results_dir_para(self.ES_T3)
        
        os.makedirs(self.DATA_DIR, exist_ok=True)
        os.makedirs(self.RESULTADOS_DIR, exist_ok=True)
        
        # Configurar paths específicos del país
        self.EXCEL_PATH = os.path.join(self.DATA_DIR, config['excel_file'])
        # El nombre lo arma core/variantes.py, no este archivo: el ejecutor autonomo
        # tiene que reconstruir exactamente el mismo para encontrar los resultados y
        # adjuntarlos al mail. Estaba escrito en los dos lados y ya se desincronizaron
        # una vez — el mail dejo de salir y nadie supo por que.
        self.RESULTADOS_BASENAME, self.SCREENSHOT_BASENAME = basenames_de_corrida(
            config['pais'],
            config.get('browser', ''),
            programada=bool(config.get('is_scheduled')),
            sufijo=self.VARIANTE,
        )
        
        # Inicializar en setup_directories_and_files
        self.SCREENSHOT_DIR = None
        self.RESULTADOS_PATH = None
        self.RUN_NUMBER = None
        # Resumen por formulario de la última corrida (lo consume la UI para el modal detallado).
        self.run_summary = {
            "ok": 0, "fail": 0, "warn": 0, "total": 0,
            "ok_rows": [], "fail_rows": [], "warn_rows": [],
        }
        # Lo setea la ventana de la corrida: con "Detener" (o al cerrarla) se frena ANTES de
        # tocar Enviar y no se sigue con las filas que faltan. Sin esto la sesión en curso
        # terminaba todas sus filas y mandaba los leads igual.
        self.stop_event = None
        # Aviso opcional al empezar y al terminar cada lead: on_lead(evento, **datos), con
        # evento "inicio" o "fin". Lo usa BrowserStack para dejar marcas en el video.
        self.on_lead = None
        self.driver = None
        self.screenshot_manager = None
        
        effective_country_config = load_effective_country_form_config(config.get('pais'), fallback_config=config)

        # Campos específicos del país
        self.country_fields = effective_country_config.get('country_fields', config.get('country_fields', {}))
        self.field_mapping = effective_country_config.get('field_mapping', config.get('field_mapping', []))
        self.data_columns = config.get('data_columns', list(self.DATA_COLUMNS))
        self.data_start_index = effective_country_config.get('data_start_index', config.get('data_start_index', 2))
        self.effective_data_keys = self._build_effective_data_keys()
        # Preferencias SI/NO de checkbox del lead actual (se recarga por fila del Excel)
        self.checkbox_prefs = {}
        # Opciones pedidas para grupos de checkboxes / selects múltiples ("WhatsApp, Llamada")
        self.checkbox_opciones = {}
        # Opción pedida por el Excel para cada grupo de radios (columna = name del radio)
        self.radio_prefs = {}
        # Cargar timeouts desde config_global.json (con defaults si no existe)
        _global_timeouts = {}
        try:
            import json as _json
            _cfg_path = os.path.join(self.BASE_DIR, "json", "config_global.json")
            with open(_cfg_path, "r", encoding="utf-8") as _f:
                _global_timeouts = _json.load(_f).get("timeouts", {})
        except Exception:
            pass

        # Defaults auto-step (pueden sobrescribirse en config)
        if 'auto_step_max_iterations' not in self.config:
            self.config['auto_step_max_iterations'] = 15
        if 'wait_kits_after_model' not in self.config:
            self.config['wait_kits_after_model'] = False
        if 'dependency_dropdown_timeout' not in self.config:
            self.config['dependency_dropdown_timeout'] = float(_global_timeouts.get('dependency_dropdown', 8.0))
        if 'dependency_dropdown_poll_interval' not in self.config:
            self.config['dependency_dropdown_poll_interval'] = 0.2
        if 'dependency_selection_retries' not in self.config:
            self.config['dependency_selection_retries'] = 2
        # Timeouts globales accesibles para métodos internos
        self._t_page_load = int(_global_timeouts.get('page_load', 20))
        self._t_element_wait = float(_global_timeouts.get('element_wait', 8.0))
        self._t_form_submit = float(_global_timeouts.get('form_submit', 10.0))
        self._t_step_change = float(_global_timeouts.get('step_change', 5.0))
        # Registro por fila de IDs de campos seleccionados (enfocado en dropdowns)
        self.current_row_field_values = {}
        self._dropdowns_sin_elegir = []
        # Campos que el Excel pidio expresamente no completar (ver utils/omitir_campo.py)
        self._campos_omitidos = []
        # Campos nuevos detectados durante la ejecución actual
        self._campos_nuevos_detectados = []
        # Callback para solicitar valores manuales (se inyecta desde la UI)
        self.manual_input_callback = _global_manual_input_callback


    def begin_row_tracking(self):
        """Resetea el tracking de IDs/valores para la fila actual."""
        self.current_row_field_values = {}
        # El set de ids propios se arma leyendo disco: se cachea por fila, no por llamada.
        self._ids_propios_cache = None
        # Dropdowns que quedaron en su placeholder: se reportan aparte para que no pasen
        # como "completados" en el Excel de resultado.
        self._dropdowns_sin_elegir = []
        # Campos que el Excel pidio no completar en ESTA fila. Cada fila es un
        # formulario distinto: sin este reset, omitir el concesionario en una URL lo
        # omitiria en todas las siguientes.
        self._campos_omitidos = []
        # Diferencias menores entre la URL del form esperada y la encontrada (fila ámbar).
        self._form_dif_menor = []
        # Qué campos opcionales se completan en esta fila (se sortea uno por campo).
        self._decision_opcionales = {}
        self._campos_sin_mapeo_exitoso = []
        self._campos_dropdown_no_encontrados = []
        # Opciones de radio / checkbox / lista múltiple que pide el Excel y el form no tiene.
        self._opciones_no_encontradas = []
        self._campos_sin_valor_asignado = []
        self._ids_din_cb_map = None  # re-elige SI/NO random por fila si hay varios valores
        # Checkboxes que el form marcó con error en el envío vacío (requeridos por JS).
        self._checkboxes_con_error = set()
        self._current_step = 1
        self._ty_cta = ""
        self._link_issue = "-"
        self._link_issue_present = False
        self._datos_vs_excel = "-"
        self._datos_mismatch = False

    def _normalize_field_id(self, field_id):
        """Normaliza un field_id para uso como clave/columna."""
        if field_id is None:
            return ""
        normalized = str(field_id).strip()
        return normalized

    def _sanitize_url(self, value):
        """Limpia espacios y saltos de línea al inicio/fin de una URL."""
        if not isinstance(value, str):
            return value
        return value.strip()

    def _record_field_value(self, field_id, value):
        """Guarda el valor final aplicado a un campo ID para la fila actual."""
        normalized_id = self._normalize_field_id(field_id)
        if not normalized_id:
            return

        if isinstance(value, (list, tuple, set)):
            text_value = " | ".join(str(v).strip() for v in value if str(v).strip())
        else:
            text_value = "" if value is None else str(value).strip()

        if text_value == "":
            return

        step = getattr(self, "_current_step", 1)
        key = f"Paso{step}::{normalized_id}"
        self.current_row_field_values[key] = text_value

    # Valores de ?model= que NO son modelos (son servicios/secciones): no deben registrarse
    # como "modelo elegido". Si el form igual tiene un dropdown de modelos, ese valor gana.
    _NON_MODEL_URL_TOKENS = (
        "posventa", "postventa", "pos venta", "onstar", "servicio", "service",
        "agendamiento", "seminuevos", "seminovos", "revision", "revisao",
        "testdrive", "test drive", "cotizacion", "cotizar", "contacto", "contato",
        "oferta", "raq", "suscripcion", "renovacion", "financiamiento", "repuestos",
        "accesorios", "acessorios", "acessilab", "garantia", "posventa gral", "gral",
    )

    def _model_from_form_url(self):
        """Extrae el ?model= de la URL del FORM (iframe), no de la landing. Devuelve '' si el
        valor es un servicio/sección (no un modelo real)."""
        from urllib.parse import urlsplit, parse_qs, unquote
        for url in (getattr(self, "expected_form_url", "") or "",
                    getattr(self, "_url_form_encontrado", "") or "",
                    self.driver.current_url if self.driver else ""):
            try:
                raw = parse_qs(urlsplit(url).query).get("model", [""])[0]
                val = unquote(raw).replace("+", " ").strip()
            except Exception:
                val = ""
            if not val:
                continue
            norm = self._normalize_text(val)
            if any(tok in norm for tok in (self._normalize_text(t) for t in self._NON_MODEL_URL_TOKENS)):
                continue  # es un servicio, no un modelo
            return val
        return ""

    def _tracked_model_value(self):
        """Modelo elegido en un dropdown del form (si se registró en esta fila)."""
        val = ""
        for key, v in (self.current_row_field_values or {}).items():
            raw_id = key.split("::", 1)[1] if "::" in key else key
            if raw_id in ("models", "model") and str(v).strip():
                val = str(v).strip()
        return val

    def _effective_model_value(self):
        """Modelo efectivo para la columna 'Modelo' de resultados:
        1) el elegido en el dropdown de modelos del form (si hay), o
        2) el ?model= de la URL del form (si es un modelo real, no un servicio)."""
        return self._tracked_model_value() or self._model_from_form_url()

    def _avisar_lead(self, evento, **datos):
        """Llama a on_lead si está puesto. Un fallo del aviso nunca corta la corrida."""
        if self.on_lead is None:
            return
        try:
            self.on_lead(evento, **datos)
        except Exception as e:
            print(f"Aviso: no se pudo marcar el lead ({evento}): {e}")

    @staticmethod
    def _short_fail_reason(result_text):
        """Motivo corto del fallo para el resumen rápido (modal/email). p.ej. 'form ausente'."""
        t = (result_text or "").lower()
        if "detenido por el usuario" in t:
            return "detenido por el usuario"
        if "form no inserto" in t or "formulario ausente" in t:
            return "form no inserto"
        if "no coincide con el esperado" in t:
            return ("form inserto no coincide (se envió lead igualmente)"
                    if "se envió lead igualmente" in t else
                    "form inserto no coincide (lead no enviado)")
        if "formulario incorrecto" in t or "distinto al esperado" in t:
            return "form incorrecto"
        if "error visual" in t or "campos sin completar" in t:
            _det = result_text.split("Error visual", 1)[-1].lstrip(": ").strip()
            _det = _det.split("(TY Page")[0].strip(" |")
            if _det:
                return f"validación del form: {_det[:120]}"
        if "link issue typ" in t:
            return "link issue TYP"
        if "issue aleatorio conocido en brasil (raq)" in t:
            return "issue aleatorio conocido de envío en Brasil (RAQ), tras 3 intentos"
        if "error landing" in t or "404" in t:
            return "landing 404"
        if "ty page" in t or "confirmación ty" in t or "confirmacion ty" in t or "sin confirmaci" in t:
            return "sin TYP"
        if "event_id" in t:
            return "event_id"
        if "dropdown no encontrado" in t:
            return "dropdown no encontrado"
        if "campos sin completar" in t:
            return "campos sin completar"
        if "error completando" in t or "error general" in t:
            return "error al completar"
        return "error"

    def _record_model_from_url_if_missing(self):
        """Si ningún select de Modelo quedó registrado en la fila, usar el ?model= del FORM."""
        for key in self.current_row_field_values:
            raw_id = key.split("::", 1)[1] if "::" in key else key
            if raw_id in ("models", "model"):
                return  # ya se registró un modelo (del Excel o aleatorio)
        url_model = self._model_from_form_url()
        if not url_model:
            return
        model_id = "model"
        for fc in (self.field_mapping or []):
            if isinstance(fc, dict):
                fid = fc.get("id")
                fid = fid[0] if isinstance(fid, list) else fid
                if fid in ("models", "model"):
                    model_id = fid
                    break
        self._record_field_value(model_id, url_model)
        print(f"🚗 Modelo (de la URL ?model=) = {url_model}")

    # ── Snapshot real del form antes de enviar ────────────────────────────────
    # El tracking normal guarda lo que se *intentó* escribir en cada paso. Si después el
    # form re-renderiza, un dropdown se resetea, o se vuelve a elegir un modelo en un paso
    # posterior, lo que viaja en el lead deja de coincidir con lo trackeado. Antes del
    # click en Enviar se relee el DOM y se pisa el tracking con el valor efectivo: el
    # Excel de resultados tiene que reflejar SIEMPRE lo último que quedó en el form.
    _SNAPSHOT_JS = r"""
    var out = [];
    var els = document.querySelectorAll("input, select, textarea");
    for (var i = 0; i < els.length; i++) {
        var e = els[i];
        var tag = e.tagName.toLowerCase();
        var type = (e.type || "").toLowerCase();
        if (tag === "input" && (type === "hidden" || type === "submit" ||
                                type === "button" || type === "reset" || type === "file")) continue;
        if (type === "checkbox" || type === "radio") continue;
        var id = e.id || e.getAttribute("name") || "";
        if (!id) continue;
        var value = "", text = "";
        if (tag === "select") {
            var sel = e.multiple
                ? [].filter.call(e.options, function(o){return o.selected;})
                : (e.selectedIndex >= 0 ? [e.options[e.selectedIndex]] : []);
            value = sel.map(function(o){return o.value;}).join(" | ");
            text  = sel.map(function(o){return (o.text||"").trim();}).join(" | ");
        } else {
            value = e.value || "";
            text  = value;
        }
        out.push({id: id, realId: e.id || "", name: e.getAttribute("name") || "",
                  tag: tag, type: type, value: value, text: text,
                  visible: !!(e.getClientRects().length && getComputedStyle(e).visibility !== "hidden")});
    }
    return out;
    """

    def _snapshot_form_state(self):
        """Estado REAL de todos los campos del form (un solo JS call). {id: entry}."""
        try:
            raw = self.driver.execute_script(self._SNAPSHOT_JS) or []
        except Exception as e:
            print(f"No se pudo leer el estado final del form: {e}")
            return {}
        snap = {}
        for entry in raw:
            if not isinstance(entry, dict):
                continue
            for key in (entry.get("realId"), entry.get("name"), entry.get("id")):
                key = (key or "").strip()
                if not key:
                    continue
                prev = snap.get(key)
                if prev is None:
                    snap[key] = entry
                elif not self._entry_value(prev) and self._entry_value(entry):
                    snap[key] = entry
        return snap

    @staticmethod
    def _con_elementos_reales(crudos, elementos):
        """Cambia el elemento que vino dentro de un objeto JS ({el: c, ...}) por el mismo
        elemento pedido con find_elements (mismo orden del documento). En el iPhone de
        BrowserStack (Safari por Appium) un elemento devuelto adentro de un objeto trae un
        id ':wdc:...' que después no se puede volver a pasar a un script ("Error converting
        element ID for using in WD atoms"): el checkbox de términos se daba por no visible
        y quedaba sin marcar (CL gm_front suscribir-onstar-link)."""
        if len(elementos) == len(crudos):
            for info, el in zip(crudos, elementos):
                info["el"] = el
        return crudos

    def _set_input_value_js(self, el, value):
        """Setea el value con el setter nativo del prototipo (React/Angular no registran
        la asignación directa de el.value)."""
        try:
            self.driver.execute_script(
                "var e=arguments[0], v=arguments[1];"
                "var proto = e instanceof window.HTMLTextAreaElement"
                "    ? window.HTMLTextAreaElement.prototype : window.HTMLInputElement.prototype;"
                "var d = Object.getOwnPropertyDescriptor(proto, 'value');"
                "if (d && d.set) { d.set.call(e, v); } else { e.value = v; }"
                "e.dispatchEvent(new Event('input',{bubbles:true}));"
                "e.dispatchEvent(new Event('change',{bubbles:true}));",
                el, value,
            )
        except Exception:
            pass

    def _hard_clear_input(self, el):
        """Vacía un input y confirma que quedó vacío.

        `clear()` puede no vaciar nada y tampoco lanzar excepción (campos con máscara o
        manejados por React). Si eso pasa, el send_keys posterior CONCATENA y se envía
        'ApellidoApellido' o un email duplicado — el lead viaja con datos corruptos.
        """
        def _current():
            try:
                return el.get_attribute("value") or ""
            except Exception:
                return ""

        for intento in range(3):
            if not _current():
                return True
            if intento == 0:
                try:
                    el.clear()
                except Exception:
                    pass
            else:
                self._set_input_value_js(el, "")
            time.sleep(0.05)
        return not _current()

    @staticmethod
    def _entry_value(entry):
        if not entry:
            return ""
        return (entry.get("text") or "").strip() or (entry.get("value") or "").strip()

    def _sync_tracked_with_dom_before_submit(self, form_data=None):
        """Pisa current_row_field_values con el estado real del form justo antes de enviar.

        - Cada `PasoN::id` pasa a valer lo que ese campo tiene AHORA en el DOM: si un
          dropdown (modelo, fecha estimada, ...) se re-eligió más tarde, queda el último.
        - Los campos con valor que nadie trackeó se agregan como `Final::<id>`.
        - Compara contra lo pedido en el Excel y deja el detalle en self._datos_vs_excel.
        """
        snap = self._snapshot_form_state()
        if not snap:
            return

        def _resolve(ids):
            for cand in ids:
                cand = str(cand or "")
                if cand and self._entry_value(snap.get(cand)):
                    return snap.get(cand)
            for cand in ids:
                cand = str(cand or "")
                if not cand:
                    continue
                for key, entry in snap.items():
                    if key.startswith(cand + "-") and self._entry_value(entry):
                        return entry
            return None

        covered = set()
        tracked_ids = set()
        for key in list(self.current_row_field_values.keys()):
            raw_id = key.split("::", 1)[1] if "::" in key else key
            tracked_ids.add(raw_id)
            entry = _resolve([raw_id])
            if not entry:
                continue
            eid = entry.get("realId") or entry.get("name") or ""
            if eid:
                covered.add(eid)
            real_value = self._entry_value(entry)
            if not real_value:
                continue
            # Un dropdown que quedó en su placeholder ("Seleccionar", "Selecione",
            # "Escolha"…) NO está elegido: registrarlo como valor hacía que el Excel de
            # resultado dijera `models = Seleccionar`, que es exactamente lo contrario de
            # lo que pasó. Se deja constancia del campo sin elegir y se sigue.
            if entry.get("tag") == "select" and self._is_placeholder_text(real_value):
                self.current_row_field_values.pop(key, None)
                if raw_id not in self._dropdowns_sin_elegir and raw_id not in self._campos_omitidos:
                    self._dropdowns_sin_elegir.append(raw_id)
                print(f"⚠ {raw_id}: el dropdown quedó en '{real_value}' (placeholder), "
                      f"no se eligió ninguna opción")
                continue
            old_value = str(self.current_row_field_values.get(key, "")).strip()
            if self._normalize_text(old_value) != self._normalize_text(real_value):
                self.current_row_field_values[key] = real_value
                print(f"🔄 {raw_id}: el form quedó con '{real_value}' (trackeado era "
                      f"'{old_value}') — se registra el valor real")

        # Campos con valor que nadie trackeó (randoms de selects no mapeados, autovalores
        # de campos auto-descubiertos, etc.). Todo lo que viaja en el lead tiene que quedar
        # registrado en el Excel de resultado como evidencia, esté o no en el de entrada.
        ids_propios = self._ids_llenados_por_la_herramienta()
        for key, entry in snap.items():
            eid = entry.get("realId") or entry.get("name") or ""
            if not eid or eid != key or eid in covered or eid in tracked_ids:
                continue
            # Un select con valor siempre es una elección que viaja. Un input de texto se
            # registra sólo si es un campo que esta herramienta llenó — auto-descubierto o
            # con valor en IDs dinámicos: el snapshot barre TODA la página, así que un input
            # suelto de la landing (buscador, newsletter) no es parte del lead y sólo
            # ensuciaría el Excel con una columna por corrida.
            es_select = entry.get("tag") == "select"
            if not es_select:
                if eid not in ids_propios or not entry.get("visible"):
                    continue
            value = self._entry_value(entry)
            if not value or self._is_placeholder_text(value):
                continue
            self.current_row_field_values[f"Final::{eid}"] = value
            print(f"📎 '{eid}' quedó en '{value}' sin estar trackeado — registrado como Final::{eid}")

        # ── Comparación contra lo pedido en el Excel ──────────────────────────
        # Sólo campos de elección (selects): en los de texto el propio flujo transforma
        # el dato a propósito (CPF/CNPJ/CEP regenerados en Brasil, documento saneado en
        # Perú, recorte por maxlength) y compararlos daría avisos falsos todo el tiempo.
        mismatches = []
        for fc in (self.field_mapping or []):
            if not isinstance(fc, dict):
                continue
            if fc.get("type", "text") != "select":
                continue
            fid_raw = fc.get("id")
            ids = fid_raw if isinstance(fid_raw, list) else [fid_raw]
            fname = fc.get("name", str(fid_raw))
            try:
                expected = self._resolve_field_value(form_data or {}, fc)
            except Exception:
                expected = ""
            expected = "" if expected is None else str(expected).strip()
            # La marca de omitir no es un valor pedido: comparar contra ella daría
            # "dealer: pedido '-' pero quedó vacío", que es justo lo que se pidió.
            if not expected or pide_omitir(expected) or self._is_placeholder_text(expected):
                continue
            entry = _resolve(ids)
            if not entry:
                continue
            real_value = self._entry_value(entry)
            if not real_value:
                mismatches.append(f"{fname}: pedido '{expected}' pero quedó vacío")
                continue
            exp_n, real_n = self._normalize_text(expected), self._normalize_text(real_value)
            if exp_n == real_n or exp_n in real_n or real_n in exp_n:
                continue
            mismatches.append(f"{fname}: pedido '{expected}' → quedó '{real_value}'")

        # Un dropdown sin elegir es un dato que el lead NO llevó: va al mismo reporte que
        # los valores distintos a los pedidos, para que no quede como una corrida limpia.
        for fid in self._dropdowns_sin_elegir:
            mismatches.append(f"{fid}: quedó sin elegir (placeholder)")

        # Lo omitido a pedido del Excel se deja dicho, pero NO ensucia la corrida: es
        # lo que se pidió que pasara. Sin esta línea, una corrida con el CPF vacío a
        # propósito se vería igual que una donde el CPF no se llegó a completar.
        omitidos = (" (omitidos por el Excel: " + ", ".join(self._campos_omitidos) + ")"
                    if self._campos_omitidos else "")

        if mismatches:
            self._datos_vs_excel = " ; ".join(mismatches) + omitidos
            self._datos_mismatch = True
            print(f"⚠️ Datos distintos a los pedidos en el Excel: {self._datos_vs_excel}")
        else:
            self._datos_vs_excel = "OK" + omitidos
            self._datos_mismatch = False





    def _resolve_data_key_from_field_config(self, field_config):
        """Obtiene el data_key efectivo de un field_config (directo o por data_index)."""
        if not isinstance(field_config, dict):
            return None

        data_key = field_config.get("data_key")
        if data_key:
            return data_key

        data_index = field_config.get("data_index")
        if isinstance(data_index, int) and 0 <= data_index < len(self.data_columns):
            return self.data_columns[data_index]

        return None

    def _build_effective_data_keys(self):
        """
        Construye el orden efectivo de data_keys según field_mapping.
        Prioriza requested_data_index y luego data_index, para alinear lectura/escritura del Excel.
        """
        ordered = []
        if isinstance(self.field_mapping, list) and self.field_mapping:
            candidates = []
            for pos, field_config in enumerate(self.field_mapping):
                if not isinstance(field_config, dict):
                    continue
                data_key = self._resolve_data_key_from_field_config(field_config)
                if not data_key:
                    continue

                requested_idx = field_config.get("requested_data_index")
                data_idx = field_config.get("data_index")

                if not isinstance(requested_idx, int) or requested_idx < 0:
                    requested_idx = data_idx if isinstance(data_idx, int) and data_idx >= 0 else pos
                if not isinstance(data_idx, int) or data_idx < 0:
                    data_idx = requested_idx

                candidates.append((requested_idx, data_idx, pos, data_key))

            candidates.sort(key=lambda item: (item[0], item[1], item[2]))
            for _, _, _, data_key in candidates:
                if data_key not in ordered:
                    ordered.append(data_key)

        if not ordered:
            ordered = list(self.data_columns)
        return ordered

    def _build_id_to_data_key_map(self):
        """Construye mapa de id de campo -> data_key según field_mapping del país."""
        id_to_data_key = {}

        for field_config in self.field_mapping or []:
            data_key = self._resolve_data_key_from_field_config(field_config)
            if not data_key:
                continue

            field_id = field_config.get("id")
            field_ids = field_id if isinstance(field_id, list) else [field_id]

            for fid in field_ids:
                normalized_id = self._normalize_field_id(fid)
                if not normalized_id:
                    continue
                if normalized_id not in id_to_data_key:
                    id_to_data_key[normalized_id] = data_key

        return id_to_data_key

    def _get_sheet_column_index_for_data_key(self, data_key):
        """Devuelve índice de columna Excel (1-based) para un data_key de entrada."""
        if not data_key:
            return None

        try:
            data_pos = self.effective_data_keys.index(data_key)
        except ValueError:
            return None

        # data_start_index es 0-based dentro de la fila (URL, Formulario, ...)
        return self.data_start_index + data_pos + 1

    @staticmethod
    def _delete_sheet_column_if_header(sheet, header_title):
        """Si la fila 1 tiene una celda con valor exacto header_title, borra esa columna."""
        target = str(header_title or "").strip()
        if not target:
            return False
        for cell in sheet[1]:
            if str(cell.value or "").strip() == target:
                sheet.delete_cols(int(cell.column))
                return True
        return False

    def write_tracked_fields_to_sheet(self, sheet, row_index):
        """Escribe en Excel columnas dinámicas por ID con los valores registrados de la fila."""
        if not self.current_row_field_values:
            return

        headers = [cell.value for cell in sheet[1] if cell.value]
        id_to_data_key = self._build_id_to_data_key_map()
        nombres_ids_dinamicos = self._cargar_nombres_ids_dinamicos()

        def _resolver_nombre_columna_dinamica(field_id):
            return nombres_ids_dinamicos.get(field_id, field_id)

        for field_id, field_value in sorted(self.current_row_field_values.items()):
            # field_id tiene formato "PasoN::raw_id" — extraer raw_id para lookup en mapping
            if "::" in field_id:
                paso_prefix, raw_id = field_id.split("::", 1)
            else:
                paso_prefix, raw_id = "", field_id

            mapped_data_key = id_to_data_key.get(raw_id)
            mapped_col_idx = self._get_sheet_column_index_for_data_key(mapped_data_key)

            # Si el ID existe en el mapping del país, columna con prefijo de paso
            if mapped_col_idx:
                resolved_label = _resolver_nombre_columna_dinamica(raw_id)
                col_name = f"{paso_prefix}::{resolved_label}" if paso_prefix else resolved_label
                if col_name not in headers:
                    headers.append(col_name)
                    sheet.cell(row=1, column=len(headers)).value = col_name
                col_idx = headers.index(col_name) + 1
                sheet.cell(row=row_index, column=col_idx).value = field_value
                continue

            resolved_label = _resolver_nombre_columna_dinamica(raw_id)
            col_name = f"{paso_prefix}::{resolved_label}" if paso_prefix else f"ID::{resolved_label}"
            if col_name not in headers:
                headers.append(col_name)
                sheet.cell(row=1, column=len(headers)).value = col_name
                print(f"Columna dinámica '{col_name}' agregada al Excel")

            col_idx = headers.index(col_name) + 1
            sheet.cell(row=row_index, column=col_idx).value = field_value

        
    # Valores aceptados en una columna del Excel que apunta a un checkbox (por name o id).
    CHECKBOX_SI = {"si", "sí", "yes", "true", "1", "x", "marcar", "on"}
    CHECKBOX_NO = {"no", "false", "0", "off", "desmarcar"}





    def _tiene_campos_obligatorios(self):
        """
        ¿El formulario tiene al menos un campo obligatorio visible?

        Si no tiene ninguno, clickear "Enviar" con el form vacío NO dispara validaciones:
        lo manda de una y genera un lead basura. Es el caso del Libro de Reclamaciones de
        Perú (form-reclamos), donde todos los campos son voluntarios.
        """
        try:
            return bool(self.driver.execute_script("""
                var campos = document.querySelectorAll(
                    'input[required], select[required], textarea[required],' +
                    '[aria-required="true"]');
                for (var i = 0; i < campos.length; i++) {
                    var e = campos[i];
                    if (e.type === 'hidden' || e.disabled) continue;
                    if (e.getClientRects().length) return true;
                }
                return false;
            """))
        except Exception:
            return True   # ante la duda, comportarse como siempre

    def _revalidar_campos_llenos(self):
        """
        Hace que el formulario limpie SOLO los mensajes de error que ya no corresponden.

        No borra nada a mano: dispara en cada campo ya completo los mismos eventos que
        genera una persona escribiendo (keyup / focusout / blur) y deja que el form decida.
        Hace falta porque el "click enviar vacío" pinta las validaciones ANTES de llenar, y
        el llenado por JS setea el .value sin disparar keyup — que es justo el evento con el
        que jquery-validation borra el mensaje. Resultado: el campo quedaba válido pero con
        el cartelito rojo puesto, y la captura mostraba un falso error.

        Los campos vacíos no se tocan: ahí el error es legítimo y tiene que verse.
        """
        try:
            revalidados = self.driver.execute_script(r"""
                var revalidados = 0;
                var campos = document.querySelectorAll('input, select, textarea');
                for (var i = 0; i < campos.length; i++) {
                    var el = campos[i];
                    if (el.type === 'hidden' || el.disabled) continue;
                    if (!el.getClientRects().length) continue;              // paso oculto
                    if (!el.value || !String(el.value).trim()) continue;    // vacío: error real
                    el.dispatchEvent(new Event('keyup',    {bubbles: true}));
                    el.dispatchEvent(new Event('focusout', {bubbles: true}));
                    el.dispatchEvent(new Event('blur',     {bubbles: true}));
                    revalidados++;
                }
                // jquery-validation: su propia API para revalidar campo por campo
                try {
                    var $ = window.jQuery;
                    if ($) {
                        $('form').each(function () {
                            var v = $(this).data('validator');
                            if (!v) return;
                            $(this).find('input, select, textarea').each(function () {
                                if (this.type === 'hidden' || this.disabled) return;
                                if (!this.getClientRects().length) return;
                                if (!this.value || !String(this.value).trim()) return;
                                try { v.element(this); } catch (e) {}
                            });
                        });
                    }
                } catch (e) {}
                return revalidados;
            """)
            if revalidados:
                print(f" ✓ {revalidados} campos revalidados (limpieza de errores ya resueltos)")
        except Exception as e:
            print(f" Revalidación de campos: error no crítico — {e}")

    def extract_form_data(self, row):
        """Convierte una fila del Excel en un diccionario normalizado"""
        row_list = list(row) if row is not None else []
        start = self.data_start_index
        values = list(row_list[start:]) if len(row_list) > start else []
        
        # LOGS DE DEPURACIÓN PARA EXCEL
        print(f"[DEBUG-EXCEL] Fila completa del Excel (en crudo): {row_list}")
        print(f"[DEBUG-EXCEL] data_start_index configurada: {start}")
        print(f"[DEBUG-EXCEL] Valores extraídos (desde la columna index {start}): {values}")
        
        normalized = {}
        for idx, key in enumerate(self.effective_data_keys):
            normalized[key] = values[idx] if idx < len(values) else ""

        # Mapeo explícito por ID (sin depender de nombre/descripción de columna).
        # La columna de cada campo se resuelve vía effective_data_keys (mismo criterio
        # deduplicado que usa _get_sheet_column_index_for_data_key para escribir el Excel).
        # Antes se indexaba por la posición del field_config tras ordenar el mapping: si dos
        # ids alias (ej. "models"/"model") apuntaban al mismo data_index, esa posición corrida
        # NO se deduplicaba y todos los campos siguientes en el orden terminaban leyendo el
        # valor de la columna equivocada (se notaba sobre todo en selects: el Excel traía dato
        # pero el campo se sorteaba al azar).
        id_values = {}
        for field_config in self.field_mapping or []:
            if not isinstance(field_config, dict):
                continue
            data_key = self._resolve_data_key_from_field_config(field_config)
            if not data_key:
                continue
            try:
                col_idx = self.effective_data_keys.index(data_key)
            except ValueError:
                continue
            value = values[col_idx] if col_idx < len(values) else ""
            field_id = field_config.get("id")
            field_ids = field_id if isinstance(field_id, list) else [field_id]
            for fid in field_ids:
                normalized_id = self._normalize_field_id(fid)
                if normalized_id and normalized_id not in id_values:
                    id_values[normalized_id] = value

        normalized["__by_id"] = id_values
        print(f"[DEBUG-EXCEL] Diccionario normalizado final: {normalized}")
        return normalized

    def get_form_value(self, form_data, key):
        """Obtiene el valor de un campo respetando listas antiguas"""
        if isinstance(form_data, dict):
            return form_data.get(key, "")

        if key in self.data_columns:
            idx = self.data_columns.index(key)
            if idx < len(form_data):
                return form_data[idx]
        return ""

    def get_form_value_str(self, form_data, key):
        """Obtiene el valor del campo como cadena"""
        value = self.get_form_value(form_data, key)
        return "" if value is None else str(value)

    def _normalize_resolved_value(self, value, field_config):
        if value is None:
            return ""
            
        val_str = str(value).strip()
        # Eliminar decimal .0 si se leyó como float
        if val_str.endswith(".0"):
            val_str = val_str[:-2]
            
        # Obtener los identificadores del campo
        field_id = str(field_config.get("id") or "").lower()
        field_name = str(field_config.get("name") or "").lower()
        
        # Verificar si es un campo de teléfono o celular
        is_phone = any(x in field_id or x in field_name for x in ("phone", "tel", "celular", "movil", "telephone"))
        
        # Verificar si es un campo de documento de Uruguay/Paraguay (ci, dni, rut, documento)
        is_document = any(x in field_id or x in field_name for x in ("document", "ci", "dni", "rut", "cedula"))
        
        digits = "".join(c for c in val_str if c.isdigit())
        if not digits:
            return val_str
            
        pais = (self.config.get("pais") or "").lower()
        
        if is_phone:
            if "paraguay" in pais:
                # 10 dígitos, debe empezar con 09
                if len(digits) == 9 and digits.startswith("9"):
                    return "0" + digits
            elif "uruguay" in pais:
                # 9 dígitos, debe empezar con 09
                if len(digits) == 8 and digits.startswith("9"):
                    return "0" + digits
                    
        elif is_document:
            if "uruguay" in pais:
                # Cédula de Uruguay tiene 8 dígitos. Si tiene 7, agregarle un 0 al inicio.
                if len(digits) == 7:
                    return "0" + digits
                
        return val_str

    # Formularios que exigen un valor CONCRETO en algún campo, imposible de sortear al azar.
    # La clave es un fragmento de la URL del form; el valor, {id_del_campo: valor_fijo}.
    #
    # clubemyev valida el VIN contra la base de vehículos reales, y el VIN de prueba que
    # tenemos es de un Spark EUV: si el modelo se sortea entre los cuatro del dropdown, el
    # form rechaza el lead con "O VIN inserido não parece ser válido" 3 de cada 4 veces.
    _VALORES_FIJOS_POR_FORM = {
        "clubemyev": {"models": "Spark EUV"},
    }

    def _valor_fijo_para(self, field_config):
        """Valor forzado para este campo en el formulario en curso, o "" si no hay."""
        try:
            url = (self.driver.current_url or "").lower()
        except Exception:
            return ""
        ids = field_config.get("__resolved_id") or field_config.get("id")
        ids = ids if isinstance(ids, list) else [ids]
        for marca, fijos in self._VALORES_FIJOS_POR_FORM.items():
            if marca not in url:
                continue
            for fid in ids:
                if fid and fid in fijos:
                    return fijos[fid]
        return ""

    @staticmethod
    def _usar_valor_fijo(field_id, field_value, ids_dinamicos):
        """¿Corresponde usar el valor fijo de json/ids_dinamicos.json para este campo?

        Solo si la celda del Excel vino vacía. **Lo que cargaste en el Excel gana
        siempre**: es el invariante que ya declaraba el sembrador de autovalores y es lo
        que espera cualquiera que escribe un dato en una celda.

        Que no lo respetara se veía así: el campo `document` (el CPF de los forms
        gm_frontend) tenía un autovalor sembrado por la app de cuando era un campo no
        mapeado. El llenado lo consultaba ANTES del Excel y cortaba ahí, así que el CPF
        cargado a mano no llegaba nunca al formulario.

        Con la celda vacía el valor fijo sigue aplicándose, que es para lo que existe la
        pestaña "IDs Dinámicos": campos que el Excel no cubre.
        """
        if str(field_value if field_value is not None else "").strip():
            return False
        return field_id in (ids_dinamicos or {})

    @staticmethod
    def _tipo_documento_brasil(*ids):
        """¿Es un campo de documento brasileño? Devuelve cpf, cnpj, cep o None.

        Recibe VARIOS ids a propósito: el del DOM y el del mapping. En los forms
        gm_frontend el campo de CPF se llama `document`, donde no está la palabra
        "cpf", así que mirando solo el id del DOM no se podría saber de qué se trata.
        """
        texto = " ".join(str(i or '').lower() for i in ids)
        if "cnpj" in texto:
            return "cnpj"
        if any(x in texto for x in ("cep", "zip", "postal")):
            return "cep"
        if "cpf" in texto:
            return "cpf"
        return None

    @staticmethod
    def _normalizar_documento_brasil(tipo, valor):
        """Deja el documento como lo espera el formulario: solo dígitos.

        NO genera nada. Si la celda vino vacía, el campo queda vacío. Los documentos se
        generan al crear el Excel (pestaña "Generar Excels con Datos"), nunca en medio
        de una corrida: un documento generado en el momento hace que el lead viaje con
        un número que no está en ninguna parte del Excel, y entonces el resultado no se
        puede comparar contra lo que se pidió.
        """
        if valor is None:
            return ""
        crudo = str(int(valor)) if isinstance(valor, (int, float)) and not isinstance(valor, bool) else str(valor).strip()
        digitos = "".join(c for c in crudo if c.isdigit())
        if not digitos:
            return crudo
        largo = {"cnpj": 14, "cep": 8}.get(tipo, 11)
        # Una celda numérica se come el cero inicial: CPF de 10 → 11, CNPJ de 13 → 14,
        # CEP de 7 → 8. Es la causa más común de un documento rechazado. Solo cuando
        # falta exactamente uno: rellenar más sería inventar datos.
        if len(digitos) == largo - 1:
            digitos = digitos.zfill(largo)
        return digitos

    def _pide_omitir_campo(self, field_id, field_value):
        """¿El Excel pidió expresamente que este campo NO se complete?

        Deja anotado cuál se omitió, porque después hay dos lugares que necesitan
        saberlo: el chequeo de dropdowns en placeholder (un concesionario bloqueado no
        es un dato que faltó) y el resumen del resultado.

        Una celda vacía NO pide nada: el default sigue siendo completar como siempre.
        """
        if not pide_omitir(field_value):
            return False
        fid = str(field_id or '').strip()
        if fid and fid not in self._campos_omitidos:
            self._campos_omitidos.append(fid)
            print(f"⊘ {fid}: el Excel pidió no completarlo")
        return True

    def _resolve_field_value(self, form_data, field_config):
        """Resuelve el valor a usar para un campo según su mapping"""
        fijo = self._valor_fijo_para(field_config)
        if fijo:
            return fijo
        val = ""
        if isinstance(form_data, dict):
            by_id = form_data.get("__by_id", {}) if isinstance(form_data.get("__by_id"), dict) else {}
            resolved_id = field_config.get("__resolved_id") or field_config.get("id")
            candidate_ids = resolved_id if isinstance(resolved_id, list) else [resolved_id]
            found = False
            for candidate_id in candidate_ids:
                normalized_id = self._normalize_field_id(candidate_id)
                if normalized_id and normalized_id in by_id:
                    val = by_id.get(normalized_id, "")
                    found = True
                    break

            if not found:
                if 'data_key' in field_config:
                    val = form_data.get(field_config['data_key'], "")
                else:
                    data_index = field_config.get('data_index')
                    if data_index is not None and data_index < len(self.data_columns):
                        key = self.data_columns[data_index]
                        val = form_data.get(key, "")
        else:
            data_index = field_config.get('data_index')
            if data_index is not None and data_index < len(form_data):
                val = form_data[data_index]

        # El mapping resuelve por id/posición. Si esa columna vino vacía pero el Excel trae
        # una columna equivalente cargada a mano (p. ej. "Fecha estimada de compra" en vez
        # de "Fecha estimada"), se usa igual: lo que el usuario escribió manda siempre.
        if (val is None or not str(val).strip()) and isinstance(form_data, dict):
            fid = field_config.get("__resolved_id") or field_config.get("id")
            fids = fid if isinstance(fid, list) else [fid]
            alt = self._excel_value_for_field_id(*fids, form_data=form_data)
            if alt:
                val = alt

        return self._normalize_resolved_value(val, field_config)

    # Números de corrida tomados por corridas SIN capturas (BrowserStack) de este proceso.
    # Las locales reservan su número creando la carpeta screenshots_<...>N; las de la nube
    # no crean esa carpeta (la evidencia es el video), así que reservan acá. Sin esto, dos
    # sesiones en paralelo del mismo país y dispositivo (una sesión por URL) tomarían el
    # mismo resultados_<...>N.xlsx.
    _NUMEROS_RESERVADOS = set()

    def setup_directories_and_files(self):
        """Configura carpetas y archivos con rutas relativas"""
        run_number = self._get_next_available_number()

        self.SCREENSHOT_DIR = os.path.join(self.RESULTADOS_DIR, f"{self.SCREENSHOT_BASENAME}{run_number}")
        self.RESULTADOS_PATH = os.path.join(self.RESULTADOS_DIR, f"{self.RESULTADOS_BASENAME}{run_number}.xlsx")

        if self.config.get("capturas", True):
            os.makedirs(self.SCREENSHOT_DIR, exist_ok=True)
        else:
            # BrowserStack: nunca carpeta de capturas (ver _NUMEROS_RESERVADOS).
            BaseFormFiller._NUMEROS_RESERVADOS.add(os.path.normcase(self.RESULTADOS_PATH))

        print(f"Carpeta de screenshots: {self.SCREENSHOT_DIR}")
        print(f"Archivo de resultados: {self.RESULTADOS_PATH}")
        print(f"Archivo Excel de datos: {self.EXCEL_PATH}")
        log_runtime(f"Excel de entrada: {self.EXCEL_PATH}")
        
        # Verificar que el Excel existe
        if not os.path.exists(self.EXCEL_PATH):
            print(f"ERROR: No se encuentra el archivo Excel: {self.EXCEL_PATH}")
            print("Los archivos disponibles en data/ son:")
            for file in os.listdir(self.DATA_DIR):
                if file.endswith('.xlsx'):
                    print(f"   - {file}")
            popup_log(
                "Error Excel",
                f"No se encuentra el archivo Excel:\n{self.EXCEL_PATH}",
                level="ERROR",
            )
            raise FileNotFoundError(f"No se encuentra el archivo Excel: {self.EXCEL_PATH}")
        
        self.RUN_NUMBER = run_number
        return run_number
    
    def _get_next_available_number(self):
        """Encuentra el próximo número disponible para carpetas y archivos"""
        i = 1
        while True:
            folder_exists = os.path.exists(os.path.join(self.RESULTADOS_DIR, f"{self.SCREENSHOT_BASENAME}{i}"))
            _archivo = os.path.join(self.RESULTADOS_DIR, f"{self.RESULTADOS_BASENAME}{i}.xlsx")
            file_exists = os.path.exists(_archivo) or \
                os.path.normcase(_archivo) in BaseFormFiller._NUMEROS_RESERVADOS

            if not folder_exists and not file_exists:
                return i
            i += 1
            
            if i > 1000:
                return 1
    
    def initialize_browser(self):
        """Inicializa el navegador según la configuración"""
        self.driver = self._browser_factory(
            browser_type=self.config['browser'],
            viewport=self.config['viewport'],
            headless=self.config.get('headless', False),
            background=self.config.get('background', True),
        )
        # capturas=False en las corridas en la nube: la evidencia es el video.
        _gestor = ScreenshotManager if self.config.get("capturas", True) else ScreenshotManagerNulo
        self.screenshot_manager = _gestor(self.driver, self.SCREENSHOT_DIR)
        self.actions = BrowserActions(self.driver)

        # Monkey patch find_element and find_elements to support name & CSS fallback for By.ID
        from selenium.webdriver.common.by import By
        original_find_element = self.driver.find_element
        original_find_elements = self.driver.find_elements

        def wrapped_find_element(by, value):
            if by == By.ID:
                try:
                    return original_find_element(by, value)
                except Exception as e:
                    # Fallback 1: Buscar por Name attribute
                    try:
                        return original_find_element(By.NAME, value)
                    except Exception:
                        pass
                    # Fallback 2: Buscar por CSS Selector
                    if any(c in value for c in ('[', '.', '#')):
                        try:
                            return original_find_element(By.CSS_SELECTOR, value)
                        except Exception:
                            pass
                    raise e
            return original_find_element(by, value)

        def wrapped_find_elements(by, value):
            if by == By.ID:
                elements = original_find_elements(by, value)
                if not elements:
                    # Fallback 1: Buscar por Name attribute
                    elements = original_find_elements(By.NAME, value)
                    # Fallback 2: Buscar por CSS Selector
                    if not elements and any(c in value for c in ('[', '.', '#')):
                        elements = original_find_elements(By.CSS_SELECTOR, value)
                return elements
            return original_find_elements(by, value)

        self.driver.find_element = wrapped_find_element
        self.driver.find_elements = wrapped_find_elements
    
    def safe_load_workbook(self, excel_path):
        """Carga el workbook de forma segura, incluso si está abierto"""
        try:
            return load_workbook(excel_path)
        except Exception as e:
            if "Permission denied" in str(e) or "used by another process" in str(e):
                print("Excel está abierto, usando modo de solo lectura...")
                try:
                    temp_path = "temp_readonly.xlsx"
                    shutil.copy2(excel_path, temp_path)
                    wb = load_workbook(temp_path)
                    os.remove(temp_path)
                    return wb
                except Exception as e2:
                    print(f"No se pudo leer el Excel: {e2}")
                    popup_log("Error Excel", f"No se pudo leer el Excel:\n{e2}", level="ERROR")
                    raise e2
            else:
                popup_log("Error Excel", f"Error al cargar workbook:\n{e}", level="ERROR")
                raise e
    
    def safe_save_workbook(self, wb, filepath):
        """Guarda el workbook de forma segura, manejando archivos abiertos"""
        try:
            wb.save(filepath)
            return True
        except Exception as e:
            if "Permission denied" in str(e) or "used by another process" in str(e):
                print(f"No se pudo guardar en {filepath} (archivo abierto)")
                print("Guardando en archivo alternativo...")
                try:
                    base, ext = os.path.splitext(filepath)
                    alt_path = f"{base}_alternativo{ext}"
                    wb.save(alt_path)
                    print(f"Resultados guardados en: {alt_path}")
                    return True
                except Exception as e2:
                    print(f"Error crítico al guardar: {e2}")
                    popup_log("Error Guardado", f"Error crítico al guardar:\n{e2}", level="ERROR")
                    return False
            else:
                popup_log("Error Guardado", f"Error al guardar workbook:\n{e}", level="ERROR")
                raise e
    
    def safe_find_element(self, by, value, max_attempts=2):
        """Busca un elemento manejando posibles stale element references"""
        attempt = 0
        while attempt < max_attempts:
            try:
                element = self.driver.find_element(by, value)
                return element
            except Exception as e:
                if "stale" in str(e).lower() and attempt < max_attempts - 1:
                    print(f"Elemento stale, reintentando... ({attempt + 1}/{max_attempts})")
                    attempt += 1
                    time.sleep(1)
                else:
                    raise e

    def _element_exists_by_id(self, element_id):
        """Chequeo rápido (sin waits) de existencia por ID, Name o Selector CSS dentro del iframe actual."""
        try:
            if bool(self.driver.execute_script("return document.getElementById(arguments[0]) !== null;", element_id)):
                return True
            if bool(self.driver.execute_script("return document.querySelector('[name=\"' + arguments[0] + '\"]') !== null;", element_id)):
                return True
            if any(x in element_id for x in ("[", ".", "#")):
                if bool(self.driver.execute_script("return document.querySelector(arguments[0]) !== null;", element_id)):
                    return True
            return False
        except Exception:
            # Fallback a Selenium (usará los métodos wrapped_find_elements)
            try:
                return len(self.driver.find_elements(By.ID, element_id)) > 0
            except Exception:
                return False

    def _pick_first_existing_id(self, ids):
        """Devuelve el primer id existente en DOM (o None)."""
        if isinstance(ids, str):
            ids = [ids]
        for fid in ids or []:
            if fid and self._element_exists_by_id(fid):
                return fid
        return None

    def _is_visible(self, by, value):
        """Verifica si un elemento está presente y visible en el iframe actual."""
        try:
            el = self.driver.find_element(by, value)
            return el.is_displayed()
        except Exception:
            return False

    # Mismo criterio que _element_exists_by_id (id, name o selector CSS), para una lista
    # de ids en un solo viaje al navegador.
    _JS_IDS_EXISTENTES = r"""
        return arguments[0].filter(function (id) {
            if (!id) return false;
            if (document.getElementById(id)) return true;
            try { if (document.querySelector('[name="' + id + '"]')) return true; } catch (e) {}
            if (/[\[.#]/.test(id)) {
                try { if (document.querySelector(id)) return true; } catch (e) {}
            }
            return false;
        });
    """

    def _ids_existentes(self, ids):
        """Los ids de la lista que existen en el DOM actual, en el mismo orden."""
        ids = [i for i in ids if isinstance(i, str) and i]
        if not ids:
            return []
        try:
            return list(self.driver.execute_script(self._JS_IDS_EXISTENTES, ids) or [])
        except Exception:
            return [i for i in ids if self._element_exists_by_id(i)]

    def _pick_first_visible_id(self, ids):
        """Devuelve el primer id existente en DOM y visible (o None).

        La existencia se resuelve de una vez para toda la lista (el mapping trae varios
        ids por campo, y antes eran hasta 3 viajes al navegador por cada uno); la
        visibilidad se sigue chequeando con Selenium, sólo para los que existen.
        """
        if isinstance(ids, str):
            ids = [ids]
        ids = list(ids or [])
        aliases = [self._VISID_ID_ALIASES.get(fid if isinstance(fid, str) else "") for fid in ids]
        existentes = set(self._ids_existentes(ids + [a for a in aliases if a]))
        # Primero los ids del mapping; si ninguno sirve, el alias estandarizado (visid).
        for candidatos in (ids, aliases):
            for fid in candidatos:
                if fid and fid in existentes:
                    try:
                        el = self.driver.find_element(By.ID, fid)
                        if el.is_displayed():
                            return fid
                    except Exception:
                        continue
        return None

    def _is_next_button_element(self, element):
        """True si el elemento parece ser un botón para avanzar al siguiente paso."""
        try:
            if not element.is_displayed():
                return False

            # Un datepicker jQuery UI trae su propio botón "Next" (mes siguiente) con la
            # clase ui-datepicker-next. Al llenar una fecha el calendario se abre, y ese
            # botón matcheaba como "avanzar de paso": el motor lo clickeaba —encima suele
            # estar deshabilitado— y reportaba "el formulario no avanzó tras clic en
            # Siguiente". Un botón deshabilitado nunca avanza nada, así que también se
            # descarta.
            clase = (element.get_attribute("class") or "").lower()
            if "datepicker" in clase or "ui-state-disabled" in clase:
                return False
            try:
                if not element.is_enabled():
                    return False
            except Exception:
                pass
            try:
                if self.driver.execute_script(
                        "return !!arguments[0].closest('.ui-datepicker, [class*=datepicker],"
                        " [class*=calendar], [role=dialog]');", element):
                    return False
            except Exception:
                pass

            text_parts = [
                element.text or "",
                element.get_attribute("data-dtm") or "",
                element.get_attribute("class") or "",
                element.get_attribute("aria-label") or "",
                element.get_attribute("title") or "",
            ]
            normalized = " ".join(self._normalize_text(part) for part in text_parts if part)
            next_keywords = (
                "siguiente", "seguinte", "continuar", "continuacao",
                "proximo", "next"
            )
            return any(keyword in normalized for keyword in next_keywords)
        except Exception:
            return False

    # Prefiltro de _find_next_button: en un solo viaje, los elementos de cada selector
    # (en orden) cuyo texto o atributos contienen una palabra de "avanzar". El chequeo
    # completo (_is_next_button_element) exige esa misma palabra, así que no se pierde
    # ninguno; sólo se evita revisar con ~9 viajes cada botón y link del form.
    _JS_CANDIDATOS_SIGUIENTE = r"""
        var sels = arguments[0], claves = arguments[1], vistos = [], out = [];
        function norm(s) {
            return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
        }
        sels.forEach(function (sel) {
            var els;
            try { els = document.querySelectorAll(sel); } catch (e) { return; }
            Array.prototype.forEach.call(els, function (el) {
                if (vistos.indexOf(el) >= 0) return;
                vistos.push(el);
                var t = norm([el.innerText || el.textContent, el.getAttribute('data-dtm'),
                              el.getAttribute('class'), el.getAttribute('aria-label'),
                              el.getAttribute('title')].join(' '));
                if (claves.some(function (k) { return t.indexOf(k) >= 0; })) out.push(el);
            });
        });
        return out;
    """
    _CLAVES_SIGUIENTE = ("siguiente", "seguinte", "continuar", "continuacao", "proximo", "next")

    def _find_next_button(self):
        """Devuelve el primer botón visible que parezca avanzar al siguiente paso."""
        selectors = [
            "button.btn-steps-submit",   # visid multi-step
            ".button.next.pulsate.stat-button-link",
            "button[class*='next']",
            "button[data-dtm*='next']",
            "button[type='button']",
            ".next-button",
            # Barrido genérico final: cualquier button/a/role=button cuyo texto/atributos
            # indiquen "Siguiente/Seguinte/Continuar/Próximo/Next".
            "button, a, [role='button']",
        ]
        try:
            candidatos = self.driver.execute_script(
                self._JS_CANDIDATOS_SIGUIENTE, selectors, list(self._CLAVES_SIGUIENTE)) or []
        except Exception:
            candidatos = []
            for selector in selectors:
                try:
                    candidatos.extend(self.driver.find_elements(By.CSS_SELECTOR, selector))
                except Exception:
                    continue
        for btn in candidatos:
            if self._is_next_button_element(btn):
                return btn
        return None

    def _has_next_button(self):
        """Detecta si hay un botón Siguiente/Seguinte/Next/Continuar visible."""
        try:
            return self._find_next_button() is not None
        except Exception:
            return False

    def _click_next_button(self, paso_label="auto"):
        """Hace clic en el botón Siguiente/Seguinte/Next/Continuar si existe."""
        try:
            btn = self._find_next_button()
            if not btn:
                print(f" No se encontró botón 'Siguiente/Seguinte' visible ({paso_label})")
                return False

            self._scroll_element_into_view(btn)
            time.sleep(0.5)
            self.driver.execute_script("arguments[0].click();", btn)
            print(f" Clic en botón de siguiente ({paso_label}) realizado")
            return True

        except Exception:
            try:
                btn = self._find_next_button()
                if btn:
                    btn.click()
                    print(f" Clic en botón de siguiente ({paso_label}) realizado con fallback")
                    return True
            except Exception:
                pass

            print(f" No se encontró botón 'Siguiente/Seguinte' visible ({paso_label})")
            return False
        except Exception as e:
            print(f" Error al hacer clic en 'Siguiente' ({paso_label}): {e}")
            return False

    def _dom_signature_visible_mapping(self):
        """Firma del DOM: ids del mapping visibles (ordenado), para detectar atascos."""
        sig = []
        for field_config in self.field_mapping or []:
            field_id = field_config.get("id")
            ids = field_id if isinstance(field_id, list) else [field_id]
            chosen = self._pick_first_visible_id(ids)
            if chosen:
                sig.append(chosen)
        return tuple(sorted(sig))

    def _finalize_model_kit_on_last_step(self, form_data):
        """Re-selecciona modelo/kit si aparecen de nuevo en el último paso (p. ej. Argentina)."""
        data = {key: self.get_form_value_str(form_data, key) for key in self.data_columns}
        modelo_valor = (data.get("model") or "").strip()
        kit_valor = (data.get("kit") or "").strip()

        # Si no hay modelo ni kit en Excel, no interferir
        if not modelo_valor and not kit_valor:
            return

        try:
            if modelo_valor and self._is_visible(By.ID, "models"):
                model_updated = False
                if self._select_current_option_matches_desired("models", modelo_valor):
                    print(" Modelo (paso final) ya coincide, se conserva")
                else:
                    print(f"Seleccionando modelo en paso final: {modelo_valor}")
                    model_updated = self.safe_select_option_if_visible("models", modelo_valor, "Modelo (paso final)")

                if model_updated:
                    try:
                        modelo_select = self.driver.find_element(By.ID, "models")
                        self.driver.execute_script(
                            """
                            var select = arguments[0];
                            select.dispatchEvent(new Event('change', { bubbles: true }));
                            select.dispatchEvent(new Event('input', { bubbles: true }));
                            if (typeof $ !== 'undefined' && $(select).selectpicker) {
                                $(select).trigger('change');
                            }
                            """,
                            modelo_select,
                        )
                    except Exception as e:
                        print(f" Aviso disparando eventos en modelo: {e}")
                    time.sleep(0.5)
        except Exception as e:
            print(f" Error con modelo en paso final: {e}")

        if not kit_valor:
            print(" Kit valor vacío en datos")
            return

        if not self._wait_for_dependent_dropdown_ready("kits[]", parent_id="models"):
            print(" No se pudo preparar kits[] en paso final dentro del timeout")
            return

        for intento in range(1, 3):
            try:
                if intento > 1:
                    print(f" Reintento {intento}/2 para seleccionar kit...")
                    time.sleep(1)
                if not self._is_visible(By.ID, "kits[]"):
                    print(" kits[] no visible en paso final")
                    return
                kit_select = self.driver.find_element(By.ID, "kits[]")
                if kit_select.get_attribute("disabled"):
                    print(" Kit dropdown aún deshabilitado")
                    continue
                if self.safe_select_option_if_visible("kits[]", kit_valor, "Kit"):
                    print(f" Kit seleccionado: {kit_valor}")
                    return
            except Exception as e:
                print(f" Error con kit (intento {intento}): {e}")
        print(" No se pudo seleccionar el kit en paso final")

    # "¿Cómo deseas realizar la compra?" (Plan de ahorro / Contado). No es un campo más: hasta
    # que se elige, Región, Ciudad y Concesionario vienen deshabilitados, y cambiarlo repuebla
    # la cascada. Por eso va ANTES que todo (mismo criterio que el Comparador de Dealers).
    _IDS_FORMA_DE_COMPRA = ("buy_pda", "purchase-type")

    def _elegir_forma_de_compra(self, form_data):
        """Si el form tiene el selector de forma de compra sin elegir, lo elige primero: lo
        que diga la columna "¿Cómo desea realizar la compra?" del Excel o, si está vacía, una
        opción real al azar."""
        select_id = self._pick_first_visible_id(list(self._IDS_FORMA_DE_COMPRA))
        if not select_id:
            return
        try:
            actual = self._get_selected_text_for_select(self.driver.find_element(By.ID, select_id)) or ""
        except Exception:
            actual = ""
        if not self._is_placeholder_text(actual):
            return   # ya viene elegido
        config = next((fc for fc in self.field_mapping or []
                       if "realizar la compra" in str(fc.get("name", "")).lower()), None)
        valor = self._resolve_field_value(form_data, config) if config else ""
        if self._pide_omitir_campo(select_id, valor):
            return
        if self.safe_select_option_if_visible(select_id, valor or "", "Forma de compra"):
            time.sleep(1)   # la cascada se habilita y se repuebla

    def _fill_visible_fields_from_mapping(self, form_data, dependencies):
        """
        Igual que fill_form_fields pero solo campos cuyo id resuelto está visible.
        Respeta dependencias entre selects (models→kits, region→city→dealer).
        """
        # --- NUEVO: Cargar dependencias de ids_dinamicos.json ---
        import json
        ids_dinamicos_path = os.path.join(self.BASE_DIR, "json", "ids_dinamicos.json")
        dyn_dependencies = {}
        if os.path.exists(ids_dinamicos_path):
            with open(ids_dinamicos_path, "r", encoding="utf-8") as f:
                data = json.load(f)
                for dep in data.get("dependencies", []):
                    padre = str(dep.get("padre") or "").strip()
                    hijo = str(dep.get("hijo") or "").strip()
                    if padre and hijo:
                        dyn_dependencies[hijo] = padre

        resolved_field_configs = []
        for field_config in self.field_mapping or []:
            field_id = field_config.get("id")
            ids = field_id if isinstance(field_id, list) else [field_id]
            chosen_id = self._pick_first_visible_id(ids)
            if not chosen_id:
                print(f"⚠️ [DEBUG-FILL] Campo '{field_config.get('name')}' (IDs/Names intentados: {ids}) NO SE ENCONTRÓ en el DOM o no es visible.")
                continue
            resolved = dict(field_config)
            resolved["__resolved_id"] = chosen_id
            resolved_field_configs.append(resolved)

        processed_ids = set()
        solo_verificar_visual = bool(self.config.get("solo_verificar_visual", False) or self.config.get("no_enviar_lead", False))

        def fill_with_dependencies(field_config):
            field_id = field_config.get("__resolved_id") or field_config.get("id")
            if field_id in processed_ids:
                return
            if solo_verificar_visual and len(processed_ids) >= 2:
                return
            # Si este campo es hijo en dependencias dinámicas, completar el padre primero
            parent_id = dyn_dependencies.get(field_id)
            if parent_id:
                parent_config = next((fc for fc in resolved_field_configs if (fc.get("__resolved_id") or fc.get("id")) == parent_id), None)
                if parent_config:
                    fill_with_dependencies(parent_config)
            # Ahora completar el campo actual
            field_type = field_config.get("type", "text")
            field_name = field_config.get("name", field_id)
            field_value = self._resolve_field_value(form_data, field_config)

            # El Excel puede pedir que este campo no se complete: un opcional que se
            # quiere probar vacío (CPF, CEP) o uno que el form tiene bloqueado (el
            # concesionario de Cadillac). Va antes que todo lo demás para que no se
            # genere un documento ni se toque el dropdown.
            if self._pide_omitir_campo(field_id, field_value):
                processed_ids.add(field_id)
                return

            # Si el campo es select y tiene dependencias normales, usar la lógica robusta
            parent_id_normal = None
            for k, v in dependencies.items():
                if v == field_id:
                    parent_id_normal = k
                    break

            if field_type == "select":
                print(f"🔹 [DEBUG-FILL] Procesando select '{field_name}' (ID: {field_id}, valor excel: '{field_value if field_value else '(vacío)'}')...")
                if parent_id_normal:
                    success = self._select_dependency_child_with_timeout(field_id, field_value, field_name, parent_id_normal)
                elif field_id == "event":
                    original_ids = field_config.get("id")
                    field_ids = original_ids if isinstance(original_ids, list) else [original_ids]
                    success = self._select_dropdown_with_fallback(field_id, field_value, field_name, fallback_ids=field_ids)
                elif field_id == "estimated-date-purchase":
                    success = self._fill_purchase_date_field(field_value, field_name)
                else:
                    success = self.safe_select_option_if_visible(field_id, field_value, field_name)
                if success:
                    processed_ids.add(field_id)
            else:
                # Text, textarea, etc. Si es dinámico, completar con valor fijo si corresponde.
                # Ojo con el orden: esto va DESPUÉS de mirar el Excel, no antes. Un valor
                # fijo solo se usa si la celda vino vacía.
                ids_dinamicos = self._cargar_ids_dinamicos()
                if self._usar_valor_fijo(field_id, field_value, ids_dinamicos):
                    dynamic_candidates = self._resolve_dynamic_id_values(ids_dinamicos[field_id])
                    if dynamic_candidates:
                        fixed_value = dynamic_candidates[0]
                        try:
                            element = self.safe_find_element(By.ID, field_id)
                            if element and element.is_displayed() and element.is_enabled():
                                # Con el setter nativo del prototipo, no `el.value = x`: React
                                # y Angular no registran la asignación directa y revierten el
                                # campo al re-renderizar. Se veía como que el valor se cargaba
                                # ("completado con ID dinámico") y el form quedaba vacío igual
                                # — así se caían los crm-validacion de Argentina, que son un
                                # único textarea obligatorio.
                                self._set_input_value_js(element, fixed_value)
                                self.driver.execute_script(
                                    "arguments[0].dispatchEvent(new Event('blur', { bubbles: true }));",
                                    element,
                                )
                                print(f"📌 Campo '{field_id}' completado con ID dinámico: {fixed_value}")
                                self._record_field_value(field_id, fixed_value)
                                processed_ids.add(field_id)
                                return
                        except Exception as e:
                            print(f" Error completando campo dinámico '{field_id}': {e}")
                # Si no es dinámico, usar el valor normal.
                # Acepta type="text", type="textarea" en el config, o detección automática
                # por tag del DOM (input + textarea se tratan igual).
                # Brasil: el CPF/CNPJ/CEP sale del Excel, siempre. Se normaliza (solo
                # dígitos, con el cero que Excel se come) pero no se genera: el
                # generador vive en la pestaña "Generar Excels con Datos".
                _fid_lower = field_id.lower()
                _is_brasil = str(self.config.get("pais", "")).lower() in ("brasil", "brazil", "br")
                # Se le pasan los dos ids: el del DOM puede ser el alias ("document"),
                # que no dice de qué documento se trata; el del mapping sí.
                _ids_mapping = field_config.get("id")
                _tipo_doc = self._tipo_documento_brasil(
                    field_id, *(_ids_mapping if isinstance(_ids_mapping, list) else [_ids_mapping]))
                if _is_brasil and _tipo_doc:
                    field_value = self._normalizar_documento_brasil(_tipo_doc, field_value)

                # Perú: sanitizar número de documento según tipo seleccionado.
                # OJO con el id: en los forms visid / gm_front el 'ci' del mapping se resuelve
                # al alias 'document' (_VISID_ID_ALIASES) ANTES de llegar acá, así que
                # comparar sólo contra "ci" dejaba estos forms sin sanitizar y el lead se
                # rechazaba por longitud cuando el tipo elegido no era DNI.
                if field_id in ("ci", "document") and str(self.config.get("pais", "")).lower() in ("peru", "pe"):
                    try:
                        doc_type_el = self.safe_find_element(By.ID, "document-type")
                        if doc_type_el:
                            from selenium.webdriver.support.ui import Select as _Select
                            doc_type_val = _Select(doc_type_el).first_selected_option.text
                            field_value = self._sanitize_peru_document(doc_type_val, field_value)
                    except Exception:
                        pass

                if field_value:
                    try:
                        element = self.safe_find_element(By.ID, field_id)
                        if element and element.is_displayed() and element.is_enabled():
                            dom_tag = (element.tag_name or "").lower()
                            dom_type = (element.get_attribute("type") or "text").lower() if dom_tag == "input" else dom_tag
                            # Ignorar tipos que no son texto libre
                            if dom_type in ("hidden", "submit", "button", "checkbox", "radio", "file", "reset", "select"):
                                processed_ids.add(field_id)
                                return
                            try:
                                # CPF en Brasil: usar JS para evitar que la máscara del campo trague dígitos
                                _is_cpf_field = (
                                    str(self.config.get("pais", "")).lower() in ("brasil", "brazil", "br")
                                    and any(x in _fid_lower for x in ("cpf", "cnpj"))
                                )
                                if _is_cpf_field:
                                    self.driver.execute_script(
                                        "var n=Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype,'value');"
                                        "n.set.call(arguments[0], arguments[1]);"
                                        "arguments[0].dispatchEvent(new Event('input',{bubbles:true}));"
                                        "arguments[0].dispatchEvent(new Event('change',{bubbles:true}));"
                                        "arguments[0].dispatchEvent(new Event('blur',{bubbles:true}));",
                                        element,
                                        field_value,
                                    )
                                else:
                                    self._fill_and_dispatch(element, field_value)
                            except Exception:
                                try:
                                    self._fill_and_dispatch(element, field_value)
                                except Exception:
                                    pass
                            print(f"✅ [DEBUG-FILL] {field_name} completado ({field_id}): {field_value}")
                            self._record_field_value(field_id, field_value)
                            processed_ids.add(field_id)
                            return
                        else:
                            status = "no encontrado en el DOM" if not element else ("no visible" if not element.is_displayed() else "deshabilitado")
                            print(f"⚠️ [DEBUG-FILL] {field_name} ({field_id}) existe pero está {status}")
                    except Exception as e:
                        print(f"❌ [DEBUG-FILL] Error completando campo '{field_id}': {e}")
                else:
                    print(f"⚠️ [DEBUG-FILL] Omitiendo '{field_name}' ({field_id}) porque su valor en Excel está vacío o es None.")
            processed_ids.add(field_id)

        if not solo_verificar_visual:
            self._elegir_forma_de_compra(form_data)

        for field_config in resolved_field_configs:
            if solo_verificar_visual and len(processed_ids) >= 2:
                print("⚠️ [DEBUG-FILL] Llenado parcial activo: se detiene el llenado tras completar 2 campos.")
                break
            fill_with_dependencies(field_config)
        if not solo_verificar_visual:
            self._auto_fill_unmapped_dropdowns(self.field_mapping)
            self._auto_fill_unmapped_text(self.field_mapping)

    # === Adobe AEM Adaptive Form (formularios "2.0") =========================
    # Lógica compartida en utils/aem_fill.py (misma fuente para desktop y LambdaTest).
    # En estos forms el ID del widget es genérico y el keyword semántico vive en el
    # <label for>, así que se localiza por label, no por ID fijo del field_mapping.


    # Sufijo del data-path cuando el guideContainer ya muestra la Thank You page.
    _AEM_TY_SUFFIX = ".guideThankYouPage.html"



    # Texto de confirmación del handraiser de Cadillac Brasil (sin tildes, minúsculas).
    _AEM_TY_TEXTO = "formulario enviado com sucesso"



    # Campos propios del Libro de Reclamaciones. Alcanza con estos dos para reconocerlo:
    # su layout no coincide con el mapping del país (Documento cae en Teléfono, Celular en
    # E-mail…) y necesita el fill directo por ID.
    _LIBRO_RECLAMACIONES_IDS = ("cc_name", "cc_telephone")

    # Fragmentos de URL que identifican un Libro de Reclamaciones, tanto en la landing como
    # en la URL del form: chevrolet.com.pe/libro-reclamaciones-virtual (inserto) y
    # gm_front/form/form-reclamos (suelto).
    _LIBRO_RECLAMACIONES_URL_HINTS = ("libro-reclamaciones", "reclamos", "reclamaciones")




    def fill_form_fields_auto_step(self, form_data):
        """
        Motor unificado: completa solo campos visibles, avanza con Siguiente mientras exista,
        luego modelo/kit final, términos y captura. Funciona en 1 paso o multipaso sin configuración extra.
        """
        current_ss_number = self.ss_counter
        solo_verificar_visual = bool(self.config.get("solo_verificar_visual", False) or self.config.get("no_enviar_lead", False))

        dependencies = {
            "models": "kits[]",
            "model": "kits[]",
            "region": "city",
            "city": "dealer",
        }
        max_iter = int(self.config.get("auto_step_max_iterations", 15))

        # Guardar form_data para que _auto_fill_unmapped_dropdowns pueda usarlo
        self._current_form_data = form_data or {}

        # Para forms sin iframe (gm_front y similares React/SPA): esperar a que el
        # framework monte los componentes antes de escanear el DOM.
        _is_standalone = not bool(getattr(self, "expected_form_url", ""))
        if _is_standalone:
            try:
                from selenium.webdriver.support.ui import WebDriverWait as _WDW
                _WDW(self.driver, 8).until(
                    lambda d: bool(
                        d.find_elements(By.CSS_SELECTOR,
                            "input:not([type='hidden']):not([type='submit']):not([type='button']), select"
                        )
                    )
                )
            except Exception:
                time.sleep(2)

        # Detectar y mapear campos nuevos antes de comenzar
        try:
            self._campos_nuevos_detectados = []
            self._discover_and_report_unmapped_fields()
        except Exception as _disc_err:
            print(f"Auto-discovery: error no crítico — {_disc_err}")

        # Sembrar valores de prueba en IDs dinámicos para los campos recién detectados
        # (regex de la regla de validación para inputs; opciones vivas para selects).
        # El Excel siempre gana; nunca pisa lo que el usuario ya cargó a mano.
        try:
            self._sembrar_valores_campos_detectados()
        except Exception as _seed_err:
            print(f"Autovalores: error no crítico — {_seed_err}")

        # Formularios "2.0" (Adobe AEM Adaptive Form): IDs con panel volátil → se
        # llena por keyword semántico del id/label en vez de ID fijo del mapping.
        self._is_aem = self._is_aem_adaptive_form()
        if self._is_aem:
            print("🧩 [DEBUG] Formulario AEM Adaptive detectado → llenado por keyword semántico")
            # Cerrar cookies antes de llenar (también en estos forms 2.0)
            try:
                self.handle_cookie_popups()
            except Exception:
                pass

        for iteration in range(max_iter):
            paso = iteration + 1
            # Captura del paso VACÍO (para pasos posteriores; el paso 1 ya lo capturó el flujo
            # principal como form_vacio antes del clic vacío).
            if iteration > 0 and self.screenshot_manager:
                try:
                    self.screenshot_manager.take_form_screenshot(
                        current_ss_number, f"vacio_paso{paso}", full_page=True)
                    print(f"Captura form_vacio_paso{paso} tomada")
                except Exception:
                    pass
            # Clic preliminar para forzar validación y activar mensajes de error de este paso
            try:
                if solo_verificar_visual:
                    raise Exception("Modo 'No enviar lead' activo — omitiendo click preliminar.")
                # Buscar el botón Siguiente o Enviar visible en este paso.
                # Si el CTA "Siguiente" YA está visible, se clickea en vacío para arrojar los
                # mensajes de error antes de llenar. Si NO está visible (CTA gated tras un campo
                # obligatorio, ej. Chevrolet Exonerados: sin modelo no hay botón), boton_accion
                # queda None → se llena primero, el botón aparece y se avanza más abajo.
                boton_accion = self._find_next_button()
                es_submit = False
                if not boton_accion:
                    boton_accion, _ = self._resolve_submit_button(wait_seconds=1)
                    es_submit = boton_accion is not None

                # Si el botón es ENVIAR y el form no tiene ningún campo obligatorio, el clic
                # preliminar NO dispara validaciones: manda el formulario vacío y genera un
                # lead basura (ej. el Libro de Reclamaciones de Perú, donde todos los campos
                # son voluntarios). En ese caso no se clickea: se llena y recién ahí se envía.
                if es_submit and not self._tiene_campos_obligatorios():
                    print("⚠️ [DEBUG] El form no tiene campos obligatorios — se omite el clic "
                          "preliminar sobre Enviar (lo enviaría vacío).")
                    boton_accion = None

                if boton_accion and boton_accion.is_displayed() and boton_accion.is_enabled():
                    print("⚡ [DEBUG] Clic preliminar sobre botón de acción para forzar validaciones antes de rellenar...")
                    try:
                        boton_accion.click()
                    except Exception:
                        self.driver.execute_script("arguments[0].click();", boton_accion)
                    time.sleep(1.0)  # Esperar a que se pinten/activen los mensajes de error
                    self._detectar_checkboxes_con_error()

                    # Captura de errores de este paso. En el paso 1 de un form de un solo paso ya
                    # la tomó el bloque de "click enviar vacío" (_errores_ss_taken).
                    if self.screenshot_manager and not (iteration == 0 and getattr(self, "_errores_ss_taken", False)):
                        _sufijo = "errores" if (iteration == 0 and not self._has_next_button()) else f"errores_paso{paso}"
                        self.screenshot_manager.take_form_screenshot(
                            current_ss_number, _sufijo, full_page=True)
                        self._errores_ss_taken = True
                        print(f"Captura form_{_sufijo} tomada")
            except Exception as _e:
                print(f"⚠️ No se pudo realizar clic preliminar de validación: {_e}")

            if getattr(self, "_is_aem", False):
                self._fill_aem_by_semantic_id(form_data)
            else:
                self._fill_visible_fields_from_mapping(form_data, dependencies)
                self._record_model_from_url_if_missing()

            if solo_verificar_visual:
                print("⚠️ [DEBUG] Llenado parcial activo: deteniendo tras primer paso.")
                break

            # Radios y checkboxes DEL PASO EN CURSO. Antes sólo se marcaban al final del
            # formulario, así que un paso intermedio que depende de un radio no se podía
            # completar y el form no dejaba avanzar. Es el caso del selector de color de
            # electricos-final (Brasil): los colores son radios ocultos por CSS con un
            # <label for> encima, no elementos decorativos.
            try:
                self._handle_terms_checkboxes()
            except Exception as _e:
                print(f" Radios/checkboxes del paso {getattr(self, '_current_step', 1)}: {_e}")

            # Antes de dejar atrás el paso: un dropdown que quedó en su placeholder no está
            # elegido. En un form multi-paso el paso anterior puede desaparecer del DOM, así
            # que si no se mira acá el chequeo del submit final ya no lo alcanza.
            self._registrar_dropdowns_en_placeholder()

            if not self._has_next_button():
                break

            # Form multi-paso: captura del paso ya completado antes de pasar al siguiente
            if self.screenshot_manager:
                self.screenshot_manager.take_form_screenshot(
                    current_ss_number, f"completado_paso{paso}", full_page=True)
                print(f"Captura form_completado_paso{paso} tomada")

            sig_before = self._dom_signature_visible_mapping()
            if not self._click_next_button("auto"):
                print(" auto_step: no hay botón Siguiente; finalizando bucle de pasos")
                break

            self._current_step += 1
            time.sleep(1.5)
            stuck = True
            for _ in range(4):
                if self._dom_signature_visible_mapping() != sig_before:
                    stuck = False
                    break
                time.sleep(0.75)
            if stuck:
                msg = (
                    "auto_step: el formulario no avanzó tras clic en Siguiente "
                    "(DOM sin cambios visibles). Revisar selectores o validaciones."
                )
                print(f" ERROR: {msg}")
                self._log(f"STUCK en iteracion {iteration}: {msg}")
                raise RuntimeError(msg)
        else:
            raise RuntimeError(f"auto_step: se alcanzó el máximo de iteraciones ({max_iter})")

        if solo_verificar_visual:
            self.reposition_to_form(self.expected_form_url)
            _last_step = int(getattr(self, "_current_step", 1) or 1)
            _stage_fin = f"completado_paso{_last_step}" if _last_step > 1 else "completado"
            form_completado_name = self.screenshot_manager.fname("form", _stage_fin, current_ss_number)
            self.screenshot_manager.take_form_screenshot(current_ss_number, _stage_fin, full_page=True)
            print("Captura 2/3: Formulario completado (Verificación visual - parcial)")
            return form_completado_name

        self._finalize_model_kit_on_last_step(form_data)
        # Rellenar requeridos visibles sin dato (ej. Rua/Número/Data de Nascimento) con
        # valores sintéticos, para no quedar con campos obligatorios vacíos al enviar.
        try:
            self._fill_unmapped_required_fields()
        except Exception as _e:
            print(f" Auto-relleno de requeridos: error no crítico — {_e}")
        self._handle_terms_checkboxes()
        # Antes de la captura: limpiar los errores que quedaron pintados en campos que ya
        # están completos (si no, la captura muestra falsos errores).
        self._revalidar_campos_llenos()

        self.reposition_to_form(self.expected_form_url)
        # Si el form fue multipaso, el 'completado' final es el ÚLTIMO paso: nombrarlo con su
        # número (completado_paso3) para que sea consistente con completado_paso1/paso2 y no
        # quede ambiguo. Para forms de 1 paso queda 'completado' a secas.
        _last_step = int(getattr(self, "_current_step", 1) or 1)
        _stage_fin = f"completado_paso{_last_step}" if _last_step > 1 else "completado"
        form_completado_name = self.screenshot_manager.fname("form", _stage_fin, current_ss_number)
        self.screenshot_manager.take_form_screenshot(current_ss_number, _stage_fin, full_page=True)
        print(f"Captura 2/3: Formulario completado ({_stage_fin})")
        return form_completado_name

    def fill_form_fields(self, form_data):
        """Llena el formulario con detección automática de pasos (un solo flujo)."""
        if getattr(self, "_gm_wrapped_active", False):
            return self._fill_gm_wrapped_dom(form_data)
        return self.fill_form_fields_auto_step(form_data)

    def _is_placeholder_text(self, option_text):
        """Detecta textos de placeholder en español/portugués (y variantes comunes)."""
        normalized = self._normalize_text(option_text)
        if not normalized:
            return True

        placeholder_keywords = (
            "seleccione", "selecciona", "seleccionar", "seleccion",
            "selecione", "selecionar", "selecao", "selecao",
            "escolha", "escolher", "escolhe",
            "elija", "elegir", "opcao", "opcoes", "opcion", "opciones",
            "porfavor", "favor", "obrigatorio", "required",
            "select", "choose", "please"
        )

        return any(keyword in normalized for keyword in placeholder_keywords)







    def _has_visible_required_field(self):
        """Indica si todavía queda visible algún campo relevante del formulario actual."""
        candidate_ids = []

        for field_config in self.field_mapping or []:
            field_id = field_config.get("id")
            if isinstance(field_id, list):
                candidate_ids.extend(fid for fid in field_id if fid)
            elif field_id:
                candidate_ids.append(field_id)

        required_fields = ((self.country_fields or {}).get("required_fields") or [])
        for field_id in required_fields:
            if field_id:
                candidate_ids.append(field_id)

        seen = set()
        for field_id in candidate_ids:
            normalized_id = self._normalize_field_id(field_id)
            if not normalized_id or normalized_id in seen:
                continue
            seen.add(normalized_id)

            if self._element_exists_by_id(normalized_id) and self._is_visible(By.ID, normalized_id):
                return True

        return False


    def _select_purchase_date_radio(self, desired_value):
        """Selecciona una opción de radio para 'estimated-date-purchase' si existe.

        Retorna True si se seleccionó, False si falló con radios presentes y
        None si no hay radios (para que el flujo continue con el select/input).
        """
        try:
            radios = self.driver.find_elements(By.CSS_SELECTOR, "input[type='radio'][name='estimated-date-purchase']")
            radios = [radio for radio in radios if radio.is_displayed()]
            if not radios:
                return None

            normalized_value = (desired_value or "").strip().lower()
            
            # Si el Excel no pide un valor específico y ya hay un radio seleccionado, conservarlo
            already_selected = next((r for r in radios if r.is_selected()), None)
            if already_selected and not normalized_value:
                desc = already_selected.get_attribute("title") or already_selected.get_attribute("value") or "opción"
                print(f" Fecha estimada (radio) ya seleccionada ({desc}), se conserva")
                return True

            target_radio = None

            if normalized_value:
                # Normalizar (sin acentos, sin espacios/nbsp) para que "1 mes" del Excel
                # matchee un label "1&nbsp;mes" del form. Match exacto primero, luego contiene.
                norm_desired = self._normalize_text(desired_value)

                def _radio_candidates(radio):
                    texts = [
                        radio.get_attribute("value"),
                        radio.get_attribute("title"),
                        radio.get_attribute("aria-label"),
                    ]
                    rid = radio.get_attribute("id")
                    if rid:
                        try:
                            texts.append(self.driver.find_element(
                                By.CSS_SELECTOR, f"label[for='{rid}']").text)
                        except Exception:
                            pass
                    try:
                        texts.append(radio.find_element(By.XPATH, "./ancestor::label[1]").text)
                    except Exception:
                        pass
                    return [self._normalize_text(t) for t in texts if t]

                radios_norm = [(radio, _radio_candidates(radio)) for radio in radios]
                for radio, cands in radios_norm:  # 1) match exacto normalizado
                    if norm_desired and any(c == norm_desired for c in cands):
                        target_radio = radio
                        break
                if not target_radio:  # 2) fallback: contiene
                    for radio, cands in radios_norm:
                        if norm_desired and any(norm_desired in c for c in cands):
                            target_radio = radio
                            break

                if target_radio:
                    print(f" Fecha estimada (radio) seleccionada: {desired_value}")
                else:
                    print(f" No se encontró radio que coincida con '{desired_value}', seleccionando aleatorio...")

            if not target_radio:
                enabled_radios = [radio for radio in radios if radio.is_enabled()]
                if not enabled_radios:
                    print(" No hay radios habilitados para fecha estimada")
                    return False
                target_radio = random.choice(enabled_radios)
                descripcion = target_radio.get_attribute("title") or target_radio.get_attribute("value") or "opción"
                print(f"🎲 Fecha estimada (radio) auto-seleccionada: {descripcion}")
            else:
                descripcion = target_radio.get_attribute("title") or target_radio.get_attribute("value") or (desired_value or "opción")

            self._scroll_element_into_view(target_radio)
            try:
                target_radio.click()
            except Exception:
                self.driver.execute_script("arguments[0].click();", target_radio)

            self.driver.execute_script(
                "arguments[0].dispatchEvent(new Event('change', { bubbles: true }));"
                "arguments[0].dispatchEvent(new Event('input', { bubbles: true }));",
                target_radio
            )
            self._record_field_value("estimated-date-purchase", descripcion)
            return True
        except Exception as e:
            print(f" Error seleccionando fecha estimada (radios): {e}")
            return False

    def _fill_purchase_date_field(self, value, field_name="Fecha estimada"):
        """Gestiona el campo de fecha estimada con radios, select o input."""
        print(f" Intentando llenar {field_name} con valor: '{value}' (vacío: {not value})")
        
        try:
            # Intentar con radios primero
            radio_result = self._select_purchase_date_radio(value)
            if radio_result is True:
                print(f" {field_name} completado exitosamente con radio")
                return True
            if radio_result is False:
                print(f" {field_name} falló con radios")
                return False
            
            # Si no hay radios (None), intentar con select
            print(f" No hay radios para {field_name}, intentando select...")
            success = self.safe_select_option_if_visible("estimated-date-purchase", value, field_name)
            if success:
                print(f" {field_name} completado exitosamente con select")
                return True
            
            # Si el select falló, intentar como input de texto
            print(f" No se pudo seleccionar {field_name} como select, intentando como input...")
            element = WebDriverWait(self.driver, 5).until(
                EC.element_to_be_clickable((By.ID, "estimated-date-purchase"))
            )
            element.clear()
            if value:
                element.send_keys(value)
                print(f" {field_name} completado como texto: {value}")
            else:
                print(f" {field_name} es input de texto pero valor está vacío")
            return True
        except Exception as e:
            print(f" Error con campo {field_name}: {e}")
            return False


    
    def _scrollear_a_iframe_sin_cargar(self, expected_form_url):
        """Lleva a la vista el iframe del form que todavía no cargó (tiene data-src y no src).
        Algunas landings (ej. chevrolet.com.ar) le ponen el src recién cuando entra en
        pantalla; si nadie scrollea hasta él, el form nunca aparece."""
        try:
            self.driver.switch_to.default_content()
            self.driver.execute_script("""
                var esperado = (arguments[0] || '').toLowerCase().split('?')[0];
                var gm = /gm_forms|gm_formns|gm_front|gm_admin/i;
                var lista = document.querySelectorAll('iframe[data-src]');
                for (var i = 0; i < lista.length; i++) {
                    var f = lista[i], ds = (f.getAttribute('data-src') || '').trim();
                    if (f.getAttribute('src') || !ds) continue;
                    if (gm.test(ds) || (esperado && ds.toLowerCase().indexOf(esperado) >= 0)) {
                        f.scrollIntoView({block: 'center'});
                        return;
                    }
                }""", expected_form_url or "")
        except Exception:
            pass

    def find_and_position_to_form(self, expected_form_url):
        """Encuentra el iframe del formulario y posiciona el viewport sobre él.
        Usa 3 intentos: el primero espera activamente el iframe específico; el segundo
        hace pre-scroll para activar lazy-loading antes de reintentar; el tercero espera
        un poco más por si la landing es lenta (Firefox a veces tarda en poner el src)."""
        expected_form_url = self._sanitize_url(expected_form_url)
        if not isinstance(expected_form_url, str):
            expected_form_url = str(expected_form_url or "").strip()
        else:
            expected_form_url = expected_form_url.strip()
        if not expected_form_url:
            return None

        # Siempre se busca en la landing. Tras el error de event_id el driver quedaba adentro
        # del iframe del form y se tomaba un iframe de ahí adentro (un pixel de doubleclick)
        # como "Form URL encontrada".
        try:
            self.driver.switch_to.default_content()
        except Exception:
            pass

        _url = expected_form_url

        def _find_gm_now(d):
            """Devuelve el iframe GM (o el que matchea expected) si YA está en el DOM, si no None."""
            try:
                iframes = d.find_elements(By.TAG_NAME, "iframe")
            except Exception:
                return None
            cand, _es_gm = self._pick_gm_iframe(iframes, expected_url=_url)
            # Solo aceptar en la espera si es GM o matchea el esperado; el fallback "primer
            # iframe visible" se resuelve más tarde en el loop principal (marca mismatch).
            if cand is not None and (_es_gm or (_url and _url.lower() in self._iframe_src_of(cand).lower())):
                return cand
            return None

        # Esperar el iframe GM del formulario (no cualquier iframe). Espera corta el primer
        # intento para ser rápido; si no aparece, pre-scroll (footer) y reintento. El tercero
        # es para landings lentas: en Firefox el form de Cadillac Vistiq tardó más de los
        # ~17 s de los dos primeros y la fila quedó como FORM NO INSERTO con el form ahí.
        _esperas = (6, 8, 12)
        max_attempts = len(_esperas)
        for attempt in range(max_attempts):
            try:
                _wait_s = _esperas[attempt]
                if attempt == 2:
                    print("El form todavía no aparece, se espera un poco más (landing lenta)...")
                try:
                    target_iframe = WebDriverWait(self.driver, _wait_s).until(_find_gm_now)
                except TimeoutException:
                    target_iframe = None

                if not target_iframe:
                    if attempt == 1:
                        self._scrollear_a_iframe_sin_cargar(_url)
                    elif attempt == 0:
                        try:
                            self.pre_scroll_for_dynamic_content()
                        except Exception:
                            pass
                        # Iframe que la landing carga recién al verlo (data-src sin src):
                        # scrollear hasta él, como haría una persona, y esperar que cargue.
                        self._scrollear_a_iframe_sin_cargar(_url)
                        time.sleep(3)
                    continue

                # Posicionar viewport sobre el iframe
                location = target_iframe.location
                viewport_height = self.driver.execute_script("return window.innerHeight")
                element_y = location['y']
                if element_y > viewport_height:
                    scroll_amount = element_y - (viewport_height * 0.3)
                    self.driver.execute_script(f"window.scrollTo(0, {scroll_amount});")
                else:
                    scroll_amount = element_y - 100
                    if scroll_amount > 0:
                        self.driver.execute_script(f"window.scrollTo(0, {scroll_amount});")

                time.sleep(1)
                # Registrar URLs en screenshot_manager para el banner
                _found_src = target_iframe.get_attribute("src") or ""
                if self.screenshot_manager:
                    self.screenshot_manager.url_form_esperado   = expected_form_url
                    self.screenshot_manager.url_form_encontrado = _found_src
                self._url_form_encontrado = _found_src
                return target_iframe

            except Exception as e:
                print(f"find_and_position_to_form intento {attempt + 1}: {e}")
                if attempt < max_attempts - 1:
                    time.sleep(1)

        return None
    
    def _entrar_al_iframe(self, iframe):
        """Pasa el driver al iframe del formulario.

        Es un método aparte para que un motor que no puede entrar al iframe lo reemplace:
        el iPhone de BrowserStack (Safari bloquea entrar a un iframe de otro dominio) se
        queda en la landing y llena el form por la capa nativa del dispositivo.
        """
        self.driver.switch_to.frame(iframe)

    def wait_for_form_ready_in_iframe(self, timeout=3):
        """Espera a que el formulario dentro del iframe esté completamente listo"""
        try:
            WebDriverWait(self.driver, timeout).until(
                lambda d: d.execute_script("return document.readyState") == "complete"
            )
            time.sleep(0.3)
        except Exception as e:
            print(f"Error en wait_for_form_ready_in_iframe: {e}")




    def _maybe_click_raq_cta(self, *urls):
        """Brasil RAQ (solicitar-contato / raq / raq-revamp): tiene una pantalla previa con un CTA
        que hay que clickear para llegar al formulario. Aplica tanto si el RAQ viene dentro del
        iframe de una landing como si la URL del form se corre suelta. En /gm_front/form/raq hay
        dos CTA "Solicitar Contato": se elige el de vehículos a combustión (href="#"), no el de
        eléctricos que navega a otra URL.
        raq-eletricos NO tiene esa pantalla."""
        from osocio.utils.brazil_raq_cta import click_brazil_raq_cta

        click_brazil_raq_cta(
            self.driver,
            self.config.get("pais", ""),
            urls,
            log_cb=lambda message, _level="info": print(message),
        )

    # Landing de eléctricos de Brasil: es a donde tiene que apuntar el CTA "Formulário"
    # de la card "Veículos elétricos" dentro del RAQ de solicitar-contato.
    _CTA_ELETRICOS_URL = "https://www.chevrolet.com.br/eletrico/solicitar-contato"


    def _slug_for(self, landing_url, form_url):
        """Slug corto y legible para nombrar las capturas de un form (siempre el mismo para el
        mismo form). Toma el último segmento significativo de la URL del form (o de la landing),
        p.ej. '.../gm_front/form/flotas-pesados?model=...' → 'flotas-pesados'."""
        from urllib.parse import urlsplit
        for url in (form_url or "", landing_url or ""):
            try:
                path = urlsplit(str(url)).path
            except Exception:
                path = ""
            segs = [s for s in path.split("/") if s and s.lower() not in ("form", "forms", "gm_front", "gm_forms", "gm_admin")]
            if segs:
                slug = segs[-1]
                # Limpiar a algo apto para nombre de archivo.
                slug = "".join(c if (c.isalnum() or c in "-_") else "-" for c in slug).strip("-_")
                slug = slug.lower()[:30].strip("-_")
                if slug:
                    return slug
        return ""

    def _detect_landing_error(self, landing_url):
        """Detecta si la landing devolvió 404 / página no encontrada. Heurística por título y
        encabezados visibles (Selenium no expone el status HTTP directamente). Devuelve un
        texto con el motivo, o '' si la landing cargó bien."""
        patterns = (
            "404", "not found", "page not found",
            "no encontrada", "no encontrado", "no existe",
            "não encontrada", "nao encontrada", "não encontrado", "nao encontrado",
        )
        try:
            title_raw = self.driver.title or ""
        except Exception:
            title_raw = ""
        title = title_raw.lower()
        for p in patterns:
            if p in title:
                return f"Landing 404 / no encontrada (título: {title_raw[:80]!r})"
        try:
            heads = self.driver.execute_script(
                "return Array.prototype.slice.call(document.querySelectorAll('h1,h2'),0,6)"
                ".map(function(e){return (e.innerText||'');}).join(' | ').toLowerCase();"
            ) or ""
        except Exception:
            heads = ""
        for p in patterns:
            if p in heads:
                return f"Landing 404 / no encontrada (encabezado contiene '{p}')"
        return ""

    # Landings sin form propio: el form está detrás de uno o más CTAs. En cada paso se elige
    # al azar un tab (si hay) y un CTA visible, y se verifica que lleve a una página cuyo path
    # cumpla `destino` (regex). Al final el flujo normal compara el form de esa página con el
    # del Excel. `landing`: la URL de la matriz, sin protocolo ni www.
    _MONTANA_ACC = "/picapes/chevrolet-montana/acessorios"
    _SONIC_ACC = "/suvs/sonic/acessorios"
    _LANDINGS_CON_CTA = (
        # Argentina, Kits de mantenimiento: tab (Todos / Autos / SUVs / Pick Ups) + "Solicitá".
        {"landing": "chevrolet.com.ar/kits-mantenimiento", "pasos": (
            {"tabs": "li.gb-tab-button[data-dtm='intro']",
             "cta": "a[href*='/kits-mantenimiento/formulario']",
             "destino": r"/kits-mantenimiento/formulario$"},)},
        # Brasil, accesorios: "Saber mais" (una categoría) y "Tenho interesse" -> /formulario.
        {"landing": "chevrolet.com.br" + _MONTANA_ACC, "pasos": (
            {"cta": f"a[title='Saber mais'][href^='{_MONTANA_ACC}/']",
             "destino": _MONTANA_ACC + r"/(?!formulario$)[^/]+$"},
            {"cta": f"a[title='Tenho interesse'][href*='{_MONTANA_ACC}/formulario']",
             "destino": _MONTANA_ACC + r"/formulario$"})},
        {"landing": "chevrolet.com.br" + _MONTANA_ACC + "/aparencia", "pasos": (
            {"cta": f"a[title='Tenho interesse'][href*='{_MONTANA_ACC}/formulario']",
             "destino": _MONTANA_ACC + r"/formulario$"},)},
        {"landing": "chevrolet.com.br" + _SONIC_ACC, "pasos": (
            {"cta": f"a[title='Saber mais'][href^='{_SONIC_ACC}/']",
             "destino": _SONIC_ACC + r"/(?!formulario$)[^/]+$"},
            {"cta": f"a[title='Tenho interesse'][href*='{_SONIC_ACC}/formulario']",
             "destino": _SONIC_ACC + r"/formulario$"})},
        # Ecuador, exonerados / proceso: el CTA lleva al form de la landing principal.
        {"landing": "chevrolet.com.ec/programas-nuevos-caminos-exonerados/proceso", "pasos": (
            {"cta": "a[href*='/programas-nuevos-caminos-exonerados#form']",
             "destino": r"/programas-nuevos-caminos-exonerados$"},)},
        # Brasil, Trailblazer: la matriz anota "(dentro de un pop-up)". Ese form (Midnight)
        # está en el modal que abre "Tenho interesse"; sin la nota, es el form de la página.
        {"landing": "chevrolet.com.br/suvs/novo-trailblazer", "popup": True, "pasos": (
            {"cta": "a[title='Tenho interesse'][data-gb-modal-id]", "modal": True},)},
    )

    def _seguir_cta(self, cta):
        """Entra por el CTA haciéndole click (lo que haría el usuario)."""
        self.driver.execute_script("arguments[0].scrollIntoView({block:'center'}); arguments[0].click();", cta)

    @staticmethod
    def _separar_nota_de_landing(landing_url):
        """La matriz a veces anota algo después de la URL: "https://… (dentro de un pop-up)".
        Devuelve (url, nota)."""
        m = re.match(r"\s*(\S+)\s+\(?(.*?)\)?\s*$", landing_url or "")
        return (m.group(1), m.group(2)) if m else ((landing_url or "").strip(), "")

    @classmethod
    def _regla_cta_de_landing(cls, landing_url):
        limpia, nota = cls._separar_nota_de_landing(landing_url)
        popup = bool(re.search(r"pop.?up", nota, re.I))
        url = re.sub(r"^https?://(www\.)?", "", limpia.split("?")[0].split("#")[0].lower()).rstrip("/")
        return next((r for r in cls._LANDINGS_CON_CTA
                     if url == r["landing"] and r.get("popup", False) == popup), None)

    # Si un camino no llega al form (ej. BR Montana accesorios: "Saber mais" → /pacotes, que
    # no tiene "Tenho interesse"), se vuelve a la landing y se prueba por otro CTA del primer
    # paso. Tope para no recorrer la página entera.
    _MAX_CTAS_A_PROBAR = 6

    def _esperar_pagina_lista(self):
        try:
            WebDriverWait(self.driver, 10).until(
                lambda d: d.execute_script("return document.readyState") in ("interactive", "complete"))
        except Exception:
            pass
        time.sleep(0.5)
        self.handle_cookie_popups()

    def _recorrer_pasos_cta(self, pasos, ya_probados):
        """Hace los pasos de la regla una vez. En el primer paso no elige los CTAs (por href)
        de `ya_probados`. Devuelve (problema, href del CTA del primer paso): problema "" si
        llegó; href None si el primer paso no tenía ningún CTA para elegir."""
        from urllib.parse import urlparse
        primer_href = None
        for i, paso in enumerate(pasos):
            if paso.get("tabs"):
                tabs = [t for t in self.driver.find_elements(By.CSS_SELECTOR, paso["tabs"]) if t.is_displayed()]
                if tabs:
                    tab = random.choice(tabs)
                    nombre_tab = (tab.text or "").strip()
                    self.driver.execute_script(
                        "arguments[0].scrollIntoView({block:'center'}); arguments[0].click();", tab)
                    time.sleep(0.8)
                    print(f"CTA de landing: tab '{nombre_tab}'")
            ctas = self.driver.find_elements(By.CSS_SELECTOR, paso["cta"])
            visibles = [c for c in ctas if c.is_displayed()] or ctas
            if i == 0 and ya_probados:
                visibles = [c for c in visibles if (c.get_attribute("href") or "") not in ya_probados]
            if not visibles:
                return (f"No se encontró ningún CTA ({paso['cta']}) en {self.driver.current_url}",
                        primer_href)
            cta = random.choice(visibles)
            if i == 0:
                primer_href = cta.get_attribute("href") or ""
            detalle = (cta.get_attribute("data-dtm") or cta.get_attribute("title") or cta.text or "").strip()
            if paso.get("modal"):
                # Abre un modal en la misma página: esperar a que aparezca un iframe nuevo.
                antes = len(self.driver.find_elements(By.TAG_NAME, "iframe"))
                self.driver.execute_script("arguments[0].scrollIntoView({block:'center'}); arguments[0].click();", cta)
                try:
                    WebDriverWait(self.driver, 10).until(
                        lambda d: len(d.find_elements(By.TAG_NAME, "iframe")) > antes)
                except Exception:
                    pass
                time.sleep(1.5)
                print(f"CTA de landing '{detalle}' → modal abierto")
                continue
            self._seguir_cta(cta)

            def llego(d):
                return re.search(paso["destino"], urlparse(d.current_url or "").path.lower().rstrip("/"))
            try:
                WebDriverWait(self.driver, 15).until(llego)
            except Exception:
                return (f"El CTA '{detalle}' no llevó a {paso['destino']} "
                        f"(quedó en {self.driver.current_url})", primer_href)
            print(f"CTA de landing '{detalle}' → {self.driver.current_url}")
            self._esperar_pagina_lista()
        return "", primer_href

    def _entrar_por_cta_de_landing(self, landing_url):
        regla = self._regla_cta_de_landing(landing_url)
        if regla is None:
            return
        try:
            inicio = self.driver.current_url
            probados, problema = [], ""
            for intento in range(self._MAX_CTAS_A_PROBAR):
                if intento:
                    print(f"↺ Ese camino no llegó al form: se prueba por otro CTA (intento {intento + 1})")
                    self.driver.get(inicio)
                    self._esperar_pagina_lista()
                nuevo_problema, href = self._recorrer_pasos_cta(regla["pasos"], set(probados))
                if not nuevo_problema:
                    self.pre_scroll_for_dynamic_content()
                    return
                if href is None and probados:
                    break   # ya no quedan CTAs sin probar en el primer paso
                problema = nuevo_problema
                if not href:
                    break   # el primer paso no tiene CTA (o no tiene href): no hay otro camino
                probados.append(href)
            if len(probados) > 1:
                nombres = ", ".join(h.rstrip("/").rsplit("/", 1)[-1] for h in probados)
                problema = (f"Se probaron {len(probados)} caminos ({nombres}) y ninguno llegó al form. "
                            f"Último: {problema}")
            self._landing_issue = problema
            print(f"⚠ {self._landing_issue}")
        except Exception as e:
            self._landing_issue = f"No se pudo entrar por el CTA de la landing: {e}"
            print(f"⚠ {self._landing_issue}")

    def process_landing_page(self, landing_url, ss_counter, take_screenshot=True):
        """Procesa la página de destino inicial"""
        try:
            self.driver.switch_to.default_content()
        except Exception:
            pass
        landing_con_nota = landing_url
        landing_url, _nota = self._separar_nota_de_landing(self._sanitize_url(landing_url))
        self.driver.get(landing_url)

        # Detección de landing rota (404 / página no encontrada): se marca para el Excel.
        try:
            _issue = self._detect_landing_error(landing_url)
            if _issue:
                self._landing_issue = _issue
                print(f"⚠ Landing con problema: {_issue}")
        except Exception:
            pass

        # Tras navegar, el sitio suele re-activar la ventana → re-aplicar 'sin foco' (background).
        try:
            from osocio.core.browser_manager import reapply_background_no_activate
            reapply_background_no_activate(self.driver)
        except Exception:
            pass

        self.handle_cookie_popups()

        try:
            # "interactive" alcanza: con page_load_strategy="eager" el DOM ya está armado ahí;
            # "complete" puede tardar mucho más porque incluye trackers/pixels de terceros de fondo.
            WebDriverWait(self.driver, 8).until(
                lambda d: d.execute_script("return document.readyState") in ("interactive", "complete")
            )
        except:
            pass

        extra_wait = 1.5 if self.config.get('headless', False) else 0.4
        time.sleep(extra_wait)

        self.pre_scroll_for_dynamic_content()

        # En headless el JS necesita más tiempo para procesar los eventos de scroll e inyectar el iframe
        if self.config.get('headless', False):
            time.sleep(3)

        # gm_front (React SPA): esperar a que los componentes monten tras el scroll
        if "gm_front" in (landing_url or "").lower():
            time.sleep(3)

        self.handle_cookie_popups()

        # Chevrolet Brasil: la landing es un selector de canal; hay que entrar al formulario primero
        # (RAQ revamp usa el mismo #contact-by-form pero DENTRO del iframe del form, no acá en el
        # top-level — ver el bloque en find_and_position_to_form, después de cambiar de contexto.)
        if "chevrolet.com.br/solicitar-contato" in landing_url:
            try:
                btn = WebDriverWait(self.driver, 10).until(
                    EC.element_to_be_clickable((By.ID, "contact-by-form"))
                )
                self.driver.execute_script("arguments[0].click();", btn)
                WebDriverWait(self.driver, 15).until(
                    lambda d: d.execute_script("return document.readyState") == "complete"
                )
                time.sleep(2)
                self.handle_cookie_popups()
                print("Chevrolet BR: click en #contact-by-form OK")
            except Exception as e:
                print(f"Chevrolet BR: no se encontró #contact-by-form — {e}")

        self._entrar_por_cta_de_landing(landing_con_nota)

        form_inserto_name =self.screenshot_manager.fname("landing", "inicial", ss_counter) if self.screenshot_manager else f"landing_inicial_{ss_counter}.png"
        if take_screenshot:
            self.screenshot_manager.url_landing = landing_url
            self.screenshot_manager.take_landing_screenshot(ss_counter, "inicial")
            print("Captura 1/3: Formulario inserto en landing")

        return form_inserto_name

    def _submit_button_css_selectors(self):
        cid = self._GUIDE_SUBMIT_CONTAINER_ID
        wpre = self._GUIDE_SUBMIT_WIDGET_ID_PREFIX
        return (
            f'div[id="{cid}"] button[type="submit"]',
            f'[id^="{cid}"] button[type="submit"]',
            f'button#{wpre}widget',
            f'button[id^="{wpre}"][id$="_widget"]',
            'button[name="guideContainer-rootPanel-guidebutton___jqName"]',
            'button[type="submit"][aria-label="Enviar"]',
            "button.submit-button.stat-button-link",
            "button.btn-visid-submit.stat-button-link",
            "button[type='button'][class*='submit']",
            "button[class*='submit']",
            "button[id*='guidebutton']",
            "button[name*='guidebutton']",
            "[id*='guidebutton'] button",
            "input[type='submit']",
        )


    def _describir_errores_visuales(self) -> str:
        """Devuelve todos los errores visuales con campo asociado: 'campo: mensaje, ...'"""
        try:
            errores = self.driver.find_elements(
                By.XPATH,
                "//*[contains(@class,'error') or contains(@style,'red') or contains(@class,'invalid')]"
            )
            # El selector es muy amplio a propósito (cubre mensajes de error de forms muy
            # distintos entre países), pero eso mismo hace que agarre falsos positivos SIN
            # texto real: el asterisco rojo que marca un campo obligatorio (siempre presente,
            # haya o no error), separadores, íconos con una sola letra, etc. Un mensaje de
            # error de verdad siempre tiene una palabra de al menos 3 letras — un símbolo
            # suelto no. Esto pasaba sobre todo en corridas con muchos leads seguidos: el
            # sitio se pone más lento, la espera de la confirmación (TY) se agota en un envío
            # que en realidad iba a terminar bien, y entonces este chequeo corría y encontraba
            # el asterisco de "obligatorio" en vez de un error real.
            _tiene_texto_real = re.compile(r"[A-Za-zÀ-ÿ]{3,}")
            errores_visibles = [
                e for e in errores
                if e.is_displayed() and e.text.strip() and _tiene_texto_real.search(e.text)
            ]
        except Exception:
            return ""
        if not errores_visibles:
            return ""
        partes = []
        vistos = set()
        for err_el in errores_visibles:
            texto = err_el.text.strip()
            if texto in vistos:
                continue
            vistos.add(texto)
            campo = ""
            try:
                campo = self.driver.execute_script("""
                    var el = arguments[0];
                    var parent = el.parentElement;
                    for (var i = 0; i < 4 && parent; i++) {
                        var inp = parent.querySelector('input,select,textarea');
                        if (inp) { return inp.id || inp.name || inp.getAttribute('placeholder') || ''; }
                        var lbl = parent.querySelector('label');
                        if (lbl && lbl.textContent.trim()) { return lbl.textContent.trim(); }
                        parent = parent.parentElement;
                    }
                    return '';
                """, err_el) or ""
            except Exception:
                pass
            partes.append(f'{campo}: "{texto}"' if campo else f'"{texto}"')
        return ", ".join(partes)

    def _resolve_submit_button(self, wait_seconds=3):
        """
        Devuelve (botón, selector_usado) o (None, None).
        Usa un único WebDriverWait con todos los CSS combinados (O(1) en vez de O(N×t)).
        """
        # 1. Un solo wait con todos los CSS selectors en paralelo via coma
        combined_css = ", ".join(self._submit_button_css_selectors())
        try:
            btn = WebDriverWait(self.driver, wait_seconds).until(
                EC.element_to_be_clickable((By.CSS_SELECTOR, combined_css))
            )
            return btn, "css:combined"
        except Exception:
            pass

        # 2. XPath por texto (ES/PT) — cubre botones sin clase 'submit' pero con texto de envío.
        #    Se hace en minúsculas via translate() para no depender de mayúsculas/acentos.
        _low = ("translate(normalize-space(.),"
                "'ABCDEFGHIJKLMNOPQRSTUVWXYZÁÉÍÓÚÃÕÂÊÔÇ','abcdefghijklmnopqrstuvwxyzaeiouaoaeoc')")
        _send_words = ("enviar", "submit", "solicitar", "finalizar", "confirmar",
                       "quero", "cadastrar", "registrar", "receber")
        _txt_cond = " or ".join(f"contains({_low}, '{w}')" for w in _send_words)
        xpath_combined = (
            "//button[contains(@class,'submit') and not(contains(@class,'next'))]"
            f" | //button[({_txt_cond}) and not(contains(@class,'next')) and not(contains(@class,'cookie'))]"
            f" | //button[@type='submit']"
            f" | //input[@type='submit']"
            f" | //*[@role='button'][{_txt_cond}]"
            f" | //a[contains(@class,'submit')][{_txt_cond}]"
        )
        try:
            btn = WebDriverWait(self.driver, wait_seconds).until(
                EC.element_to_be_clickable((By.XPATH, xpath_combined))
            )
            return btn, "xpath:texto"
        except Exception:
            pass

        # 3. Fallback genérico: barrer TODOS los botones/inputs submit visibles dentro de un <form>
        #    y quedarse con el que no sea 'Siguiente' ni cierre/cookie. Esto ataca el bug de
        #    "no encuentra el botón que sí está" cuando el markup no matchea los selectores fijos.
        try:
            candidatos = self.driver.find_elements(
                By.CSS_SELECTOR,
                "form button, form input[type='submit'], form [role='button']")
            if not candidatos:
                candidatos = self.driver.find_elements(
                    By.CSS_SELECTOR, "button, input[type='submit'], [role='button']")
            for el in candidatos:
                try:
                    if not (el.is_displayed() and el.is_enabled()):
                        continue
                    if self._is_next_button_element(el):
                        continue
                    blob = self._normalize_text(
                        " ".join(filter(None, [
                            el.text or "",
                            el.get_attribute("class") or "",
                            el.get_attribute("aria-label") or "",
                            el.get_attribute("id") or "",
                            el.get_attribute("type") or "",
                        ])))
                    if any(bad in blob for bad in ("cookie", "cerrar", "close", "aceptar cookies", "fechar")):
                        continue
                    # Es un submit real si type=submit, o su texto/atributos sugieren envío.
                    _is_type_submit = (el.get_attribute("type") or "").lower() == "submit"
                    if _is_type_submit or any(w in blob for w in _send_words):
                        return el, "scan:form"
                except Exception:
                    continue
        except Exception:
            pass
        return None, None

    def fill_fields_present(self, form_data, field_mapping=None):
        """
        Llena campos usando mapping pero SOLO los presentes en el DOM actual.
        Útil para formularios multi-paso: no toma screenshots ni marca términos.
        """
        mapping = field_mapping or self.field_mapping or []
        # Que el auto-relleno de no mapeados pueda consultar lo pedido en el Excel también
        # cuando se entra por este camino (forms multi-paso).
        self._current_form_data = form_data or {}

        resolved_field_configs = []
        for field_config in mapping:
            field_id = field_config.get("id")
            ids = field_id if isinstance(field_id, list) else [field_id]
            chosen_id = self._pick_first_existing_id(ids)
            if not chosen_id:
                continue
            resolved = dict(field_config)
            resolved["__resolved_id"] = chosen_id
            resolved_field_configs.append(resolved)

        for field_config in resolved_field_configs:
            field_type = field_config.get("type", "text")
            field_id = field_config.get("__resolved_id") or field_config.get("id")
            field_name = field_config.get("name", field_id)
            field_value = self._resolve_field_value(form_data, field_config)

            # Mismo criterio que en el llenado normal: si el Excel pidió omitirlo, no
            # se toca. Son dos caminos distintos y los dos tienen que respetarlo.
            if self._pide_omitir_campo(field_id, field_value):
                continue

            if field_type != "select" and not field_value:
                continue

            if field_type == "select":
                original_ids = field_config.get("id")
                fallback_ids = original_ids if isinstance(original_ids, list) else [original_ids]

                if field_id == "event":
                    self._select_dropdown_with_fallback(field_id, field_value, field_name, fallback_ids=fallback_ids)
                elif field_id == "estimated-date-purchase":
                    self._fill_purchase_date_field(field_value, field_name)
                else:
                    self.safe_select_option_if_visible(field_id, field_value, field_name)
                continue

            # text / textarea — ambos se tratan igual (input y textarea por ID)
            try:
                element = WebDriverWait(self.driver, 5).until(
                    EC.element_to_be_clickable((By.ID, field_id))
                )
                try:
                    element.clear()
                    element.send_keys(field_value)
                except Exception:
                    # Fallback JS para textareas que no responden a send_keys
                    self.driver.execute_script(
                        "arguments[0].focus();"
                        "arguments[0].value = arguments[1];"
                        "arguments[0].dispatchEvent(new Event('input', { bubbles: true }));"
                        "arguments[0].dispatchEvent(new Event('change', { bubbles: true }));"
                        "arguments[0].dispatchEvent(new Event('blur', { bubbles: true }));",
                        element,
                        field_value,
                    )
                print(f"{field_name} completado ({field_id}): {field_value}")
                self._record_field_value(field_id, field_value)
            except Exception:
                # No bloquear el flujo por un campo puntual
                continue

        self._auto_fill_unmapped_dropdowns(mapping)
        self._auto_fill_unmapped_text(mapping)

    # --- Helpers reutilizables para formularios de 3 pasos ---
    def _fill_optional_model_and_kit(self, data, model_id="models", kit_id="kits[]", model_key="model", kit_key="kit"):
        """Reaplica la selección de modelo y kit si vuelven a mostrarse en pasos posteriores"""
        if not self._is_visible(By.ID, model_id):
            print(f" Modelo select (ID: {model_id}) no visible en paso 3")
            return

        modelo_valor = data.get(model_key, "") if isinstance(data, dict) else ""
        if not modelo_valor:
            print(" Modelo vacío o no disponible en los datos (paso 3)")
            return

        try:
            self.safe_select_option_if_visible(model_id, modelo_valor, "Modelo (paso 3)")
            time.sleep(1)

            kit_valor = data.get(kit_key, "") if isinstance(data, dict) else ""
            
            if kit_valor and self._is_visible(By.ID, kit_id):
                print(f" Intentando seleccionar kit: {kit_valor}")
                time.sleep(0.5)
                if not self.safe_select_option_if_visible(kit_id, kit_valor, "Kit"):
                    print(f" No se pudo seleccionar kit con valor: {kit_valor}")
            elif not kit_valor:
                print(" Kit valor está vacío")
            elif not self._is_visible(By.ID, kit_id):
                print(f" Kit select (ID: {kit_id}) no está visible")
        except Exception as e:
            print(f" Error completando modelo/kit en paso 3: {e}")

    def _fill_text_fields_with_fallback_ids(self, fields):
        """Completa campos de texto aceptando múltiples IDs alternativos por campo"""
        for field in fields:
            name = field.get('name', 'Campo')
            value = field.get('value', '')
            ids = field.get('ids') or []

            if isinstance(ids, str):
                ids = [ids]

            if not value:
                print(f" Saltando {name}: valor vacío")
                continue

            completado = False
            for field_id in ids:
                if not self._is_visible(By.ID, field_id):
                    continue

                try:
                    element = WebDriverWait(self.driver, 10).until(
                        EC.element_to_be_clickable((By.ID, field_id))
                    )
                    element.clear()
                    element.send_keys(value)
                    print(f" {name} completado ({field_id}): {value}")
                    completado = True
                    break
                except Exception as e:
                    print(f" Error completando {name} con id '{field_id}': {e}")

            if not completado:
                print(f" No se pudo completar {name}: elemento no disponible")

    def _fill_mileage_field(self, value, field_ids=None, field_name="Kilometraje"):
        """Completa el campo de kilometraje aceptando inputs o selects (con auto-selección si vacío)"""
        is_empty = not value or str(value).strip() == ""
        
        ids = field_ids or ['estimated-mileage', 'mileage']

        for field_id in ids:
            if not self._is_visible(By.ID, field_id):
                continue

            try:
                element = self.driver.find_element(By.ID, field_id)
                tag_name = element.tag_name.lower()

                if tag_name == 'select':
                    # Para select: intentar auto-selección aunque esté vacío
                    if self.safe_select_option_if_visible(field_id, value, field_name):
                        return True
                else:
                    # Para input text: solo completar si hay valor
                    if is_empty:
                        print(f" Saltando {field_name} (input text): valor vacío")
                        return False
                    
                    element = WebDriverWait(self.driver, 10).until(
                        EC.element_to_be_clickable((By.ID, field_id))
                    )
                    element.clear()
                    element.send_keys(value)
                    print(f" {field_name} completado ({field_id}): {value}")
                    return True
            except Exception as e:
                print(f" Error completando {field_name} con id '{field_id}': {e}")

        if is_empty:
            print(f" {field_name}: no se encontró select para auto-selección")
        else:
            print(f" No se pudo completar {field_name}: elemento no disponible")
        return False


    def _fill_text_field_direct(self, field_ids, value, field_name):
        """Intenta rellenar un campo de texto probando múltiples IDs"""
        for field_id in field_ids:
            try:
                element = WebDriverWait(self.driver, 5).until(
                    EC.element_to_be_clickable((By.ID, field_id))
                )
                element.clear()
                element.send_keys(value)
                print(f" {field_name} completado como texto ({field_id}): {value}")
                return True
            except Exception as e:
                print(f" No se pudo completar {field_name} con id '{field_id}' como texto: {e}")
        print(f" No se pudo completar {field_name} como texto")
        return False

    # Tabla de inferencia: patrones de texto → data_key conocido
    _INFER_DATAKEY_MAP = {
        "firstname":  ("nombre", "name", "first", "fname", "nome", "given"),
        "lastname":   ("apellido", "lastname", "surname", "lname", "sobrenome", "family"),
        "email":      ("email", "correo", "mail", "e-mail", "emailaddress"),
        "phone":      ("telefono", "celular", "phone", "mobile", "cel", "tel", "fono", "movil",
                       "whatsapp", "celphone", "telefone"),
        "document":   ("documento", "doc", "cedula", "cedula", "dni", "rut", "ci", "cpf",
                       "rfc", "identif", "passport", "pasaporte"),
        "model":      ("modelo", "model", "vehiculo", "veiculo", "auto", "car"),
    }

    @staticmethod
    def _normalize_for_infer(text):
        """Minúsculas, sin tildes, sin espacios/guiones."""
        import unicodedata
        nfkd = unicodedata.normalize("NFKD", (text or "").lower())
        ascii_str = "".join(c for c in nfkd if not unicodedata.combining(c))
        return ascii_str.replace(" ", "").replace("-", "").replace("_", "")




    _VALID_CEPS = [
        "01310100", "04538133", "20040020", "30112010",
        "40015970", "60060100", "80010010", "90010280",
        "69010060", "74805100",
    ]



    def _generate_synthetic_value(self, element):
        """Genera un valor aleatorio para un campo requerido sin datos, según sus atributos HTML."""
        import re as _re
        tag = (element.tag_name or "").lower()
        input_type = (element.get_attribute("type") or "text").lower() if tag == "input" else "textarea"

        # Brasil: detectar CPF/CNPJ/CEP por ID, name o placeholder
        if str(self.config.get("pais", "")).lower() in ("brasil", "brazil", "br"):
            _hints = " ".join(filter(None, [
                element.get_attribute("id") or "",
                element.get_attribute("name") or "",
                element.get_attribute("placeholder") or "",
                element.get_attribute("aria-label") or "",
            ])).lower()
            if "cep" in _hints or "zip" in _hints or "postal" in _hints:
                return self._generate_brazil_document("cep")
            if "cnpj" in _hints:
                return self._generate_brazil_document("cnpj")
            if "cpf" in _hints:
                return self._generate_brazil_document("cpf")
        maxlength = element.get_attribute("maxlength")
        minlength = element.get_attribute("minlength")
        pattern   = element.get_attribute("pattern") or ""
        inputmode = (element.get_attribute("inputmode") or "").lower()

        # Hints generales (id/name/placeholder/aria-label) para inferir tipo semántico
        _all_hints = " ".join(filter(None, [
            element.get_attribute("id") or "",
            element.get_attribute("name") or "",
            element.get_attribute("placeholder") or "",
            element.get_attribute("aria-label") or "",
        ])).lower()

        # Fecha (nacimiento / data de nascimento / fecha): generar fecha válida de adulto
        _date_hints = ("nascimento", "nacimiento", "birth", "dob", "aniversario",
                       "fecha", "data-de", "data_de", "dataname", "cumple")
        if input_type == "date" or any(h in _all_hints for h in _date_hints):
            y = random.randint(1975, 2003)
            m = random.randint(1, 12)
            d = random.randint(1, 28)
            if input_type == "date":
                return f"{y:04d}-{m:02d}-{d:02d}"
            return f"{d:02d}/{m:02d}/{y:04d}"

        max_len = min(int(maxlength) if maxlength and str(maxlength).isdigit() else 20, 30)
        min_len = max(int(minlength) if minlength and str(minlength).isdigit() else 1, 1)
        target  = max(min_len, min(max_len, 10))

        if input_type == "email":
            _fd = getattr(self, "_current_form_data", {}) or {}
            _first = "".join(c for c in str(_fd.get("firstname") or "auto") if c.isalpha())[:8]
            _last  = "".join(c for c in str(_fd.get("lastname")  or "")      if c.isalpha())[:8]
            _pais_map = {
                "argentina": "ar", "bolivia": "bo", "brasil": "br", "brazil": "br",
                "chile": "cl", "colombia": "co", "ecuador": "ec",
                "paraguay": "py", "peru": "pe", "uruguay": "uy",
            }
            _pais_raw = str(self.config.get("pais") or "").lower().strip()
            _pais_abbr = _pais_map.get(_pais_raw, _pais_raw[:2]) if _pais_raw else "xx"
            _nums = str(random.randint(10, 99))
            _local = f"{_first}{_last}_{_pais_abbr}{_nums}" if _last else f"{_first}_{_pais_abbr}{_nums}"
            return f"{_local}@mrm.com"

        is_numeric = (
            input_type in ("number", "tel")
            or inputmode in ("numeric", "tel", "decimal")
            or bool(pattern and _re.search(r'^\^?\[?0-9', pattern))
            or any(h in _all_hints for h in ("numero", "número", "number", "quantidade", "cantidad"))
        )
        if is_numeric:
            _n = max(1, min(target, 4))  # números cortos (ej. número de casa)
            return "".join(str(random.randint(0, 9)) for _ in range(_n))

        # textarea / texto libre: alfanumérico
        chars = "abcdefghijklmnopqrstuvwxyz0123456789"
        return "".join(random.choice(chars) for _ in range(target))

    def _is_field_required(self, element):
        """True si el campo es requerido: attr required/aria-required, su label trae '*', o
        lo exige el validador del form (jQuery Validate: clase "required", data-rule-required,
        data-msg-required o sus reglas). Ej.: Chile embajadores pide edad, año, versión,
        color e Instagram sólo por el validador."""
        try:
            return bool(self.driver.execute_script(
                "var el=arguments[0];"
                "if(el.required || el.getAttribute('aria-required')==='true') return true;"
                "if((el.className||'').toString().split(/\\s+/).indexOf('required')>=0) return true;"
                "if(el.hasAttribute('data-rule-required') || el.hasAttribute('data-msg-required')) return true;"
                "try{ if(window.jQuery && jQuery(el).rules){ var r=jQuery(el).rules(); if(r && r.required) return true; } }catch(e){}"
                "var id=el.id;"
                "if(id){var l=document.querySelector('label[for=\"'+(window.CSS&&CSS.escape?CSS.escape(id):id)+'\"]');"
                "  if(l && (l.textContent||'').indexOf('*')>=0) return true;}"
                "var p=el.closest('label'); if(p && (p.textContent||'').indexOf('*')>=0) return true;"
                "return false;",
                element,
            ))
        except Exception:
            return bool(element.get_attribute("required") or element.get_attribute("aria-required") == "true")

    def _fill_unmapped_required_fields(self):
        """Rellena con valores sintéticos los campos REQUERIDOS visibles que quedaron vacíos
        (no mapeados o sin dato en el Excel). Cubre campos extra de ciertos forms
        (ej. Rua, Número, Data de Nascimento) sin tener que mapearlos uno por uno."""
        try:
            # Sólo los que están vacíos y no deshabilitados, en un solo viaje: lo habitual
            # es que ya tengan dato, y antes eran 4 viajes por input para saltearlos.
            els = self.driver.execute_script(
                "return Array.prototype.filter.call(document.querySelectorAll("
                "  'input:not([type=hidden]):not([type=submit]):not([type=button])"
                ":not([type=checkbox]):not([type=radio]):not([type=file]):not([type=reset]), textarea'),"
                "  function (e) { return !e.disabled && !(e.value || '').trim(); });") or []
        except Exception:
            return 0
        filled = 0
        for el in els:
            try:
                if not el.is_displayed() or not el.is_enabled():
                    continue
                if el.get_attribute("disabled") is not None:
                    continue
                # OJO: no saltar readonly — los datepickers de fecha (ej. Data de Nascimento)
                # suelen ser readonly y aun así requeridos; se setean por JS igual.
                if (el.get_attribute("value") or "").strip():
                    continue  # ya tiene dato (mapeado, autocompletado por CEP, etc.)
                if not self._is_field_required(el):
                    continue
                # Primero un valor con sentido por el nombre del campo (edad, año, color,
                # versión, Instagram...); si no hay, el sintético genérico.
                try:
                    from osocio.utils.data_generator import valor_plausible_por_nombre
                    value = valor_plausible_por_nombre(
                        el.get_attribute("id") or el.get_attribute("name") or "",
                        el.get_attribute("aria-label") or el.get_attribute("placeholder") or "")
                except Exception:
                    value = ""
                value = value or self._generate_synthetic_value(el)
                if not value:
                    continue
                self._scroll_element_into_view(el)
                self._fill_and_dispatch(el, value)
                fid = el.get_attribute("id") or el.get_attribute("name") or ""
                print(f"🧩 Requerido sin dato completado con valor sintético: {fid} = {value}")
                self._record_field_value(fid, value)
                filled += 1
            except StaleElementReferenceException:
                continue
            except Exception as e:
                print(f" Requerido sintético: error — {e}")
        if filled:
            print(f"🧩 {filled} campo(s) requerido(s) sin dato completado(s) con valor sintético")
        return filled

    def _infer_data_key(self, field_id, field_name, field_placeholder=""):
        """
        Intenta deducir el data_key del campo a partir de su id/nombre/placeholder.
        Retorna un string con el data_key inferido, o None si no hay match.
        """
        tokens = [
            self._normalize_for_infer(field_id),
            self._normalize_for_infer(field_name),
            self._normalize_for_infer(field_placeholder),
        ]
        for data_key, keywords in self._INFER_DATAKEY_MAP.items():
            for token in tokens:
                if token and any(kw in token or token in kw for kw in keywords):
                    return data_key
        return None

    def _discover_and_report_unmapped_fields(self):
        """
        Escanea TODOS los campos visibles del formulario activo.
        Los que no están en el mapping se agregan como auto_discovered=True,
        se persisten en fixed_field_mappings.json y se reportan en json/nuevos_campos_<pais>.json.
        Llena los requeridos en el siguiente ciclo; los opcionales se mapean pero no se llenan.
        """
        mapped_ids = self._get_mapped_select_ids()
        
        # Ampliar mapped_ids para incluir todos sus alias de visid y evitar falsas detecciones
        expanded_mapped_ids = set(mapped_ids)
        for original_id in mapped_ids:
            alias = self._VISID_ID_ALIASES.get(original_id)
            if alias:
                expanded_mapped_ids.add(alias)
            for k, v in self._VISID_ID_ALIASES.items():
                if v == original_id:
                    expanded_mapped_ids.add(k)
        
        nuevos = []

        scan_targets = [
            ("//select", "select"),
            (
                "//input[not(@type='hidden')][not(@type='submit')]"
                "[not(@type='button')][not(@type='checkbox')][not(@type='radio')]"
                "[not(@type='file')][not(@type='reset')]",
                "text",
            ),
            ("//textarea", "textarea"),
        ]

        for xpath, ftype in scan_targets:
            try:
                elements = self.driver.find_elements(By.XPATH, xpath)
            except Exception:
                continue
            for el in elements:
                try:
                    fid = el.get_attribute("id") or el.get_attribute("name")
                    if not fid or fid in expanded_mapped_ids:
                        continue
                    if not el.is_displayed():
                        continue
                    required = bool(
                        el.get_attribute("required")
                        or el.get_attribute("aria-required") == "true"
                    )
                    label = (
                        el.get_attribute("aria-label")
                        or el.get_attribute("placeholder")
                        or el.get_attribute("name")
                        or fid
                    )
                    placeholder = el.get_attribute("placeholder") or ""
                    campo = {
                        "id": fid,
                        "type": ftype,
                        "name": label,
                        "required": required,
                        "data_index": None,
                        "auto_discovered": True,
                        "optional": not required,
                    }
                    # Para campos de texto requeridos, intentar inferir data_key
                    # Esto permite que se rellenen en la misma ejecución
                    if required and ftype in ("text", "textarea"):
                        inferred = self._infer_data_key(fid, label, placeholder)
                        if inferred:
                            campo["data_key"] = inferred
                            print(f"🔎 Campo requerido '{fid}' → inferido como '{inferred}'")
                    nuevos.append(campo)
                    mapped_ids.add(fid)
                except Exception:
                    continue

        if nuevos:
            self._campos_nuevos_detectados.extend(nuevos)
            self._persistir_campos_nuevos(nuevos)

        return nuevos




    def _resolve_dynamic_id_values(self, raw_value):
        """Normaliza un valor dinámico a una lista de candidatos no vacíos."""
        if raw_value is None:
            return []
        if isinstance(raw_value, dict):
            raw_value = (
                raw_value.get("valor")
                if "valor" in raw_value
                else raw_value.get("valores", raw_value.get("value", raw_value.get("values")))
            )
            if raw_value is None:
                return []
        if isinstance(raw_value, (list, tuple, set)):
            return [str(item).strip() for item in raw_value if str(item).strip()]
        text = str(raw_value).strip()
        if not text:
            return []
        if "|" in text:
            return [item.strip() for item in text.split("|") if item.strip()]
        return [text]

    @staticmethod
    def _sanitize_field_value(value):
        """Reemplaza 'test' (palabra completa, cualquier capitalización) por 'prueba'."""
        import re
        return re.sub(r'\btest\b', 'prueba', str(value), flags=re.IGNORECASE)

    def _fill_and_dispatch(self, element, value):
        """Rellena un input/textarea con value y dispara los eventos necesarios para frameworks JS."""
        value = self._sanitize_field_value(value)
        self.driver.execute_script(
            "var el=arguments[0],v=arguments[1];"
            "el.focus();"
            "try{"
            "  var proto = el.tagName === 'TEXTAREA' ? window.HTMLTextAreaElement.prototype : window.HTMLInputElement.prototype;"
            "  Object.getOwnPropertyDescriptor(proto,'value').set.call(el,v);"
            "}catch(e){el.value=v;}"
            "el.dispatchEvent(new Event('input',{bubbles:true}));"
            "el.dispatchEvent(new Event('change',{bubbles:true}));"
            "el.dispatchEvent(new Event('blur',{bubbles:true}));",
            element, value,
        )

    # Columnas del Excel que corresponden a campos de elección cuyo <select> puede quedar
    # FUERA del field_mapping (el id real cambia según la versión del form). Sin esto, un
    # valor que el usuario cargó a mano en el Excel se ignoraba y el campo se sorteaba.
    # OJO: form_data/normalized casi siempre está indexado por la clave CANÓNICA en inglés
    # de DATA_COLUMNS (ej. "purchase_date"), no por el texto de columna en español — sólo
    # coincide con el header en español cuando ambos normalizan igual (ej. "región"→"region").
    # Cada entrada tiene que incluir esa clave canónica o la búsqueda nunca la encuentra.
    _ID_TO_EXCEL_HEADERS = {
        "estimated-date-purchase": ["purchase_date", "fecha estimada", "fecha estimada de compra", "fecha de compra"],
        "estimated-day":           ["purchase_date", "fecha estimada", "fecha estimada de compra", "fecha de compra"],
        "estimated-date":          ["purchase_date", "fecha estimada", "fecha estimada de compra", "fecha de compra"],
        "region":        ["region", "región"],
        "state":         ["region", "región"],
        "city":          ["ciudad"],
        "dealer":        ["concesionario"],
        "event":         ["evento"],
        "event-name":    ["event", "evento"],
        "document-type": ["doc_type", "tipo de documento", "tipo de documento (perú)"],
        "models":        ["model", "modelo"],
        "model":         ["modelo"],
        "color":         ["color"],
        "kit":           ["kit"],
        "insurance":     ["seguro"],
        "version":       ["version", "versión"],
    }

    def _excel_value_for_field_id(self, *field_ids, form_data=None):
        """Valor que el Excel pide para un id HTML, buscando por NOMBRE de columna.
        Sirve tanto para campos fuera del mapping como para cuando la columna que el
        mapping resuelve por posición vino vacía pero hay una columna equivalente cargada."""
        if form_data is None:
            form_data = getattr(self, "_current_form_data", {}) or {}
        if not isinstance(form_data, dict):
            return ""
        norm_data = {self._normalize_text(k): v
                     for k, v in form_data.items() if isinstance(k, str)}
        for fid in field_ids:
            fid_n = str(fid or "").strip().lower()
            if not fid_n:
                continue
            for header in self._ID_TO_EXCEL_HEADERS.get(fid_n, []) + [fid_n]:
                val = norm_data.get(self._normalize_text(header), "")
                if val is not None and str(val).strip() and str(val).strip().lower() != "none":
                    return str(val).strip()
        return ""

    # Probabilidad de completar un campo OPCIONAL que no trae dato cargado.
    _PROB_OPCIONAL = 0.5

    def _llenar_opcional_al_azar(self, field_id=""):
        """¿Se completa este campo opcional en esta fila? Se decide una vez por campo y por
        fila, para que el mismo campo no quede lleno en un paso y vacío en el siguiente."""
        cache = getattr(self, "_decision_opcionales", None)
        if cache is None:
            cache = self._decision_opcionales = {}
        clave = str(field_id or "")
        if clave not in cache:
            cache[clave] = random.random() < self._PROB_OPCIONAL
        return cache[clave]

    def _auto_fill_unmapped_text(self, field_mapping=None):
        """Llena inputs de texto y textarea que NO están en el mapping del país.

        Hasta ahora el único autofill para campos fuera del mapping era el de <select>, así
        que un campo de texto sin mapear quedaba vacío aunque tuviera valor cargado en IDs
        dinámicos. Con eso se caían formularios enteros: crm-validacion-si-ar y -no-ar de
        Argentina son un <textarea> obligatorio y un checkbox, nada más, y el textarea nunca
        se completaba.

        Prioridad del valor: IDs dinámicos > forma inferida del nombre del campo.

        Sólo se tocan campos vacíos, visibles, habilitados y que además sean obligatorios o
        tengan valor cargado: el DOM incluye toda la página, y un input suelto de la landing
        (buscador, newsletter) no es parte del lead.
        """
        mapped_ids = self._get_mapped_select_ids(field_mapping)
        ya_llenos = set()
        for _k in getattr(self, "current_row_field_values", {}) or {}:
            ya_llenos.add(_k.split("::", 1)[1] if "::" in _k else _k)

        ids_dinamicos = self._cargar_ids_dinamicos()
        try:
            from osocio.utils.regex_desde_prosa import regex_por_semantica
            from osocio.utils.valor_campo_generator import GeneradorValorCampo
        except Exception:
            regex_por_semantica, GeneradorValorCampo = None, None

        try:
            elementos = self.driver.find_elements(
                By.XPATH,
                "//textarea | //input[not(@type) or @type='text' or @type='email'"
                " or @type='tel' or @type='number' or @type='search']")
        except Exception as e:
            print(f" Error buscando campos de texto no mapeados: {e}")
            return False

        llenados = 0
        for el in elementos:
            try:
                fid = (el.get_attribute("id") or el.get_attribute("name") or "").strip()
                if not fid or fid in mapped_ids or fid in ya_llenos:
                    continue
                if not el.is_displayed() or not el.is_enabled():
                    continue
                if (el.get_attribute("value") or "").strip():
                    continue
                if el.get_attribute("readonly") is not None:
                    continue

                requerido = bool(el.get_attribute("required")
                                 or el.get_attribute("aria-required") == "true")
                candidatos = self._resolve_dynamic_id_values(ids_dinamicos.get(fid))
                valor = candidatos[0] if candidatos else ""

                if not valor:
                    if not regex_por_semantica:
                        continue
                    # Sin dato cargado, el obligatorio se completa siempre y el opcional se
                    # sortea: un campo opcional a veces lo llena el usuario y a veces no, y
                    # las corridas tienen que cubrir los dos casos. Si el dato SÍ estaba
                    # cargado no se llega hasta acá — ese valor manda y no se sortea nada.
                    if not requerido:
                        if not self._llenar_opcional_al_azar(fid):
                            continue
                    etiqueta = (el.get_attribute("aria-label")
                                or el.get_attribute("placeholder") or "")
                    patron = regex_por_semantica(fid, etiqueta)
                    if not patron:
                        continue
                    generados = GeneradorValorCampo().generar_desde_regex(patron, max_variantes=1)
                    if not generados:
                        continue
                    valor = generados[0]

                self._set_input_value_js(el, valor)
                if not (el.get_attribute("value") or "").strip():
                    continue
                self._record_field_value(fid, valor)
                llenados += 1
                print(f"📌 Campo de texto no mapeado '{fid}' completado: {valor[:40]}")
            except Exception:
                continue

        if llenados:
            print(f" Campos de texto no mapeados completados: {llenados}")
        return llenados > 0

    def _llenar_listboxes_custom(self):
        """Desplegables que no son <select>: un botón con aria-haspopup="listbox" que abre una
        lista de [role=option] (AR gm_front/form/kits: "Kits de Mantenimiento", de selección
        múltiple). Sin elegir, "términos" queda deshabilitado. Se eligen al azar: una
        cantidad al azar si es múltiple, una si no; nunca un placeholder."""
        try:
            triggers = [b for b in self.driver.find_elements(By.CSS_SELECTOR, "button[aria-haspopup='listbox']")
                        if b.is_displayed() and b.is_enabled()]
        except Exception:
            return 0
        llenados = 0
        for trig in triggers:
            try:
                resumen = (trig.text or "").strip()
                if resumen and not self._is_placeholder_text(resumen):
                    continue   # ya tiene algo elegido
                nombre = trig.get_attribute("id") or trig.get_attribute("title") or "listbox"
                if trig.get_attribute("aria-expanded") != "true":
                    self.driver.execute_script("arguments[0].click();", trig)
                    time.sleep(0.6)
                lista = self.driver.execute_script(
                    "var t = arguments[0], c = t.parentElement;"
                    "for (var i = 0; i < 3 && c && !c.querySelector('[role=listbox]'); i++) c = c.parentElement;"
                    "return c ? c.querySelector('[role=listbox]') : null;", trig)
                if lista is None:
                    continue
                opciones = [o for o in lista.find_elements(By.CSS_SELECTOR, "[role=option]")
                            if (o.text or "").strip() and not self._is_placeholder_text(o.text)
                            and o.get_attribute("aria-disabled") != "true"]
                if not opciones:
                    continue
                multiple = (lista.get_attribute("aria-multiselectable") or "").lower() == "true"
                elegir = random.sample(opciones, random.randint(1, len(opciones))) if multiple else [random.choice(opciones)]
                textos = []
                for o in elegir:
                    self.driver.execute_script("arguments[0].click();", o)
                    textos.append((o.text or "").strip())
                    time.sleep(0.3)
                if trig.get_attribute("aria-expanded") == "true":
                    self.driver.execute_script("arguments[0].click();", trig)   # cerrar la lista
                    time.sleep(0.3)
                self._record_field_value(nombre, " | ".join(textos))
                print(f"🎲 {nombre} ({'múltiple' if multiple else 'lista'}) - elegidas: {', '.join(textos)}")
                llenados += 1
            except Exception as e:
                print(f" Listbox no crítico — {e}")
        return llenados

    def _auto_fill_unmapped_dropdowns(self, field_mapping=None):
        """Completa campos no mapeados: respeta lo pedido en el Excel, después IDs
        dinámicos, y sólo sortea cuando no hay ningún valor pedido."""
        self._llenar_listboxes_custom()
        mapped_ids = self._get_mapped_select_ids(field_mapping)
        # Ids ya llenados/registrados por el mapping en ESTA fila. Cubre el caso en que el
        # id real del form difiere del de la config (ej. 'estimated-day' vs
        # 'estimated-date-purchase'): sin esto, el select ya llenado con el valor del Excel
        # se re-selecciona acá con la 1ª opción y se pisa el dato.
        already_filled_ids = set()
        for _k in getattr(self, "current_row_field_values", {}) or {}:
            raw = _k.split("::", 1)[1] if "::" in _k else _k
            already_filled_ids.add(raw)
        ids_dinamicos = self._cargar_ids_dinamicos()
        try:
            # id y name de todos los selects en un solo viaje: lo habitual es que estén
            # todos mapeados, y antes se preguntaba atributo por atributo para saltearlos.
            selects_info = self.driver.execute_script(
                "return Array.prototype.map.call(document.querySelectorAll('select'), function (s) {"
                "  return {el: s, id: s.id || '', name: s.getAttribute('name') || ''}; });") or []
            selects_info = self._con_elementos_reales(
                selects_info, self.driver.find_elements(By.TAG_NAME, "select"))
        except Exception as e:
            print(f" Error buscando dropdowns no mapeados: {e}")
            return False
        filled_any = False

        for info in selects_info:
            select_element = info.get("el")
            select_id = None
            try:
                select_id = info.get("id") or info.get("name")
                if not select_id or select_element is None:
                    continue
                # Solo saltear si tiene id Y ese id ya está en el mapping (campos por name nunca están en mapped_ids)
                elem_real_id = info.get("id")
                if elem_real_id and elem_real_id in mapped_ids:
                    continue
                # Saltear si el mapping ya llenó este select en esta fila (id real ≠ id de config)
                if (elem_real_id and elem_real_id in already_filled_ids) or (select_id in already_filled_ids):
                    continue
                if not select_element.is_enabled():
                    continue
                if select_element.get_attribute("multiple") is not None:
                    # Los <select multiple> se salteaban por completo, así que uno obligatorio
                    # dejaba el formulario sin poder enviarse (hobbies[] de retail-colorado en
                    # Chile). Suelen venir envueltos en Bootstrap Select, que oculta el select
                    # real y pinta su propio widget: por eso además del change hay que pedirle
                    # al plugin que se refresque, o el usuario ve el campo vacío.
                    # Lo que pide el Excel (columna = name, opciones separadas por coma) y, si
                    # no pide nada, una cantidad al azar (1..todas) de opciones reales al azar,
                    # nunca el placeholder ("Seleccione", "Elige al menos una opción").
                    pedidas = self._opciones_pedidas_checkbox(
                        (info.get("name") or "").lower(), elem_real_id)
                    if pedidas is not None and self._pide_omitir_campo(select_id, ",".join(pedidas)):
                        continue
                    try:
                        reales = [(i, v, t) for i, v, t in self.driver.execute_script(
                            "return Array.from(arguments[0].options).map(function (o, i) {"
                            "  return [i, o.value || '', (o.disabled || !(o.value || '').trim()) ? '' : (o.text || '').trim()]; });",
                            select_element) or [] if t and not self._is_placeholder_text(t)]
                        elegir = []
                        if pedidas:
                            marcar, faltan = self.opciones_a_marcar(pedidas, [(v, t) for _, v, t in reales])
                            elegir = [reales[k][0] for k in sorted(marcar)]
                            self._avisar_opciones_no_encontradas(select_id, faltan)
                        if not elegir and reales:
                            elegir = [i for i, _, _ in random.sample(reales, random.randint(1, len(reales)))]
                        elegidas = self.driver.execute_script(
                            "var s = arguments[0], idx = arguments[1], out = [];"
                            "Array.from(s.options).forEach(function (o) { o.selected = false; });"
                            "idx.forEach(function (i) { var o = s.options[i]; o.selected = true; out.push((o.text || '').trim()); });"
                            "s.dispatchEvent(new Event('change', { bubbles: true }));"
                            "try { if (window.jQuery && window.jQuery(s).selectpicker) { window.jQuery(s).selectpicker('refresh'); } } catch (e) {}"
                            "return out;", select_element, elegir) or []
                    except Exception as e:
                        print(f" {select_id}: no se pudo elegir en el select múltiple — {e}")
                        elegidas = []
                    if elegidas:
                        self._record_field_value(select_id, " | ".join(elegidas))
                        print(f"{'☑' if pedidas else '🎲'} {select_id} (múltiple) - elegidas: {', '.join(elegidas)}")
                        filled_any = True
                    continue

                # Para selects no mapeados siempre intentamos seleccionar.
                # No confiamos en first_selected_option como señal de "ya lleno" porque
                # algunos forms Angular/React pre-seleccionan la primera opción en DOM pero
                # requieren un evento activo del usuario para validar el campo.

                select = Select(select_element)
                # Construir lista de opciones válidas (no placeholder, no disabled, con value)
                valid_options = []
                for opt in select.options:
                    opt_text = opt.text.strip()
                    opt_val = (opt.get_attribute("value") or "").strip()
                    if not opt_text or opt.get_attribute("disabled"):
                        continue
                    if self._is_placeholder_text(opt_text):
                        continue
                    valid_options.append(opt)

                # Fallback: si el filtro de placeholder fue demasiado estricto,
                # tomar opciones con value no vacío y que NO sean placeholder
                if not valid_options:
                    for opt in select.options:
                        opt_text = opt.text.strip()
                        opt_val = (opt.get_attribute("value") or "").strip()
                        if opt_val and opt_val != "0" and not self._is_placeholder_text(opt_text):
                            valid_options.append(opt)

                if not valid_options:
                    print(f"⚠️ Select '{select_id}': sin opciones seleccionables, se omite")
                    continue

                chosen_option = None
                from_excel = False

                # Prioridad 1: lo que pidió el usuario en el Excel. Manda siempre sobre el
                # random y sobre los IDs dinámicos.
                excel_val = self._excel_value_for_field_id(elem_real_id, select_id)
                if excel_val and not self._is_placeholder_text(excel_val):
                    exp = self._normalize_text(excel_val)

                    def _match_excel_option():
                        try:
                            current_valid = self._get_valid_select_options(select_element)
                        except Exception:
                            current_valid = valid_options
                        found = next(
                            (o for o in current_valid if self._normalize_text(o.text) == exp), None)
                        if found is None:
                            found = next(
                                (o for o in current_valid if exp and exp in self._normalize_text(o.text)), None)
                        if found is None:
                            found = next(
                                (o for o in current_valid
                                 if self._normalize_text(o.get_attribute("value") or "") == exp), None)
                        return found, current_valid

                    # No rendirse al primer chequeo: en navegadores/dispositivos más lentos
                    # (Firefox, Edge, LambdaTest) las opciones de un dropdown dependiente
                    # pueden seguir cargando de forma asíncrona. Sin esta espera, la opción
                    # pedida en el Excel todavía no estaba en el DOM cuando se comparaba y
                    # el código caía al azar aunque el Excel sí tuviera el dato correcto.
                    chosen_option, _latest_valid = _match_excel_option()
                    _deadline = time.time() + 4.0
                    while chosen_option is None and time.time() < _deadline:
                        time.sleep(0.3)
                        chosen_option, _latest_valid = _match_excel_option()
                    if _latest_valid:
                        valid_options = _latest_valid

                    if chosen_option is None:
                        print(f"⚠️ Select '{select_id}': el Excel pide '{excel_val}' pero el "
                              f"dropdown no ofrece esa opción (tras esperar) → se elige una al azar")
                    else:
                        from_excel = True

                # Prioridad 2: valor fijo si el ID está en IDs dinámicos
                if chosen_option is None and select_id in ids_dinamicos:
                    fixed_candidates = self._resolve_dynamic_id_values(ids_dinamicos[select_id])
                    matched_options = []
                    for candidate in fixed_candidates:
                        matched = next(
                            (o for o in valid_options if o.text.strip() == candidate or o.get_attribute("value") == candidate),
                            None
                        )
                        if matched:
                            matched_options.append((matched, candidate))

                    if matched_options:
                        chosen_option, matched_value = random.choice(matched_options)
                        print(f"📌 Select no mapeado '{select_id}' valor fijo: {matched_value}")
                    else:
                        print(f"⚠️ '{select_id}': ningún valor dinámico coincide, usando aleatorio")

                # Prioridad 3: aleatorio (nadie pidió nada para este campo). Región, ciudad y
                # concesionario rotan para no repetirse en las corridas del día.
                if chosen_option is None:
                    chosen_option = self._elegir_al_azar(select_id, info.get("label") or select_id, valid_options)
                elif from_excel:
                    from osocio.utils.rotacion_dealers import tipo_de_campo
                    self._rotacion_anotar(tipo_de_campo(select_id, info.get("label")), select_id,
                                          chosen_option.text, al_azar=False)

                option_value = chosen_option.get_attribute("value") or chosen_option.text
                option_text  = chosen_option.text.strip()

                # 1) Selenium nativo — cambia el DOM value
                try:
                    select.select_by_value(option_value)
                except Exception:
                    try:
                        select.select_by_visible_text(option_text)
                    except Exception:
                        pass

                # 2) send_keys con el texto — genera eventos de teclado REALES que
                #    Angular/React procesan dentro de su propio zone (no son sintéticos)
                try:
                    select_element.send_keys(option_text)
                except Exception:
                    pass

                # 3) Eventos JS como capa adicional (focus → change → input → blur)
                self.driver.execute_script(
                    "var el=arguments[0],val=arguments[1];"
                    "try{Object.getOwnPropertyDescriptor(window.HTMLSelectElement.prototype,'value').set.call(el,val);}catch(e){}"
                    "el.dispatchEvent(new Event('focus',{bubbles:true}));"
                    "el.dispatchEvent(new Event('change',{bubbles:true,cancelable:true}));"
                    "el.dispatchEvent(new Event('input',{bubbles:true,cancelable:true}));"
                    "el.dispatchEvent(new Event('blur',{bubbles:true}));",
                    select_element, option_value
                )
                time.sleep(0.3)
                print(f"{'✓' if from_excel else '🎲'} Select no mapeado '{select_id}' → "
                      f"'{option_text}'{' (pedido en el Excel)' if from_excel else ''}")
                self._record_field_value(select_id, option_text)
                filled_any = True
            except Exception as e:
                print(f" _auto_fill_unmapped_dropdowns id='{select_id}' error: {e}")
                continue

        # Aplicar IDs dinámicos en inputs y textareas no mapeados.
        try:
            text_elements = self.driver.find_elements(
                By.XPATH,
                "//input[not(@type='hidden')][not(@type='submit')][not(@type='button')]"
                "[not(@type='checkbox')][not(@type='radio')][not(@type='file')][not(@type='reset')]"
                " | //textarea"
            )
        except Exception as e:
            print(f" Error buscando inputs/textarea no mapeados: {e}")
            text_elements = []

        form_data = getattr(self, "_current_form_data", {}) or {}

        for element in text_elements:
            field_id = None
            try:
                field_id = element.get_attribute("id") or element.get_attribute("name")
                if not field_id or field_id in mapped_ids:
                    continue
                if not element.is_displayed() or not element.is_enabled():
                    continue

                tag_name = (element.tag_name or "").lower()
                input_type = (element.get_attribute("type") or "text").lower() if tag_name == "input" else "textarea"
                if input_type in {"hidden", "submit", "button", "checkbox", "radio", "file", "reset"}:
                    continue

                current_value = (element.get_attribute("value") or "").strip()
                if current_value:
                    continue

                fill_value = None
                source_label = ""

                # Prioridad 1: IDs dinámicos (comportamiento existente)
                if field_id in ids_dinamicos:
                    dynamic_candidates = self._resolve_dynamic_id_values(ids_dinamicos[field_id])
                    if dynamic_candidates:
                        fill_value = random.choice(dynamic_candidates)
                        source_label = "ID dinámico"

                # Prioridad 2: inferir data_key y tomar valor de form_data
                if not fill_value and form_data:
                    field_name = (
                        element.get_attribute("aria-label")
                        or element.get_attribute("placeholder")
                        or element.get_attribute("name")
                        or field_id
                    )
                    placeholder = element.get_attribute("placeholder") or ""
                    inferred_key = self._infer_data_key(field_id, field_name, placeholder)
                    if inferred_key and form_data.get(inferred_key):
                        fill_value = str(form_data[inferred_key])
                        source_label = f"inferido→{inferred_key}"

                # Prioridad 3: probe numérico → alfa para inputs requeridos sin valor
                if not fill_value:
                    is_req = bool(
                        element.get_attribute("required")
                        or element.get_attribute("aria-required") == "true"
                    )
                    if not is_req:
                        # Campo no mapeado sin valor asignado: queda vacío. Se registra
                        # para avisar en el Excel/mail que conviene setearlo en IDs Dinámicos.
                        if not hasattr(self, "_campos_sin_valor_asignado"):
                            self._campos_sin_valor_asignado = []
                        if field_id not in self._campos_sin_valor_asignado:
                            self._campos_sin_valor_asignado.append(field_id)
                        continue

                    # Decidir orden de prueba: si type/inputmode sugiere numérico, probar num primero
                    _inputmode = (element.get_attribute("inputmode") or "").lower()
                    _likely_num = input_type in ("number", "tel") or _inputmode in ("numeric", "tel", "decimal")
                    _base = ["12345678", "Carlos"] if _likely_num else ["Carlos", "12345678"]
                    # Primero un valor con forma razonable segun lo que el nombre del campo
                    # dice ser: el probe generico deja el formulario enviable pero con datos
                    # sin sentido (en registro-gm-tour la edad quedaba en 12345678 y el talle
                    # de calzado tambien). Si el form lo rechaza, se cae al probe de siempre.
                    _plausible = ""
                    try:
                        from osocio.utils.data_generator import valor_plausible_por_nombre
                        # No se reusa field_name: sólo existe si entró por la prioridad 2.
                        _etiqueta = (element.get_attribute("aria-label")
                                     or element.get_attribute("placeholder")
                                     or element.get_attribute("name") or "")
                        _plausible = valor_plausible_por_nombre(field_id, _etiqueta)
                    except Exception:
                        _plausible = ""
                    _probes = ([_plausible] if _plausible else []) + _base

                    _probe_success = False
                    for _probe in _probes:
                        self._fill_and_dispatch(element, _probe)
                        time.sleep(0.25)
                        _cls = element.get_attribute("class") or ""
                        _has_error = any(c in _cls for c in ("error", "invalid", "is-invalid", "ng-invalid"))
                        if not _has_error:
                            fill_value = _probe
                            source_label = "auto-probe"
                            _probe_success = True
                            break

                    if not _probe_success:
                        print(f"⚠️ Campo no mapeado '{field_id}': no se pudo auto-completar")
                        if not hasattr(self, "_campos_sin_mapeo_exitoso"):
                            self._campos_sin_mapeo_exitoso = []
                        self._campos_sin_mapeo_exitoso.append(field_id)
                        continue

                if fill_value and source_label != "auto-probe":
                    self._fill_and_dispatch(element, fill_value)
                print(f"📌 Campo no mapeado '{field_id}' completado [{source_label}]: {fill_value}")
                self._record_field_value(field_id, fill_value)
                filled_any = True
                time.sleep(0.1)
            except Exception as e:
                print(f" _auto_fill_unmapped_dropdowns field='{field_id}' error: {e}")
                continue

        # Manejo especial: kits[] es un select múltiple Bootstrap Select
        # El <select> real está oculto (display:none), hay que interactuar con el botón del widget
        try:
            # By.ID se traduce a "#kits[]" y los corchetes son sintaxis de selector de
            # atributo: reventaba con InvalidSelectorException en TODAS las corridas, antes
            # de mirar siquiera si el campo existe. Por XPath el id se pasa como literal.
            kits_elements = self.driver.find_elements(
                By.XPATH, '//*[@id="kits[]" or @name="kits[]"]')
            if kits_elements:
                kits_el = kits_elements[0]
                # NO chequeamos is_displayed() porque Bootstrap Select oculta el <select> real

                # Esperar hasta 8s a que se habilite Y carguen opciones vía AJAX
                valid_kits = []
                for _ in range(8):
                    if kits_el.get_attribute("disabled"):
                        time.sleep(1)
                        continue
                    valid_kits = self._get_valid_select_options(kits_el)
                    if valid_kits:
                        break
                    time.sleep(1)

                if valid_kits:
                    fixed_kit_candidates = self._resolve_dynamic_id_values(ids_dinamicos.get("kits[]"))
                    matched_kits = []
                    for candidate in fixed_kit_candidates:
                        matched_kit = next(
                            (
                                opt for opt in valid_kits
                                if opt.text.strip() == str(candidate) or (opt.get_attribute("value") or "") == str(candidate)
                            ),
                            None,
                        )
                        if matched_kit:
                            matched_kits.append((matched_kit, candidate))

                    if matched_kits:
                        chosen, matched_kit_value = random.choice(matched_kits)
                    else:
                        chosen = random.choice(valid_kits)
                        matched_kit_value = None
                    chosen_val = chosen.get_attribute("value") or chosen.text.strip()
                    chosen_text = chosen.text.strip()
                    if matched_kit_value is not None:
                        print(f"📌 kits[] valor fijo: {matched_kit_value}")
                    elif fixed_kit_candidates:
                        print("⚠️ 'kits[]': ningún valor dinámico coincide, usando aleatorio")

                    # Usar la API de jQuery selectpicker con los brackets correctamente escapados
                    selected = self.driver.execute_script("""
                        var val = arguments[0];
                        try {
                            var jq = (typeof window.jQuery !== 'undefined') ? window.jQuery : (typeof $ !== 'undefined' ? $ : null);
                            if (!jq) { return null; }
                            var $sel = jq('#kits\\\\[\\\\]');
                            if ($sel.length && typeof $sel.selectpicker === 'function') {
                                $sel.selectpicker('val', [val]);
                                $sel.trigger('changed.bs.select');
                                $sel.trigger('change');
                                $sel.selectpicker('refresh');
                                return 'selectpicker';
                            }
                        } catch(e) {}
                        // Fallback: manipulación directa del DOM
                        var sel = document.getElementById('kits[]');
                        if (sel) {
                            for (var i = 0; i < sel.options.length; i++) {
                                if (sel.options[i].value === val || sel.options[i].text.trim() === val) {
                                    sel.options[i].selected = true;
                                    sel.dispatchEvent(new Event('change', { bubbles: true }));
                                    sel.dispatchEvent(new Event('input', { bubbles: true }));
                                    return 'dom';
                                }
                            }
                        }
                        return null;
                    """, chosen_val)

                    if selected:
                        print(f"🎲 kits[] auto-seleccionado via {selected}: {chosen_text}")
                        self._record_field_value("kits[]", chosen_text)
                        filled_any = True
                    else:
                        # Último fallback: clic real en el botón del dropdown y luego en el item
                        try:
                            kit_btn = self.driver.find_element(By.CSS_SELECTOR, "button[data-id='kits[]']")
                            if kit_btn.is_displayed() and kit_btn.is_enabled():
                                kit_btn.click()
                                time.sleep(0.5)
                                # Buscar el li con el texto del kit en el dropdown abierto
                                li_items = self.driver.find_elements(
                                    By.CSS_SELECTOR, ".dropdown.bootstrap-select.kits .dropdown-menu li:not(.disabled) a span.text"
                                )
                                for li in li_items:
                                    if li.text.strip() == chosen_text:
                                        li.click()
                                        print(f"🎲 kits[] auto-seleccionado via clic real: {chosen_text}")
                                        self._record_field_value("kits[]", chosen_text)
                                        filled_any = True
                                        break
                                else:
                                    # cerrar el dropdown sin seleccionar
                                    kit_btn.click()
                        except Exception as e_click:
                            print(f" kits[] clic fallback error: {e_click}")

                elif kits_el.get_attribute("disabled"):
                    print(" kits[] sigue deshabilitado tras espera, se omite")
                else:
                    print(" kits[] habilitado pero sin opciones válidas tras espera")
        except Exception as e:
            print(f" _auto_fill_unmapped_dropdowns kits[] error: {e}")

        if not filled_any:
            print(" No se encontraron campos no mapeados para auto-completar")
        # Con todos los dropdowns ya elegidos: que el concesionario al azar no se repita hoy.
        try:
            self._evitar_concesionario_repetido()
        except Exception as e:
            print(f" Rotación de concesionarios: no crítico — {e}")
        return filled_any

    def _normalize_text(self, value):
        """Normaliza texto eliminando acentos, espacios y mayúsculas"""
        if value is None:
            return ""

        text = str(value).strip().lower()
        text = unicodedata.normalize('NFKD', text)
        text = ''.join(ch for ch in text if not unicodedata.combining(ch))
        text = text.replace('-', ' ').replace('_', ' ')
        text = ''.join(ch for ch in text if ch.isalnum())
        return text


















    def _find_input_click_target(self, input_element):
        try:
            target = self.driver.execute_script(
                """
                    const elem = arguments[0];
                    // Prioridad 1: label padre (más confiable para checkboxes custom)
                    const parentLabel = elem.closest('label');
                    if (parentLabel) {
                        return parentLabel;
                    }
                    // Prioridad 2: label externo con for="id"
                    if (elem.id) {
                        const forLabel = document.querySelector(`label[for="${elem.id}"]`);
                        if (forLabel) {
                            return forLabel;
                        }
                    }
                    // Prioridad 3: hermano siguiente si no es input
                    if (elem.nextElementSibling && elem.nextElementSibling.tagName && elem.nextElementSibling.tagName.toLowerCase() !== 'input') {
                        return elem.nextElementSibling;
                    }
                    return elem;
                """,
                input_element,
            )
            return target
        except Exception:
            return input_element

    def _click_element_stable(self, element):
        if element is None:
            return False

        if not hasattr(element, "click"):
            return False

        try:
            self._scroll_element_into_view(element)
        except Exception:
            pass

        for _ in range(2):
            try:
                element.click()
                return True
            except Exception:
                try:
                    self.driver.execute_script("arguments[0].click();", element)
                    return True
                except Exception:
                    try:
                        self.driver.execute_script(
                            """
                                const el = arguments[0];
                                if (typeof PointerEvent !== 'undefined') {
                                    el.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true }));
                                    el.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
                                }
                                el.dispatchEvent(new MouseEvent('mousedown', { bubbles: true }));
                                el.dispatchEvent(new MouseEvent('click', { bubbles: true }));
                                el.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
                            """,
                            element,
                        )
                        return True
                    except Exception:
                        pass
                    time.sleep(0.2)

        return False

    
    def _get_field_label(self, element):
        """Intenta obtener la etiqueta visible de un campo del formulario."""
        try:
            field_id = element.get_attribute("id")
            if field_id:
                labels = self.driver.find_elements(By.XPATH, f"//label[@for='{field_id}']")
                if labels and labels[0].text.strip():
                    return labels[0].text.strip()
            aria = element.get_attribute("aria-label") or ""
            if aria.strip():
                return aria.strip()
            placeholder = element.get_attribute("placeholder") or ""
            if placeholder.strip():
                return placeholder.strip()
            name = element.get_attribute("name") or ""
            return name.strip()
        except Exception:
            return ""

    def _find_unfilled_visible_fields(self):
        """Devuelve lista de campos visibles que parecen vacíos y no están en field_mapping."""
        mapped_ids = set()
        for entry in self.field_mapping:
            fid = entry.get("id")
            if isinstance(fid, list):
                mapped_ids.update(str(f) for f in fid if f)
            elif fid:
                mapped_ids.add(str(fid))

        unfilled = []
        try:
            elements = self.driver.find_elements(
                By.XPATH,
                "//input[not(@type='hidden')][not(@type='submit')][not(@type='button')]"
                "[not(@type='checkbox')][not(@type='radio')][not(@type='file')][not(@type='reset')]"
                " | //select | //textarea"
            )
            for el in elements:
                try:
                    if not el.is_displayed() or not el.is_enabled():
                        continue
                    field_id = (el.get_attribute("id") or el.get_attribute("name") or "").strip()
                    if not field_id or field_id in mapped_ids:
                        continue
                    tag = el.tag_name.lower()
                    if tag == "select":
                        try:
                            selected_val = (Select(el).first_selected_option.get_attribute("value") or "").strip()
                            if selected_val in ("", "0", "-1"):
                                unfilled.append({"id": field_id, "label": self._get_field_label(el) or field_id, "element": el, "type": "select"})
                        except Exception:
                            pass
                    else:
                        val = (el.get_attribute("value") or "").strip()
                        if not val:
                            unfilled.append({"id": field_id, "label": self._get_field_label(el) or field_id, "element": el, "type": "text"})
                except Exception:
                    pass
        except Exception:
            pass
        return unfilled

    def _handle_unmapped_fields_after_failure(self):
        """Detecta campos no mapeados tras fallo de envío y solicita valores al usuario."""
        if not self.manual_input_callback:
            return False

        unfilled = self._find_unfilled_visible_fields()
        if not unfilled:
            print("⚠️ El formulario falló pero no se detectaron campos visibles sin mapear.")
            return False

        filled_any = False
        for info in unfilled:
            field_id = info["id"]
            label = info["label"]
            element = info["element"]
            ftype = info["type"]

            print(f"⚠️ Campo no mapeado detectado: '{label}' (id: {field_id})")
            try:
                value = self.manual_input_callback(field_id, label)
            except Exception:
                value = None

            if not value:
                print("  → Omitido por el usuario.")
                continue

            try:
                if ftype == "select":
                    sel = Select(element)
                    try:
                        sel.select_by_visible_text(value)
                    except Exception:
                        sel.select_by_value(value)
                else:
                    element.clear()
                    element.send_keys(value)
                print(f"  → Rellenado con: '{value}'")
                filled_any = True
            except Exception as e:
                print(f"  → No se pudo rellenar '{label}': {e}")

        return filled_any

    # Valor actual de los campos de texto editables y visibles, por id y por name.
    _VALORES_TEXTO_VISIBLES_JS = r"""
        var out = {};
        var sel = 'input:not([type]),input[type="text"],input[type="email"],input[type="tel"],' +
                  'input[type="number"],input[type="search"],input[type="url"],textarea';
        document.querySelectorAll(sel).forEach(function (el) {
            if (el.disabled || el.readOnly || !el.getClientRects().length) return;
            var v = String(el.value || '').trim();
            if (el.id) out[el.id] = v;
            var n = el.getAttribute('name');
            if (n && !(n in out)) out[n] = v;
        });
        return out;
    """

    @staticmethod
    def _campos_llenados_quedaron_vacios(ids_llenados, valores_dom, minimo=2):
        """True si el form se reseteó después de llenarlo: de los campos de texto que el
        robot llenó y que siguen visibles, hay al menos `minimo` y TODOS están vacíos.
        Lógica pura (testeable sin navegador). Con menos de `minimo` campos no se opina:
        un campo solo vacío puede ser un opcional o uno que el form limpió a propósito."""
        presentes = [valores_dom[i] for i in ids_llenados if i in valores_dom]
        if len(presentes) < minimo:
            return False
        return all(not str(v or "").strip() for v in presentes)

    def _ids_llenados_paso_actual(self):
        paso = getattr(self, "_current_step", 1)
        prefijo = f"Paso{paso}::"
        return [k[len(prefijo):] for k in (getattr(self, "current_row_field_values", None) or {})
                if k.startswith(prefijo)]

    def _form_se_reseteo_tras_llenar(self):
        """¿Los campos que se acaban de llenar quedaron vacíos? Pasa cuando el form se
        re-renderiza o recarga solo (p. ej. tras el error de event_id, o si terminaba de
        inicializarse mientras se llenaba) y borra todo antes del envío."""
        ids = self._ids_llenados_paso_actual()
        if not ids:
            return False
        try:
            valores = self.driver.execute_script(self._VALORES_TEXTO_VISIBLES_JS) or {}
        except Exception:
            return False
        return self._campos_llenados_quedaron_vacios(ids, valores)

    def _rellenar_si_form_se_reseteo(self, form_data, es_libro_reclamaciones=False):
        """Si el form borró lo que se llenó, espera a que se estabilice y lo vuelve a
        llenar (una sola vez). Devuelve el nombre de la captura 'completado' nueva, o
        None si no hizo falta rellenar."""
        if not self._form_se_reseteo_tras_llenar():
            return None
        print("  ↺ El formulario se vació después de llenarlo (se re-renderizó/recargó). "
              "Esperando a que se estabilice y rellenando...")
        try:
            WebDriverWait(self.driver, 10).until(
                lambda d: d.execute_script("return document.readyState") == "complete"
            )
        except Exception:
            pass
        time.sleep(1.5)
        if es_libro_reclamaciones:
            return self._fill_libro_reclamaciones_direct(form_data)
        return self.fill_form_fields(form_data)

    def _esperar_recarga_tras_event_id(self, use_iframe, expected_form_url, timeout=12):
        """Tras el error de event_id el form se recarga solo. Espera a que esa recarga
        haya pasado de verdad (los campos que se llenaron vuelven a estar vacíos en un
        documento ya cargado) en vez de un sleep fijo: si se rellena antes de la recarga,
        la recarga borra todo y el reintento se envía vacío. Si el form nunca se resetea,
        se sigue igual al agotar el timeout (mismo comportamiento que antes)."""
        fin = time.time() + timeout
        time.sleep(1)
        while time.time() < fin:
            try:
                if use_iframe:
                    self.driver.switch_to.default_content()
                    _ifr, _ = self._pick_gm_iframe(
                        self.driver.find_elements(By.TAG_NAME, "iframe"),
                        expected_url=expected_form_url)
                    if _ifr is None:
                        time.sleep(0.5)
                        continue
                    self.driver.switch_to.frame(_ifr)
                listo = self.driver.execute_script("return document.readyState") == "complete"
                if listo and self._form_se_reseteo_tras_llenar():
                    print("  ✓ Formulario recargado tras error event_id")
                    time.sleep(1)  # dejar que termine de montar dropdowns/validaciones
                    return True
            except Exception:
                pass
            time.sleep(0.5)
        print(f"  ⚠ No se detectó la recarga del formulario en {timeout}s; se rellena igual")
        return False

    def _detect_event_id_error(self):
        """Detecta el cartel de error 'Lo siento / Ocurrió un inconveniente' (falta de event_id)."""
        return any(
            pattern in text.lower()
            for text in self._visible_send_error_texts()
            for pattern in self._EVENT_ID_PATTERNS
        )

    def _visible_send_error_texts(self):
        """Lee el texto visible del documento y de los contenedores comunes de error."""
        texts = []
        try:
            page_text = self.driver.find_element(By.TAG_NAME, "body").text
            if page_text:
                texts.append(page_text)
        except Exception:
            pass
        try:
            popup_els = self.driver.find_elements(
                By.CSS_SELECTOR,
                "div[class*='modal'], div[class*='popup'], div[role='dialog'], "
                "div[role='alert'], div[class*='alert'], div[class*='error-msg'], "
                "div[class*='message'], p[class*='error']"
            )
            for el in popup_els:
                try:
                    if el.is_displayed():
                        text = el.text
                        if text:
                            texts.append(text)
                except Exception:
                    continue
        except Exception:
            pass
        return texts

    @staticmethod
    def _is_brazil_raq_form_url(form_url):
        from urllib.parse import urlsplit

        try:
            parsed = urlsplit(str(form_url or "").strip())
            return (
                (parsed.hostname or "").lower() == "secure-developments.com"
                and parsed.path.rstrip("/").lower()
                == "/commonwealth/brasil/gm_forms/raq"
            )
        except ValueError:
            return False

    @staticmethod
    def _is_raq_submission(*urls):
        from urllib.parse import unquote, urlsplit

        raq_form_paths = {"raq", "raq-nuevo", "raq-revamp"}
        raq_landing_paths = {
            "solicitar-contato",
            "solicitar-contacto",
            "solicitar-cotacao",
            "solicitar-cotizacion",
        }
        excluded_markers = ("eletrico", "electric", "camiones", "pda-")
        paths = []
        for url in urls:
            try:
                path = unquote(urlsplit(str(url or "").strip()).path).casefold().rstrip("/")
            except ValueError:
                continue
            folded_path = unicodedata.normalize("NFD", path)
            folded_path = "".join(
                char for char in folded_path if unicodedata.category(char) != "Mn"
            )
            paths.append(folded_path)

        for path in paths:
            final_segment = path.rsplit("/", 1)[-1]
            if (
                final_segment in raq_form_paths
                and not any(marker in path for marker in excluded_markers)
            ):
                return True
        if any(
            "raq" in path.rsplit("/", 1)[-1]
            and path.rsplit("/", 1)[-1] not in raq_form_paths
            for path in paths
        ):
            return False
        return any(
            path.rsplit("/", 1)[-1] in raq_landing_paths
            and not any(marker in path for marker in excluded_markers)
            for path in paths
        )

    def _raq_total_attempts(self, landing_url, expected_form_url):
        if not self._is_raq_submission(landing_url, expected_form_url):
            return 0
        country = unicodedata.normalize(
            "NFD", str((self.config or {}).get("pais", "")).casefold()
        )
        country = "".join(
            char for char in country if unicodedata.category(char) != "Mn"
        )
        return 3 if country in {"brasil", "brazil", "br"} else 2

    def _detect_brazil_raq_known_issue(self, expected_form_url):
        if not self._is_brazil_raq_form_url(expected_form_url):
            return False
        for text in self._visible_send_error_texts():
            folded = unicodedata.normalize("NFD", text.casefold())
            folded = "".join(
                char for char in folded if unicodedata.category(char) != "Mn"
            )
            if any(
                pattern in folded
                for pattern in self._BRAZIL_RAQ_SEND_ERROR_PATTERNS
            ):
                return True
        return False

    @classmethod
    def _brazil_raq_final_issue_result(cls):
        return (
            f"{cls._BRAZIL_RAQ_KNOWN_ISSUE_RESULT} "
            f"Mensaje: «{cls._BRAZIL_RAQ_SEND_ERROR_COPY}»"
        )

    def _retry_raq_submission(
        self,
        form_data,
        landing_url,
        expected_form_url,
        ss_counter,
        use_iframe,
        is_libro_reclamaciones,
        total_attempts,
    ):
        """Reload and refill a complete RAQ flow for each remaining attempt."""
        form_inserto_name = ""
        last_error = ""
        for attempt in range(2, total_attempts + 1):
            self.frenar_si_pidieron_detener()
            print(
                f"  ↺ RAQ: intento completo {attempt}/{total_attempts} "
                "(recargando landing y formulario)..."
            )
            try:
                self.driver.switch_to.default_content()
                form_inserto_name = self.process_landing_page(
                    landing_url,
                    ss_counter,
                    take_screenshot=False,
                )
                if use_iframe:
                    retry_iframe = self.find_and_position_to_form(expected_form_url)
                    if not retry_iframe:
                        try:
                            retry_iframe, _ = self._pick_gm_iframe(
                                self.driver.find_elements(By.TAG_NAME, "iframe"),
                                expected_url=expected_form_url,
                            )
                        except Exception:
                            retry_iframe = None
                    if not retry_iframe:
                        raise RuntimeError(
                            "no se encontró el iframe del RAQ tras recargar la landing"
                        )
                    retry_iframe_src = (
                        retry_iframe.get_attribute("src") or expected_form_url
                    )
                    self._entrar_al_iframe(retry_iframe)
                    self._maybe_click_raq_cta(landing_url, retry_iframe_src)
                else:
                    self.driver.switch_to.default_content()
                    self._maybe_click_raq_cta(landing_url, expected_form_url)

                self.wait_for_form_ready_in_iframe()
                if is_libro_reclamaciones:
                    form_completado_name = self._fill_libro_reclamaciones_direct(
                        form_data
                    )
                else:
                    form_completado_name = self.fill_form_fields(form_data)
                filled_again = self._rellenar_si_form_se_reseteo(
                    form_data, is_libro_reclamaciones
                )
                if filled_again:
                    form_completado_name = filled_again
                if self.screenshot_manager and self.config.get("capturas", True):
                    try:
                        self.screenshot_manager.take_form_screenshot(
                            ss_counter,
                            f"completado_intento{attempt}",
                            full_page=True,
                        )
                    except Exception as screenshot_error:
                        print(
                            "  ⚠ No se pudo guardar la captura del reintento; "
                            f"se continúa con el envío: {screenshot_error}"
                        )

                result_text, ty_page_name = self.submit_and_verify_form(
                    ss_counter, expected_form_url
                )
                if ty_page_name is not None:
                    return result_text, ty_page_name, form_inserto_name, ""
                last_error = result_text or "sin confirmación del envío"
            except DetenidoPorUsuario:
                raise
            except Exception as exc:
                last_error = f"Error durante el intento {attempt}: {exc}"
                print(f"  ⚠ {last_error}")

        return "", None, form_inserto_name, last_error

    def _apply_row_color(self, sheet, row_index, is_ok, start_col=None,
                         form_coincide_col=None, form_coincide_ok=None, estado=None,
                         lead_salio=True):
        """Colorea SOLO las columnas de resultado (desde start_col): verde (ok), naranja
        (aviso de URL / form / TYP) o rojo (error). Los datos de entrada quedan sin color.

        El naranja tiene dos tonos según si el lead salió o no: "Reintentar fallidos"
        lee el color de "Resultado" para saber qué filas volver a correr."""
        from osocio.utils.reintento_fallidos import (NARANJA_ENVIADO, NARANJA_SIN_ENVIO,
                                                     ROJO_FALLA)
        GREEN_ROW  = PatternFill(fill_type="solid", fgColor="C6EFCE")
        RED_ROW    = PatternFill(fill_type="solid", fgColor=ROJO_FALLA)
        GREEN_CELL = PatternFill(fill_type="solid", fgColor="375623")
        RED_CELL   = PatternFill(fill_type="solid", fgColor="C00000")
        ORANGE_CELL = PatternFill(fill_type="solid", fgColor="FFC000")
        WHITE_FONT = Font(color="FFFFFF", bold=True)

        if estado is None:
            estado = "ok" if is_ok else "error"
        if estado == "ok":
            row_fill = GREEN_ROW
        elif estado == "aviso":
            row_fill = PatternFill(fill_type="solid",
                                   fgColor=NARANJA_ENVIADO if lead_salio else NARANJA_SIN_ENVIO)
        else:
            row_fill = RED_ROW
        for col in range(start_col or 1, sheet.max_column + 1):
            sheet.cell(row=row_index, column=col).fill = row_fill

        if form_coincide_col and form_coincide_ok is not None:
            cell = sheet.cell(row=row_index, column=form_coincide_col)
            if form_coincide_ok:
                cell.fill, cell.font = GREEN_CELL, WHITE_FONT
            elif estado == "error":
                cell.fill, cell.font = RED_CELL, WHITE_FONT
            else:
                cell.fill, cell.font = ORANGE_CELL, Font(color="000000", bold=True)

    @staticmethod
    def _color_estado_url(valor):
        """Color de la celda de estado de una URL: verde 200, ámbar redirige, rojo el resto.
        Con "Esperada: … | Inserta: …" manda el peor de los dos."""
        txt = str(valor or "").strip().upper()
        if txt in ("-", ""):
            return None
        peor = "C6EFCE"
        for parte in txt.split("|"):
            p = parte.strip()
            if p.startswith(("ESPERADA:", "INSERTA:")):
                p = p.split(":", 1)[1].strip()
            if p.startswith("200"):
                continue
            if "REDIRIGE" in p:
                peor = "FFC000" if peor == "C6EFCE" else peor
            else:
                return "FFC7CE"
        return peor

    def _estado_urls_form(self, esperada, inserta):
        """Texto de "Estado URL form": el de la esperada y, si el form inserto es OTRA URL,
        también el de la inserta (para ver que la que realmente está en la landing anda)."""
        base = getattr(self, "_estado_url_form", "-") or "-"
        inserta = (inserta or "").strip()
        if not esperada or not inserta.lower().startswith("http") \
                or self._diferencia_url_form(inserta, esperada)[0]:
            return base
        try:
            from osocio.utils.url_status import check_url_status
            st = check_url_status(inserta)
            return f"Esperada: {base} | Inserta: {st.get('label', '-')}"
        except Exception:
            return base

    def pidieron_detener(self):
        ev = getattr(self, "stop_event", None)
        return bool(ev is not None and ev.is_set())

    def frenar_si_pidieron_detener(self):
        """Justo antes de tocar Enviar: si se pidió detener, el lead no sale."""
        if self.pidieron_detener():
            print("⏹ Detención pedida por el usuario: NO se toca Enviar.")
            raise DetenidoPorUsuario(MENSAJE_DETENIDO)

    def submit_and_verify_form(self, current_ss_number, expected_form_url):
        """Envía el formulario y verifica resultado"""
        expected_form_url = self._sanitize_url(expected_form_url)
        # `chequeo_campos` llena el formulario COMPLETO (todos los campos, todos los pasos)
        # y sólo se saltea el envío. Es distinto de solo_verificar_visual/no_enviar_lead, que
        # cortan el llenado a los 2 campos porque su objetivo es nada más ver que el form
        # carga. Acá interesa lo contrario: verificar que todo se llena, sin generar leads.
        if bool(self.config.get("solo_verificar_visual", False)
                or self.config.get("no_enviar_lead", False)
                or self.config.get("chequeo_campos", False)):
            print("🚫 [DEBUG] Modo 'No enviar lead' activo. Omitiendo envío final.")
            return "PASS (Verificación visual)", "Verificación visual"
        try:
            boton_enviar, used_sel = self._resolve_submit_button(wait_seconds=3)
            if not boton_enviar:
                raise Exception("No se encontró el botón de envío con ningún selector")
            print(f"Botón enviar encontrado con selector: {used_sel}")

            # Foto del estado REAL del form justo antes de enviar: es lo que viaja en el
            # lead y lo que hay que poder comparar después contra la base de datos.
            try:
                self._sync_tracked_with_dom_before_submit(getattr(self, "_current_form_data", {}))
            except Exception as _se:
                print(f"Aviso: no se pudo sincronizar el tracking con el DOM: {_se}")

            self._scroll_element_into_view(boton_enviar)
            time.sleep(0.3)
            self.frenar_si_pidieron_detener()

            try:
                boton_enviar.click()
            except:
                self.driver.execute_script("arguments[0].click();", boton_enviar)

            print("Clic en enviar (completado) realizado. Verificando resultado...")

            # Detección de TY para forms 2.0 (/tools/forms): mensaje de agradecimiento.
            # OJO: no basta con buscar texto — el encabezado del form ("...e entraremos
            # em contato") daría falso positivo. Sólo hay TY si el form (botón Enviar) ya
            # NO está visible (fue reemplazado por la confirmación) Y hay una frase fuerte.
            def _tiene_thankyou_texto_2_0(d):
                try:
                    _cur = (d.current_url or "").lower()
                except Exception:
                    _cur = ""
                if "/tools/" not in _cur:
                    return False
                # Si el botón Enviar sigue visible, el form NO se envió → no es TY.
                try:
                    _submit_visible = d.execute_script("""
                        var els = document.querySelectorAll("button, input[type='submit'], input[type='button']");
                        for (var i=0;i<els.length;i++){
                            var e=els[i];
                            var t=((e.innerText||e.value||"")+"").trim().toLowerCase();
                            if(e.offsetParent!==null && (t==='enviar' || t.indexOf('enviar')===0)){ return true; }
                        }
                        return false;
                    """)
                    if _submit_visible:
                        return False
                except Exception:
                    pass
                try:
                    _txt = d.execute_script(
                        "return (document.body && document.body.innerText) ? document.body.innerText : '';"
                    ) or ""
                except Exception:
                    _txt = ""
                _txt = _txt.lower()
                # Frases que sólo aparecen en la confirmación (no en el encabezado del form).
                _markers = (
                    "obrigado", "obrigada",
                    "recebemos sua solicit", "recebemos seu contato",
                    "sua solicitação foi recebida", "solicitação enviada",
                    "recebido com sucesso", "recebida com sucesso",
                    "enviado com sucesso", "cadastro realizado",
                    "dados enviados", "mensagem enviada",
                    "gracias por", "thank you for",
                )
                return any(m in _txt for m in _markers)

            # Verificación positiva: esperar div#thank-you con display:block (dentro del iframe)
            def _ty_visible(d):
                # AEM por content path (ej. Cadillac Brasil): la TY no es un div nuevo,
                # el mismo guideContainer cambia su data-path a …guideThankYouPage.html.
                # Es un chequeo estructural, así que va primero: no depende de textos.
                if getattr(self, "_aem_content_path", ""):
                    try:
                        if self._aem_ty_presente():
                            return True
                    except Exception:
                        pass
                # GM Wrapped reemplaza el formulario por la historia calculada, no por una
                # thank-you page. Es la confirmación propia de su POST /api/submit.
                if getattr(self, "_gm_wrapped_active", False) and self._gm_wrapped_success_visible():
                    return True
                # Plataforma clásica: div#thank-you display:block
                try:
                    el = d.find_element(By.CSS_SELECTOR, "div#thank-you")
                    style = el.get_attribute("style") or ""
                    if "display: block" in style or "display:block" in style:
                        return True
                except Exception:
                    pass
                # Bolivia: iframe navega a nueva URL cuyo documento tiene div.rp-wrapper
                try:
                    d.find_element(By.CSS_SELECTOR, "div.rp-wrapper")
                    return True
                except Exception:
                    pass
                # Libro de Reclamaciones de Perú (form-reclamos): su confirmación no es un
                # div#thank-you sino un div propio que REEMPLAZA al formulario, con el número
                # correlativo del reclamo y un CTA para descargarlo. El lead se enviaba bien
                # pero, al no reconocer esta TY, se reportaba como "sin confirmación TY Page"
                # y se reintentaba al pepe, generando un segundo reclamo por cada corrida.
                try:
                    el = d.find_element(By.CSS_SELECTOR, "div.reclamos-typ")
                    if el.is_displayed():
                        return True
                except Exception:
                    pass
                # Forms 2.0 (URL con /tools/forms): la TY NO es div#thank-you sino un
                # mensaje de agradecimiento (Gracias / Obrigado / Thank you / etc.).
                try:
                    if _tiene_thankyou_texto_2_0(d):
                        return True
                except Exception:
                    pass
                return False

            # El banner de error de event_id ("Lo siento, ocurrió un inconveniente…") es
            # EFÍMERO: en algunos forms se borra a los ~5s. Si sólo se lo busca después de
            # agotar los 15s de espera de la TY ya no está, y el envío fallido se reportaba
            # como "Formulario sigue visible" en vez de como error de servidor. Por eso se
            # chequea durante la espera y se corta apenas aparece.
            _event_id_seen = [False]
            _brazil_raq_issue_seen = [False]

            def _ty_or_event_id_error(d):
                if _ty_visible(d):
                    return True
                try:
                    if self._detect_brazil_raq_known_issue(expected_form_url):
                        _brazil_raq_issue_seen[0] = True
                        return True
                    if self._detect_event_id_error():
                        _event_id_seen[0] = True
                        return True
                except Exception:
                    pass
                return False

            try:
                WebDriverWait(self.driver, 15).until(_ty_or_event_id_error)
                if _brazil_raq_issue_seen[0]:
                    raise TimeoutException("Brazil RAQ known send issue detected")
                if _event_id_seen[0]:
                    raise TimeoutException("event_id error detectado durante la espera de TY")
                result_text = "Lead enviado correctamente"
                print("TY div detectado. Esperando carga completa...")
                time.sleep(1)

            except TimeoutException:
                if _brazil_raq_issue_seen[0] or self._detect_brazil_raq_known_issue(
                    expected_form_url
                ):
                    result_text = (
                        "ERROR_BRAZIL_RAQ_KNOWN: "
                        + self._BRAZIL_RAQ_SEND_ERROR_COPY
                    )
                    print(f" Error conocido de envío Brasil RAQ: {result_text}")
                    return result_text, None
                if _event_id_seen[0]:
                    result_text = "ERROR_EVENT_ID: Error de servidor al envío - formulario recargado automáticamente"
                    print(f" Error event_id detectado en página: {result_text}")
                    return result_text, None

                # T3/AEM: capturar SIEMPRE el estado post-submit aunque no haya TY, para
                # que se vea qué pasó (form más largo → full-page).
                if getattr(self, "_is_aem", False) and self.screenshot_manager:
                    try:
                        self.driver.switch_to.default_content()
                        self.screenshot_manager.take_form_screenshot(current_ss_number, "post_submit", full_page=True)
                        print("Captura post_submit (sin TY) tomada")
                    except Exception as _pe:
                        print(f"Error capturando post_submit: {_pe}")

                # Chequeo específico: error de event_id del servidor ("Lo siento / Ocurrió un inconveniente")
                if self._detect_brazil_raq_known_issue(expected_form_url):
                    result_text = (
                        "ERROR_BRAZIL_RAQ_KNOWN: "
                        + self._BRAZIL_RAQ_SEND_ERROR_COPY
                    )
                    print(f" Error conocido de envío Brasil RAQ: {result_text}")
                    return result_text, None
                if self._detect_event_id_error():
                    result_text = "ERROR_EVENT_ID: Error de servidor al envío - formulario recargado automáticamente"
                    print(f" Error event_id detectado en página: {result_text}")
                    return result_text, None

                # Fallback: checks negativos
                desc_errores = self._describir_errores_visuales()
                if desc_errores:
                    result_text = f"Error visual detectado: {desc_errores} (TY Page no detectada)"
                    print(result_text)
                    return result_text, None
                if self._has_visible_required_field():
                    result_text = "Formulario sigue visible (TY Page no detectada)"
                    print(result_text)
                    return result_text, None
                # Sin errores y sin campos visibles pero sin TY — señal para retry
                print("TY Page no detectada (sin errores). Señalando para retry...")
                return "Enviado sin confirmación TY Page", None

            # TY con CTA: buscar link/CTA en la TY, verificarlo con click real y dejar
            # captura de evidencia en la carpeta de screenshots del browser. (gm_forms /
            # gm_front — no aplica a forms 2.0/AEM, que tienen su propio flujo.)
            try:
                from osocio.utils.ty_cta import investigate_ty_cta, format_ty_cta, format_link_issue
                _cta_info = investigate_ty_cta(
                    self.driver, log=print,
                    evidence_dir=self.SCREENSHOT_DIR,
                    take_screenshot=bool(self.config.get("capturas", True)),
                )
                self._ty_cta = format_ty_cta(_cta_info)
                self._link_issue = format_link_issue(_cta_info)
                self._link_issue_present = bool(_cta_info.get("has_weird"))
            except Exception as _cta_e:
                print(f"Error investigando CTA en TY: {_cta_e}")

            # TY div detectado — capturar la TY ACOTADA al área del form (muestra "Solicitud
            # enviada"), NO toda la landing (para eso están landing_inicial y landing_final).
            # Si falla la captura o se cae la conexión del driver después de haber confirmado
            # la TYP, el lead YA se envió correctamente: no pisar `result_text` ni devolver
            # `ty_page_name=None` (eso dispararía reintentos duplicados o marcaría FAIL).
            ty_page_name = ""
            try:
                self.driver.switch_to.default_content()
                print("Salido del contexto iframe")
                self.reposition_to_form(expected_form_url)
                ty_page_name = self.screenshot_manager.fname("form", "typage", current_ss_number)
                self.screenshot_manager.take_form_screenshot(current_ss_number, "typage", full_page=True)
                print("Captura 3/3: TY Page (área del formulario)")
            except Exception as _ty_cap_e:
                print(f"  ⚠ TY confirmada pero falló la captura post-envío: {_ty_cap_e}")
            return result_text, ty_page_name

        except DetenidoPorUsuario:
            raise
        except Exception as e:
            result_text = f"Error al enviar: {e}"
            print(result_text)
            return result_text, None
    
    def _log(self, msg):
        """Log a consola. No escribe archivo: el portable no debe dejar debug_run.log al usuario."""
        try:
            print(msg)
        except Exception:
            pass

    def run(self, progress_callback=None):
        """Ejecuta el proceso completo - MÉTODO UNIFICADO PARA TODOS LOS PAÍSES"""
        try:
            # Configuración inicial
            self.setup_directories_and_files()
            self._log(f"run() iniciado — {self.config.get('pais','?')}")
            self.initialize_browser()
            
            print(f"\nINICIANDO EJECUCIÓN #{self.RUN_NUMBER} - {self.config['pais'].upper()}")
            print(f"Screenshots: {self.SCREENSHOT_DIR}")
            print(f"Resultados: {self.RESULTADOS_PATH}")
            
            # Cargar Excel
            wb = self.safe_load_workbook(self.EXCEL_PATH)
            sheet = wb.active

            if self._delete_sheet_column_if_header(sheet, "Mensajes Error"):
                print("Columna 'Mensajes Error' eliminada del libro (ya no se usa)")
            
            # Verificar y crear columnas necesarias
            headers = [cell.value for cell in sheet[1] if cell.value]
            required_columns = ["Estado", "Resultado", "Formulario Inserto", "Formulario Completado", "TY Page",
                                "TYP con CTA", "LINK ISSUE TYP",
                                "Form URL esperada", "Form URL encontrada", "Form coincide",
                                "Datos vs Excel", "Motivo",
                                "Estado URL landing", "Estado URL form",
                                "CTA Eletricos BR"]

            for col_name in required_columns:
                if col_name not in headers:
                    headers.append(col_name)
                    sheet.cell(row=1, column=len(headers)).value = col_name
                    print(f"Columna '{col_name}' agregada al Excel")

            self.safe_save_workbook(wb, self.RESULTADOS_PATH)

            # Obtener índices de columnas
            headers = [cell.value for cell in sheet[1] if cell.value]
            result_col = headers.index("Resultado") + 1
            estado_col = headers.index("Estado") + 1 if "Estado" in headers else None
            form_inserto_col = headers.index("Formulario Inserto") + 1
            form_completado_col = headers.index("Formulario Completado") + 1
            ty_page_col = headers.index("TY Page") + 1
            ty_cta_col = headers.index("TYP con CTA") + 1 if "TYP con CTA" in headers else None
            link_issue_col = headers.index("LINK ISSUE TYP") + 1 if "LINK ISSUE TYP" in headers else None
            form_url_esperada_col   = headers.index("Form URL esperada") + 1
            form_url_encontrada_col = headers.index("Form URL encontrada") + 1
            form_coincide_col = headers.index("Form coincide") + 1
            datos_vs_excel_col = headers.index("Datos vs Excel") + 1 if "Datos vs Excel" in headers else None
            motivo_col = headers.index("Motivo") + 1 if "Motivo" in headers else None
            estado_url_landing_col = (headers.index("Estado URL landing") + 1
                                      if "Estado URL landing" in headers else None)
            estado_url_form_col = (headers.index("Estado URL form") + 1
                                   if "Estado URL form" in headers else None)
            cta_eletricos_col = (headers.index("CTA Eletricos BR") + 1
                                 if "CTA Eletricos BR" in headers else None)

            ss_counter = 1
            _total_leads = max(0, sheet.max_row - 1)
            _done_leads = 0
            # Resumen autoritativo por formulario (lo lee la UI para el modal / email).
            self.run_summary = {
                "ok": 0, "fail": 0, "warn": 0, "total": _total_leads,
                "ok_rows": [], "fail_rows": [], "warn_rows": [],
            }

            # Encabezados SIN filtrar los vacíos: los índices tienen que alinear con la fila
            raw_headers = [cell.value for cell in sheet[1]]

            # Procesar cada fila
            for i, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
                if self.pidieron_detener():
                    print(f"⏹ Detenido por el usuario: no se procesan las filas desde la {i}.")
                    break
                self.begin_row_tracking()
                # Columnas SI/NO que apuntan a un checkbox por name/id (ver build_checkbox_prefs)
                self.checkbox_prefs = self.build_checkbox_prefs(raw_headers, row)
                if self.checkbox_prefs:
                    print(f"  ☑ Preferencias de checkbox (Excel): {self.checkbox_prefs}")
                # Columnas con el name de un grupo de checkboxes y las opciones separadas por coma
                self.checkbox_opciones = self.build_checkbox_opciones(raw_headers, row)
                # Columnas con el name de un grupo de radios (ver build_radio_prefs)
                self.radio_prefs = self.build_radio_prefs(raw_headers, row)
                if len(row) < 2:
                    print(f"Saltando fila {i}: no tiene suficientes columnas")
                    continue
                    
                landing_url, expected_form_url = row[:2]
                landing_url = self._sanitize_url(landing_url)
                expected_form_url = self._sanitize_url(expected_form_url)
                if not isinstance(landing_url, str):
                    landing_url = str(landing_url or "").strip()
                if not isinstance(expected_form_url, str):
                    expected_form_url = str(expected_form_url or "").strip()
                else:
                    expected_form_url = expected_form_url.strip()

                if not landing_url or landing_url.strip() == "":
                    if not expected_form_url or expected_form_url.strip() == "":
                        print(f"Saltando fila {i}: no hay URL de landing ni de formulario")
                        continue
                    # Form standalone: navegar directo a la URL del form, sin iframe
                    print(f"Fila {i}: sin landing URL — navegando directo al form: {expected_form_url}")
                    landing_url = expected_form_url
                    expected_form_url = ""

                # Formularios AEM identificados por content path (ej. Cadillac Brasil):
                # la columna "Formulario" no es una URL sino la ruta del componente
                # (/content/forms/af/...). El form está embebido en la landing, sin
                # iframe, y se lo reconoce por el atributo data-path del guideContainer.
                self._aem_content_path = ""
                if expected_form_url.startswith("/content/"):
                    self._aem_content_path = expected_form_url.rstrip("/")
                    print(f"🧩 Formulario AEM por content path: {self._aem_content_path}")
                    expected_form_url = ""

                use_iframe = bool(expected_form_url)
                self._configure_gm_wrapped_row(landing_url, expected_form_url, raw_headers, row)
                self._avisar_lead("inicio", fila=i, numero=_done_leads + 1, total=_total_leads,
                                  url=landing_url)

                form_data = self.extract_form_data(row)
                result_text = ""
                form_url_mismatch = False
                self.expected_form_url = expected_form_url
                self.ss_counter = ss_counter

                form_inserto_name = ""
                form_completado_name = ""
                ty_page_name = ""
                self._url_form_encontrado = ""
                self._errores_ss_taken = False
                self._landing_issue = ""   # 404 / error de carga de la landing (se llena en process_landing_page)
                # Región / ciudad / concesionario elegidos en esta fila (rotación del día).
                self._rotacion_fila = {}
                self._aviso_rotacion = ""

                # Estado HTTP real de las URLs: Selenium no expone el status code, así que
                # si la landing da 404 o el form está caído (503), el lead falla sin decir
                # por qué. Se consulta aparte para que el Excel muestre la causa.
                self._estado_url_landing = "-"
                self._estado_url_form = "-"
                self._url_status_problema = ""
                # Chequeo extra del CTA de eléctricos (sólo aplica al RAQ de Brasil).
                self._cta_eletricos = "-"
                try:
                    from osocio.utils.url_status import check_url_status, format_status_pair
                    _st_landing = check_url_status(landing_url)
                    _st_form = check_url_status(expected_form_url) if expected_form_url else {}
                    self._estado_url_landing = _st_landing.get("label", "-")
                    self._estado_url_form = _st_form.get("label", "-") if _st_form else "-"
                    self._url_status_problema = format_status_pair(_st_landing, _st_form)
                    print(f"🌐 Estado URL landing: {self._estado_url_landing}")
                    if expected_form_url:
                        print(f"🌐 Estado URL form:    {self._estado_url_form}")
                except Exception as _use:
                    print(f"Aviso: no se pudo verificar el estado de las URLs: {_use}")
                # Resetear URLs y frame en screenshot_manager al inicio de cada fila
                if self.screenshot_manager:
                    self.screenshot_manager.url_form_esperado   = expected_form_url
                    self.screenshot_manager.url_form_encontrado = ""
                    # Slug del form para los nombres de captura (siempre el mismo dentro de la fila).
                    self.screenshot_manager.form_slug = self._slug_for(landing_url, expected_form_url)
                    self.screenshot_manager.current_frame       = None

                print(f"\n Procesando fila {i}: {landing_url}")

                try:
                    # 1. Procesar landing page. Si vamos a pausar para login manual (solo en la
                    #    primera fila), la captura de landing se toma DESPUÉS del login.
                    _pausar = (i == 2 and bool(self.config.get('pausar_autenticacion', False)))
                    form_inserto_name = self.process_landing_page(landing_url, ss_counter,
                                                                  take_screenshot=not _pausar)

                    # 1b. Pausa opcional para autenticación manual (SSO / MFA / credenciales)
                    if _pausar:
                        from tkinter import messagebox
                        self._log("[INFO] Pausando ejecución para autenticación manual...")
                        res = messagebox.askokcancel(
                            "Ocioso — Autenticación Manual",
                            "Se pausó la ejecución antes del primer formulario para que puedas iniciar sesión.\n\n"
                            "1. Completá la autenticación / login en la ventana del navegador.\n"
                            "2. Asegurate de quedar en la página del formulario.\n"
                            "3. 'Aceptar' continúa con el llenado automático; 'Cancelar' detiene el proceso.",
                        )
                        if not res:
                            raise InterruptedError("Ejecución cancelada por el usuario durante la pausa de autenticación.")
                        self._log("[INFO] Resumiendo ejecución...")
                        # Ya autenticado: por defecto mandar el navegador fuera de pantalla para que
                        # el resto del llenado corra en segundo plano y no le robe el foco al usuario.
                        # Si el usuario activó "Preview: ver navegador durante todo el envío", se deja
                        # visible el navegador el resto de la corrida.
                        if not self.config.get('preview_visible_browser', False):
                            try:
                                self.driver.set_window_position(10000, 0)
                            except Exception:
                                pass
                        try:
                            self.driver.switch_to.default_content()
                        except Exception:
                            pass
                        # El pre-scroll/lazy-load anterior corrió sobre la pantalla de login, no
                        # sobre la landing: hay que reprocesarla ya autenticado o el iframe del
                        # formulario nunca llega a estar en el DOM.
                        form_inserto_name = self.process_landing_page(landing_url, ss_counter,
                                                                      take_screenshot=True)

                    # 2. Buscar iframe (solo si hay URL esperada en columna B); si no, formulario embebido en la página
                    if use_iframe:
                        target_iframe = self.find_and_position_to_form(expected_form_url)
                        # Form AEM que el Excel pide por su URL de iframe (…/formcontainer
                        # .iframe.br) pero la landing muestra embebido: se valida por la ruta,
                        # antes de caer a cualquier otro iframe de la página.
                        _ruta_aem = ""
                        if not target_iframe:
                            self.driver.switch_to.default_content()
                            _ruta_aem = self._aem_form_embebido(expected_form_url)
                        if not target_iframe and not _ruta_aem:
                            # Antes de agarrar "cualquier iframe GM": unos segundos más por el
                            # esperado. En Edge el correcto a veces llega tarde y se tomaba otro.
                            target_iframe = self._esperar_iframe_esperado(expected_form_url)
                            if target_iframe is not None:
                                print("Formulario esperado encontrado en la espera extra")
                        if not target_iframe and not _ruta_aem:
                            print("Formulario esperado no encontrado, buscando iframe GM disponible...")
                            try:
                                _cand, _es_gm = self._pick_gm_iframe(
                                    self.driver.find_elements(By.TAG_NAME, "iframe"),
                                    expected_url=expected_form_url)
                            except Exception:
                                _cand, _es_gm = None, False
                            if _cand is not None:
                                target_iframe = _cand
                                # Un iframe GM puede ser el mismo form con la URL escrita distinta
                                # (eso lo resuelve _diferencia_url_form más abajo) o OTRO form de la
                                # página. Antes se daba por bueno cualquier GM y el lead se llenaba
                                # en otro form y salía PASS (Perú agrofest, Brasil eletricos en Edge).
                                _src_cand = self._iframe_src_of(_cand)
                                if not _es_gm:
                                    form_url_mismatch = True
                                elif _src_cand and not self._diferencia_url_form(
                                        _src_cand, expected_form_url)[0]:
                                    print(f"⚠ El iframe GM disponible es OTRO form: {_src_cand}")
                                    form_url_mismatch = True
                            else:
                                form_url_mismatch = True
                        if target_iframe:
                            if form_url_mismatch:
                                print("Usando iframe disponible (URL de formulario no coincide con Excel)")
                            else:
                                print("Formulario correcto encontrado y posicionado")

                            _iframe_src = ""
                            try:
                                _iframe_src = target_iframe.get_attribute("src") or ""
                            except Exception:
                                pass

                            self._entrar_al_iframe(target_iframe)
                            if self.screenshot_manager:
                                self.screenshot_manager.current_frame = target_iframe

                            if not _iframe_src or _iframe_src.strip() == "" or _iframe_src.startswith("about:"):
                                try:
                                    _iframe_src = self.driver.execute_script("return window.location.href;") or ""
                                except Exception:
                                    pass

                            if _iframe_src and not _iframe_src.startswith("http"):
                                try:
                                    from urllib.parse import urljoin
                                    self.driver.switch_to.parent_frame()
                                    _landing_url = self.driver.current_url
                                    if self.screenshot_manager and self.screenshot_manager.current_frame:
                                        self.driver.switch_to.frame(self.screenshot_manager.current_frame)
                                    else:
                                        self.driver.switch_to.frame(target_iframe)
                                    _iframe_src = urljoin(_landing_url, _iframe_src)
                                except Exception:
                                    pass

                            if self.screenshot_manager:
                                self.screenshot_manager.url_form_encontrado = _iframe_src
                            self._url_form_encontrado = _iframe_src
                            print("Cambiado al contexto del iframe")
                            # Antes del click: la pantalla de cards todavía está visible.
                            self._verificar_cta_eletricos_br(landing_url, _iframe_src)
                            self._maybe_click_raq_cta(landing_url, _iframe_src)
                        elif _ruta_aem:
                            self._url_form_encontrado = _ruta_aem
                            if self.screenshot_manager:
                                self.screenshot_manager.url_form_encontrado = _ruta_aem
                            print(f"Formulario AEM embebido (sin iframe) correcto: {_ruta_aem}")
                        else:
                            form_url_mismatch = True
                            self.driver.switch_to.default_content()
                            print("No se encontró ningún iframe, intentando con documento principal")
                    else:
                        self.driver.switch_to.default_content()
                        print("Columna B vacía: formulario embebido en documento principal (sin iframe)")
                        # Form suelto (sin landing): el RAQ de Brasil igual arranca en la pantalla del CTA
                        self._maybe_click_raq_cta(landing_url)

                    # 2b. AEM por content path: confirmar que el guideContainer de la página
                    # es el formulario pedido en el Excel antes de llenar nada. Si no está,
                    # el lead falla con la causa exacta en vez de un error genérico.
                    if getattr(self, "_aem_content_path", ""):
                        if self._aem_form_presente():
                            self._url_form_encontrado = self._aem_content_path
                            print(f"Formulario AEM correcto en la página (data-path: {self._aem_content_path})")
                        else:
                            _paths = self._aem_guide_data_paths()
                            print(f"Formulario AEM NO encontrado. data-path presentes: {_paths}")
                            form_url_mismatch = True

                    # 3. Esperar a que el formulario esté listo
                    self.wait_for_form_ready_in_iframe()

                    # 3a. Captura del FORMULARIO VACÍO (área del form, antes de tocar nada).
                    if self.screenshot_manager:
                        try:
                            self.screenshot_manager.take_form_screenshot(ss_counter, "vacio", full_page=True)
                            print("Captura form_vacio tomada (formulario vacío inicial)")
                        except Exception as _e:
                            print(f"  ⚠ Captura form_vacio: {_e}")

                    # Detección T3/AEM temprana: los forms 2.0 son más largos → capturas full-page
                    self._is_aem = self._is_aem_adaptive_form()

                    # 3b. Click enviar vacío + captura errores (todos excepto libro-reclamaciones).
                    # El Libro de Reclamaciones se detecta por URL (landing o form) o por DOM,
                    # pero el llenado directo por ids cc_* sólo aplica si esos campos existen
                    # de verdad: si una URL trae 'reclamos' pero el form es otro, se llena con
                    # el motor normal en vez de quedar vacío.
                    _is_libro_reclamaciones = self._is_libro_reclamaciones_form(landing_url)
                    if _is_libro_reclamaciones and not self._has_libro_reclamaciones_fields():
                        print("URL de reclamos pero sin campos cc_*: se llena con el motor normal.")
                        _is_libro_reclamaciones = False
                    if not _is_libro_reclamaciones:
                        try:
                            _btn_empty, _ = self._resolve_submit_button(wait_seconds=2)
                            # Solo se clickea en vacío un ENVIAR real. Un CTA tipo "Siguiente"
                            # (ej. btn-steps-submit) matchea class*='submit' pero NO debe
                            # clickearse vacío: puede estar ausente hasta elegir un campo
                            # obligatorio o avanzar de paso indebidamente. Se llena primero.
                            if _btn_empty and self._is_next_button_element(_btn_empty):
                                _btn_empty = None
                            if _btn_empty:
                                self._scroll_element_into_view(_btn_empty)
                                time.sleep(0.3)
                                try:
                                    _btn_empty.click()
                                except Exception:
                                    self.driver.execute_script("arguments[0].click();", _btn_empty)
                                if getattr(self, "_gm_wrapped_active", False):
                                    self._gm_wrapped_initial_validation_clicked = True
                                time.sleep(0.5)  # esperar a que JS muestre los errores de validación
                                self._detectar_checkboxes_con_error()
                                if self.screenshot_manager:
                                    self.screenshot_manager.take_form_screenshot(ss_counter, "errores", full_page=True)
                                    self._errores_ss_taken = True
                                    print("Captura form_errores tomada (formulario vacío)")
                        except Exception as _e:
                            print(f"  ⚠ Click enviar vacío: {_e}")

                    # 4. Llenar campos del formulario
                    _original_field_mapping = None

                    try:
                        if _is_libro_reclamaciones:
                            print("URL libro-reclamaciones detectada: llenando nombre/teléfono/email directamente.")
                            form_completado_name = self._fill_libro_reclamaciones_direct(form_data)
                        else:
                            self._log(f"fill_form_fields() iniciando — fila {i}")
                            form_completado_name = self.fill_form_fields(form_data)
                            self._log(f"fill_form_fields() OK — fila {i}")

                        # 4b. Si el form se re-renderizó mientras se llenaba y borró todo, se
                        #     rellena antes de enviar (si no, se envía vacío y falla la validación).
                        if not (self.config.get("solo_verificar_visual", False) or self.config.get("no_enviar_lead", False)):
                            _relleno = self._rellenar_si_form_se_reseteo(form_data, _is_libro_reclamaciones)
                            if _relleno:
                                form_completado_name = _relleno

                        # 5. Enviar y verificar formulario
                        result_text, ty_page_name = self.submit_and_verify_form(ss_counter, expected_form_url)

                        # 5b. Fix específico Brasil: re-ingresar doc via send_keys antes del retry genérico
                        _raq_total_attempts = self._raq_total_attempts(
                            landing_url, expected_form_url
                        )
                        if (
                            ty_page_name is None
                            and not _raq_total_attempts
                            and "Error visual" in (result_text or "")
                        ):
                            if self._refill_brasil_doc_sendkeys(form_data):
                                print("  ↺ Re-ingreso doc Brasil via send_keys, reintentando envío...")
                                result_text, ty_page_name = self.submit_and_verify_form(ss_counter, expected_form_url)

                        # 5b2. Los RAQ se reintentan desde la landing completa para evitar
                        # falsos negativos; fuera de Brasil son 2 intentos totales y en Brasil 3.
                        _event_id_retry_done = False
                        if (
                            ty_page_name is None
                            and _raq_total_attempts
                            and not self.config.get("solo_verificar_visual", False)
                            and not self.config.get("no_enviar_lead", False)
                        ):
                            _event_id_retry_done = True
                            _initial_result_text = result_text
                            print(f"  ↺ RAQ fallido: se permiten hasta {_raq_total_attempts} intentos totales.")
                            (
                                _retry_result,
                                _retry_ty_page,
                                _retry_form_inserto,
                                _retry_error,
                            ) = self._retry_raq_submission(
                                form_data,
                                landing_url,
                                expected_form_url,
                                ss_counter,
                                use_iframe,
                                _is_libro_reclamaciones,
                                _raq_total_attempts,
                            )
                            if _retry_ty_page is not None:
                                result_text = _retry_result
                                ty_page_name = _retry_ty_page
                                if _retry_form_inserto:
                                    form_inserto_name = _retry_form_inserto
                            elif (
                                self._is_brazil_raq_form_url(expected_form_url)
                                and isinstance(_retry_error, str)
                                and _retry_error.startswith(
                                    "ERROR_BRAZIL_RAQ_KNOWN:"
                                )
                            ):
                                result_text = self._brazil_raq_final_issue_result()
                                ty_page_name = None
                            else:
                                result_text = (
                                    _retry_error
                                    or _initial_result_text
                                    or "Error RAQ: sin confirmación del envío."
                                )
                        elif (
                            ty_page_name is None
                            and isinstance(result_text, str)
                            and result_text.startswith("ERROR_EVENT_ID:")
                        ):
                            _event_id_retry_done = True
                            print("  ↺ Error event_id (intento 1). Esperando recarga automática del formulario...")
                            try:
                                # Esperar la recarga real del form (antes: sleep(4) fijo, que a
                                # veces rellenaba ANTES de la recarga y ésta borraba todo).
                                self._esperar_recarga_tras_event_id(use_iframe, expected_form_url)
                                if use_iframe:
                                    _ev_iframe = self.find_and_position_to_form(expected_form_url)
                                    if not _ev_iframe:
                                        # Mismo respaldo que el flujo principal: cualquier iframe GM.
                                        # Sin esto se llenaba la landing (BR captiva-ev en Mac: tomó la
                                        # flecha "Next Slide" del carrusel como el "Siguiente" del form).
                                        try:
                                            _ev_iframe, _ = self._pick_gm_iframe(
                                                self.driver.find_elements(By.TAG_NAME, "iframe"),
                                                expected_url=expected_form_url)
                                        except Exception:
                                            _ev_iframe = None
                                    if not _ev_iframe:
                                        raise RuntimeError("tras el error de event_id no se encontró el "
                                                           "iframe del form en la landing")
                                    self._entrar_al_iframe(_ev_iframe)
                                self.wait_for_form_ready_in_iframe()
                                if _is_libro_reclamaciones:
                                    form_completado_name = self._fill_libro_reclamaciones_direct(form_data)
                                else:
                                    form_completado_name = self.fill_form_fields(form_data)
                                _relleno = self._rellenar_si_form_se_reseteo(form_data, _is_libro_reclamaciones)
                                if _relleno:
                                    form_completado_name = _relleno
                                if self.screenshot_manager:
                                    self.screenshot_manager.take_form_screenshot(ss_counter, "completado_intento2", full_page=True)
                                    print("Captura formulario completo (intento 2 tras error event_id)")
                                result_text_2, ty_page_name_2 = self.submit_and_verify_form(ss_counter, expected_form_url)
                                if ty_page_name_2 is not None:
                                    result_text = result_text_2
                                    ty_page_name = ty_page_name_2
                                elif isinstance(result_text_2, str) and result_text_2.startswith("ERROR_EVENT_ID:"):
                                    result_text = ("Error event_id: lead NO enviado — el sitio mostró el cartel de error "
                                                   "de event_id al enviar, también en el reintento (2 intentos)")
                                    ty_page_name = None
                                    try:
                                        self.driver.switch_to.default_content()
                                        self.reposition_to_form(expected_form_url)
                                        ty_page_name = self.screenshot_manager.fname("landing", "typage", ss_counter)
                                        self.screenshot_manager.take_landing_screenshot(ss_counter, "typage")
                                    except Exception as _cap_e:
                                        print(f"Error capturando evidencia event_id: {_cap_e}")
                                else:
                                    result_text = ("Error event_id: lead NO enviado — el sitio mostró el cartel de error "
                                                   f"de event_id al enviar y el reintento falló: {result_text_2 or 'sin detalle'}")
                                    ty_page_name = ty_page_name_2
                            except Exception as _ev_e:
                                print(f"  Error en retry event_id: {_ev_e}")
                                result_text = ("Error event_id: lead NO enviado — el sitio mostró el cartel de error "
                                               f"de event_id al enviar y no se pudo reintentar: {_ev_e}")

                        # 5c-1. Retry rápido: recargar SOLO el iframe del formulario (no toda la
                        #       landing), rellenar de nuevo y reenviar, quedando posicionado en el form.
                        if ty_page_name is None and not _event_id_retry_done and use_iframe:
                            print(f"  ↺ Intento 2/2 (rápido): recargando solo el iframe (motivo: {result_text!r})...")
                            try:
                                if self._reload_form_iframe(expected_form_url):
                                    if _is_libro_reclamaciones:
                                        form_completado_name = self._fill_libro_reclamaciones_direct(form_data)
                                    else:
                                        form_completado_name = self.fill_form_fields(form_data)
                                    result_text, ty_page_name = self.submit_and_verify_form(ss_counter, expected_form_url)
                            except Exception as _rl_e:
                                print(f"  Retry por recarga de iframe falló, se recargará la landing: {_rl_e}")

                        # 5c-2. Retry genérico (2º fallback): recargar toda la landing + rellenar + reenviar
                        if ty_page_name is None and not _event_id_retry_done:
                            print(f"  ↺ Intento 2/2: recargando landing y rellenando de nuevo (motivo: {result_text!r})...")
                            try:
                                self.driver.switch_to.default_content()
                            except Exception:
                                pass
                            form_inserto_name = self.process_landing_page(landing_url, ss_counter)
                            if use_iframe:
                                _retry_iframe = self.find_and_position_to_form(expected_form_url)
                                if not _retry_iframe and form_url_mismatch:
                                    try:
                                        _retry_iframe, _ = self._pick_gm_iframe(
                                            self.driver.find_elements(By.TAG_NAME, "iframe"),
                                            expected_url=expected_form_url)
                                    except Exception:
                                        _retry_iframe = None
                                if _retry_iframe:
                                    self._entrar_al_iframe(_retry_iframe)
                                else:
                                    self.driver.switch_to.default_content()
                            self.wait_for_form_ready_in_iframe()
                            if _is_libro_reclamaciones:
                                form_completado_name = self._fill_libro_reclamaciones_direct(form_data)
                            else:
                                form_completado_name = self.fill_form_fields(form_data)
                            result_text, ty_page_name = self.submit_and_verify_form(ss_counter, expected_form_url)
                            if ty_page_name is None:
                                result_text = (result_text or "Fallo") + " (2 intentos fallidos)"
                                try:
                                    self.driver.switch_to.default_content()
                                    self.reposition_to_form(expected_form_url)
                                    ty_page_name = f"landing_typage_{ss_counter}.png"
                                    self.screenshot_manager.take_landing_screenshot(ss_counter, "typage")
                                    print("Captura evidencia tras 2 intentos fallidos")
                                except Exception as _cap_e:
                                    print(f"Error capturando evidencia: {_cap_e}")

                    except DetenidoPorUsuario:
                        result_text = MENSAJE_DETENIDO
                    except Exception as e:
                        # Errores durante llenado o envío (iframe o documento principal)
                        _exc_info = f"[{type(e).__name__}] {e}"
                        print(f"Error en fill/submit: {_exc_info}")
                        self._log(f"EXCEPTION fila {i}: {_exc_info}")
                        try:
                            desc_errores = self._describir_errores_visuales()
                            if desc_errores:
                                result_text = f" Error completando {_exc_info}: {desc_errores}"
                            else:
                                result_text = f" Error completando: {_exc_info}"
                        except Exception:
                            result_text = f" Error completando: {_exc_info}"
                    finally:
                        if _original_field_mapping is not None:
                            self.field_mapping = _original_field_mapping

                    # 6. Volver al contexto principal
                    try:
                        self.driver.switch_to.default_content()
                        print("Vuelto al contexto principal")
                    except Exception as _sw_e:
                        print(f"  ⚠ No se pudo volver al contexto principal post-envío: {_sw_e}")

                    # 6b. Captura de LANDING COMPLETA post-envío (aparezca o no la thank-you page).
                    if self.screenshot_manager:
                        try:
                            self.screenshot_manager.current_frame = None
                            self.screenshot_manager.take_landing_screenshot(ss_counter, "final")
                            print("Captura landing_final tomada (post-envío)")
                        except Exception as _e:
                            print(f"  ⚠ Captura landing_final: {_e}")

                except Exception as e:
                    if result_text == "Lead enviado correctamente":
                        print(f"  ⚠ Error post-envío con TYP ya confirmada (se mantiene PASS): {e}")
                    else:
                        result_text = f" Error general: {e}"
                        print(result_text)
                    try:
                        self.driver.switch_to.default_content()
                    except:
                        pass
                
                # 7. Guardar resultados en Excel
                # Limpiar prefijo interno ERROR_EVENT_ID si quedó sin procesar
                if isinstance(result_text, str) and result_text.startswith("ERROR_EVENT_ID:"):
                    result_text = result_text[len("ERROR_EVENT_ID:"):].strip() or "Error event_id (sin detalles)"

                # Determinar si el lead se envió OK antes de agregar prefijos
                _lead_ok = (result_text == "Lead enviado correctamente")
                _envio_ok = _lead_ok
                _motivo_envio = "" if _envio_ok else self._short_fail_reason(result_text)

                # Landing rota (404): cualquier problema de la landing es fallo del form.
                _landing_issue = getattr(self, "_landing_issue", "")
                if _landing_issue:
                    _prev = (result_text or "").strip()
                    result_text = f"[Error Landing] {_landing_issue}"
                    if _prev and not _prev.lower().startswith("lead enviado"):
                        result_text += f" || {_prev}"
                    _lead_ok = False

                # Estado del form inserto en TRES niveles (no dos), y si el lead viajó
                # igual pese al form equivocado (eso va en naranja, no en rojo).
                self._form_inserto_estado = "inserto_ok"
                self._form_mismatch_enviado = False
                # El "no coincide" se marca al BUSCAR el form; si después se entró al iframe y
                # su URL es la esperada, era el form correcto (mismo criterio que la columna
                # "Form coincide"). Pasaba en BrowserStack Android con el segundo lead de la
                # sesión: el form tardaba en aparecer, se tomaba por la vía de respaldo y la
                # fila quedaba ámbar con URL esperada == URL encontrada.
                # Si es el mismo form pero la URL no es idéntica (mayúsculas, tildes, %20, "/",
                # parámetros), el lead cuenta como OK y la fila queda ámbar con el aviso: la URL
                # esperada del Excel hay que corregirla.
                self._form_dif_menor = []
                _encontrada = getattr(self, "_url_form_encontrado", "") or ""
                if expected_form_url and _encontrada:
                    _mismo_form, _difs = self._diferencia_url_form(_encontrada, expected_form_url)
                    if _mismo_form:
                        if form_url_mismatch:
                            print("ℹ El form encontrado es el esperado (se ubicó por la vía de respaldo)")
                        form_url_mismatch = False
                        self._form_dif_menor = _difs
                if form_url_mismatch:
                    _found_for_msg = getattr(self, "_url_form_encontrado", "") or ""
                    # Un iframe vacío (about:blank) no es "otro form": es que la landing no
                    # tiene el form cargado (iframe sin src). Se reporta como FORM NO INSERTO.
                    if _found_for_msg.strip().lower() in ("about:blank", "about:srcdoc"):
                        _found_for_msg = ""
                        self._url_form_encontrado = ""
                    self._form_mismatch_enviado = bool(_lead_ok)
                    self._form_inserto_estado = "inserto_otro" if _found_for_msg else "no_inserto"
                    _lead_str = "se envió lead igualmente" if _lead_ok else "lead no enviado"
                    # Preservar el error de envío original (si lo hubo) para mapear TODOS los errores.
                    _orig_err = "" if _lead_ok else (result_text or "").strip()
                    if _found_for_msg:
                        # SÍ hay un formulario inserto (iframe con src), pero es distinto al esperado.
                        # "Form no inserto" se reserva para cuando NO hay ningún form.
                        _mismatch_msg = (
                            f"[Error Form] Form inserto NO coincide con el esperado, {_lead_str} — "
                            f"URL esperada: {expected_form_url or '?'} | "
                            f"URL encontrada: {_found_for_msg}"
                        )
                    else:
                        # No hay NINGÚN form GM en la landing (iframe sin src / inexistente).
                        _mismatch_msg = (
                            f"[Error Form] FORM NO INSERTO (iframe sin src / sin form en la landing) — "
                            f"URL esperada: {expected_form_url or '?'} | "
                            f"URL encontrada: ninguno | {_lead_str}"
                        )
                    # Mapear TODOS los errores: el del form + el de envío (si el form llenó pero falló).
                    if _orig_err and not _orig_err.lower().startswith("lead enviado"):
                        result_text = f"{_mismatch_msg} || Error de envío: {_orig_err}"
                    else:
                        result_text = _mismatch_msg
                    _lead_ok = False
                _sin_mapeo = getattr(self, "_campos_sin_mapeo_exitoso", [])
                if _sin_mapeo:
                    result_text = (result_text or "") + (
                        f" | Campos sin completar (sin valor asignado): {', '.join(_sin_mapeo)}"
                        f" — asignales un valor en ⚙ IDs Dinámicos"
                    )
                    # No se pudieron completar todos los campos → el lead NO cuenta como PASS
                    _lead_ok = False
                _sin_valor = getattr(self, "_campos_sin_valor_asignado", [])
                if _sin_valor:
                    result_text = (result_text or "") + (
                        f" | Aviso — campos opcionales vacíos (sin valor asignado): {', '.join(_sin_valor)}"
                        f" — podés asignarles un valor en ⚙ IDs Dinámicos"
                    )
                # Rotación del día: se anota lo que usó esta fila y, si el concesionario
                # quedó repetido (único o ya usados todos), se aclara en el resultado.
                if getattr(self, "_aviso_rotacion", ""):
                    result_text = (result_text or "") + f" | Aviso — {self._aviso_rotacion}"
                self._registrar_rotacion_fila()
                _no_encontrados = getattr(self, "_campos_dropdown_no_encontrados", [])
                if _no_encontrados:
                    result_text = (result_text or "") + f" | Dropdown no encontrado: {'; '.join(_no_encontrados)}"
                    # Un dropdown que no se pudo completar es un fallo de campo → NO es PASS.
                    _lead_ok = False
                # Lo mismo con una opción de radio / checkbox / lista que pidió el Excel.
                if getattr(self, "_opciones_no_encontradas", []):
                    result_text = (result_text or "") + \
                        f" | Opción no encontrada: {'; '.join(self._opciones_no_encontradas)}"
                    _lead_ok = False
                # Issue en el CTA/link de la TY page → columna LINK ISSUE en rojo y el lead falla.
                if getattr(self, "_link_issue_present", False):
                    _li = getattr(self, "_link_issue", "") or ""
                    result_text = (result_text or "") + f" | LINK ISSUE TYP: {_li}".rstrip()
                    _lead_ok = False
                if self._form_dif_menor:
                    result_text = (result_text or "") + (
                        f" | Aviso: la URL del form difiere de la esperada en "
                        f"{', '.join(self._form_dif_menor)} (es el mismo form) — "
                        f"esperada: {expected_form_url} | encontrada: {_encontrada}"
                    )
                # Estado de la fila en TRES niveles: ok / aviso (URL, form, TYP) / error (campos
                # o envío). Es lo que lee el resumen del final, el mail y "Reintentar fallidos".
                _campos_err = []
                if _sin_mapeo:
                    _campos_err.append(f"campos sin completar: {', '.join(_sin_mapeo)}")
                if _no_encontrados:
                    _campos_err.append(f"dropdown no encontrado: {'; '.join(_no_encontrados)}")
                if getattr(self, "_opciones_no_encontradas", []):
                    _campos_err.append(
                        f"opción no encontrada: {'; '.join(self._opciones_no_encontradas)}")
                if getattr(self, "_datos_mismatch", False):
                    _campos_err.append(
                        f"datos distintos a los del Excel: {getattr(self, '_datos_vs_excel', '')}")
                _estado_fila, _errores_fila, _avisos_fila = self.clasificar_fila(
                    envio_ok=_envio_ok, motivo_envio=_motivo_envio,
                    landing_caida=bool(_landing_issue), form_estado=self._form_inserto_estado,
                    campos_con_error=_campos_err,
                    link_issue=bool(getattr(self, "_link_issue_present", False)),
                    dif_menor=list(self._form_dif_menor),
                    url_problema=getattr(self, "_url_status_problema", "") or "",
                    cta_eletricos=getattr(self, "_cta_eletricos", "") or "")
                # ¿Salió el lead? (lo que se reintenta es lo que no salió, o lo que dio error)
                _lead_salio = bool(_envio_ok and not _landing_issue
                                   and self._form_inserto_estado != "no_inserto")
                if estado_col:
                    sheet.cell(row=i, column=estado_col).value = _estado_fila.upper()
                sheet.cell(row=i, column=result_col).value = result_text
                # OJO: NO se tocan las columnas de entrada (Modelo/Nombre/etc. las setea el
                # usuario). El modelo realmente elegido queda en las columnas de tracking
                # (PasoN::models / PasoN::model), para poder comparar pedido vs completado.
                sheet.cell(row=i, column=form_inserto_col).value = form_inserto_name
                sheet.cell(row=i, column=form_completado_col).value = form_completado_name if form_completado_name else "-"
                sheet.cell(row=i, column=ty_page_col).value = ty_page_name if ty_page_name else "-"
                if ty_cta_col:
                    sheet.cell(row=i, column=ty_cta_col).value = getattr(self, "_ty_cta", "") or "-"
                if link_issue_col:
                    sheet.cell(row=i, column=link_issue_col).value = getattr(self, "_link_issue", "-") or "-"
                if expected_form_url:
                    sheet.cell(row=i, column=form_url_esperada_col).value = expected_form_url
                _found_url = getattr(self, "_url_form_encontrado", "")
                sheet.cell(row=i, column=form_url_encontrada_col).value = _found_url
                _form_coincide_val = ""
                _form_coincide_ok = None
                if expected_form_url:
                    _form_coincide_ok = self._mismas_urls_de_form(_found_url, expected_form_url)
                    _mismatch_enviado = getattr(self, "_form_mismatch_enviado", False)
                    # Si la landing nunca cargó (404 / sin respuesta / redirect), el form
                    # jamás se buscó: decir "no coincide" sería engañoso.
                    _lt = str(getattr(self, "_estado_url_landing", "-") or "-").upper()
                    _landing_falla = bool(
                        _lt not in ("-", "") and
                        (not _lt.startswith("200") or "REDIRIGE" in _lt)
                    )
                    if _form_coincide_ok and self._form_dif_menor:
                        _form_coincide_val = f"PASS con diferencias: {', '.join(self._form_dif_menor)}"
                    elif _form_coincide_ok:
                        _form_coincide_val = "PASS"
                    elif _landing_falla:
                        _form_coincide_val = (
                            f"N/D — la landing no cargó "
                            f"({getattr(self, '_estado_url_landing', '-')})")
                    elif _mismatch_enviado:
                        _form_coincide_val = "FAIL — form inserto no coincide, se envió lead igualmente"
                    elif getattr(self, "_form_inserto_estado", "") == "no_inserto":
                        _form_coincide_val = "FAIL — form NO inserto (iframe sin src)"
                    else:
                        _form_coincide_val = "FAIL — form inserto no coincide con el esperado"
                sheet.cell(row=i, column=form_coincide_col).value = _form_coincide_val
                if datos_vs_excel_col:
                    sheet.cell(row=i, column=datos_vs_excel_col).value = (
                        getattr(self, "_datos_vs_excel", "-") or "-")

                # Motivo del fallo: por qué no salió el lead, sin leer el Resultado entero
                _motivo = "-"
                if _estado_fila == "error":
                    _motivo = "ERROR: " + " | ".join(_errores_fila)
                    if _avisos_fila:
                        _motivo += " || AVISO: " + " | ".join(_avisos_fila)
                elif _estado_fila == "aviso":
                    _motivo = ("AVISO: " + " | ".join(_avisos_fila)
                               + (" (lead enviado)" if _lead_salio else " (lead no enviado)"))
                if motivo_col:
                    sheet.cell(row=i, column=motivo_col).value = _motivo
                if estado_url_landing_col:
                    sheet.cell(row=i, column=estado_url_landing_col).value = (
                        getattr(self, "_estado_url_landing", "-") or "-")
                if estado_url_form_col:
                    sheet.cell(row=i, column=estado_url_form_col).value = self._estado_urls_form(
                        expected_form_url, _found_url)
                if cta_eletricos_col:
                    sheet.cell(row=i, column=cta_eletricos_col).value = (
                        getattr(self, "_cta_eletricos", "-") or "-")

                self.write_tracked_fields_to_sheet(sheet, i)

                # Colorear SOLO las columnas de resultado: verde si lead OK, rojo si error
                self._apply_row_color(sheet, i, _estado_fila == "ok", start_col=result_col,
                                      form_coincide_col=form_coincide_col, form_coincide_ok=_form_coincide_ok,
                                      estado=_estado_fila, lead_salio=_lead_salio)

                # Aviso (URL / form / TYP): las celdas clave en naranja fuerte.
                if _estado_fila == "aviso":
                    for _c in (result_col, motivo_col, estado_col):
                        if not _c:
                            continue
                        _cell = sheet.cell(row=i, column=_c)
                        _cell.fill = PatternFill(fill_type="solid", fgColor="FFC000")
                        _cell.font = Font(color="000000", bold=True)

                # Estado de las URLs: verde 200, ámbar si redirige, rojo si 404/503/sin respuesta.
                # "Esperada: … | Inserta: …" toma el color del peor de los dos.
                for _c in (estado_url_landing_col, estado_url_form_col):
                    if not _c:
                        continue
                    _cell = sheet.cell(row=i, column=_c)
                    _fg = self._color_estado_url(_cell.value)
                    if _fg:
                        _cell.fill = PatternFill(fill_type="solid", fgColor=_fg)
                if estado_col:
                    _ce = sheet.cell(row=i, column=estado_col)
                    _ce.fill = PatternFill(fill_type="solid", fgColor={
                        "ok": "375623", "aviso": "FFC000", "error": "C00000"}[_estado_fila])
                    _ce.font = Font(color="000000" if _estado_fila == "aviso" else "FFFFFF", bold=True)

                # Enviado OK pero con datos distintos a los pedidos en el Excel: la fila no
                # puede quedar verde a secas — se marca en ámbar el detalle de la diferencia.
                if datos_vs_excel_col and getattr(self, "_datos_mismatch", False):
                    _dv = sheet.cell(row=i, column=datos_vs_excel_col)
                    _dv.fill = PatternFill(fill_type="solid", fgColor="FFC000")
                    _dv.font = Font(color="000000", bold=True)

                # LINK ISSUE TYP: naranja (aviso) si hay link raro, aunque el lead haya salido OK
                if link_issue_col and getattr(self, "_link_issue_present", False):
                    _cell = sheet.cell(row=i, column=link_issue_col)
                    _cell.fill = PatternFill(fill_type="solid", fgColor="FFC000")
                    _cell.font = Font(color="000000", bold=True)

                self.safe_save_workbook(wb, self.RESULTADOS_PATH)
                # Acumular resumen por formulario (autoritativo, mismo criterio que el color).
                try:
                    if _estado_fila == "ok":
                        self.run_summary["ok"] += 1
                        self.run_summary["ok_rows"].append(i)
                    else:
                        # fila + motivo corto + URL (para el resumen rápido del modal / email).
                        # La URL importa: con "fila 6" solo, hay que abrir el Excel para saber
                        # cual fallo. En URL suelta landing_url ya trae la URL del form.
                        _fila_res = {
                            "row": i,
                            "reason": "; ".join(_errores_fila or _avisos_fila)[:200],
                            "url": landing_url or "",
                            "url_form": expected_form_url or "",
                            # "Reintentar fallidos" toma lo que dio error o el lead que no salió
                            "reintentar": _estado_fila == "error" or not _lead_salio,
                        }
                        if _estado_fila == "error":
                            self.run_summary["fail"] += 1
                            self.run_summary["fail_rows"].append(_fila_res)
                        else:
                            self.run_summary["warn"] += 1
                            self.run_summary["warn_rows"].append(_fila_res)
                except Exception:
                    pass
                self._avisar_lead("fin", fila=i, numero=_done_leads + 1, total=_total_leads,
                                  url=landing_url, ok=_estado_fila == "ok",
                                  motivo="; ".join(_errores_fila or _avisos_fila)[:120])
                _done_leads += 1
                if progress_callback:
                    try:
                        progress_callback(_done_leads, _total_leads)
                    except Exception:
                        pass
                ss_counter += 1

            # Layout final: columnas de RESULTADO primero, datos de entrada al final. Se
            # hace recién acá porque durante la corrida se leen los datos del lead de la
            # misma hoja (URL en A, Formulario en B, campos desde data_start_index) y
            # reordenar antes desalinearía esa lectura.
            try:
                from osocio.utils.excel_layout import reordenar_archivo
                reordenar_archivo(self.RESULTADOS_PATH, log=print)
            except Exception as _re:
                print(f"Aviso: no se pudo reordenar el Excel: {_re}")

            print(f"\nProceso finalizado. Ejecución #{self.RUN_NUMBER} completada")
            print(f"Screenshots guardados en: {self.SCREENSHOT_DIR}")
            print(f"Resultados guardados en: {self.RESULTADOS_PATH}")
            print(f"Se capturaron {ss_counter-1} sets completos de screenshots")

            # Limpiar temporales de captura que hayan quedado sueltos (no deben viajar al email).
            # Sin capturas (BrowserStack) no hay carpeta: nada que limpiar ni recomprimir.
            if not self.config.get("capturas", True):
                return
            try:
                import glob as _g
                for _t in _g.glob(os.path.join(self.SCREENSHOT_DIR, "temp_*.png")):
                    try:
                        os.remove(_t)
                    except Exception:
                        pass
            except Exception:
                pass

            # Garantizar que TODAS las capturas pesen < 50 MB (recomprime solo si se pasa).
            try:
                from osocio.core.screenshot_manager import enforce_screenshot_budget
                enforce_screenshot_budget(self.SCREENSHOT_DIR, max_mb=48)
            except Exception as _eb:
                print(f"Aviso: no se pudo aplicar el presupuesto de capturas: {_eb}")

        except Exception as e:
            print(f"Error crítico: {e}")
        finally:
            self.cleanup()
    def detect_form_type(self):
        """Detecta si es formulario de 1 paso o 3 pasos"""
        try:
            if self._find_next_button():
                return 3
            
            # Si no encuentra botones de siguiente, es de 1 paso
            return 1
            
        except Exception as e:
            print(f"Error detectando tipo de formulario: {e}")
            return 1  # Por defecto asumir 1 paso
    
    def cleanup(self):
        """Limpia recursos"""
        if self.driver:
            self._quit_driver_with_timeout(self.driver, timeout=15)
            self.driver = None

    @staticmethod
    def _quit_driver_with_timeout(driver, timeout=15):
        """driver.quit() puede quedar colgado si el navegador/webdriver dejó de
        responder (proceso zombie, crash a medias, etc.). Sin límite, eso bloquea
        para siempre al hilo que está corriendo la ejecución — y con él, el modal
        de resultados nunca llega a mostrarse: la app queda "congelada" para el
        usuario aunque el mainloop de Tk siga vivo. Se corre el quit() en un hilo
        aparte y, si no vuelve a tiempo, se sigue igual (el proceso del navegador
        queda huérfano, pero se puede matar aparte; no vale la pena colgar toda
        la app por eso)."""
        done = threading.Event()

        def _do_quit():
            try:
                driver.quit()
            except Exception as e:
                print(f"Aviso: error cerrando el navegador: {e}")
            finally:
                done.set()

        threading.Thread(target=_do_quit, daemon=True).start()
        if not done.wait(timeout):
            print(f"⚠️ El navegador no respondió a quit() en {timeout}s — "
                  f"se continúa sin esperarlo (puede quedar un proceso huérfano).")