"""
ios_nativo.py
=============
Llena el form en iPhone Safari DENTRO de la landing, por la capa nativa del iPhone.

Por qué así: el form vive en un iframe de otro dominio y Safari en iPhone bloquea que
la automatización entre a ese iframe (switch_to.frame -> "Blocked a frame ...
cross-origin"). La capa nativa (NATIVE_APP) ve la pantalla como la ve el sistema del
iPhone: el form aparece sin importar el dominio, y se toca y tipea como una persona.

La capa nativa no ve ids, pero cada control trae su etiqueta visible ("Nombre",
"Cédula", "Ciudad"...). Con esa etiqueta se detecta qué es cada campo, igual que la app
lo hace por id en los demás navegadores: el que decide qué valor va es quien llama
(callback valor_para), con la lógica de siempre del proyecto.

Cómo ve el iPhone cada control:
  texto     -> XCUIElementTypeTextField / TextView, con un StaticText (su label) adentro
  select    -> XCUIElementTypeOther cuyo value es la opción elegida ("Seleccionar" al
               principio), con un StaticText (su label) adentro. Al tocarlo, iOS 16 abre un
               menú (CollectionView con un botón por opción); versiones viejas, una ruedita.
  checkbox  -> XCUIElementTypeSwitch, value "0"/"1", con su texto al lado
  enviar    -> XCUIElementTypeButton "Enviar"

Detalles de la capa nativa:
  - No hay JavaScript: nada de is_displayed()/get_attribute() de Selenium (inyectan JS).
    Se lee page_source (XML, una llamada por pantalla) y se ubica cada elemento por XPath
    con su posición actual.
  - Al tipear, Safari hace zoom y cambian posiciones y tamaños. Por eso no se calcula nada
    de antemano: después de cada acción se vuelve a leer la pantalla.
  - Para scrollear se vuelve a la capa web (WEBVIEW): ahí la landing sí acepta JS.
"""

import random
import re
import time
import unicodedata
import xml.etree.ElementTree as ET
from typing import Callable, Dict, List, Optional

from selenium.webdriver.common.by import By

_CMD_CONTEXTOS = ("getContexts", "GET", "/session/$sessionId/contexts")
_CMD_CONTEXTO = ("switchToContext", "POST", "/session/$sessionId/context")

_T = "XCUIElementType"
_BOTONES_CERRAR = ("Done", "Listo", "OK", "Aceptar")

def _kw_botones():
    """Textos de botón Siguiente / Enviar: los mismos que usa la app (core/campos_inferencia)."""
    from osocio.core.campos_inferencia import _NEXT_KEYWORDS, _SUBMIT_KEYWORDS
    return (tuple(_norm(k) for k in _NEXT_KEYWORDS), tuple(_norm(k) for k in _SUBMIT_KEYWORDS))
# Checkbox que se marcan: términos, privacidad, autorizaciones (mismo criterio que
# _handle_terms_checkboxes de la app, por texto en vez de por name).
_CHECKBOX_A_MARCAR = ("acepto", "termin", "autoriz", "privacidad", "politica", "consent",
                      "concordo", "aceito", "declaro", "li e",
                      # Grupo "Preferencia de contacto" / "Preferência de contato" (Chile
                      # gm_forms, Colombia preferencia-de-canales): obligatorio por JS, sin "*";
                      # mientras no se marca, el form deja "términos" deshabilitado.
                      "preferencia")
# Respaldo de la detección de TY (la principal es estructural, ver esperar_ty).
_TEXTOS_TY = ("gracias por", "solicitud enviada", "se pondra en contacto", "hemos recibido",
              "nos pondremos en contacto", "obrigado", "recebemos sua", "enviado com sucesso",
              "thank you for")
# Cartel de error de event_id (el form no llegó a enviarse y se recarga solo): la misma
# lista que la app (BaseFormFiller._EVENT_ID_PATTERNS), única fuente.
def _patrones_event_id():
    from osocio.core.base_form_filler import BaseFormFiller
    return tuple(dict.fromkeys(_norm(p) for p in BaseFormFiller._EVENT_ID_PATTERNS))


# valor_para() devuelve esto cuando el Excel pidió NO completar el campo ('-', 'omitir'...).
OMITIR = object()

# Franja de pantalla donde se actúa: arriba la tapa la barra de estado, abajo la barra de
# Safari y el teclado / menú de los selects.
_Y_MIN, _Y_MAX = 60, 620


def _texto(e) -> str:
    # Según el control, el texto visible viene en label, name o value.
    return (e.get("label") or e.get("name") or e.get("value") or "").strip()


def _norm(s: str) -> str:
    s = unicodedata.normalize("NFKD", (s or "").lower())
    return " ".join("".join(c for c in s if not unicodedata.combining(c)).split())


def _es_placeholder(texto: str) -> bool:
    """"Seleccionar", "Seleccione", "Escolha"… (no vacío): el texto de un select sin elegir."""
    from osocio.core.campos_inferencia import _is_placeholder
    return bool(texto) and len(texto) <= 40 and _is_placeholder(texto)


def _num(e, k) -> int:
    try:
        return int(float(e.get(k) or 0))
    except ValueError:
        return 0


def _adentro(hijo, padre) -> bool:
    cx = _num(hijo, "x") + _num(hijo, "width") / 2
    cy = _num(hijo, "y") + _num(hijo, "height") / 2
    return (_num(padre, "x") <= cx <= _num(padre, "x") + _num(padre, "width")
            and _num(padre, "y") <= cy <= _num(padre, "y") + _num(padre, "height"))


class FormNativoIOS:
    def __init__(self, driver, iframe, log: Callable = print):
        self.d = driver
        self.iframe = iframe
        self.log = log
        for nombre, metodo, ruta in (_CMD_CONTEXTOS, _CMD_CONTEXTO):
            driver.command_executor._commands[nombre] = (metodo, ruta)
        contextos = driver.execute("getContexts")["value"] or []
        if "NATIVE_APP" not in contextos:
            raise RuntimeError(f"El iPhone no expone la capa nativa: {contextos}")
        self.web = next(c for c in contextos if c != "NATIVE_APP")
        # En la capa nativa el iframe aparece como un contenedor con su title.
        self.titulo_iframe = (iframe.get_attribute("title") or "").strip()
        # Preguntas de radio ya decididas en este form (aunque el form traiga una marcada
        # de entrada, se sortea igual, como en los navegadores).
        self._radios_hechos = set()
        # Grupos de checkboxes de elección ("Preferencia de contacto") con una opción ya
        # marcada: con una alcanza.
        self._grupos_hechos = set()
        # Segunda pasada cuando "términos" no se dejó marcar: se marcan todos los
        # checkboxes del form (uno puede habilitar a otro, ej. product_info -> terms).
        self.marcar_todos = False
        # Quién elige la opción al azar de un select: elegir_opcion(etiqueta, opciones) ->
        # texto o None. El runner lo usa para rotar región / ciudad / concesionario.
        self.elegir_opcion = None
        # Lo que pide el Excel para un checkbox: preferencia_checkbox(c) -> True (marcar),
        # False (desmarcar) o None (la regla de siempre: términos / obligatorios).
        self.preferencia_checkbox = None
        # Lista múltiple: opciones_multi(c) -> {"total", "indices" (las pedidas, por orden
        # en la lista) o None (al azar), "omitir"} o None si no se sabe nada de ella.
        self.opciones_multi = None

    # ── contextos y scroll ───────────────────────────────────────────────────
    def _nativo(self):
        self.d.execute("switchToContext", {"name": "NATIVE_APP"})

    def _webview(self):
        self.d.execute("switchToContext", {"name": self.web})

    def _offset(self) -> int:
        return int(self.d.execute_script("return window.pageYOffset") or 0)

    def _scroll_por(self, dy: int) -> bool:
        """Scrollea la landing. False si ya no se movió (fin de la página)."""
        antes = self._offset()
        self.d.execute_script("window.scrollBy(0, arguments[0]);", dy)
        time.sleep(0.7)
        if self._offset() != antes:
            return True
        # La página no se mueve: el form puede estar en un modal con scroll propio (BR
        # novo-trailblazer, "Tenho interesse"). Se scrollea el primer ancestro del iframe que
        # tenga scroll vertical (es la landing, así que acá sí hay DOM).
        try:
            movio = self.d.execute_script(
                "var e = arguments[0].parentElement, dy = arguments[1];"
                "while (e && e !== document.body) {"
                "  var s = getComputedStyle(e).overflowY;"
                "  if ((s === 'auto' || s === 'scroll') && e.scrollHeight > e.clientHeight + 2) {"
                "    var a = e.scrollTop; e.scrollTop = a + dy; return e.scrollTop !== a; }"
                "  e = e.parentElement; }"
                "return false;", self.iframe, dy)
            if movio:
                time.sleep(0.7)
            return bool(movio)
        except Exception:
            return False

    def _arrastrar_form(self) -> bool:
        """La página ya no baja pero el form sigue (está en un modal que scrollea por su
        cuenta, ej. BR novo-trailblazer "Tenho interesse"): arrastrar con el dedo sobre el
        form. True si los controles se movieron."""
        self._nativo()
        try:
            antes = [c["y"] for c in self.escanear()["controles"]]
            alto = self._alto_pantalla()
            self.d.execute_script("mobile: dragFromToForDuration", {
                "fromX": 215, "fromY": int(alto * 0.62), "toX": 215, "toY": int(alto * 0.32), "duration": 0.6})
            time.sleep(0.8)
            despues = [c["y"] for c in self.escanear()["controles"]]
            return bool(antes) and antes != despues
        except Exception:
            return False
        finally:
            self._webview()

    def ir_al_form(self):
        self._webview()
        self.d.execute_script("arguments[0].scrollIntoView({block:'start'});", self.iframe)
        time.sleep(1.2)

    # ── lectura de la pantalla ───────────────────────────────────────────────
    def _fuente(self):
        """La pantalla nativa como árbol XML.

        Sin el atributo "visible": calcularlo para cada elemento es lo más caro de leer la
        pantalla del iPhone (~4-5 s por lectura con él). La visibilidad se deduce de la
        posición (ver _visible). Si el device no acepta la opción, se lee completa.
        """
        try:
            xml = self.d.execute_script("mobile: source",
                                        {"format": "xml", "excludedAttributes": "visible,accessible"})
            if xml:
                return ET.fromstring(xml)
        except Exception:
            pass
        return ET.fromstring(self.d.page_source)

    def _alto_pantalla(self) -> int:
        if not getattr(self, "_alto", None):
            try:
                self._alto = int(self.d.get_window_size().get("height") or 932)
            except Exception:
                self._alto = 932
        return self._alto

    def _visible(self, e) -> bool:
        """Visible = con tamaño y dentro de la pantalla (o el atributo, si vino)."""
        if e.get("visible") is not None:
            return e.get("visible") == "true"
        y, h, w = _num(e, "y"), _num(e, "height"), _num(e, "width")
        return w > 0 and h > 0 and y + h > 0 and y < self._alto_pantalla()

    def escanear(self) -> Dict:
        """Controles del form a la vista, de arriba a abajo. Hay que estar en NATIVE_APP."""
        raiz = self._fuente()
        web = raiz.find(f".//{_T}WebView")
        todos = list(web.iter()) if web is not None else []
        # Sólo textos legibles: los íconos (ej. la flechita de un select, "") y los
        # separadores ("-") no son label de nada.
        estaticos = [e for e in todos if e.tag == f"{_T}StaticText"
                     and any(ch.isalnum() for ch in _texto(e))]
        # Los checkboxes que cuentan son los del form (la landing puede tener otros).
        contenedor = self._contenedor_del_form(raiz)

        def etiqueta_de(ctrl, excluir=""):
            for s in estaticos_form:
                t = _texto(s)
                if t != excluir and _adentro(s, ctrl):
                    return t
            return ""

        # Textos del form (no de la landing): el menú fijo de la landing ("Cotizá ya",
        # "Accesorios") queda encima del form al scrollear y no es label de ningún campo.
        # Por pertenencia al árbol del iframe, no por posición: el menú fijo queda ENCIMA
        # del form, así que por coordenadas parecería estar adentro.
        if contenedor is not None:
            del_form = {id(e) for e in contenedor.iter()}
            estaticos_form = [s for s in estaticos if id(s) in del_form]
        else:
            estaticos_form = estaticos

        def etiqueta_arriba(ctrl):
            """El label puesto ARRIBA del control (no adentro), ej. "MODELOS" sobre el select
            en los forms en pasos de Colombia: el texto más cercano por encima, pegado
            (hasta 30 px) y alineado con su borde izquierdo. Sólo textos del form."""
            y, x = _num(ctrl, "y"), _num(ctrl, "x")
            cerca = [s for s in estaticos_form
                     # hasta 30 px de corrimiento: la caja de "TU INSTAGRAM" arranca después del "@"
                     if 0 <= y - (_num(s, "y") + _num(s, "height")) <= 30 and abs(_num(s, "x") - x) <= 30]
            return _texto(max(cerca, key=lambda s: _num(s, "y"))) if cerca else ""

        kw_siguiente, kw_enviar = _kw_botones()
        controles, enviar, siguiente, radios = [], None, None, []
        for e in todos:
            tag = e.tag.replace(_T, "")
            visible = self._visible(e)
            opcion_radio = self._opcion_de_radio(e, estaticos) if tag == "Other" and visible else None
            if opcion_radio is not None:
                radios.append((e, opcion_radio))
            elif tag in ("TextField", "TextView", "SecureTextField") and visible:
                # iOS informa el texto de ejemplo (placeholder, ej. "12345678-9" en el RUT)
                # como valor de un campo vacío: eso no cuenta como dato.
                valor = (e.get("value") or "").strip()
                if valor and valor == (e.get("placeholderValue") or "").strip():
                    valor = ""
                # Un ejemplo sin letras ("12345678-9", "00123456789") no nombra al campo: antes
                # que eso, el label de arriba ("RUT", "Nº DE DOCUMENTO").
                ejemplo = (e.get("placeholderValue") or "").strip()
                con_letras = ejemplo if any(ch.isalpha() for ch in ejemplo) else ""
                controles.append({"tipo": "texto", "e": e, "valor": valor,
                                  "etiqueta": etiqueta_de(e) or con_letras or etiqueta_arriba(e) or ejemplo})
            elif tag == "Other" and visible and 30 <= _num(e, "height") <= 100 and (
                    ((e.get("value") or "").strip() and not (e.get("label") or "").strip())
                    # Select sin opción elegida que trae el placeholder en el label y no en el
                    # value (AR gm_front/form/kits: "Kits de Mantenimiento" → "Seleccionar").
                    or (e.get("value") is None and _es_placeholder((e.get("label") or "").strip()))):
                valor = (e.get("value") or e.get("label") or "").strip()
                etiqueta = etiqueta_de(e, excluir=valor) or etiqueta_arriba(e)
                if etiqueta:   # sin label (adentro o justo arriba) no es un select del form
                    control = {"tipo": "select", "e": e, "valor": valor, "etiqueta": etiqueta,
                               "habilitado": e.get("enabled") == "true"}
                    if _norm(etiqueta) == "lugar donde vives":
                        control["single"] = True
                    controles.append(control)
            elif (tag in ("Button", "Other") and visible
                  and _norm(_texto(e)) == "lugar donde vives"
                  and (contenedor is None or id(e) in del_form)):
                valor = (e.get("value") or "").strip()
                if not valor or _norm(valor) == "lugar donde vives":
                    valor = "Seleccionar"
                etiqueta = (
                    etiqueta_de(e, excluir=_texto(e))
                    or etiqueta_arriba(e)
                    or _texto(e)
                )
                controles.append({
                    "tipo": "select", "e": e, "valor": valor, "etiqueta": etiqueta,
                    "habilitado": e.get("enabled") == "true", "single": True,
                })
            # Por pertenencia al árbol del form, no por posición: un tab del menú fijo de la
            # landing ("Universo EV" en BR tenho-interesse) también es un Switch y queda
            # ENCIMA del form; tocarlo hace saltar la página.
            elif tag == "Switch" and (contenedor is None or id(e) in del_form):
                controles.append(self._checkbox(e, estaticos))
            elif tag == "Button" and visible and _norm(_texto(e)).startswith(kw_enviar):
                enviar = e
            elif tag == "Button" and visible and _norm(_texto(e)).startswith(kw_siguiente):
                siguiente = e
        # Radios sin estado (Sí | No): sólo si hay otra opción igual en la misma fila. Un
        # label flotante ("Nombre", "Modelos" en gm_front/form/kits) también es un Other
        # angosto con su texto adentro, pero está solo en su fila.
        sin_estado = [(e, s) for e, s in radios if e.get("value") is None]
        radios = [(e, s) for e, s in radios if e.get("value") is not None or any(
            o is not e and abs(_num(o, "y") - _num(e, "y")) <= 5 for o, _ in sin_estado)]
        controles += self._grupos_de_radios(radios, estaticos)
        controles += self._listas_multiples(todos, estaticos_form)
        # Campo partido en dos cajas en la misma fila (ej. Celular: "+56" | número): la caja
        # sin label toma el de la caja de su izquierda.
        for c in controles:
            if c["tipo"] == "texto" and not c["etiqueta"]:
                y, x = _num(c["e"], "y"), _num(c["e"], "x")
                vecina = max((o for o in controles if o is not c and o["tipo"] == "texto" and o["etiqueta"]
                              and abs(_num(o["e"], "y") - y) <= 6 and _num(o["e"], "x") < x),
                             key=lambda o: _num(o["e"], "x"), default=None)
                if vecina is not None:
                    c["etiqueta"] = vecina["etiqueta"]
        # Grupo con el título AFUERA de los Switch (Colombia preferencia-de-canales:
        # "PREFERENCIA DE CONTACTO" arriba y las opciones en dos filas abajo): el título es
        # el texto más cercano por encima del Switch que no sea la opción de otro checkbox.
        # Sólo opciones de un grupo: comparten fila con otro checkbox. Un checkbox suelto
        # (un consentimiento) no toma como título el label del campo de arriba (Brasil
        # tenho-interesse: "DATA ESTIMADA DE COMPRA *" arriba del "Autorizo...").
        cbs = [c for c in controles if c["tipo"] == "checkbox"]
        opciones_cb = {c["etiqueta"] for c in cbs}
        for c in cbs:
            en_fila = any(o is not c and abs(_num(o["e"], "y") - _num(c["e"], "y")) <= 10 for o in cbs)
            if en_fila and not c.get("grupo"):
                tope = _num(c["e"], "y")
                arriba = [s for s in estaticos_form
                          if _texto(s) not in opciones_cb and len(_texto(s)) > 2 and not _texto(s).isdigit()
                          and 0 <= tope - (_num(s, "y") + _num(s, "height")) <= 130]
                if arriba:
                    c["grupo"] = _texto(max(arriba, key=lambda s: _num(s, "y")))
        # Duplicados (el mismo control anidado dos veces). Un checkbox se ubica por SU fila:
        # los de un grupo empiezan todos en la misma línea (el título del grupo). La x cuenta:
        # dos cajas en la misma fila (Celular "+56" | número) son dos controles.
        vistos, out = set(), []
        for c in sorted(controles, key=lambda c: c.get("fila", _num(c["e"], "y"))):
            c["y"] = c.get("fila", _num(c["e"], "y"))
            clave = (c["tipo"], c["y"] // 8, _num(c["e"], "x") // 8)
            if clave in vistos:
                continue
            vistos.add(clave)
            out.append(c)
        textos = [{"texto": _texto(s), "x": _num(s, "x"), "y": _num(s, "y")} for s in estaticos]
        return {"controles": out, "enviar": enviar, "siguiente": siguiente, "textos": textos}

    @staticmethod
    def _listas_multiples(todos, estaticos):
        """<select multiple> con bootstrap-select (Chile retail-colorado, "¿Cuáles son tus
        pasatiempos?"): el select real es un Other angosto con value "0 Items" y lo que se
        toca es el Button de al lado ("Elige al menos una opción."). Un control por lista:
        dónde tocar para abrirla, dónde tocar para cerrarla (su título) y lo que muestra."""
        out = []
        botones = [b for b in todos if b.tag == f"{_T}Button" and _texto(b)]
        for e in todos:
            if e.tag != f"{_T}Other" or not re.match(r"^\d+\s+items?$", (e.get("value") or "").strip(), re.I):
                continue
            y = _num(e, "y") + _num(e, "height") // 2
            boton = min((b for b in botones if abs(_num(b, "y") + _num(b, "height") // 2 - y) <= 30),
                        key=lambda b: abs(_num(b, "y") - _num(e, "y")), default=None)
            if boton is None:
                continue
            arriba = [s for s in estaticos if 0 <= _num(boton, "y") - (_num(s, "y") + _num(s, "height")) <= 70
                      and _num(s, "x") <= _num(boton, "x") + 10 and len(_texto(s)) > 2]
            titulo = max(arriba, key=lambda s: _num(s, "y"), default=None)
            out.append({"tipo": "multi", "e": boton, "select": e,
                        "valor": _texto(boton), "elegidos": (e.get("value") or "").strip(),
                        "etiqueta": _texto(titulo) if titulo is not None else _texto(boton),
                        "cerrar": None if titulo is None else
                        (_num(titulo, "x") + 20, _num(titulo, "y") + _num(titulo, "height") // 2)})
        return out

    # Filas de la lista de bootstrap-select debajo del botón (en puntos): la primera opción
    # queda ~71 pt debajo del borde superior del botón y cada fila mide ~32 pt. La lista no se
    # puede leer mientras está abierta (leer la capa nativa ahí hace caer a Safari), así que
    # se toca por posición, entre las primeras opciones, que toda lista tiene.
    _MULTI_PRIMERA, _MULTI_FILA, _MULTI_FILAS = 71, 32.2, 4
    # Altura (pt) a la que se sube el botón antes de abrir la lista: debajo del menú fijo
    # de la landing (el título del campo, que se toca para cerrar, queda arriba del botón),
    # con lugar para ~18 filas abajo.
    _MULTI_ARRIBA = 220

    def _elegir_multi(self, c, plan: Optional[Dict] = None) -> str:
        """Abre la lista, toca las opciones por posición, la cierra tocando el título del
        campo y devuelve lo que muestra el campo después.

        plan (del runner, leído del form): "indices" = las filas que pide el Excel; sin
        índices, una cantidad al azar entre las filas que hay (y que entran en pantalla).
        """
        plan = plan or {}
        # Con el botón abajo en la pantalla, bootstrap-select abre la lista hacia ARRIBA y
        # los toques por posición caen afuera (CL "Pasatiempos" con opciones pedidas más
        # abajo de la 4ª). Se sube el botón cerca del borde de arriba antes de abrir.
        if _num(c["e"], "y") > self._MULTI_ARRIBA:
            self._webview()
            try:
                self._scroll_por(int(_num(c["e"], "y") - self._MULTI_ARRIBA))
            finally:
                self._nativo()
            c = next((n for n in self.escanear()["controles"]
                      if n["tipo"] == "multi" and n["etiqueta"] == c["etiqueta"]), c)
        b = c["e"]
        bx, by = _num(b, "x") + 40, _num(b, "y")

        def y_fila(i):
            return int(by + self._MULTI_PRIMERA + self._MULTI_FILA * i)

        self.d.execute_script("mobile: tap", {"x": bx, "y": by + _num(b, "height") // 2})
        time.sleep(1.5)
        if plan.get("indices"):
            filas = [i for i in plan["indices"] if y_fila(i) < self._alto_pantalla() - 60]
            afuera = [i for i in plan["indices"] if i not in filas]
            if afuera:
                self.log(f"      ⚠ opciones {afuera} de '{c['etiqueta']}' quedan fuera de la pantalla")
        else:
            # Cantidad al azar entre las filas que hay: sin saber el total, las primeras 4
            # (las que toda lista tiene).
            hay = plan.get("total") or self._MULTI_FILAS
            entran = [i for i in range(hay) if y_fila(i) < self._alto_pantalla() - 60] or [0]
            filas = random.sample(entran, random.randint(1, len(entran)))
        for i in sorted(filas):
            self.d.execute_script("mobile: tap", {"x": bx, "y": y_fila(i)})
            time.sleep(0.6)
        cx, cy = c["cerrar"] or (bx, by - 40)
        self.d.execute_script("mobile: tap", {"x": cx, "y": cy})
        time.sleep(1.2)
        ahora = next((n for n in self.escanear()["controles"]
                      if n["tipo"] == "multi" and n["etiqueta"] == c["etiqueta"]), None)
        return ahora["valor"] if ahora is not None else "(sin verificar)"

    @staticmethod
    def _opcion_de_radio(e, estaticos):
        """Si e es una opción de radio, su texto (StaticText). Si no, None.

        En la capa nativa una opción de radio es un Other con value '0'/'1' (marcada) y
        sin label, con el texto de la opción ("Si", "Renovar") abajo de todo, adentro.
        """
        abajo = _num(e, "y") + _num(e, "height")
        valor, label = (e.get("value") or "").strip(), (e.get("label") or "").strip()
        if valor not in ("0", "1"):
            # Radio sin estado en la capa nativa (Chile retail-colorado, "¿Eres
            # emprendedor?" Sí / No): un Other angosto, sin value, cuyo label es su texto.
            if valor or not label or len(label) > 20 or _num(e, "width") > 60:
                return None
            return next((s for s in estaticos if _adentro(s, e) and _texto(s) == label
                         and abs(_num(s, "y") + _num(s, "height") - abajo) <= 12), None)
        if label not in ("", "0", "1"):
            return None
        return next((s for s in estaticos if _adentro(s, e) and _texto(s) not in ("0", "1")
                     and abs(_num(s, "y") + _num(s, "height") - abajo) <= 12), None)

    @staticmethod
    def _grupos_de_radios(radios, estaticos) -> List[Dict]:
        """Un control por pregunta: título, opciones (texto, dónde tocar) y la marcada.

        El título es el texto que está justo arriba de las opciones (hasta 60 px), que no
        sea el texto de una opción. Las opciones de una misma pregunta comparten título.
        """
        textos_opcion = {id(s) for _, s in radios}
        grupos: Dict[str, Dict] = {}
        for e, s in radios:
            y = _num(e, "y")
            arriba = [t for t in estaticos if id(t) not in textos_opcion
                      and _num(t, "y") < y and y - _num(t, "y") <= 60]
            titulo = _texto(max(arriba, key=lambda t: _num(t, "y"))) if arriba else f"radio@{y // 40}"
            fila = _num(s, "y") + _num(s, "height") // 2
            g = grupos.setdefault(titulo, {"tipo": "radio", "e": e, "etiqueta": titulo, "valor": "",
                                           "opciones": [], "fila": fila, "sin_estado": True})
            g["sin_estado"] = g["sin_estado"] and e.get("value") is None
            g["opciones"].append({"texto": _texto(s), "marcada": e.get("value") == "1",
                                  "tap": (_num(s, "x") + _num(s, "width") // 2, fila)})
            if e.get("value") == "1":
                g["valor"] = _texto(s)
        return list(grupos.values())

    @staticmethod
    def _checkbox(e, estaticos) -> Dict:
        """Un checkbox (XCUIElementTypeSwitch) con su opción, su grupo y dónde tocarlo.

        En los grupos ("Preferencia de contacto": E-mail / Llamada / WhatsApp) cada opción es
        un Switch que EMPIEZA en el título del grupo y se estira hasta su fila: su opción es
        el texto que termina donde termina el Switch, no el primero que tiene adentro. Se
        toca el cuadradito (entre el borde del Switch y el texto), no el centro: el centro
        cae en el título del grupo, o en el link de "términos y condiciones".
        """
        x, y = _num(e, "x"), _num(e, "y")
        abajo = y + _num(e, "height")
        adentro = [s for s in estaticos if _adentro(s, e)]
        opcion = min(adentro, key=lambda s: abs(_num(s, "y") + _num(s, "height") - abajo), default=None)
        if opcion is not None and abs(_num(opcion, "y") + _num(opcion, "height") - abajo) > 20:
            opcion = None
        etiqueta = _texto(opcion) if opcion is not None else ""
        # El título del grupo está ARRIBA de la opción (un superíndice "1" de la misma
        # línea, como en "términos y condiciones¹", no es un título).
        tope = _num(opcion, "y") - 8 if opcion is not None else y + _num(e, "height")
        titulo = next((_texto(s) for s in adentro
                       if s is not opcion and abs(_num(s, "y") - y) <= 4 and _num(s, "y") < tope
                       and len(_texto(s)) > 2 and not _texto(s).isdigit()), "")
        if opcion is not None:
            fila = _num(opcion, "y") + _num(opcion, "height") // 2
            ox = _num(opcion, "x")
            # El texto empieza lejos del borde (consentimientos): el cuadradito está entre
            # los dos. Si empieza casi en el borde, el cuadradito está en el texto: después
            # de un toque, iOS agranda el recuadro del vecino de fila (CO preferencia-de-
            # canales: SMS pasa de x=26 a x=15) y tocar desde el borde cae afuera.
            tap_x = (x + ox) // 2 if ox > x + 16 else max(x, ox) + 12
        else:
            fila, tap_x = y + _num(e, "height") // 2, x + 12
        return {"tipo": "checkbox", "e": e, "valor": (e.get("value") or "0"), "etiqueta": etiqueta,
                "grupo": titulo, "fila": fila, "abajo": abajo, "tap": (tap_x, fila)}

    def _elemento(self, e):
        """El WebElement de un nodo del page_source, por tipo y posición actual."""
        xp = f"//{_T}WebView//{e.tag}[@x='{_num(e, 'x')}' and @y='{_num(e, 'y')}']"
        encontrados = self.d.find_elements(By.XPATH, xp)
        return encontrados[0] if encontrados else None

    def _tocar_centro(self, e):
        self.d.execute_script("mobile: tap", {"x": _num(e, "x") + _num(e, "width") // 2,
                                              "y": _num(e, "y") + _num(e, "height") // 2})

    def _cerrar_teclado(self):
        for nombre in _BOTONES_CERRAR:
            for b in self.d.find_elements(By.XPATH, f"//{_T}Button[@name='{nombre}']"):
                try:
                    b.click()
                    time.sleep(0.5)
                    return
                except Exception:
                    continue

    # ── acciones ─────────────────────────────────────────────────────────────
    def _llenar_texto(self, c, valor: str) -> str:
        el = self._elemento(c["e"])
        if el is None:
            return "no encontrado"
        el.click()
        time.sleep(0.7)
        el.send_keys(valor)
        time.sleep(0.3)
        quedo = el.get_dom_attribute("value") or ""
        self._cerrar_teclado()
        return quedo

    def _elegir(self, c, opcion: Optional[str]) -> str:
        r = self._abrir_y_elegir(c, opcion)
        if r != "no abrió ni ruedita ni menú":
            return r
        # El toque no abrió nada: suele ser que el select quedó debajo del menú fijo de la
        # landing (arriba) o de la barra de Safari (abajo), que se comen el toque. Se lo
        # lleva al medio de la pantalla y se vuelve a tocar.
        y = _num(c["e"], "y")
        self.log(f"      ⚠ '{c['etiqueta']}' no abrió (y={y}): se centra y se reintenta")
        self._webview()
        try:
            self._scroll_por(int(y - 380))
        finally:
            self._nativo()
        nuevo = next((n for n in self.escanear()["controles"]
                      if n["tipo"] == "select" and n["etiqueta"] == c["etiqueta"]), None)
        return self._abrir_y_elegir(nuevo, opcion) if nuevo is not None else r

    def _abrir_y_elegir(self, c, opcion: Optional[str]) -> str:
        el = self._elemento(c["e"])
        if el is None:
            return "no encontrado"
        el.click()
        time.sleep(1.2)
        ruedas = self.d.find_elements(By.XPATH, f"//{_T}PickerWheel")
        if ruedas:
            return self._elegir_en_ruedita(ruedas[0], opcion)
        r = self._elegir_en_menu(opcion, c.get("etiqueta", ""))
        if r == "no abrió ni ruedita ni menú":
            r = self._elegir_en_lista_web(
                c, opcion, single=bool(c.get("single"))
            ) or r
        return r

    def _elegir_en_lista_web(self, c, opcion: Optional[str], single: bool = False) -> str:
        """Desplegable hecho con botones (role=listbox / role=option, AR gm_front/form/kits:
        "Kits de Mantenimiento"): al tocarlo aparecen las opciones como Button debajo, dentro
        del form. Se eligen al azar (una cantidad al azar: puede ser de selección múltiple)
        y se vuelve a tocar el desplegable para cerrarlo. "" si no apareció ninguna lista."""
        from osocio.core.campos_inferencia import _is_placeholder
        y0 = _num(c["e"], "y") + _num(c["e"], "height")
        x0, ancho = _num(c["e"], "x"), _num(c["e"], "width")
        kw_siguiente, kw_enviar = _kw_botones()
        raiz = self._fuente()
        caja = self._contenedor_del_form(raiz)
        # Cada opción es una fila (Other o Button, sin value) del ancho del desplegable,
        # justo debajo de él: "Aceite y Filtro", "Bujías"... Los labels de los campos son
        # más bajos (~15 px) y los selects tienen value.
        opciones = [b for b in (caja.iter() if caja is not None else [])
                    if b.tag in (f"{_T}Button", f"{_T}Other", f"{_T}Cell") and b.get("value") is None
                    and _texto(b) and not _is_placeholder(_texto(b))
                    and 28 <= _num(b, "height") <= 70 and abs(_num(b, "x") - x0) <= 15
                    and _num(b, "width") >= ancho * 0.8
                    and 0 <= _num(b, "y") - y0 <= 400
                    and not _norm(_texto(b)).startswith(kw_enviar + kw_siguiente)]
        # Un mismo texto puede venir dos veces (contenedor y botón): una opción por texto.
        unicas = {}
        for b in opciones:
            unicas.setdefault(_texto(b), b)
        opciones = list(unicas.values())
        if not opciones:
            return ""
        if opcion:
            elegir = [b for b in opciones if _norm(_texto(b)) == _norm(opcion)] or [random.choice(opciones)]
        elif single:
            textos = [_texto(b) for b in opciones]
            elegida = self.elegir_opcion(c.get("etiqueta", ""), textos) \
                if self.elegir_opcion is not None else None
            coincidencia = next(
                (b for b in opciones if _norm(_texto(b)) == _norm(elegida)), None
            )
            elegir = [coincidencia if coincidencia is not None else random.choice(opciones)]
        else:
            elegir = random.sample(opciones, random.randint(1, len(opciones)))
        textos = [_texto(b) for b in elegir]
        self.log(f"      lista: {len(opciones)} opciones {[_texto(b) for b in opciones][:6]}")
        for b in sorted(elegir, key=lambda b: -_num(b, "y")):   # de abajo hacia arriba
            self._tocar_centro(b)
            time.sleep(0.4)
        if not single:
            self._tocar_centro(c["e"])   # cerrar la lista múltiple
            time.sleep(0.6)
        return " | ".join(textos)

    def _elegir_en_ruedita(self, rueda, opcion: Optional[str]) -> str:
        try:
            if not opcion:
                raise ValueError
            rueda.send_keys(opcion)
        except Exception:
            self.d.execute_script("mobile: selectPickerWheelValue",
                                  {"elementId": rueda.id, "order": "next", "offset": 0.15})
        time.sleep(0.6)
        valor = rueda.get_dom_attribute("value") or ""
        self._cerrar_teclado()
        time.sleep(1.0)
        return valor

    def _elegir_en_menu(self, opcion: Optional[str], etiqueta: str = "") -> str:
        """Elige en el menú de iOS la opción pedida o, si no hay, una real al azar."""
        from osocio.core.campos_inferencia import _is_placeholder

        raiz = self._fuente()
        menu = raiz.find(f".//{_T}CollectionView")
        etiquetas = [] if menu is None else [_texto(b) for b in menu.iter(f"{_T}Button") if _texto(b)]
        if not etiquetas:
            return "no abrió ni ruedita ni menú"
        reales = [t for t in etiquetas if not _is_placeholder(t)]
        if not reales:
            self._cerrar_menu()
            return "sin opciones"
        elegida = None
        if opcion:
            o = _norm(opcion)
            elegida = next((t for t in reales if _norm(t) == o), None) \
                or next((t for t in reales if o in _norm(t) or _norm(t) in o), None)
        if elegida is None and self.elegir_opcion is not None:
            try:
                elegida = self.elegir_opcion(etiqueta, reales)
            except Exception:
                elegida = None
            if elegida not in reales:
                elegida = None
        elegida = elegida or random.choice(reales)
        self.log(f"      menú: {len(reales)} opciones reales {reales[:6]}{'...' if len(reales) > 6 else ''}")
        comillas = "'" if '"' in elegida else '"'
        boton = self.d.find_element(
            By.XPATH, f"//{_T}CollectionView//{_T}Button[@label={comillas}{elegida}{comillas}]")
        if boton.get_dom_attribute("visible") != "true":
            self.d.execute_script("mobile: scroll", {"elementId": boton.id, "toVisible": True})
            time.sleep(0.4)
        boton.click()
        time.sleep(1.2)  # el select siguiente (ej. concesionario) carga opciones al cambiar
        return elegida

    def _cerrar_menu(self):
        # Tocar arriba de todo, fuera del menú, lo cierra sin elegir.
        try:
            self.d.execute_script("mobile: tap", {"x": 20, "y": 120})
            time.sleep(0.5)
        except Exception:
            pass

    def _marcar_checkbox(self, c, objetivo: str = "1") -> str:
        """Hay que estar en NATIVE_APP y con el checkbox a la vista. objetivo "0" desmarca
        (el Excel pidió NO, o es una opción de un grupo que el Excel no pidió)."""
        hecho = "marcado" if objetivo == "1" else "desmarcado"
        if c["valor"] == objetivo:
            return f"ya estaba {hecho}"
        nuevo = c
        for _intento in range(2):   # a veces el primer toque después de scrollear no entra
            tap_x, tap_y = nuevo.get("tap") or (_num(nuevo["e"], "x") + 12, nuevo["y"])
            self.d.execute_script("mobile: tap", {"x": tap_x, "y": tap_y})
            time.sleep(0.6)
            nuevo = self._mismo_checkbox(c)
            if nuevo is None:
                return "tocado"
            if nuevo["valor"] == objetivo:
                return hecho
        # Último intento: activarlo por accesibilidad (el click de XCUITest sobre el Switch
        # lo activa como un toque de VoiceOver: va al input, no al link del texto). En
        # acdelco.cl el cuadradito no está donde la capa nativa dice.
        el = self._elemento(nuevo["e"])
        if el is not None:
            try:
                el.click()
                time.sleep(0.6)
                nuevo = self._mismo_checkbox(c) or nuevo
                if nuevo["valor"] == objetivo:
                    return hecho
            except Exception:
                pass
        return f"sigue en {nuevo['valor']}"

    # Opciones que nunca se eligen al azar: abren un bloque obligatorio que el lead no
    # tiene cómo completar (Libro de Reclamaciones: "menor de edad" pide responsable legal).
    _RADIO_SEGURA = ("mayor de edad",)
    _RADIO_EVITAR = ("menor de edad",)

    @staticmethod
    def _clave_radio(c):
        """Una pregunta de radio ya hecha se recuerda por título Y opciones: las que no
        tienen título se llaman por su altura ("radio@13") y, con el scroll, otra pregunta
        puede caer con el mismo nombre (PE libro de reclamaciones: RECLAMO y QUEJA llegan
        como preguntas de una opción)."""
        return (c["etiqueta"], tuple(o["texto"] for o in c.get("opciones", [])))

    def _elegir_radio(self, c, pedido: Optional[str]) -> str:
        """Toca una opción de la pregunta: la del Excel, o una al azar. Hay que estar en
        NATIVE_APP. Devuelve la opción que quedó marcada en pantalla."""
        self._radios_hechos.add(self._clave_radio(c))
        opciones = c["opciones"]
        elegida = None
        if pedido:
            p = _norm(pedido)
            elegida = next((o for o in opciones if _norm(o["texto"]) == p), None) \
                or next((o for o in opciones if p in _norm(o["texto"]) or _norm(o["texto"]) in p), None)
        elegida = elegida or next((o for o in opciones
                                   if any(k in _norm(o["texto"]) for k in self._RADIO_SEGURA)), None)
        if elegida is None:
            # Al azar, nunca una opción que rompe el lead. Si el pedazo sólo trae esa, no se toca.
            posibles = [o for o in opciones if not any(k in _norm(o["texto"]) for k in self._RADIO_EVITAR)]
            if not posibles:
                return "(no se toca)"
            elegida = random.choice(posibles)
        if c.get("sin_estado"):
            # La capa nativa no dice cuál está marcada: se toca una vez y listo.
            self.d.execute_script("mobile: tap", {"x": elegida["tap"][0], "y": elegida["tap"][1]})
            time.sleep(0.6)
            return elegida["texto"]
        for _intento in range(2):
            self.d.execute_script("mobile: tap", {"x": elegida["tap"][0], "y": elegida["tap"][1]})
            time.sleep(0.6)
            ahora = next((n for n in self.escanear()["controles"]
                          if n["tipo"] == "radio" and n["etiqueta"] == c["etiqueta"]), None)
            if ahora is None or ahora["valor"] == elegida["texto"]:
                return elegida["texto"]
            elegida = next((o for o in ahora["opciones"] if o["texto"] == elegida["texto"]), elegida)
        return f"no quedó marcada '{elegida['texto']}'"

    def checkboxes_pendientes(self) -> List[Dict]:
        """Los checkboxes sin marcar que la regla de la app manda marcar (términos, *)."""
        self._nativo()
        try:
            return [c for c in self.escanear()["controles"]
                    if c["tipo"] == "checkbox" and self._pendiente(c)]
        finally:
            self._webview()

    def _mismo_checkbox(self, c):
        """El checkbox c en la pantalla actual (por etiqueta y grupo; si no, por posición)."""
        cbs = [n for n in self.escanear()["controles"] if n["tipo"] == "checkbox"]
        if c.get("etiqueta"):
            for n in cbs:
                if n["etiqueta"] == c["etiqueta"] and n.get("grupo") == c.get("grupo"):
                    return n
        return next((n for n in cbs if abs(n["y"] - c["y"]) < 15), None)

    def checkboxes_rechazados(self) -> List[Dict]:
        """Después de tocar Enviar: los checkboxes sin marcar que el form exige.

        Es la lógica de la app para los checkboxes obligatorios por JS (#27), con lo que se
        ve en el iPhone: el form frena el envío y pone un aviso justo DEBAJO del checkbox o
        de su grupo ("Seleccione al menos una opción.", "Acepta términos y condiciones.").
        Si el aviso es de un grupo, se devuelven todas sus opciones sin marcar (como en
        Chrome, que marca todos los checkboxes con error).
        """
        self._nativo()
        try:
            pantalla = self.escanear()
        finally:
            self._webview()
        # Sin texto propio ni de grupo no es una casilla del form que se pueda pedir
        # (en Chile hay una así, invisible, que no se deja marcar).
        cbs = [c for c in pantalla["controles"]
               if c["tipo"] == "checkbox" and (c["etiqueta"] or c.get("grupo"))]
        etiquetas = {c["etiqueta"] for c in cbs} | {c.get("grupo", "") for c in cbs}
        grupos: Dict[str, List[Dict]] = {}
        for c in cbs:
            grupos.setdefault(c.get("grupo") or c["etiqueta"] or str(c["y"]), []).append(c)
        rechazados = []
        for opciones in grupos.values():
            abajo = max(c.get("abajo", c["y"]) for c in opciones)
            x_min = min(_num(c["e"], "x") for c in opciones)
            aviso = next((t for t in pantalla["textos"]
                          if t["texto"] not in etiquetas and len(t["texto"]) > 3
                          and abajo - 2 <= t["y"] <= abajo + 45 and abs(t["x"] - x_min) <= 60), None)
            if aviso is not None:
                rechazados += [c for c in opciones if c["valor"] != "1"]
        return rechazados

    def marcar(self, c) -> str:
        """Marca un checkbox desde la capa web/nativa: lo trae a la vista si hace falta."""
        try:
            self._webview()
            if not (_Y_MIN <= c["y"] <= _Y_MAX):
                self._scroll_por(int(c["y"] - 300))
            self._nativo()
            actual = self._mismo_checkbox(c) or c
            return self._marcar_checkbox(actual, objetivo="0" if self._pref_checkbox(c) is False else "1")
        finally:
            self._webview()

    # ── recorrido completo ───────────────────────────────────────────────────
    def _pendiente(self, c) -> bool:
        """Un control falta llenar según lo que MUESTRA (no según una lista de hechos):
        así el zoom de Safari o un re-render no hacen que se llene dos veces."""
        from osocio.core.campos_inferencia import _is_placeholder
        if c["tipo"] == "texto":
            return not c["valor"].strip()
        if c["tipo"] == "select":
            # "3 seleccionados" (lista múltiple con opciones elegidas) no es un placeholder.
            if re.match(r"^\d+\s+sele", _norm(c["valor"])):
                return False
            return _is_placeholder(c["valor"])
        if c["tipo"] == "radio":
            return self._clave_radio(c) not in self._radios_hechos
        if c["tipo"] == "multi":
            if re.match(r"^\d+\s+sele", _norm(c["valor"])):   # "3 seleccionados"
                return False
            return c.get("elegidos", "").startswith("0") or _is_placeholder(c["valor"]) \
                or "al menos" in _norm(c["valor"])
        # Checkbox: lo que pide el Excel manda (marcar o desmarcar). Si no pide nada, se marca
        # si es de términos/privacidad o si es obligatorio (* en el label), igual que la app.
        pref = self._pref_checkbox(c)
        if pref is not None:
            return c["valor"] != ("1" if pref else "0")
        if self._es_eleccion_de_grupo(c) and c["grupo"] in self._grupos_hechos:
            return False
        texto = f"{c['etiqueta']} {c.get('grupo', '')}"
        if getattr(self, "marcar_todos", False) and texto.strip():
            return c["valor"] != "1"
        return c["valor"] != "1" and ("*" in texto
                                      or any(k in _norm(texto) for k in _CHECKBOX_A_MARCAR))

    def _pref_checkbox(self, c) -> Optional[bool]:
        hook = getattr(self, "preferencia_checkbox", None)
        if hook is None:
            return None
        try:
            return hook(c)
        except Exception:
            return None

    def _plan_multi(self, c) -> Optional[Dict]:
        hook = getattr(self, "opciones_multi", None)
        if hook is None:
            return None
        try:
            return hook(c)
        except Exception:
            return None

    @staticmethod
    def _es_eleccion_de_grupo(c) -> bool:
        """Opción de un grupo de elección ("SMS" en "Preferencia de contacto"): se marca por
        el título del grupo, no por su texto. De esos alcanza con marcar una; un
        consentimiento ("Acepto...") cuenta por sí solo aunque tenga un título arriba."""
        return bool(c.get("grupo")) and not ("*" in c["etiqueta"]
                                             or any(k in _norm(c["etiqueta"]) for k in _CHECKBOX_A_MARCAR))

    def llenar(self, valor_para: Callable[[str, str], Optional[str]],
               limite_seg: int = 360,
               al_llenar: Optional[Callable[[Dict], None]] = None) -> List[Dict]:
        """Recorre el form de arriba a abajo y llena cada control que falte.

        valor_para(tipo, etiqueta) -> valor de texto, opción de select (None = al azar),
        u OMITIR para no tocar el campo.
        al_llenar(registro) se llama después de cada campo (para registrar lo que quedó).
        Devuelve un registro por acción: tipo, etiqueta, pedido, quedó.
        """
        self.ir_al_form()
        intentos: Dict[tuple, int] = {}
        esperando_padre = set()   # selects que no se habilitaron (les falta el padre)
        registro = []
        pasos = 0
        fin = time.time() + limite_seg
        while time.time() < fin:
            self._nativo()
            try:
                pantalla = self.escanear()
                pendientes = []
                for c in pantalla["controles"]:
                    if not (_Y_MIN <= c["y"] <= _Y_MAX) or not self._pendiente(c):
                        continue
                    clave = (c["tipo"], _norm(c["etiqueta"]))
                    if c["tipo"] == "radio":
                        clave = ("radio",) + self._clave_radio(c)
                    if intentos.get(clave, 0) >= 2:   # ya se intentó dos veces: no insistir
                        continue
                    pendientes.append((clave, c))
                if pendientes:
                    clave, c = pendientes[0]
                    intentos[clave] = intentos.get(clave, 0) + 1
                    registro.append(self._accion(c, valor_para))
                    r = registro[-1]
                    if r["quedo"] in ("(sin dato)", "(omitido)"):
                        intentos[clave] = 99   # omitido a propósito: no volver a intentarlo
                    if r["quedo"].startswith("no se habilitó"):
                        esperando_padre.add(clave)
                    elif c["tipo"] == "select" and not r["quedo"].startswith(("no ", "sin ", "ERROR")):
                        # Se eligió un select: los que esperaban a su padre (Ciudad y
                        # Concesionario antes que Provincia, en Argentina) se vuelven a probar.
                        for k in esperando_padre - {clave}:
                            intentos.pop(k, None)
                        esperando_padre.clear()
                    if al_llenar is not None:
                        try:
                            al_llenar(r)
                        except Exception:
                            pass
                    self.log(f"    · {r['tipo']:8} {r['etiqueta'][:28]:28} "
                             f"pedido='{r['pedido']}' quedó='{r['quedo']}'")
                    continue
                enviar, siguiente = pantalla["enviar"], pantalla["siguiente"]
                # Form en pasos (wizard): con el paso completo a la vista, avanzar.
                if enviar is None and siguiente is not None and _Y_MIN <= _num(siguiente, "y") <= _Y_MAX                         and pasos < 6:
                    el = self._elemento(siguiente)
                    if el is not None:
                        el.click()
                        pasos += 1
                        self.log(f"    → paso siguiente ('{_texto(siguiente)}')")
                        time.sleep(1.5)
                        continue
            finally:
                self._webview()
            # Nada pendiente a la vista: si ya se ve Enviar, terminó el form; si no, bajar.
            if enviar is not None and _num(enviar, "y") <= _Y_MAX:
                break
            if not self._scroll_por(250) and not self._arrastrar_form():
                break
        else:
            self.log(f"    ⚠ se cortó el recorrido a los {limite_seg}s")
        return registro

    # Mismos tiempos que la app para dropdowns dependientes (desplegables.py,
    # _get_dependency_wait_settings): hasta 8 s, revisando cada 0,2 s, 2 reintentos.
    _DEP_TIMEOUT, _DEP_POLL, _DEP_REINTENTOS = 8.0, 0.2, 2

    def _esperar_habilitado(self, c):
        """Hijo de una dependencia (ej. concesionario <- ciudad): esperar a que se habilite."""
        limite = time.time() + self._DEP_TIMEOUT
        while time.time() < limite:
            nuevo = next((n for n in self.escanear()["controles"]
                          if n["tipo"] == "select" and n["etiqueta"] == c["etiqueta"]), None)
            if nuevo is not None and nuevo.get("habilitado"):
                return nuevo
            time.sleep(self._DEP_POLL)
        return None

    def _accion(self, c, valor_para) -> Dict:
        reg = {"tipo": c["tipo"], "etiqueta": c["etiqueta"], "pedido": "", "quedo": ""}
        try:
            if c["tipo"] == "radio":
                # Con las opciones que muestra la pantalla: así el runner reconoce el grupo
                # aunque haya dos preguntas "Sí / No".
                pedido = valor_para(c["tipo"], c["etiqueta"], [o["texto"] for o in c["opciones"]])
            elif c["tipo"] in ("texto", "select"):
                pedido = valor_para(c["tipo"], c["etiqueta"])
            if c["tipo"] in ("texto", "select", "radio"):
                if pedido is OMITIR:
                    if c["tipo"] == "radio":
                        self._radios_hechos.add(self._clave_radio(c))
                    reg["pedido"], reg["quedo"] = "-", "(omitido)"
                    return reg
            if c["tipo"] == "radio":
                reg["pedido"] = pedido or "(al azar)"
                reg["quedo"] = self._elegir_radio(c, pedido)
                return reg
            if c["tipo"] == "multi":
                plan = self._plan_multi(c) or {}
                if plan.get("omitir"):
                    reg["pedido"], reg["quedo"] = "-", "(omitido)"
                    return reg
                reg["pedido"] = plan.get("pedido") or "(al azar)"
                reg["quedo"] = self._elegir_multi(c, plan)
                return reg
            if c["tipo"] == "texto":
                reg["pedido"] = pedido or ""
                reg["quedo"] = self._llenar_texto(c, reg["pedido"]) if reg["pedido"] else "(sin dato)"
            elif c["tipo"] == "select":
                if not c.get("habilitado", True):
                    listo = self._esperar_habilitado(c)
                    if listo is None:
                        reg["quedo"] = f"no se habilitó en {self._DEP_TIMEOUT:.0f}s (¿falta el campo padre?)"
                        return reg
                    c = listo
                reg["pedido"] = pedido or "(al azar)"
                for intento in range(self._DEP_REINTENTOS + 1):
                    reg["quedo"] = self._elegir(c, pedido)
                    if reg["quedo"] != "sin opciones":
                        break
                    # Habilitado pero todavía sin opciones reales: el padre recién cambió.
                    time.sleep(1.5)
                    c = self._esperar_habilitado(c) or c
                if not reg["quedo"].startswith(("no ", "sin ", "ERROR")):
                    # Lo que quedó es lo que MUESTRA el select ahora, no lo que se tocó.
                    elegida = reg["quedo"]
                    ahora = next((n for n in self.escanear()["controles"]
                                  if n["tipo"] == "select" and n["etiqueta"] == c["etiqueta"]), None)
                    reg["quedo"] = ahora["valor"] if ahora is not None else elegida
                    if ahora is not None and _norm(ahora["valor"]) != _norm(elegida):
                        self.log(f"      ⚠ se tocó '{elegida}' pero el select muestra '{ahora['valor']}'")
            elif c["tipo"] == "checkbox":
                pref = self._pref_checkbox(c)
                if pref is False:
                    reg["pedido"] = "desmarcar (Excel)"
                    reg["quedo"] = self._marcar_checkbox(c, objetivo="0")
                    return reg
                reg["pedido"] = "marcar (Excel)" if pref else "marcar"
                reg["quedo"] = self._marcar_checkbox(c)
                if reg["quedo"] == "marcado" and self._es_eleccion_de_grupo(c):
                    self._grupos_hechos.add(c["grupo"])
        except Exception as e:
            reg["quedo"] = f"ERROR {str(e).splitlines()[0][:120]}"
        return reg

    def elegir_de_nuevo(self, etiqueta: str, intentos: int = 8) -> str:
        """Vuelve a elegir (al azar, por elegir_opcion) en el select con esa etiqueta, ya
        completado: lo busca bajando desde el principio del form. Devuelve lo que quedó, o
        "" si no lo encontró."""
        self.ir_al_form()
        for _ in range(intentos):
            self._nativo()
            try:
                c = next((n for n in self.escanear()["controles"] if n["tipo"] == "select"
                          and n["etiqueta"] == etiqueta and _Y_MIN <= n["y"] <= _Y_MAX), None)
                if c is not None:
                    r = self._elegir(c, None)
                    self.log(f"    · select   {etiqueta[:28]:28} de nuevo → '{r}'")
                    return "" if r.startswith(("no ", "sin ", "ERROR")) else r
            finally:
                self._webview()
            if not self._scroll_por(250):
                break
        return ""

    def tocar_texto(self, texto: str, intentos: int = 8) -> bool:
        """Toca, dentro del form, el link/botón con ese texto (ej. el CTA "Solicitar
        Contato" del RAQ de Brasil, que hay que tocar para que aparezca el form). Baja de a
        poco hasta encontrarlo a la vista."""
        buscado = _norm(texto)
        self.ir_al_form()
        for _ in range(intentos):
            self._nativo()
            try:
                raiz = self._fuente()
                caja = self._contenedor_del_form(raiz)
                for e in (caja.iter() if caja is not None else raiz.iter()):
                    if e.tag.replace(_T, "") in ("Link", "Button", "StaticText") \
                            and _norm(_texto(e)) == buscado and self._visible(e) \
                            and _Y_MIN <= _num(e, "y") <= _Y_MAX:
                        self._tocar_centro(e)
                        time.sleep(1.5)
                        return True
            finally:
                self._webview()
            if not self._scroll_por(250):
                break
        return False

    def tocar_enviar(self) -> bool:
        self._webview()
        for _ in range(8):
            self._nativo()
            try:
                enviar = self.escanear()["enviar"]
                if enviar is not None and _Y_MIN <= _num(enviar, "y") <= _Y_MAX:
                    el = self._elemento(enviar)
                    if el is not None:
                        el.click()
                        return True
            finally:
                self._webview()
            if not self._scroll_por(200) and not self._arrastrar_form():
                break
        return False

    def esperar_ty(self, timeout: int = 15):
        """Espera el resultado del envío. Devuelve (estado, texto):
          ("ty", texto)        apareció la thank you page
          ("event_id", texto)  apareció el cartel de error de event_id (hay que reintentar)
          ("nada", "")         ninguna de las dos (se deja diagnóstico en el log)

        TY con el mismo criterio que la app (_ty_visible del motor): el form REEMPLAZADO
        por otro contenido (div.rp-wrapper / div#thank-you), no un texto fijo, porque cada
        form dice otra cosa. En la capa nativa el iframe es un contenedor con su title: si
        adentro ya no quedan campos ni botones de avanzar/enviar y hay texto, es la TY.
        Como respaldo, textos de agradecimiento conocidos.
        """
        patrones_eid = _patrones_event_id()
        limite = time.time() + timeout
        while time.time() < limite:
            self._nativo()
            try:
                raiz = self._fuente()
                for e in raiz.iter(f"{_T}StaticText"):
                    t = _texto(e)
                    if any(p in _norm(t) for p in patrones_eid):
                        return "event_id", t
                caja = self._contenedor_del_form(raiz)
                if caja is not None:
                    hay_campos = any(e.tag.replace(_T, "") in ("TextField", "TextView", "SecureTextField")
                                     for e in caja.iter())
                    kw_siguiente, kw_enviar = _kw_botones()
                    hay_enviar = any(e.tag == f"{_T}Button"
                                     and _norm(_texto(e)).startswith(kw_enviar + kw_siguiente)
                                     for e in caja.iter())
                    textos = [_texto(e) for e in caja.iter(f"{_T}StaticText") if _texto(e)]
                    if not hay_campos and not hay_enviar and textos:
                        return "ty", " / ".join(textos[:2])
                for e in raiz.iter(f"{_T}StaticText"):
                    t = _texto(e)
                    if any(m in _norm(t) for m in _TEXTOS_TY):
                        return "ty", t
            finally:
                self._webview()
            time.sleep(1.5)
        self._diagnostico_sin_ty()
        return "nada", ""

    def esperar_recarga(self, timeout: int = 12) -> bool:
        """Tras el error de event_id el form se recarga solo. Igual que la app
        (_esperar_recarga_tras_event_id): esperar a que los campos que se llenaron vuelvan
        a estar vacíos antes de rellenar; si se rellena antes, la recarga borra todo."""
        fin = time.time() + timeout
        time.sleep(1)
        while time.time() < fin:
            self.ir_al_form()
            self._nativo()
            try:
                textos = [c for c in self.escanear()["controles"] if c["tipo"] == "texto"]
                if textos and all(not c["valor"].strip() for c in textos):
                    self.log("    ✓ Formulario recargado tras error event_id")
                    time.sleep(1)  # que terminen de montar dropdowns/validaciones
                    return True
            finally:
                self._webview()
            time.sleep(0.5)
        self.log(f"    ⚠ No se detectó la recarga del formulario en {timeout}s; se rellena igual")
        return False

    def _diagnostico_sin_ty(self):
        """Sin TY: dejar en el log qué muestra el form, para saber si rebotó o si la TY es
        de un tipo que no se reconoce."""
        self._nativo()
        try:
            raiz = self._fuente()
            caja = self._contenedor_del_form(raiz)
            if caja is None:
                self.log(f"    (diagnóstico) no se encontró el contenedor del form '{self.titulo_iframe}'")
                return
            campos = sum(1 for e in caja.iter() if e.tag.replace(_T, "") in ("TextField", "TextView"))
            botones = [_texto(e) for e in caja.iter(f"{_T}Button") if _texto(e)]
            textos = [_texto(e) for e in caja.iter(f"{_T}StaticText")
                      if _texto(e) and self._visible(e)]
            self.log(f"    (diagnóstico) campos de texto: {campos} | botones: {botones[:5]}")
            self.log(f"    (diagnóstico) textos visibles: {[t[:60] for t in textos[:12]]}")
        except Exception as e:
            self.log(f"    (diagnóstico) {str(e).splitlines()[0][:120]}")
        finally:
            self._webview()

    def _contenedor_del_form(self, raiz):
        """El nodo nativo que corresponde al iframe: un Other con el title del iframe. Si no
        hay (el iframe no tiene title, o no coincide, ej. los camiones de Ecuador), el nodo
        más chico que contiene todos los campos del form."""
        if self.titulo_iframe:
            for e in raiz.iter(f"{_T}Other"):
                if (e.get("label") or "").strip() == self.titulo_iframe:
                    return e
        return self._ancestro_comun_de_campos(raiz)

    @staticmethod
    def _ancestro_comun_de_campos(raiz):
        """El ancestro común más profundo de los campos (texto, switches) del WebView. None si
        no hay campos o si el único común es el WebView entero (no ayuda a separar la landing)."""
        web = raiz.find(f".//{_T}WebView")
        if web is None:
            return None
        padre = {hijo: p for p in web.iter() for hijo in p}
        campos = [e for e in web.iter()
                  if e.tag.replace(_T, "") in ("TextField", "SecureTextField", "TextView", "Switch")]
        if not campos:
            return None

        def cadena(e):
            out = []
            while e is not None:
                out.append(e)
                e = padre.get(e)
            return out[::-1]   # desde el WebView hasta el campo

        comun = cadena(campos[0])
        for c in campos[1:]:
            otra = cadena(c)
            n = 0
            while n < min(len(comun), len(otra)) and comun[n] is otra[n]:
                n += 1
            comun = comun[:n]
        return comun[-1] if len(comun) > 1 else None

    def mostrar_ty(self):
        """Deja la TY a la vista unos segundos para que quede en el video (igual que la app)."""
        self.ir_al_form()
        time.sleep(6)
