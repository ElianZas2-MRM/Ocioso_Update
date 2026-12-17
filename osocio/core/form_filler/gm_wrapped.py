"""Special handling for Chevrolet GM Wrapped forms."""

import random
import re
import unicodedata
from datetime import date, datetime
from urllib.parse import urlsplit

from openpyxl.utils.datetime import from_excel
from selenium.webdriver.common.by import By
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC


class GMWrappedMixin:
    _GM_WRAPPED_DEFAULT_BIRTH_DATES = ("15/05/1985", "23/08/1992")
    _GM_WRAPPED_FIELDS = {
        "name": "wf-name",
        "birth_date": "wf-birth-date",
        "location": "wf-location",
        "email": "wf-email",
    }

    @staticmethod
    def _gm_wrapped_normalize(value):
        text = unicodedata.normalize("NFKD", str(value or "").strip().lower())
        text = "".join(char for char in text if not unicodedata.combining(char))
        return re.sub(r"[^a-z0-9]+", " ", text).strip()

    @classmethod
    def _gm_wrapped_is_chevrolet_landing(cls, url):
        try:
            parts = urlsplit(str(url or "").strip())
            hostname = (parts.hostname or "").lower()
            market_domain = (
                hostname == "chevrolet.com"
                or hostname.endswith(".chevrolet.com")
                or re.search(r"(?:^|\.)chevrolet\.com\.[a-z]{2,3}$", hostname) is not None
            )
            return market_domain and parts.path.rstrip("/").lower().endswith(
                "/tu-indice-chevrolet"
            )
        except ValueError:
            return False

    @classmethod
    def _gm_wrapped_is_form_url(cls, url):
        try:
            parts = urlsplit(str(url or "").strip())
            hostname = (parts.hostname or "").lower()
            return (
                (hostname == "secure-developments.com"
                 or hostname.endswith(".secure-developments.com"))
                and parts.path.rstrip("/").lower().endswith("/gm_wrapped")
            )
        except ValueError:
            return False

    def _configure_gm_wrapped_row(self, landing_url, form_url, headers, row):
        self._gm_wrapped_active = (
            self._gm_wrapped_is_form_url(form_url)
            or self._gm_wrapped_is_chevrolet_landing(landing_url)
        )
        self._gm_wrapped_initial_validation_clicked = False
        self._gm_wrapped_excel_headers = list(headers or [])
        self._gm_wrapped_excel_row = list(row or [])

    def _gm_wrapped_location_field_id(self):
        country = self._gm_wrapped_normalize((self.config or {}).get("pais"))
        path = urlsplit(str(getattr(self, "expected_form_url", "") or "")).path.lower()
        if country == "ecuador" or "/ecuador/" in path:
            return "wf-city"
        if country == "colombia" or "/colombia/" in path:
            return "wf-department"
        return "wf-location"

    @staticmethod
    def _gm_wrapped_has_value(value):
        if value is None:
            return False
        return str(value).strip().lower() not in ("", "-", "n/a", "nan", "none")

    def _gm_wrapped_excel_value(self, form_data, aliases):
        by_id = (form_data or {}).get("__by_id", {})
        for source in (by_id, form_data or {}):
            if not isinstance(source, dict):
                continue
            for alias in aliases:
                for key, value in source.items():
                    if self._gm_wrapped_normalize(key) == self._gm_wrapped_normalize(alias) \
                            and self._gm_wrapped_has_value(value):
                        return value

        wanted = {self._gm_wrapped_normalize(alias) for alias in aliases}
        for header, value in zip(
            getattr(self, "_gm_wrapped_excel_headers", []),
            getattr(self, "_gm_wrapped_excel_row", []),
        ):
            if self._gm_wrapped_normalize(header) in wanted and self._gm_wrapped_has_value(value):
                return value
        return ""

    @staticmethod
    def _gm_wrapped_parse_birth_date(value):
        parsed = None
        if isinstance(value, datetime):
            parsed = value.date()
        elif isinstance(value, date):
            parsed = value
        elif isinstance(value, (int, float)) and not isinstance(value, bool):
            numeric = int(value)
            if float(value) != numeric:
                raise ValueError("la fecha del Excel debe ser una fecha real")
            if 10_000_000 <= numeric <= 99_999_999:
                try:
                    parsed = datetime.strptime(str(numeric), "%Y%m%d").date()
                except ValueError:
                    raise ValueError("la fecha del Excel no es válida")
            else:
                try:
                    converted = from_excel(numeric)
                except (TypeError, ValueError, OverflowError):
                    raise ValueError("la fecha del Excel no es válida")
                if isinstance(converted, datetime):
                    parsed = converted.date()
                elif isinstance(converted, date):
                    parsed = converted
                else:
                    raise ValueError("la fecha del Excel no es válida")
        else:
            text = str(value or "").strip()
            if not text:
                raise ValueError("la fecha está vacía")
            if re.fullmatch(r"\d{8}", text):
                try:
                    parsed = datetime.strptime(text, "%d%m%Y").date()
                except ValueError:
                    raise ValueError("use una fecha real en formato día/mes/año")
            else:
                for pattern in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%Y/%m/%d"):
                    try:
                        parsed = datetime.strptime(text, pattern).date()
                        break
                    except ValueError:
                        continue
            if parsed is None:
                try:
                    parsed = datetime.fromisoformat(text).date()
                except ValueError:
                    raise ValueError("use una fecha real en formato día/mes/año")

        if parsed.year < 1920 or parsed > date.today():
            raise ValueError("la fecha debe estar entre 1920 y hoy")
        return parsed.strftime("%d/%m/%Y")

    def _gm_wrapped_birth_date(self, form_data):
        value = self._gm_wrapped_excel_value(
            form_data,
            ("wf-birth-date", "birthDate", "birth_date", "date_of_birth",
             "fecha de nacimiento", "fecha nacimiento", "birthday", "dob"),
        )
        if self._gm_wrapped_has_value(value):
            return self._gm_wrapped_parse_birth_date(value)

        configured = self._cargar_ids_dinamicos() or {}
        candidates = []
        found_configured = False
        invalid_count = 0
        for field_id in ("wf-birth-date", "birthDate", "birth_date"):
            raw_values = configured.get(field_id, [])
            if raw_values:
                found_configured = True
            for raw_value in raw_values:
                try:
                    parsed = self._gm_wrapped_parse_birth_date(raw_value)
                except ValueError:
                    invalid_count += 1
                    continue
                if parsed not in candidates:
                    candidates.append(parsed)

        if candidates:
            if invalid_count:
                print(f"GM Wrapped ignoró {invalid_count} fecha(s) dinámica(s) inválida(s).")
            return random.choice(candidates)
        if found_configured:
            raise ValueError("Los valores configurados para wf-birth-date no contienen fechas válidas.")
        return random.choice(self._GM_WRAPPED_DEFAULT_BIRTH_DATES)

    def _gm_wrapped_values(self, form_data):
        first_name = self._gm_wrapped_excel_value(
            form_data, ("firstname", "first_name", "first name", "nombre")
        )
        last_name = self._gm_wrapped_excel_value(
            form_data, ("lastname", "last_name", "last name", "surname", "apellido")
        )
        full_name = self._gm_wrapped_excel_value(
            form_data, ("full_name", "full name", "nombre completo", "nombre y apellido")
        )
        name = " ".join(str(part).strip() for part in (first_name, last_name) if self._gm_wrapped_has_value(part))
        if not name and self._gm_wrapped_has_value(full_name):
            name = str(full_name).strip()
        email = self._gm_wrapped_excel_value(
            form_data, ("email", "e-mail", "correo", "correo electronico")
        )
        if not name:
            raise ValueError("GM Wrapped requiere nombre y/o apellido en el Excel.")
        if not self._gm_wrapped_has_value(email):
            raise ValueError("GM Wrapped requiere un email en el Excel.")
        return {
            "name": name,
            "birth_date": self._gm_wrapped_birth_date(form_data),
            "email": str(email).strip(),
        }

    def _gm_wrapped_click_calculate(self):
        button = WebDriverWait(self.driver, 10).until(
            EC.element_to_be_clickable(
                (By.CSS_SELECTOR, "#gm-wrapped-form-root button[type='submit']")
            )
        )
        try:
            button.click()
        except Exception:
            self.driver.execute_script("arguments[0].click();", button)
        self._gm_wrapped_initial_validation_clicked = True

    def _gm_wrapped_fill_input(self, field_id, value):
        element = WebDriverWait(self.driver, 15).until(
            EC.visibility_of_element_located((By.ID, field_id))
        )
        if not element.is_enabled():
            raise RuntimeError(f"El campo {field_id} está deshabilitado.")
        element.clear()
        element.send_keys(value)
        actual = element.get_attribute("value") or ""
        if actual != value:
            raise RuntimeError(f"No se pudo verificar el valor ingresado en {field_id}.")

    def _gm_wrapped_choose_location(self):
        try:
            select = WebDriverWait(self.driver, 15).until(
                self._gm_wrapped_location_trigger_ready
            )
        except TimeoutException as exc:
            raise RuntimeError(
                "No se encontró un desplegable de ubicación visible y habilitado en GM Wrapped."
            ) from exc
        field_id = select.get_attribute("id") or self._gm_wrapped_location_field_id()
        try:
            select.click()
        except Exception:
            self.driver.execute_script("arguments[0].click();", select)

        try:
            options = WebDriverWait(self.driver, 15).until(
                self._gm_wrapped_visible_location_options
            )
        except TimeoutException as exc:
            raise RuntimeError(
                "El desplegable GM Wrapped no mostró opciones de ciudad; "
                "verifica que la configuración del formulario haya cargado."
            ) from exc

        option = random.choice(options)
        label = (option.text or "").strip()
        if not label:
            raise RuntimeError("El desplegable GM Wrapped mostró una opción sin texto.")
        option.click()

        try:
            WebDriverWait(self.driver, 5).until(
                lambda driver: self._gm_wrapped_normalize(
                    self._gm_wrapped_selected_location(driver, field_id)
                ) == self._gm_wrapped_normalize(label)
            )
        except TimeoutException as exc:
            raise RuntimeError(
                f"No se pudo verificar la ubicación seleccionada: {label}."
            ) from exc
        return field_id, label

    @staticmethod
    def _gm_wrapped_location_trigger_ready(driver):
        for field_id in ("wf-city", "wf-department"):
            matches = driver.find_elements(By.ID, field_id)
            for trigger in matches:
                if trigger.is_displayed() and trigger.is_enabled():
                    return trigger
        for trigger in driver.find_elements(
            By.CSS_SELECTOR, "#gm-wrapped-form-root .wrapped-dropdown__trigger"
        ):
            if trigger.is_displayed() and trigger.is_enabled():
                return trigger
        return False

    @classmethod
    def _gm_wrapped_visible_location_options(cls, driver):
        options = []
        for option in driver.find_elements(
            By.CSS_SELECTOR, "#gm-wrapped-form-root [role='listbox'] [role='option']"
        ):
            text = cls._gm_wrapped_normalize(option.text)
            if option.is_displayed() and text and text not in (
                "lugar donde vives", "ciudad", "departamento", "provincia",
            ):
                options.append(option)
        return options or False

    @staticmethod
    def _gm_wrapped_selected_location(driver, field_id):
        matches = driver.find_elements(By.ID, field_id)
        if not matches:
            matches = driver.find_elements(
                By.CSS_SELECTOR, "#gm-wrapped-form-root .wrapped-dropdown__trigger"
            )
        return (matches[0].text or "").strip() if matches else ""

    def _gm_wrapped_mark_consent(self):
        consent = WebDriverWait(self.driver, 15).until(
            EC.element_to_be_clickable((By.ID, "wf-consent"))
        )
        if not consent.is_selected():
            consent.click()
        if not consent.is_selected():
            raise RuntimeError("No se pudo marcar el consentimiento de datos.")

    def _fill_gm_wrapped_dom(self, form_data):
        values = self._gm_wrapped_values(form_data)
        self._current_form_data = form_data
        if not getattr(self, "_gm_wrapped_initial_validation_clicked", False):
            self._gm_wrapped_click_calculate()

        self._gm_wrapped_fill_input("wf-name", values["name"])
        self._record_field_value("wf-name", values["name"])
        self._gm_wrapped_fill_input("wf-birth-date", values["birth_date"])
        self._record_field_value("wf-birth-date", values["birth_date"])
        location_field_id, location = self._gm_wrapped_choose_location()
        self._record_field_value(location_field_id, location)
        self._gm_wrapped_fill_input("wf-email", values["email"])
        self._record_field_value("wf-email", values["email"])
        self._gm_wrapped_mark_consent()
        self._record_field_value("wf-consent", "true")
        self._revalidar_campos_llenos()

        self.reposition_to_form(self.expected_form_url)
        screenshot_number = int(getattr(self, "ss_counter", 1) or 1)
        filename = self.screenshot_manager.fname("form", "completado", screenshot_number)
        self.screenshot_manager.take_form_screenshot(
            screenshot_number, "completado", full_page=True
        )
        return filename

    def _gm_wrapped_success_visible(self):
        try:
            stories = self.driver.find_element(By.ID, "gm-wrapped-stories-root")
            return stories.is_displayed() and bool((stories.text or "").strip())
        except Exception:
            return False
