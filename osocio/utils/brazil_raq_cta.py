import time
from urllib.parse import urlsplit

from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait


def click_brazil_raq_cta(driver, country_name, urls, log_cb=None, timeout=8):
    """Open the combustion-vehicle RAQ form CTA on Brazil's generic RAQ page."""
    country = str(country_name or "").strip().lower()
    if country not in ("brasil", "brazil", "br"):
        return False

    urls = tuple(str(url or "").strip() for url in urls)
    blob = " ".join(url.lower() for url in urls)
    if "raq" not in blob or "eletrico" in blob:
        return False

    is_gm_front_raq = False
    for url in urls:
        try:
            path = urlsplit(url).path.lower().rstrip("/")
        except ValueError:
            continue
        if path.endswith("/gm_front/form/raq"):
            is_gm_front_raq = True
            break

    if not (
        is_gm_front_raq
        or "solicitar-contato" in blob
        or "gm_forms/raq" in blob
        or "raq-revamp" in blob
    ):
        return False

    def log(message, level="info"):
        if log_cb:
            log_cb(message, level)
        else:
            print(message)

    try:
        if is_gm_front_raq:
            def _combustion_cta(d):
                for element in d.find_elements(By.CSS_SELECTOR, "a.contact-option__link[href='#']"):
                    if (
                        element.is_displayed()
                        and element.is_enabled()
                        and "solicitar contato" in (element.text or "").strip().lower()
                    ):
                        return element
                return False

            button = WebDriverWait(driver, timeout).until(_combustion_cta)
        else:
            button = WebDriverWait(driver, timeout).until(
                EC.element_to_be_clickable((By.ID, "contact-by-form"))
            )

        try:
            button.click()
        except Exception:
            driver.execute_script("arguments[0].click();", button)
        log("Click en CTA Solicitar Contato (RAQ Brasil)")
        time.sleep(1.5)
        return True
    except Exception as error:
        log(f"No se pudo abrir el formulario desde el CTA RAQ Brasil: {error}", "warn")
        return False
