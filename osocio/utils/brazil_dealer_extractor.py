"""Extract complete dealer catalogs from the supported Brazilian GM forms."""

from __future__ import annotations

import json
import re
import urllib.error
import urllib.parse
import urllib.request
from http.cookiejar import CookieJar
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo


GM_FORMS_BASE_URL = "https://secure-developments.com/commonwealth/brasil/gm_forms"
GM_FRONT_BASE_URL = "https://secure-developments.com/commonwealth/brasil/gm_front/form"
LOOKUP_LATITUDE = "-23.5507277"
LOOKUP_LONGITUDE = "-46.6344844"

FORM_DEFINITIONS = {
    "spark-euv-2026": {
        "label": "Spark EUV",
        "legacy_page": "spark-euv-2026?model=spark%20euv",
        "front_page": "spark-euv-2026?model=spark%20euv",
    },
    "sos-electricos-movs": {
        "label": "Blazer EV",
        "legacy_page": "sos-electricos-movs?model=blazer%20ev",
        "front_page": "sos-electricos-movs?model=blazer%20ev",
    },
    "raq-eletricos": {
        "label": "RAQ Elétricos",
        "legacy_page": "raq-eletricos",
        "front_page": "raq-eletricos",
    },
}

HEADERS = ("ID región", "Región", "ID ciudad", "Ciudad", "ID dealer", "Dealer")
REQUIRED_FIELDS = ("region_id", "region", "cities_id", "city", "id", "name", "bac")


def _text(value: Any) -> str:
    if value is None or not str(value).strip():
        return ""
    return str(value).strip()


def _join_key(value: Any) -> str:
    import unicodedata

    text = unicodedata.normalize("NFD", _text(value))
    text = "".join(char for char in text if unicodedata.category(char) != "Mn")
    return " ".join(text.upper().split())


def parse_brazil_form_url(url: str) -> dict[str, str]:
    """Validate a supported Brazil form URL and identify its catalog source."""
    parsed = urllib.parse.urlparse((url or "").strip())
    if parsed.scheme != "https" or parsed.hostname != "secure-developments.com":
        raise ValueError("Solo se admiten URLs HTTPS de secure-developments.com.")

    parts = [part for part in parsed.path.split("/") if part]
    if len(parts) < 4 or parts[:2] != ["commonwealth", "brasil"]:
        raise ValueError("La URL no pertenece a un formulario de Brasil compatible.")
    if parts[2] == "gm_forms" and len(parts) == 4:
        source = "gm_forms"
        slug = parts[3]
    elif parts[2] == "gm_front" and len(parts) == 5 and parts[3] == "form":
        source = "gm_front"
        slug = parts[4]
    else:
        raise ValueError("La URL no usa una ruta gm_forms o gm_front reconocida.")

    definition = FORM_DEFINITIONS.get(slug)
    if not definition:
        raise ValueError(f"El formulario brasileño '{slug}' todavía no está soportado.")
    return {
        "source": source,
        "slug": slug,
        "label": definition["label"],
        "sheet_name": catalog_sheet_name(source, slug),
        "url": urllib.parse.urlunparse(parsed),
    }


def catalog_sheet_name(source: str, slug: str) -> str:
    definition = FORM_DEFINITIONS.get(slug)
    if not definition or source not in ("gm_forms", "gm_front"):
        raise ValueError(f"Formulario no compatible: {source}/{slug}")
    version = "GM Forms" if source == "gm_forms" else "GM Front"
    return f"{definition['label']} - {version}"


def find_catalog_sheet_for_url(url: str, sheet_names: list[str]) -> str | None:
    """Find the generated catalog sheet corresponding to a supported form URL."""
    info = parse_brazil_form_url(url)
    by_lower = {name.casefold(): name for name in sheet_names}
    expected = info["sheet_name"]
    if expected.casefold() in by_lower:
        return by_lower[expected.casefold()]
    # Earlier exports used one unsuffixed sheet per form.
    legacy_name = info["label"]
    if legacy_name.casefold() in by_lower:
        return by_lower[legacy_name.casefold()]
    return None


def default_form_urls(source: str) -> list[str]:
    if source not in ("gm_forms", "gm_front", "both"):
        raise ValueError(f"Origen no compatible: {source}")
    urls = []
    sources = ("gm_forms", "gm_front") if source == "both" else (source,)
    for form_source in sources:
        base = GM_FORMS_BASE_URL if form_source == "gm_forms" else GM_FRONT_BASE_URL
        page_key = "legacy_page" if form_source == "gm_forms" else "front_page"
        for slug, definition in FORM_DEFINITIONS.items():
            urls.append(f"{base}/{definition[page_key]}")
    return urls


class FormClient:
    """HTTP client for the public AJAX catalog used by legacy gm_forms pages."""

    def __init__(self, referer: str) -> None:
        self.referer = referer
        self.opener = urllib.request.build_opener(
            urllib.request.HTTPCookieProcessor(CookieJar())
        )

    def _open(self, request: urllib.request.Request) -> bytes:
        try:
            with self.opener.open(request, timeout=30) as response:
                return response.read()
        except (urllib.error.HTTPError, urllib.error.URLError, TimeoutError) as exc:
            raise RuntimeError(
                f"No se pudo consultar {request.full_url}: {exc}"
            ) from exc

    def load_form(self) -> None:
        request = urllib.request.Request(
            self.referer,
            headers={"User-Agent": "Mozilla/5.0 (compatible; DealerCatalogExport/1.0)"},
        )
        self._open(request)

    def get_dealers(self, form_slug: str) -> list[dict[str, Any]]:
        query = urllib.parse.urlencode(
            {
                "lat": LOOKUP_LATITUDE,
                "lng": LOOKUP_LONGITUDE,
                "form": form_slug,
            }
        )
        request = urllib.request.Request(
            f"{GM_FORMS_BASE_URL}/front/getDealersByGeolocation?{query}",
            headers={
                "Accept": "application/json",
                "Referer": self.referer,
                "User-Agent": "Mozilla/5.0 (compatible; DealerCatalogExport/1.0)",
                "X-Requested-With": "XMLHttpRequest",
            },
        )
        raw = self._open(request)
        try:
            payload = json.loads(raw.decode("utf-8"))
        except (UnicodeDecodeError, json.JSONDecodeError) as exc:
            raise RuntimeError(
                f"Respuesta inesperada del formulario: {request.full_url}"
            ) from exc

        if not isinstance(payload, dict) or not payload.get("action"):
            raise RuntimeError(f"El formulario rechazó la consulta: {request.full_url}")
        dealers = payload.get("data")
        if not isinstance(dealers, list):
            raise RuntimeError(f"El formulario {form_slug} no devolvió una lista.")
        return dealers


def required_text(dealer: dict[str, Any], key: str) -> str:
    value = dealer.get(key)
    if value is None or not str(value).strip():
        raise RuntimeError(
            f"Dealer con dato vacío en '{key}': {dealer.get('id', '<sin id>')}"
        )
    return str(value).strip()


def validated_rows(
    dealers: list[dict[str, Any]], form_name: str
) -> tuple[list[tuple[str, ...]], int]:
    by_bac: dict[str, tuple[str, ...]] = {}
    ids_by_bac: dict[str, str] = {}
    bac_by_id: dict[str, str] = {}
    city_regions: dict[str, tuple[str, str]] = {}
    duplicates_removed = 0

    for dealer in dealers:
        for field in REQUIRED_FIELDS:
            required_text(dealer, field)

        region_id = required_text(dealer, "region_id")
        region = required_text(dealer, "region")
        city_id = required_text(dealer, "cities_id")
        city = required_text(dealer, "city")
        dealer_id = required_text(dealer, "id")
        dealer_name = required_text(dealer, "name")
        bac = required_text(dealer, "bac")

        region_for_city = city_regions.get(city_id)
        if region_for_city and region_for_city != (region_id, region):
            raise RuntimeError(
                f"ID de ciudad {city_id} asociado a más de una región en {form_name}."
            )
        city_regions[city_id] = (region_id, region)

        previous_bac = bac_by_id.get(dealer_id)
        if previous_bac and previous_bac != bac:
            raise RuntimeError(
                f"ID de dealer {dealer_id} asociado a BAC distintos en {form_name}."
            )
        bac_by_id[dealer_id] = bac

        previous_id = ids_by_bac.get(bac)
        row = (region_id, region, city_id, city, dealer_id, dealer_name)
        if previous_id:
            previous_row = by_bac[bac]
            if previous_id != dealer_id or previous_row != row:
                raise RuntimeError(
                    f"BAC repetido con datos incompatibles ({bac}) en {form_name}."
                )
            duplicates_removed += 1
            continue

        ids_by_bac[bac] = dealer_id
        by_bac[bac] = row

    rows = sorted(
        by_bac.values(),
        key=lambda row: (
            row[1].casefold(),
            row[3].casefold(),
            row[5].casefold(),
            row[4],
        ),
    )
    if len({row[4] for row in rows}) != len(rows):
        raise RuntimeError(f"Se detectaron IDs de dealer duplicados en {form_name}.")
    if any(not all(value.strip() for value in row) for row in rows):
        raise RuntimeError(f"Hay regiones, ciudades o dealers vacíos en {form_name}.")
    return rows, duplicates_removed


def validated_front_rows(
    regions: list[dict[str, Any]],
    cities: list[dict[str, Any]],
    dealers: list[dict[str, Any]],
    form_name: str,
) -> tuple[list[tuple[str, ...]], dict[str, int]]:
    regions_by_code = {}
    for region in regions:
        code = _join_key(region.get("code"))
        if not code or not _text(region.get("id")) or not _text(region.get("name")):
            raise RuntimeError(f"Región con datos incompletos en {form_name}.")
        if code in regions_by_code:
            raise RuntimeError(f"Código de región duplicado ({code}) en {form_name}.")
        regions_by_code[code] = region

    cities_by_key = {}
    for city in cities:
        region_id = _text(city.get("region_id"))
        city_name = _join_key(city.get("name"))
        if not region_id or not city_name or not _text(city.get("id")):
            raise RuntimeError(f"Ciudad con datos incompletos en {form_name}.")
        key = (region_id, city_name)
        if key in cities_by_key and str(cities_by_key[key]["id"]) != str(city["id"]):
            raise RuntimeError(
                f"Ciudad ambigua ({city.get('name')}) asociada a la región {region_id}."
            )
        cities_by_key[key] = city

    rows_by_bac = {}
    ids_by_bac = {}
    bac_by_id = {}
    for dealer in dealers:
        dealer_id = _text(dealer.get("id"))
        bac = _text(dealer.get("bac"))
        name = _text(dealer.get("name"))
        state = _join_key(dealer.get("state"))
        city_name = _join_key(dealer.get("city"))
        if not all((dealer_id, bac, name, state, city_name)):
            raise RuntimeError(
                f"Dealer con dato vacío en {form_name}: {dealer_id or '<sin id>'}."
            )
        region = regions_by_code.get(state)
        if not region:
            raise RuntimeError(
                f"No se pudo asociar la región '{dealer.get('state')}' "
                f"del dealer {dealer_id} en {form_name}."
            )
        city = cities_by_key.get((str(region["id"]), city_name))
        if not city:
            raise RuntimeError(
                f"No se pudo asociar la ciudad '{dealer.get('city')}' "
                f"del dealer {dealer_id} en {form_name}."
            )

        row = (
            str(region["id"]).strip(),
            str(region["code"]).strip(),
            str(city["id"]).strip(),
            str(city["name"]).strip(),
            dealer_id,
            name,
        )
        previous_id = ids_by_bac.get(bac)
        if previous_id:
            if previous_id != dealer_id or rows_by_bac[bac] != row:
                raise RuntimeError(f"BAC duplicado con datos incompatibles ({bac}) en {form_name}.")
            continue
        previous_bac = bac_by_id.get(dealer_id)
        if previous_bac:
            if previous_bac != bac:
                raise RuntimeError(
                    f"ID de dealer {dealer_id} asociado a BAC distintos en {form_name}."
                )
            continue
        rows_by_bac[bac] = row
        ids_by_bac[bac] = dealer_id
        bac_by_id[dealer_id] = bac

    rows = sorted(
        rows_by_bac.values(),
        key=lambda row: (row[1].casefold(), row[3].casefold(), row[5].casefold(), row[4]),
    )
    if not rows:
        raise RuntimeError(f"El formulario {form_name} no devolvió dealers.")
    if any(not all(value.strip() for value in row) for row in rows):
        raise RuntimeError(f"Hay regiones, ciudades o dealers vacíos en {form_name}.")

    used_regions = {row[0] for row in rows}
    used_cities = {row[2] for row in rows}
    all_region_ids = {str(region["id"]) for region in regions}
    all_city_ids = {str(city["id"]) for city in cities}
    summary = {
        "dealers": len(rows),
        "regions": len(used_regions),
        "cities": len(used_cities),
        "duplicates_removed": len(dealers) - len(rows),
        "empty_regions_excluded": len(all_region_ids - used_regions),
        "empty_cities_excluded": len(all_city_ids - used_cities),
    }
    return rows, summary


_GM_FRONT_EXTRACTION_SCRIPT = r"""
const done = arguments[arguments.length - 1];
const slug = arguments[0];
(async () => {
  const config = window.APP_CONFIG;
  if (!config || !config.apiBaseUrl || !config.apiKey) {
    throw new Error("No está disponible la configuración del catálogo GM Front.");
  }
  const base = config.apiBaseUrl.replace(/\/+$/, "");
  const headers = {Accept: "application/json", "X-API-Key": config.apiKey};
  function unpack(payload) {
    if (payload && typeof payload._p === "string") {
      return JSON.parse(decodeURIComponent(escape(atob(payload._p))));
    }
    return payload;
  }
  async function get(path, search = "") {
    const response = await fetch(`${base}/${path}${search}`, {headers});
    if (!response.ok) throw new Error(`${path}: HTTP ${response.status}`);
    return unpack(await response.json());
  }
  function list(payload, name) {
    const result = Array.isArray(payload) ? payload : payload && payload.data;
    if (!Array.isArray(result)) throw new Error(`${name} no devolvió una lista.`);
    return result;
  }
  const flow = await get(`flow/form/${encodeURIComponent(slug)}`, location.search);
  const flowData = flow && (flow.flow || flow.data && flow.data.flow);
  const nodes = flowData && (flowData.flow_nodes || flowData.flowNodes) || [];
  const fields = nodes.flatMap(node => node.flow_node_fields || node.flowNodeFields || []);
  const related = fields.filter(field => ["region", "city", "dealer"].includes(field.name));
  const dealerField = related.find(field => field.name === "dealer");
  if (!dealerField || dealerField.id_relationship == null) {
    throw new Error("El formulario no declara una relación de dealers.");
  }
  const relationship = String(dealerField.id_relationship);
  if (related.some(field => String(field.id_relationship) !== relationship)) {
    throw new Error("Región, ciudad y dealer no comparten la misma relación.");
  }
  const query = `?id_relationship=${encodeURIComponent(relationship)}`;
  const [regions, cities, dealers] = await Promise.all([
    get("regions", query), get("cities", query), get("dealers", query)
  ]);
  done({
    relationship,
    regions: list(regions, "Regiones").map(item => ({id:item.id, name:item.name, code:item.code})),
    cities: list(cities, "Ciudades").map(item => ({id:item.id, name:item.name, region_id:item.region_id})),
    dealers: list(dealers, "Dealers").map(item => ({
      id:item.id, name:item.name, bac:item.bac, city:item.city, state:item.state
    }))
  });
})().catch(error => done({error: String(error)}));
"""


def _fetch_gm_front_catalog(driver: Any, url: str, info: dict[str, str]) -> dict[str, Any]:
    from selenium.webdriver.support.ui import WebDriverWait

    driver.get(url)
    try:
        WebDriverWait(driver, 30).until(
            lambda current: current.execute_script(
                "return !!(window.APP_CONFIG && window.APP_CONFIG.apiBaseUrl && window.APP_CONFIG.apiKey)"
            )
        )
    except Exception as exc:
        raise RuntimeError(
            f"No se cargó la configuración GM Front para {info['label']}."
        ) from exc

    driver.set_script_timeout(60)
    payload = driver.execute_async_script(_GM_FRONT_EXTRACTION_SCRIPT, info["slug"])
    if not isinstance(payload, dict) or payload.get("error"):
        message = payload.get("error", "Respuesta inválida del catálogo.") if isinstance(payload, dict) else "Respuesta inválida del catálogo."
        raise RuntimeError(f"No se pudo extraer {info['label']} desde GM Front: {message}")

    rows, summary = validated_front_rows(
        payload.get("regions", []),
        payload.get("cities", []),
        payload.get("dealers", []),
        info["label"],
    )
    summary["relationship_id"] = int(payload["relationship"])
    return {
        **info,
        "rows": rows,
        "summary": summary,
    }


def extract_catalog(url: str, driver: Any = None) -> dict[str, Any]:
    info = parse_brazil_form_url(url)
    if info["source"] == "gm_forms":
        client = FormClient(info["url"])
        client.load_form()
        raw_dealers = client.get_dealers(info["slug"])
        rows, duplicates_removed = validated_rows(raw_dealers, info["label"])
        summary = {
            "dealers": len(rows),
            "regions": len({row[0] for row in rows}),
            "cities": len({row[2] for row in rows}),
            "duplicates_removed": duplicates_removed,
        }
        return {**info, "rows": rows, "summary": summary}
    if driver is None:
        raise ValueError("La extracción de GM Front requiere un navegador Selenium.")
    return _fetch_gm_front_catalog(driver, info["url"], info)


def write_catalog_workbook(
    catalogs: list[dict[str, Any]],
    output: Path | str,
    *,
    include_source_in_sheet: bool = True,
) -> dict[str, dict[str, int]]:
    workbook = Workbook()
    workbook.remove(workbook.active)
    workbook.properties.creator = "Osocio Dealer Catalog Export"
    summaries = {}
    table_names = set()

    for catalog in catalogs:
        sheet_name = (
            catalog["sheet_name"]
            if include_source_in_sheet
            else catalog["label"]
        )
        sheet = workbook.create_sheet(sheet_name[:31])
        sheet.append(HEADERS)
        for row in catalog["rows"]:
            sheet.append(row)
        sheet.freeze_panes = "A2"
        sheet.sheet_view.showGridLines = False
        sheet.row_dimensions[1].height = 24
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")

        base_table_name = re.sub(r"[^A-Za-z0-9_]", "", f"Dealers_{catalog['slug']}_{catalog['source']}")
        table_name = base_table_name
        suffix = 2
        while table_name.casefold() in table_names:
            table_name = f"{base_table_name}_{suffix}"
            suffix += 1
        table_names.add(table_name.casefold())
        table = Table(displayName=table_name, ref=f"A1:F{sheet.max_row}")
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        sheet.add_table(table)
        for column, width in enumerate((12, 14, 12, 30, 12, 42), start=1):
            sheet.column_dimensions[chr(64 + column)].width = width
        summaries[sheet_name] = catalog["summary"]

    if not catalogs:
        raise ValueError("No hay catálogos para escribir.")
    output = Path(output)
    output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output)
    return summaries


def extract_brazil_catalogs(
    form_urls: list[str],
    output: Path | str,
    *,
    browser_type: str = "chrome",
    include_source_in_sheet: bool = True,
    log_cb=None,
) -> dict[str, dict[str, int]]:
    """Extract unique supported form URLs and write a workbook with one sheet per form."""
    log = log_cb or (lambda _message: None)
    infos = [parse_brazil_form_url(url) for url in form_urls]
    unique_urls = {}
    for url, info in zip(form_urls, infos):
        key = (info["source"], info["slug"])
        unique_urls.setdefault(key, info["url"])
    if not unique_urls:
        raise ValueError("No se encontraron URLs de formularios para extraer.")

    front_urls = [url for (source, _slug), url in unique_urls.items() if source == "gm_front"]
    driver = None
    catalogs = []
    try:
        if front_urls:
            from osocio.core.browser_manager import BrowserManager

            driver = BrowserManager.create_browser(
                browser_type=browser_type,
                viewport="fullscreen",
                headless=False,
                background=True,
            )
        for url in unique_urls.values():
            info = parse_brazil_form_url(url)
            log(f"Extrayendo {info['label']} ({'GM Front' if info['source'] == 'gm_front' else 'GM Forms'})...")
            catalogs.append(extract_catalog(url, driver=driver))
    finally:
        if driver is not None:
            driver.quit()

    summaries = write_catalog_workbook(
        catalogs,
        output,
        include_source_in_sheet=include_source_in_sheet,
    )
    return summaries
