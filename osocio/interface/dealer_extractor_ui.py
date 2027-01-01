"""Pantalla independiente para exportar catálogos de dealers de Brasil."""

import logging
import os
import threading
from datetime import datetime
from tkinter import Label, StringVar, filedialog, messagebox, ttk

from osocio.interface.widgets import BotonRedondo as Button, Marco as Frame
from osocio.paths import RESULTS_DEALERS_DIR
from osocio.utils.brazil_dealer_extractor import (
    default_form_urls,
    extract_brazil_catalogs,
)

LOGGER = logging.getLogger(__name__)

_SOURCES = {
    "GM Forms": "gm_forms",
    "GM Front": "gm_front",
    "GM Forms + GM Front": "both",
}


def build_dealer_extractor_tab(parent, colors):
    """Construye la sección para extraer y guardar catálogos de dealers brasileños."""
    app_bg = colors["APP_BG_COLOR"]
    card_bg = colors["CARD_BG_COLOR"]
    text_primary = colors["TEXT_PRIMARY"]
    text_secondary = colors["TEXT_SECONDARY"]
    button_active = colors["BUTTON_ACTIVE"]
    button_hover = colors["BUTTON_HOVER"]
    button_inactive = colors["BUTTON_INACTIVE"]
    root = parent.winfo_toplevel()

    card = Frame(
        parent,
        bg=card_bg,
        bd=0,
        highlightthickness=1,
        highlightbackground=colors["BORDER_COLOR"],
    )
    card.pack(fill="x", pady=(0, 10), ipady=5)

    Label(
        card,
        text="EXTRAER CATÁLOGOS DE DEALERS · BRASIL",
        font=("Segoe UI", 10, "bold"),
        bg=card_bg,
        fg=text_secondary,
    ).pack(anchor="w", padx=16, pady=(14, 4))
    Label(
        card,
        text=(
            "Generá un Excel con regiones, ciudades y dealers de los formularios "
            "brasileños. Esta herramienta es independiente de Comparar Dealers."
        ),
        font=("Segoe UI", 9),
        bg=card_bg,
        fg=text_primary,
        wraplength=850,
        justify="left",
    ).pack(anchor="w", padx=16, pady=(0, 14))

    options = Frame(card, bg=card_bg)
    options.pack(fill="x", padx=16, pady=(0, 10))

    source_var = StringVar(value="GM Forms + GM Front")
    Label(
        options,
        text="Origen",
        font=("Segoe UI", 9, "bold"),
        bg=card_bg,
        fg=text_primary,
    ).pack(side="left", padx=(0, 8))
    source_combo = ttk.Combobox(
        options,
        textvariable=source_var,
        values=list(_SOURCES),
        state="readonly",
        width=22,
    )
    source_combo.pack(side="left")

    browser_var = StringVar(value="chrome")
    Label(
        options,
        text="Navegador para GM Front",
        font=("Segoe UI", 9, "bold"),
        bg=card_bg,
        fg=text_primary,
    ).pack(side="left", padx=(22, 8))
    browser_combo = ttk.Combobox(
        options,
        textvariable=browser_var,
        values=("chrome", "firefox", "edge"),
        state="readonly",
        width=12,
    )
    browser_combo.pack(side="left")

    status_var = StringVar(value="Listo para extraer los tres formularios disponibles.")
    Label(
        card,
        textvariable=status_var,
        font=("Segoe UI", 9),
        bg=card_bg,
        fg=text_secondary,
        wraplength=850,
        justify="left",
    ).pack(anchor="w", padx=16, pady=(4, 6))

    output_var = StringVar(value="")
    Label(
        card,
        textvariable=output_var,
        font=("Segoe UI", 8),
        bg=card_bg,
        fg=text_primary,
        wraplength=850,
        justify="left",
    ).pack(anchor="w", padx=16, pady=(0, 10))

    button_row = Frame(card, bg=card_bg)
    button_row.pack(fill="x", padx=16, pady=(0, 12))

    def set_running(running):
        state = "disabled" if running else "readonly"
        source_combo.configure(state=state)
        browser_combo.configure(state=state)
        extract_button.configure(
            state="disabled" if running else "normal",
            cursor="arrow" if running else "hand2",
            bg=button_inactive if running else button_active,
        )

    def extraction_failed(error):
        set_running(False)
        status_var.set("No se pudo completar la extracción.")
        messagebox.showerror("Extraer Dealers Brasil", error, parent=root)

    def extraction_succeeded(path, summaries):
        set_running(False)
        output_var.set(f"Excel guardado en: {path}")
        details = [
            f"{sheet}: {summary['dealers']} dealers · "
            f"{summary['regions']} regiones · {summary['cities']} ciudades"
            for sheet, summary in summaries.items()
        ]
        status_var.set("Extracción completada. " + " | ".join(details))
        messagebox.showinfo(
            "Extraer Dealers Brasil",
            f"Catálogo generado con {sum(s['dealers'] for s in summaries.values())} "
            f"dealers en {len(summaries)} pestaña(s):\n\n{path}",
            parent=root,
        )

    def start_extraction():
        source = _SOURCES[source_var.get()]
        form_urls = default_form_urls(source)
        output_dir = os.path.join(RESULTS_DEALERS_DIR, "brazil_dealer_catalogs")
        os.makedirs(output_dir, exist_ok=True)
        suggested_name = "dealers_brasil_extraidos_{}.xlsx".format(
            datetime.now().strftime("%Y%m%d_%H%M%S")
        )
        output_path = filedialog.asksaveasfilename(
            parent=root,
            title="Guardar catálogo de dealers",
            initialdir=output_dir,
            initialfile=suggested_name,
            defaultextension=".xlsx",
            filetypes=(("Excel", "*.xlsx"),),
        )
        if not output_path:
            return

        selected_browser = browser_var.get()
        set_running(True)
        status_var.set("Extrayendo catálogos; puede tardar un momento...")
        output_var.set("")

        def update_status(message):
            root.after(0, lambda text=message: status_var.set(text))

        def work():
            try:
                summaries = extract_brazil_catalogs(
                    form_urls,
                    output_path,
                    browser_type=selected_browser,
                    include_source_in_sheet=True,
                    log_cb=update_status,
                )
            except Exception as exc:
                LOGGER.exception("Error extrayendo catálogos de dealers de Brasil")
                root.after(0, lambda error=str(exc): extraction_failed(error))
                return
            root.after(
                0,
                lambda result=summaries: extraction_succeeded(output_path, result),
            )

        threading.Thread(target=work, daemon=True).start()

    extract_button = Button(
        button_row,
        text="  EXTRAER DEALERS",
        font=("Segoe UI", 9, "bold"),
        bg=button_active,
        fg=text_primary,
        activebackground=button_hover,
        activeforeground=text_primary,
        relief="flat",
        bd=0,
        padx=18,
        pady=8,
        cursor="hand2",
        command=start_extraction,
    )
    extract_button.pack(side="left")

    Label(
        button_row,
        text="GM Front abre el navegador seleccionado para consultar el catálogo.",
        font=("Segoe UI", 8, "italic"),
        bg=card_bg,
        fg=text_secondary,
    ).pack(side="left", padx=12)

    return card
