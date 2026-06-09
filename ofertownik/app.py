from __future__ import annotations

from dataclasses import asdict, fields
import json
import os
import re
import sys
import tkinter as tk
import webbrowser
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any

if __package__ in {None, ""}:
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from ofertownik.calculator import calculate_item, calculate_totals, special_steel_grade_for_item
from ofertownik.defaults import (
    EXECUTION_CLASS_NDT,
    apply_execution_class_defaults,
    complexity_options,
    contract_size_options,
    corrosion_options,
    corrosion_price,
    display_complexity_for_settings,
    rates_for_complexity,
    transport_options,
    weight_category_options,
)
from ofertownik.exports import export_docx, export_pdf, money, number
from ofertownik.importers import import_file, parse_number
from ofertownik.models import OfferItem, OfferMeta, PricingSettings, offer_from_dict, offer_to_dict


APP_TITLE = "Ofertownik konstrukcji stalowych"
APP_ROOT = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parents[1]
RESOURCE_ROOT = Path(getattr(sys, "_MEIPASS", APP_ROOT))
LAST_SETTINGS_PATH = APP_ROOT / "data" / "last_settings.json"
BUYCOFFEE_URL = "https://buycoffee.to/wojciechu1983"
STEELTIME_URL = "https://steeltime.pl"


def resource_path(*parts: str) -> Path:
    relative_path = Path(*parts)
    for base_path in (APP_ROOT, RESOURCE_ROOT):
        candidate = base_path / relative_path
        if candidate.exists():
            return candidate
    return APP_ROOT / relative_path


def pricing_settings_from_dict(payload: dict[str, Any]) -> PricingSettings:
    allowed = {field.name for field in fields(PricingSettings)}
    filtered = {key: value for key, value in payload.items() if key in allowed}
    return PricingSettings(**filtered)


class OfferApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1360x820")
        self.minsize(1100, 680)

        self.meta = OfferMeta()
        self.settings = PricingSettings()
        self._load_last_settings()
        self.items: list[OfferItem] = []
        self.meta_vars: dict[str, tk.StringVar] = {}
        self.setting_vars: dict[str, tk.StringVar] = {}
        self.setting_bool_vars: dict[str, tk.BooleanVar] = {}
        self.summary_vars: dict[str, tk.StringVar] = {}
        self.scope_text: tk.Text | None = None
        self.notes_text: tk.Text | None = None
        self.tree: ttk.Treeview | None = None
        self.corrosion_tree: ttk.Treeview | None = None
        self.ndt_tree: ttk.Treeview | None = None
        self.transport_rates_tree: ttk.Treeview | None = None
        self.transport_items_tree: ttk.Treeview | None = None
        self.complexity_tree: ttk.Treeview | None = None
        self.weight_category_tree: ttk.Treeview | None = None
        self.contract_size_tree: ttk.Treeview | None = None
        self.default_corrosion_combo: ttk.Combobox | None = None
        self.bulk_complexity_combo: ttk.Combobox | None = None
        self.bulk_complexity_var = tk.StringVar(value="Standard")
        self.buycoffee_button_image: tk.PhotoImage | None = None
        self.buycoffee_qr_source_image: tk.PhotoImage | None = None
        self.buycoffee_qr_image: tk.PhotoImage | None = None
        self.status_var = tk.StringVar(value="Gotowe.")

        self._configure_style()
        self._build_ui()
        self._load_vars_from_state()
        self.refresh_all()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _configure_style(self) -> None:
        style = ttk.Style(self)
        if "clam" in style.theme_names():
            style.theme_use("clam")
        style.configure("TFrame", background="#F5F2EA")
        style.configure("TLabel", background="#F5F2EA", foreground="#263238")
        style.configure("TLabelframe", background="#F5F2EA", foreground="#263238")
        style.configure("TLabelframe.Label", background="#F5F2EA", foreground="#1F3A5F", font=("Segoe UI", 10, "bold"))
        style.configure("TNotebook", background="#F5F2EA", borderwidth=0)
        style.configure("TNotebook.Tab", padding=(16, 8), font=("Segoe UI", 10))
        style.configure("Accent.TButton", background="#1F3A5F", foreground="#FFFFFF", font=("Segoe UI", 10, "bold"))
        style.map("Accent.TButton", background=[("active", "#2C5282")])
        style.configure("Treeview", rowheight=26, font=("Segoe UI", 9), fieldbackground="#FFFFFF", background="#FFFFFF")
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"), background="#DFE5EC")

    def _load_last_settings(self) -> None:
        if not LAST_SETTINGS_PATH.exists():
            return
        try:
            payload = json.loads(LAST_SETTINGS_PATH.read_text(encoding="utf-8"))
            settings_payload = payload.get("settings", payload)
            if isinstance(settings_payload, dict):
                self.settings = pricing_settings_from_dict(settings_payload)
        except Exception:
            self.settings = PricingSettings()

    def _save_last_settings(self) -> None:
        try:
            LAST_SETTINGS_PATH.parent.mkdir(parents=True, exist_ok=True)
            payload = {"version": 1, "settings": asdict(self.settings)}
            LAST_SETTINGS_PATH.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception:
            # Zapamietywanie ustawien nie powinno blokowac pracy nad oferta.
            pass

    def _on_close(self) -> None:
        self._read_state_from_vars()
        self._save_last_settings()
        self.destroy()

    def _build_ui(self) -> None:
        root = ttk.Frame(self, padding=12)
        root.pack(fill=tk.BOTH, expand=True)

        toolbar = ttk.Frame(root)
        toolbar.pack(fill=tk.X, pady=(0, 10))
        ttk.Button(toolbar, text="Wczytaj listę strukturalną", style="Accent.TButton", command=self.import_list).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(toolbar, text="Dodaj pozycje", command=self.add_item).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(toolbar, text="Usun zaznaczone", command=self.delete_selected).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(toolbar, text="Przelicz", style="Accent.TButton", command=self.recalculate_offer).pack(side=tk.LEFT, padx=(8, 8))
        ttk.Button(toolbar, text="Zapisz projekt", command=self.save_project).pack(side=tk.LEFT, padx=(16, 8))
        ttk.Button(toolbar, text="Wczytaj projekt", command=self.load_project).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(toolbar, text="Eksportuj DOCX + PDF", style="Accent.TButton", command=self.export_offer).pack(side=tk.RIGHT)

        notebook = ttk.Notebook(root)
        notebook.pack(fill=tk.BOTH, expand=True)

        data_tab_outer = ttk.Frame(notebook)
        data_tab = self._make_scrollable_tab(data_tab_outer, padding=14)
        dictionaries_tab = ttk.Frame(notebook, padding=14)
        items_tab = ttk.Frame(notebook, padding=8)
        summary_tab_outer = ttk.Frame(notebook)
        summary_tab = self._make_scrollable_tab(summary_tab_outer, padding=14)
        coffee_tab_outer = ttk.Frame(notebook)
        coffee_tab = self._make_scrollable_tab(coffee_tab_outer, padding=24)
        notebook.add(data_tab_outer, text="Dane i stawki")
        notebook.add(dictionaries_tab, text="Słowniki")
        notebook.add(items_tab, text="Pozycje wyceny")
        notebook.add(summary_tab_outer, text="Podsumowanie")
        notebook.add(coffee_tab_outer, text="Postaw kawę")

        self._build_data_tab(data_tab)
        self._build_dictionaries_tab(dictionaries_tab)
        self._build_items_tab(items_tab)
        self._build_summary_tab(summary_tab)
        self._build_coffee_tab(coffee_tab)

        status = ttk.Label(root, textvariable=self.status_var, anchor=tk.W)
        status.pack(fill=tk.X, pady=(8, 0))

    def _make_scrollable_tab(self, parent: ttk.Frame, padding: int = 0) -> ttk.Frame:
        canvas = tk.Canvas(parent, highlightthickness=0, background="#F5F2EA")
        scrollbar = ttk.Scrollbar(parent, orient=tk.VERTICAL, command=canvas.yview)
        content = ttk.Frame(canvas, padding=padding)
        window_id = canvas.create_window((0, 0), window=content, anchor=tk.NW)

        def resize_content(_event: tk.Event[Any]) -> None:
            canvas.configure(scrollregion=canvas.bbox("all"))

        def resize_window(event: tk.Event[Any]) -> None:
            canvas.itemconfigure(window_id, width=event.width)

        def on_mousewheel(event: tk.Event[Any]) -> str:
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
            return "break"

        content.bind("<Configure>", resize_content)
        canvas.bind("<Configure>", resize_window)
        canvas.bind("<Enter>", lambda _event: self.bind_all("<MouseWheel>", on_mousewheel))
        canvas.bind("<Leave>", lambda _event: self.unbind_all("<MouseWheel>"))
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        return content

    def _build_data_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        parent.columnconfigure(1, weight=1)

        meta_frame = ttk.LabelFrame(parent, text="Dane oferty", padding=12)
        meta_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 8), pady=(0, 12))
        settings_frame = ttk.LabelFrame(parent, text="Parametry globalne z kalkulatora", padding=12)
        settings_frame.grid(row=0, column=1, sticky="nsew", padx=(8, 0), pady=(0, 12))

        meta_specs = [
            ("offer_no", "Nr oferty"),
            ("project_name", "Nazwa projektu"),
            ("client_name", "Klient / inwestor"),
            ("prepared_by", "Osoba przygotowujaca"),
            ("calculation_date", "Data kalkulacji"),
            ("currency", "Waluta"),
        ]
        for row, (field, label) in enumerate(meta_specs):
            ttk.Label(meta_frame, text=label).grid(row=row, column=0, sticky=tk.W, pady=4)
            var = tk.StringVar()
            self.meta_vars[field] = var
            entry = ttk.Entry(meta_frame, textvariable=var)
            entry.grid(row=row, column=1, sticky="ew", pady=4, padx=(10, 0))
            entry.bind("<FocusOut>", lambda _event: self.refresh_all())
        meta_frame.columnconfigure(1, weight=1)

        setting_specs = [
            ("execution_class", "Klasa wykonania"),
            ("material_price", "Cena materialu bazowa [zl/kg]"),
            ("labor_rate", "Stawka produkcyjna [zl/rbg]"),
            ("overhead_percent", "Koszty ogolne [%]"),
            ("risk_percent", "Rezerwa ryzyka [%]"),
            ("margin_percent", "Marza [%]"),
            ("discount_percent", "Rabat [%]"),
            ("vat_percent", "VAT [%]"),
            ("default_corrosion", "Domyslne zabezpieczenie"),
        ]
        for row, (field, label) in enumerate(setting_specs):
            ttk.Label(settings_frame, text=label).grid(row=row, column=0, sticky=tk.W, pady=4)
            var = tk.StringVar()
            self.setting_vars[field] = var
            if field == "default_corrosion":
                entry: ttk.Widget = ttk.Combobox(
                    settings_frame,
                    textvariable=var,
                    values=list(corrosion_options(self.settings)),
                    state="readonly",
                )
                self.default_corrosion_combo = entry
            elif field == "execution_class":
                entry = ttk.Combobox(settings_frame, textvariable=var, values=list(EXECUTION_CLASS_NDT), state="readonly")
            else:
                entry = ttk.Entry(settings_frame, textvariable=var)
            entry.grid(row=row, column=1, sticky="ew", pady=4, padx=(10, 0))
            entry.bind("<FocusOut>", lambda _event: self.refresh_all())
            if isinstance(entry, ttk.Combobox):
                if field == "execution_class":
                    entry.bind("<<ComboboxSelected>>", self._execution_class_selected)
                else:
                    entry.bind("<<ComboboxSelected>>", lambda _event: self.refresh_all())
        settings_frame.columnconfigure(1, weight=1)

        fixed_frame = ttk.LabelFrame(parent, text="Koszty stale oferty", padding=12)
        fixed_frame.grid(row=1, column=0, sticky="nsew", padx=(0, 8), pady=(0, 12))
        fixed_specs = [
            ("fixed_documentation", "Dokumentacja / CE / DTR"),
            ("fixed_workshop_design", "Projekt warsztatowy"),
            ("fixed_assembly", "Montaz"),
            ("fixed_ndt", "Badania NDT / odbiory"),
            ("fixed_packaging", "Opakowanie / zaladunek"),
        ]
        for row, (field, label) in enumerate(fixed_specs):
            ttk.Label(fixed_frame, text=label).grid(row=row, column=0, sticky=tk.W, pady=4)
            var = tk.StringVar()
            self.setting_vars[field] = var
            entry = ttk.Entry(fixed_frame, textvariable=var)
            entry.grid(row=row, column=1, sticky="ew", pady=4, padx=(10, 0))
            entry.bind("<FocusOut>", lambda _event: self.refresh_all())
        fixed_frame.columnconfigure(1, weight=1)

        transport_label_row = len(fixed_specs)
        ttk.Label(fixed_frame, text="Transporty").grid(row=transport_label_row, column=0, sticky=tk.W, pady=(12, 4))
        self.transport_items_tree = ttk.Treeview(
            fixed_frame,
            columns=("type", "quantity", "unit_cost", "cost"),
            show="headings",
            height=5,
        )
        self.transport_items_tree.heading("type", text="Rodzaj")
        self.transport_items_tree.heading("quantity", text="Ilosc")
        self.transport_items_tree.heading("unit_cost", text="Stawka")
        self.transport_items_tree.heading("cost", text="Koszt")
        self.transport_items_tree.column("type", width=180, stretch=True)
        self.transport_items_tree.column("quantity", width=70, stretch=False, anchor=tk.E)
        self.transport_items_tree.column("unit_cost", width=80, stretch=False, anchor=tk.E)
        self.transport_items_tree.column("cost", width=90, stretch=False, anchor=tk.E)
        self.transport_items_tree.grid(row=transport_label_row + 1, column=0, columnspan=2, sticky="ew", pady=(0, 6))
        self.transport_items_tree.bind("<Double-1>", self.edit_transport_item_cell)
        transport_buttons = ttk.Frame(fixed_frame)
        transport_buttons.grid(row=transport_label_row + 2, column=0, columnspan=2, sticky="ew")
        ttk.Button(transport_buttons, text="Dodaj transport", command=self.add_transport_item).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(transport_buttons, text="Usun transport", command=self.delete_transport_item).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(transport_buttons, text="Przelicz", style="Accent.TButton", command=self.recalculate_offer).pack(side=tk.RIGHT)

        text_frame = ttk.LabelFrame(parent, text="Zakres, uwagi i zalozenia do oferty", padding=12)
        text_frame.grid(row=1, column=1, sticky="nsew", padx=(8, 0), pady=(0, 12))
        ttk.Label(text_frame, text="Zakres").pack(anchor=tk.W)
        self.scope_text = tk.Text(text_frame, height=4, wrap=tk.WORD, font=("Segoe UI", 9))
        self.scope_text.pack(fill=tk.BOTH, expand=True, pady=(2, 8))
        ttk.Label(text_frame, text="Uwagi").pack(anchor=tk.W)
        self.notes_text = tk.Text(text_frame, height=4, wrap=tk.WORD, font=("Segoe UI", 9))
        self.notes_text.pack(fill=tk.BOTH, expand=True, pady=(2, 0))

        ndt_frame = ttk.LabelFrame(parent, text="Klasa wykonania i NDT", padding=12)
        ndt_frame.grid(row=2, column=0, sticky="nsew", padx=(0, 8), pady=(0, 12))
        ndt_specs = [
            ("ndt_base_units", "Baza punktow NDT (0 = ilosc elementow)"),
            ("ndt_vt_percent", "VT [%]"),
            ("ndt_pt_percent", "PT penetranty [%]"),
            ("ndt_ut_percent", "UT ultradzwieki [%]"),
            ("ndt_rt_percent", "RT rentgen [%]"),
        ]
        for row, (field, label) in enumerate(ndt_specs):
            ttk.Label(ndt_frame, text=label).grid(row=row, column=0, sticky=tk.W, pady=4, padx=(0, 8))
            var = tk.StringVar()
            self.setting_vars[field] = var
            entry = ttk.Entry(ndt_frame, textvariable=var, width=16)
            entry.grid(row=row, column=1, sticky="ew", pady=4, padx=(0, 16))
            entry.bind("<FocusOut>", lambda _event: self.refresh_all())

        ndt_enabled_specs = [
            ("ndt_vt_enabled", "Uwzględniaj VT"),
            ("ndt_pt_enabled", "Uwzględniaj PT"),
            ("ndt_ut_enabled", "Uwzględniaj UT"),
            ("ndt_rt_enabled", "Uwzględniaj RT"),
        ]
        for row, (field, label) in enumerate(ndt_enabled_specs):
            var = tk.BooleanVar()
            self.setting_bool_vars[field] = var
            ttk.Checkbutton(ndt_frame, text=label, variable=var, command=self.refresh_all).grid(
                row=row,
                column=2,
                sticky=tk.W,
                pady=4,
                padx=(12, 0),
            )
        ndt_frame.columnconfigure(1, weight=1)
        ndt_frame.columnconfigure(3, weight=1)

        technology_frame = ttk.LabelFrame(parent, text="Technologie materialowe", padding=12)
        technology_frame.grid(row=2, column=1, sticky="nsew", padx=(8, 0), pady=(0, 12))
        technology_enabled_var = tk.BooleanVar()
        self.setting_bool_vars["technology_enabled"] = technology_enabled_var
        ttk.Checkbutton(
            technology_frame,
            text="Uwzględniaj koszt technologii materiałowych",
            variable=technology_enabled_var,
            command=self.refresh_all,
        ).grid(row=0, column=0, columnspan=2, sticky=tk.W, pady=(0, 8))
        technology_specs = [
            ("technology_cost_per_grade", "Koszt technologii dla gatunku [zl]"),
            ("technology_manual_cost", "Reczna korekta technologii [zl]"),
        ]
        for row, (field, label) in enumerate(technology_specs):
            ttk.Label(technology_frame, text=label).grid(row=row + 1, column=0, sticky=tk.W, pady=4)
            var = tk.StringVar()
            self.setting_vars[field] = var
            entry = ttk.Entry(technology_frame, textvariable=var)
            entry.grid(row=row + 1, column=1, sticky="ew", pady=4, padx=(10, 0))
            entry.bind("<FocusOut>", lambda _event: self.refresh_all())
        ttk.Label(
            technology_frame,
            text="Automatyka wykrywa materialy spoza typowych S235/S275/S355, np. 16Mo3, P235GH, C45, stal nierdzewna.",
            wraplength=430,
        ).grid(row=3, column=0, columnspan=2, sticky=tk.W, pady=(10, 0))
        technology_frame.columnconfigure(1, weight=1)

    def _build_dictionaries_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        parent.columnconfigure(1, weight=1)
        parent.rowconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)
        parent.rowconfigure(2, weight=1)

        corrosion_frame = ttk.LabelFrame(parent, text="Systemy antykorozji", padding=12)
        corrosion_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        corrosion_frame.rowconfigure(0, weight=1)
        corrosion_frame.columnconfigure(0, weight=1)

        self.corrosion_tree = ttk.Treeview(corrosion_frame, columns=("system", "price"), show="headings", height=12)
        self.corrosion_tree.heading("system", text="System")
        self.corrosion_tree.heading("price", text="Cena [zl/kg]")
        self.corrosion_tree.column("system", width=260, stretch=True)
        self.corrosion_tree.column("price", width=120, stretch=False, anchor=tk.E)
        self.corrosion_tree.grid(row=0, column=0, sticky="nsew")
        self.corrosion_tree.bind("<Double-1>", self.edit_corrosion_dictionary_cell)

        corrosion_buttons = ttk.Frame(corrosion_frame)
        corrosion_buttons.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        ttk.Button(corrosion_buttons, text="Dodaj system", command=self.add_corrosion_system).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(corrosion_buttons, text="Usun system", command=self.delete_corrosion_system).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(corrosion_buttons, text="Przelicz", style="Accent.TButton", command=self.recalculate_offer).pack(side=tk.RIGHT)

        ndt_frame = ttk.LabelFrame(parent, text="Badania NDT", padding=12)
        ndt_frame.grid(row=0, column=1, sticky="nsew", padx=(8, 0))
        ndt_frame.rowconfigure(0, weight=1)
        ndt_frame.columnconfigure(0, weight=1)

        self.ndt_tree = ttk.Treeview(ndt_frame, columns=("test", "percent", "unit_cost"), show="headings", height=8)
        self.ndt_tree.heading("test", text="Badanie")
        self.ndt_tree.heading("percent", text="Zakres [%]")
        self.ndt_tree.heading("unit_cost", text="Cena [zl/punkt]")
        self.ndt_tree.column("test", width=220, stretch=True)
        self.ndt_tree.column("percent", width=110, stretch=False, anchor=tk.E)
        self.ndt_tree.column("unit_cost", width=130, stretch=False, anchor=tk.E)
        self.ndt_tree.grid(row=0, column=0, sticky="nsew")
        self.ndt_tree.bind("<Double-1>", self.edit_ndt_dictionary_cell)

        ttk.Label(
            ndt_frame,
            text="Zmiana klasy EXC w zakladce Dane i stawki podmienia domyslne procenty badan. Tutaj mozesz je skorygowac dla konkretnej oferty.",
            wraplength=470,
        ).grid(row=1, column=0, sticky=tk.W, pady=(10, 0))
        ttk.Button(ndt_frame, text="Przelicz", style="Accent.TButton", command=self.recalculate_offer).grid(row=2, column=0, sticky=tk.E, pady=(10, 0))

        transport_frame = ttk.LabelFrame(parent, text="Transport", padding=12)
        transport_frame.grid(row=1, column=0, sticky="nsew", padx=(0, 8), pady=(12, 0))
        transport_frame.rowconfigure(0, weight=1)
        transport_frame.columnconfigure(0, weight=1)

        self.transport_rates_tree = ttk.Treeview(transport_frame, columns=("type", "rate"), show="headings", height=7)
        self.transport_rates_tree.heading("type", text="Zakres transportu")
        self.transport_rates_tree.heading("rate", text="Stawka bazowa [zl/transport]")
        self.transport_rates_tree.column("type", width=230, stretch=True)
        self.transport_rates_tree.column("rate", width=145, stretch=False, anchor=tk.E)
        self.transport_rates_tree.grid(row=0, column=0, sticky="nsew")
        self.transport_rates_tree.bind("<Double-1>", self.edit_transport_rate_cell)

        transport_buttons = ttk.Frame(transport_frame)
        transport_buttons.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        ttk.Button(transport_buttons, text="Dodaj zakres", command=self.add_transport_rate).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(transport_buttons, text="Usun zakres", command=self.delete_transport_rate).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(transport_buttons, text="Przelicz", style="Accent.TButton", command=self.recalculate_offer).pack(side=tk.RIGHT)

        complexity_frame = ttk.LabelFrame(parent, text="Złożoność", padding=12)
        complexity_frame.grid(row=1, column=1, sticky="nsew", padx=(8, 0), pady=(12, 0))
        complexity_frame.rowconfigure(0, weight=1)
        complexity_frame.columnconfigure(0, weight=1)

        self.complexity_tree = ttk.Treeview(
            complexity_frame,
            columns=("name", "rbg_t", "rbg_piece"),
            show="headings",
            height=7,
        )
        self.complexity_tree.heading("name", text="Poziom")
        self.complexity_tree.heading("rbg_t", text="rbg/t")
        self.complexity_tree.heading("rbg_piece", text="rbg/szt")
        self.complexity_tree.column("name", width=210, stretch=True)
        self.complexity_tree.column("rbg_t", width=90, stretch=False, anchor=tk.E)
        self.complexity_tree.column("rbg_piece", width=90, stretch=False, anchor=tk.E)
        self.complexity_tree.grid(row=0, column=0, sticky="nsew")
        self.complexity_tree.bind("<Double-1>", self.edit_complexity_dictionary_cell)

        complexity_buttons = ttk.Frame(complexity_frame)
        complexity_buttons.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        ttk.Button(complexity_buttons, text="Dodaj poziom", command=self.add_complexity_rate).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(complexity_buttons, text="Usun poziom", command=self.delete_complexity_rate).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(complexity_buttons, text="Przelicz", style="Accent.TButton", command=self.recalculate_offer).pack(side=tk.RIGHT)

        weight_frame = ttk.LabelFrame(parent, text="Klasy wagowe elementów wysyłkowych", padding=12)
        weight_frame.grid(row=2, column=0, sticky="nsew", padx=(0, 8), pady=(12, 0))
        weight_frame.rowconfigure(0, weight=1)
        weight_frame.columnconfigure(0, weight=1)

        self.weight_category_tree = ttk.Treeview(
            weight_frame,
            columns=("name", "min_kg", "max_kg", "multiplier"),
            show="headings",
            height=7,
        )
        self.weight_category_tree.heading("name", text="Klasa")
        self.weight_category_tree.heading("min_kg", text="Min kg")
        self.weight_category_tree.heading("max_kg", text="Max kg")
        self.weight_category_tree.heading("multiplier", text="Mnożnik RBG")
        self.weight_category_tree.column("name", width=230, stretch=True)
        self.weight_category_tree.column("min_kg", width=80, stretch=False, anchor=tk.E)
        self.weight_category_tree.column("max_kg", width=80, stretch=False, anchor=tk.E)
        self.weight_category_tree.column("multiplier", width=100, stretch=False, anchor=tk.E)
        self.weight_category_tree.grid(row=0, column=0, sticky="nsew")
        self.weight_category_tree.bind("<Double-1>", self.edit_weight_category_cell)

        weight_buttons = ttk.Frame(weight_frame)
        weight_buttons.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        ttk.Button(weight_buttons, text="Dodaj klase", command=self.add_weight_category).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(weight_buttons, text="Usun klase", command=self.delete_weight_category).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(weight_buttons, text="Przelicz", style="Accent.TButton", command=self.recalculate_offer).pack(side=tk.RIGHT)

        contract_frame = ttk.LabelFrame(parent, text="Wielkość kontraktu", padding=12)
        contract_frame.grid(row=2, column=1, sticky="nsew", padx=(8, 0), pady=(12, 0))
        contract_frame.rowconfigure(0, weight=1)
        contract_frame.columnconfigure(0, weight=1)

        self.contract_size_tree = ttk.Treeview(
            contract_frame,
            columns=("name", "min_t", "max_t", "multiplier"),
            show="headings",
            height=7,
        )
        self.contract_size_tree.heading("name", text="Zakres")
        self.contract_size_tree.heading("min_t", text="Min t")
        self.contract_size_tree.heading("max_t", text="Max t")
        self.contract_size_tree.heading("multiplier", text="Mnożnik RBG")
        self.contract_size_tree.column("name", width=260, stretch=True)
        self.contract_size_tree.column("min_t", width=90, stretch=False, anchor=tk.E)
        self.contract_size_tree.column("max_t", width=90, stretch=False, anchor=tk.E)
        self.contract_size_tree.column("multiplier", width=120, stretch=False, anchor=tk.E)
        self.contract_size_tree.grid(row=0, column=0, sticky="nsew")
        self.contract_size_tree.bind("<Double-1>", self.edit_contract_size_cell)

        contract_buttons = ttk.Frame(contract_frame)
        contract_buttons.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        ttk.Button(contract_buttons, text="Dodaj zakres", command=self.add_contract_size_category).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(contract_buttons, text="Usun zakres", command=self.delete_contract_size_category).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(contract_buttons, text="Przelicz", style="Accent.TButton", command=self.recalculate_offer).pack(side=tk.RIGHT)

    def _build_items_tab(self, parent: ttk.Frame) -> None:
        parent.rowconfigure(1, weight=1)
        parent.columnconfigure(0, weight=1)

        bulk_frame = ttk.Frame(parent)
        bulk_frame.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 8))
        ttk.Label(bulk_frame, text="Hurtowa zmiana złożoności:").pack(side=tk.LEFT, padx=(0, 8))
        self.bulk_complexity_combo = ttk.Combobox(
            bulk_frame,
            textvariable=self.bulk_complexity_var,
            values=list(complexity_options(self.settings)),
            state="readonly",
            width=24,
        )
        self.bulk_complexity_combo.pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(bulk_frame, text="Ustaw dla wszystkich pozycji", command=self.apply_bulk_complexity).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(bulk_frame, text="Przelicz", style="Accent.TButton", command=self.recalculate_offer).pack(side=tk.LEFT)

        columns = [column[0] for column in self._tree_columns()]
        self.tree = ttk.Treeview(parent, columns=columns, show="headings", selectmode="extended")
        for key, label, width, _field in self._tree_columns():
            self.tree.heading(key, text=label)
            self.tree.column(key, width=width, minwidth=45, stretch=False, anchor=tk.W)
        yscroll = ttk.Scrollbar(parent, orient=tk.VERTICAL, command=self.tree.yview)
        xscroll = ttk.Scrollbar(parent, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
        self.tree.grid(row=1, column=0, sticky="nsew")
        yscroll.grid(row=1, column=1, sticky="ns")
        xscroll.grid(row=2, column=0, sticky="ew")
        self.tree.bind("<Double-1>", self.edit_cell)

        hint = ttk.Label(
            parent,
            text="Podwojne klikniecie w komorke pozwala ja edytowac. Kolumny kosztowe i RBG przeliczaja sie automatycznie.",
        )
        hint.grid(row=3, column=0, sticky=tk.W, pady=(8, 0))

    def _build_summary_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        summary_frame = ttk.LabelFrame(parent, text="Wynik kalkulacji", padding=14)
        summary_frame.grid(row=0, column=0, sticky="n")
        summary_specs = [
            ("execution_class", "Klasa wykonania"),
            ("total_mass_kg", "Masa calkowita konstrukcji"),
            ("total_quantity", "Liczba elementow"),
            ("contract_size_category", "Wielkosc kontraktu"),
            ("contract_labor_multiplier", "Mnoznik kontraktu RBG"),
            ("base_labor_hours_before_contract", "RBG przed mnoznikiem kontraktu"),
            ("total_labor_hours", "Pracochlonnosc calkowita"),
            ("material_cost", "Koszt materialu"),
            ("labor_cost", "Koszt robocizny"),
            ("corrosion_cost", "Koszt zabezpieczenia antykorozyjnego"),
            ("item_extra_cost", "Koszty dodatkowe z pozycji"),
            ("transport_cost", "Koszt transportu"),
            ("fixed_costs", "Koszty stale oferty"),
            ("ndt_base_units", "Baza punktow NDT"),
            ("ndt_vt", "VT - ilosc / koszt"),
            ("ndt_pt", "PT - ilosc / koszt"),
            ("ndt_ut", "UT - ilosc / koszt"),
            ("ndt_rt", "RT - ilosc / koszt"),
            ("ndt_cost", "Koszt badan NDT"),
            ("technology_cost", "Koszt technologii materialowych"),
            ("special_steel_grades", "Nietypowe gatunki"),
            ("technical_cost", "Koszt techniczny razem"),
            ("overhead_cost", "Narzut kosztow ogolnych"),
            ("risk_cost", "Rezerwa ryzyka"),
            ("margin_cost", "Marza"),
            ("discount_value", "Rabat"),
            ("net_price", "CENA OFERTOWA NETTO"),
            ("vat_value", "VAT"),
            ("gross_price", "CENA BRUTTO"),
            ("net_per_kg", "Cena netto za kg"),
            ("net_per_labor_hour", "Cena netto za rbg"),
        ]
        for row, (key, label) in enumerate(summary_specs):
            row_bg = "#FFFFFF" if row % 2 == 0 else "#EEF3F6"
            label_widget = tk.Label(
                summary_frame,
                text=label,
                anchor=tk.W,
                background=row_bg,
                foreground="#263238",
                font=("Segoe UI", 10),
                padx=10,
                pady=5,
            )
            label_widget.grid(row=row, column=0, sticky="ew")
            var = tk.StringVar()
            self.summary_vars[key] = var
            value_widget = tk.Label(
                summary_frame,
                textvariable=var,
                anchor=tk.E,
                background=row_bg,
                foreground="#1F3A5F",
                font=("Segoe UI", 10, "bold"),
                padx=10,
                pady=5,
            )
            value_widget.grid(row=row, column=1, sticky="ew")
        summary_frame.columnconfigure(0, minsize=330)
        summary_frame.columnconfigure(1, minsize=260)

    def _build_coffee_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)

        card = tk.Frame(
            parent,
            background="#FFFFFF",
            padx=34,
            pady=28,
            highlightbackground="#D8E0E6",
            highlightthickness=1,
        )
        card.grid(row=0, column=0, sticky="n", pady=(8, 0))
        card.columnconfigure(0, weight=1)

        tk.Label(
            card,
            text="Postaw kawę",
            background="#FFFFFF",
            foreground="#1F3A5F",
            font=("Segoe UI", 20, "bold"),
        ).grid(row=0, column=0, sticky="ew", pady=(0, 12))

        tk.Label(
            card,
            text="Jeżeli aplikacja ułatwiła Ci prace i chcesz wspomóc rozwój to możesz postawić mi kawkę :)",
            background="#FFFFFF",
            foreground="#263238",
            font=("Segoe UI", 11),
            justify=tk.CENTER,
            wraplength=640,
        ).grid(row=1, column=0, sticky="ew", pady=(0, 18))

        button_path = resource_path("assets", "buycoffee_button_dark.png")
        if button_path.exists():
            try:
                self.buycoffee_button_image = tk.PhotoImage(file=str(button_path))
            except tk.TclError:
                self.buycoffee_button_image = None

        if self.buycoffee_button_image is not None:
            tk.Button(
                card,
                image=self.buycoffee_button_image,
                command=lambda: self._open_external_url(BUYCOFFEE_URL),
                background="#FFFFFF",
                activebackground="#FFFFFF",
                borderwidth=0,
                cursor="hand2",
                relief=tk.FLAT,
            ).grid(row=2, column=0, pady=(0, 22))
        else:
            ttk.Button(
                card,
                text="Postaw kawę na BuyCoffee",
                style="Accent.TButton",
                command=lambda: self._open_external_url(BUYCOFFEE_URL),
            ).grid(row=2, column=0, pady=(0, 22))

        qr_path = resource_path("assets", "QR_buycoffee.png")
        if qr_path.exists():
            try:
                self.buycoffee_qr_source_image = tk.PhotoImage(file=str(qr_path))
                max_dimension = max(self.buycoffee_qr_source_image.width(), self.buycoffee_qr_source_image.height())
                scale = max(1, (max_dimension + 319) // 320)
                self.buycoffee_qr_image = self.buycoffee_qr_source_image.subsample(scale, scale)
                tk.Label(card, image=self.buycoffee_qr_image, background="#FFFFFF").grid(row=3, column=0, pady=(0, 18))
            except tk.TclError:
                self.buycoffee_qr_source_image = None
                self.buycoffee_qr_image = None

        if self.buycoffee_qr_image is None:
            tk.Label(
                card,
                text=BUYCOFFEE_URL,
                background="#FFFFFF",
                foreground="#1F3A5F",
                font=("Segoe UI", 11, "underline"),
                cursor="hand2",
            ).grid(row=3, column=0, pady=(0, 18))

        tk.Frame(card, background="#E3E8ED", height=1).grid(row=4, column=0, sticky="ew", pady=(4, 18))

        tk.Label(
            card,
            text="Zajrzyj również tutaj jeżeli chcesz efektywniej zarządzać swoją produkcją",
            background="#FFFFFF",
            foreground="#263238",
            font=("Segoe UI", 11),
            justify=tk.CENTER,
            wraplength=640,
        ).grid(row=5, column=0, sticky="ew", pady=(0, 10))

        steeltime_link = tk.Label(
            card,
            text="SteelTime.pl",
            background="#FFFFFF",
            foreground="#1F3A5F",
            font=("Segoe UI", 13, "bold underline"),
            cursor="hand2",
        )
        steeltime_link.grid(row=6, column=0, pady=(0, 2))
        steeltime_link.bind("<Button-1>", lambda _event: self._open_external_url(STEELTIME_URL))

    def _open_external_url(self, url: str) -> None:
        try:
            webbrowser.open_new_tab(url)
            self.status_var.set(f"Otwieram: {url}")
        except Exception as exc:
            messagebox.showerror("Nie można otworzyć linku", f"Nie udało się otworzyć adresu:\n{url}\n\n{exc}")

    def _tree_columns(self) -> list[tuple[str, str, int, str | None]]:
        return [
            ("lp", "Lp", 48, None),
            ("group", "Grupa", 130, "group"),
            ("description", "Opis", 220, "description"),
            ("profile_material", "Profil / material", 180, "profile_material"),
            ("quantity", "Ilosc", 80, "quantity"),
            ("length_m", "Dlugosc [m]", 95, "length_m"),
            ("unit_weight_kg", "Masa jedn. [kg]", 110, "unit_weight_kg"),
            ("total_weight_kg", "Masa calk. [kg]", 115, "total_weight_kg"),
            ("weight_category", "Klasa wag.", 180, None),
            ("complexity", "Zlozonosc", 115, "complexity"),
            ("labor_hours_per_tonne", "rbg/t", 75, "labor_hours_per_tonne"),
            ("labor_hours_per_piece", "rbg/szt", 80, "labor_hours_per_piece"),
            ("labor_hours", "RBG", 80, None),
            ("steel_price", "Stal zl/kg", 85, "steel_price"),
            ("material_cost", "Koszt mat.", 105, None),
            ("corrosion", "Zabezp.", 130, "corrosion"),
            ("corrosion_price", "Zabezp. zl/kg", 105, "corrosion_price"),
            ("corrosion_cost", "Koszt zabezp.", 115, None),
            ("technology_required", "Tech.", 70, None),
            ("extra_cost", "Dodatek", 90, "extra_cost"),
            ("notes", "Uwagi", 220, "notes"),
        ]

    def _load_vars_from_state(self) -> None:
        for field, var in self.meta_vars.items():
            var.set(str(getattr(self.meta, field)))
        for field, var in self.setting_vars.items():
            var.set(str(getattr(self.settings, field)))
        for field, var in self.setting_bool_vars.items():
            var.set(bool(getattr(self.settings, field)))
        self.refresh_dictionary_tables()
        self._refresh_corrosion_combobox_values()
        if self.scope_text:
            self.scope_text.delete("1.0", tk.END)
            self.scope_text.insert("1.0", self.meta.scope)
        if self.notes_text:
            self.notes_text.delete("1.0", tk.END)
            self.notes_text.insert("1.0", self.meta.notes)

    def _read_state_from_vars(self) -> None:
        for field, var in self.meta_vars.items():
            setattr(self.meta, field, var.get().strip())
        if self.scope_text:
            self.meta.scope = self.scope_text.get("1.0", tk.END).strip()
        if self.notes_text:
            self.meta.notes = self.notes_text.get("1.0", tk.END).strip()

        text_fields = {"default_corrosion", "execution_class"}
        for field, var in self.setting_vars.items():
            value = var.get().strip()
            if field in text_fields:
                fallback = "Malowanie C3" if field == "default_corrosion" else "EXC2"
                setattr(self.settings, field, value or fallback)
                continue
            parsed = parse_number(value)
            if parsed is not None:
                setattr(self.settings, field, parsed)
        for field, var in self.setting_bool_vars.items():
            setattr(self.settings, field, bool(var.get()))

    def refresh_dictionary_tables(self) -> None:
        if self.corrosion_tree is not None:
            self.corrosion_tree.delete(*self.corrosion_tree.get_children())
            for name, price in corrosion_options(self.settings).items():
                self.corrosion_tree.insert("", tk.END, iid=name, values=(name, number(price)))
        if self.transport_rates_tree is not None:
            self.transport_rates_tree.delete(*self.transport_rates_tree.get_children())
            for name, price in transport_options(self.settings).items():
                self.transport_rates_tree.insert("", tk.END, iid=name, values=(name, number(price)))
        if self.complexity_tree is not None:
            self.complexity_tree.delete(*self.complexity_tree.get_children())
            for name, values in complexity_options(self.settings).items():
                self.complexity_tree.insert(
                    "",
                    tk.END,
                    iid=name,
                    values=(
                        name,
                        number(float(values.get("labor_hours_per_tonne", 0.0))),
                        number(float(values.get("labor_hours_per_piece", 0.0))),
                    ),
                )
        if self.weight_category_tree is not None:
            self.weight_category_tree.delete(*self.weight_category_tree.get_children())
            for index, category in enumerate(weight_category_options(self.settings)):
                max_value = category.get("max_kg")
                self.weight_category_tree.insert(
                    "",
                    tk.END,
                    iid=str(index),
                    values=(
                        str(category.get("name", "")),
                        number(self._float_value(category.get("min_kg", 0.0))),
                        "bez limitu" if max_value in {None, ""} else number(self._float_value(max_value)),
                        number(self._float_value(category.get("labor_multiplier", 1.0))),
                    ),
                )
        if self.contract_size_tree is not None:
            self.contract_size_tree.delete(*self.contract_size_tree.get_children())
            for index, category in enumerate(contract_size_options(self.settings)):
                max_value = category.get("max_t")
                self.contract_size_tree.insert(
                    "",
                    tk.END,
                    iid=str(index),
                    values=(
                        str(category.get("name", "")),
                        number(self._float_value(category.get("min_t", 0.0))),
                        "bez limitu" if max_value in {None, ""} else number(self._float_value(max_value)),
                        number(self._float_value(category.get("labor_multiplier", 1.0))),
                    ),
                )
        if self.ndt_tree is not None:
            self.ndt_tree.delete(*self.ndt_tree.get_children())
            rows = [
                ("VT", "Badania wizualne VT", self.settings.ndt_vt_percent, self.settings.ndt_vt_unit_cost),
                ("PT", "Badania penetracyjne PT", self.settings.ndt_pt_percent, self.settings.ndt_pt_unit_cost),
                ("UT", "Badania ultradzwiekowe UT", self.settings.ndt_ut_percent, self.settings.ndt_ut_unit_cost),
                ("RT", "Badania radiograficzne RT", self.settings.ndt_rt_percent, self.settings.ndt_rt_unit_cost),
            ]
            for key, label, percent, unit_cost in rows:
                self.ndt_tree.insert("", tk.END, iid=key, values=(label, number(percent), number(unit_cost)))
        self.refresh_transport_items_table()
        self._refresh_complexity_combobox_values()

    def refresh_transport_items_table(self) -> None:
        if self.transport_items_tree is None:
            return
        self.transport_items_tree.delete(*self.transport_items_tree.get_children())
        for index, item in enumerate(self.settings.transport_items):
            transport_type = str(item.get("type", ""))
            quantity = self._float_value(item.get("quantity", 0.0))
            unit_cost = self._float_value(item.get("unit_cost", transport_options(self.settings).get(transport_type, 0.0)))
            cost = quantity * unit_cost
            self.transport_items_tree.insert(
                "",
                tk.END,
                iid=str(index),
                values=(transport_type, number(quantity), number(unit_cost), number(cost)),
            )

    def _refresh_corrosion_combobox_values(self) -> None:
        values = list(corrosion_options(self.settings))
        if self.default_corrosion_combo is not None:
            self.default_corrosion_combo.configure(values=values)
        if self.settings.default_corrosion not in self.settings.corrosion_prices and values:
            self.settings.default_corrosion = values[0]
            if "default_corrosion" in self.setting_vars:
                self.setting_vars["default_corrosion"].set(values[0])

    def _refresh_complexity_combobox_values(self) -> None:
        values = list(complexity_options(self.settings))
        if self.bulk_complexity_combo is not None:
            self.bulk_complexity_combo.configure(values=values)
        if self.bulk_complexity_var.get() not in values and values:
            self.bulk_complexity_var.set(values[0])

    def _execution_class_selected(self, _event: tk.Event[Any] | None = None) -> None:
        selected = self.setting_vars.get("execution_class", tk.StringVar(value="EXC2")).get()
        apply_execution_class_defaults(self.settings, selected)
        for field in ["execution_class", "ndt_vt_percent", "ndt_pt_percent", "ndt_ut_percent", "ndt_rt_percent"]:
            if field in self.setting_vars:
                self.setting_vars[field].set(str(getattr(self.settings, field)))
        self.refresh_dictionary_tables()
        self.refresh_all()

    def refresh_all(self) -> None:
        self._read_state_from_vars()
        self.refresh_dictionary_tables()
        self._refresh_corrosion_combobox_values()
        self.refresh_tree()
        self.refresh_summary()

    def recalculate_offer(self) -> None:
        self._read_state_from_vars()
        self._refresh_corrosion_combobox_values()
        for item in self.items:
            if item.corrosion not in self.settings.corrosion_prices:
                item.corrosion = self.settings.default_corrosion
            item.corrosion_price = corrosion_price(item.corrosion, self.settings)
            item.complexity = display_complexity_for_settings(item.complexity, self.settings)
            item.labor_hours_per_tonne, item.labor_hours_per_piece = rates_for_complexity(item.complexity, self.settings)
            if item.steel_price <= 0:
                item.steel_price = self.settings.material_price
            item.normalize_defaults(self.settings)
        for transport_item in self.settings.transport_items:
            transport_type = str(transport_item.get("type", ""))
            transport_item["unit_cost"] = transport_options(self.settings).get(transport_type, 0.0)
            transport_item["quantity"] = self._float_value(transport_item.get("quantity", 0.0))
        self.refresh_dictionary_tables()
        self.refresh_tree()
        self.refresh_summary()
        self._save_last_settings()
        self.status_var.set("Oferta zostala przeliczona na podstawie aktualnych ustawien i slownikow.")

    def apply_bulk_complexity(self) -> None:
        selected = self.bulk_complexity_var.get()
        if not selected or selected not in complexity_options(self.settings):
            return
        rbg_t, rbg_piece = rates_for_complexity(selected, self.settings)
        for item in self.items:
            item.complexity = selected
            item.labor_hours_per_tonne = rbg_t
            item.labor_hours_per_piece = rbg_piece
        self.refresh_tree()
        self.refresh_summary()
        self.status_var.set(f"Ustawiono zlozonosc '{selected}' dla wszystkich pozycji.")

    def refresh_tree(self) -> None:
        if self.tree is None:
            return
        selected = set(self.tree.selection())
        self.tree.delete(*self.tree.get_children())
        for index, item in enumerate(self.items):
            item.normalize_defaults(self.settings)
            calc = calculate_item(item, self.settings)
            values = {
                "lp": str(index + 1),
                "group": item.group,
                "description": item.description,
                "profile_material": item.profile_material,
                "quantity": number(item.quantity),
                "length_m": number(item.length_m),
                "unit_weight_kg": number(item.unit_weight_kg),
                "total_weight_kg": number(item.total_weight_kg),
                "weight_category": calc.weight_category,
                "complexity": item.complexity,
                "labor_hours_per_tonne": number(item.labor_hours_per_tonne),
                "labor_hours_per_piece": number(item.labor_hours_per_piece),
                "labor_hours": number(calc.labor_hours),
                "steel_price": number(item.steel_price),
                "material_cost": number(calc.material_cost),
                "corrosion": item.corrosion,
                "corrosion_price": number(item.corrosion_price),
                "corrosion_cost": number(calc.corrosion_cost),
                "technology_required": "Tak" if special_steel_grade_for_item(item) else "Nie",
                "extra_cost": number(item.extra_cost),
                "notes": item.notes,
            }
            iid = str(index)
            self.tree.insert("", tk.END, iid=iid, values=[values[key] for key, *_ in self._tree_columns()])
        for iid in selected:
            if self.tree.exists(iid):
                self.tree.selection_add(iid)

    def refresh_summary(self) -> None:
        totals = calculate_totals(self.items, self.settings)
        currency = self.meta.currency or "PLN"
        display = {
            "execution_class": self.settings.execution_class,
            "total_mass_kg": f"{number(totals.total_mass_kg)} kg",
            "total_quantity": f"{number(totals.total_quantity)} szt.",
            "contract_size_category": totals.contract_size_category or "-",
            "contract_labor_multiplier": number(totals.contract_labor_multiplier),
            "base_labor_hours_before_contract": f"{number(totals.base_labor_hours_before_contract)} rbg",
            "total_labor_hours": f"{number(totals.total_labor_hours)} rbg",
            "material_cost": money(totals.material_cost, currency),
            "labor_cost": money(totals.labor_cost, currency),
            "corrosion_cost": money(totals.corrosion_cost, currency),
            "item_extra_cost": money(totals.item_extra_cost, currency),
            "transport_cost": money(totals.transport_cost, currency),
            "fixed_costs": money(totals.fixed_costs, currency),
            "ndt_base_units": number(totals.ndt_base_units),
            "ndt_vt": f"{number(totals.ndt_vt_qty)} / {money(totals.ndt_vt_cost, currency)}",
            "ndt_pt": f"{number(totals.ndt_pt_qty)} / {money(totals.ndt_pt_cost, currency)}",
            "ndt_ut": f"{number(totals.ndt_ut_qty)} / {money(totals.ndt_ut_cost, currency)}",
            "ndt_rt": f"{number(totals.ndt_rt_qty)} / {money(totals.ndt_rt_cost, currency)}",
            "ndt_cost": money(totals.ndt_cost, currency),
            "technology_cost": money(totals.technology_cost, currency),
            "special_steel_grades": ", ".join(totals.special_steel_grades) or "-",
            "technical_cost": money(totals.technical_cost, currency),
            "overhead_cost": money(totals.overhead_cost, currency),
            "risk_cost": money(totals.risk_cost, currency),
            "margin_cost": money(totals.margin_cost, currency),
            "discount_value": money(totals.discount_value, currency),
            "net_price": money(totals.net_price, currency),
            "vat_value": money(totals.vat_value, currency),
            "gross_price": money(totals.gross_price, currency),
            "net_per_kg": f"{number(totals.net_per_kg)} {currency}/kg",
            "net_per_labor_hour": f"{number(totals.net_per_labor_hour)} {currency}/rbg",
        }
        for key, value in display.items():
            if key in self.summary_vars:
                self.summary_vars[key].set(value)
        self.status_var.set(f"Pozycji: {len(self.items)} | Masa: {number(totals.total_mass_kg)} kg | Netto: {money(totals.net_price, currency)}")

    def edit_corrosion_dictionary_cell(self, event: tk.Event[Any]) -> None:
        if self.corrosion_tree is None:
            return
        row_id = self.corrosion_tree.identify_row(event.y)
        column_id = self.corrosion_tree.identify_column(event.x)
        if not row_id or column_id not in {"#1", "#2"}:
            return
        bbox = self.corrosion_tree.bbox(row_id, column_id)
        if not bbox:
            return
        old_name = row_id
        field = "system" if column_id == "#1" else "price"
        current = old_name if field == "system" else str(self.settings.corrosion_prices.get(old_name, 0.0))
        editor = ttk.Entry(self.corrosion_tree)
        editor.insert(0, current)
        x, y, width, height = bbox
        editor.place(x=x, y=y, width=width, height=height)
        editor.focus_set()

        def commit(_event: tk.Event[Any] | None = None) -> None:
            value = editor.get().strip()
            editor.destroy()
            if field == "price":
                parsed = parse_number(value)
                if parsed is not None:
                    self.settings.corrosion_prices[old_name] = parsed
                    self.status_var.set("Zmieniono slownik antykorozji. Kliknij Przelicz, aby zastosowac ceny do pozycji.")
            elif value:
                self._rename_corrosion_system(old_name, value)
            self.refresh_dictionary_tables()
            self._refresh_corrosion_combobox_values()

        editor.bind("<Return>", commit)
        editor.bind("<FocusOut>", commit)
        editor.bind("<Escape>", lambda _event: editor.destroy())

    def edit_ndt_dictionary_cell(self, event: tk.Event[Any]) -> None:
        if self.ndt_tree is None:
            return
        row_id = self.ndt_tree.identify_row(event.y)
        column_id = self.ndt_tree.identify_column(event.x)
        if not row_id or column_id not in {"#2", "#3"}:
            return
        bbox = self.ndt_tree.bbox(row_id, column_id)
        if not bbox:
            return
        attr = self._ndt_attr(row_id, "percent" if column_id == "#2" else "unit_cost")
        editor = ttk.Entry(self.ndt_tree)
        editor.insert(0, str(getattr(self.settings, attr)))
        x, y, width, height = bbox
        editor.place(x=x, y=y, width=width, height=height)
        editor.focus_set()

        def commit(_event: tk.Event[Any] | None = None) -> None:
            parsed = parse_number(editor.get().strip())
            editor.destroy()
            if parsed is not None:
                setattr(self.settings, attr, parsed)
                if attr in self.setting_vars:
                    self.setting_vars[attr].set(str(parsed))
                self.status_var.set("Zmieniono slownik NDT. Kliknij Przelicz, aby odswiezyc wynik oferty.")
            self.refresh_dictionary_tables()

        editor.bind("<Return>", commit)
        editor.bind("<FocusOut>", commit)
        editor.bind("<Escape>", lambda _event: editor.destroy())

    def _ndt_attr(self, test: str, kind: str) -> str:
        prefix = test.lower()
        suffix = "percent" if kind == "percent" else "unit_cost"
        return f"ndt_{prefix}_{suffix}"

    def edit_complexity_dictionary_cell(self, event: tk.Event[Any]) -> None:
        if self.complexity_tree is None:
            return
        row_id = self.complexity_tree.identify_row(event.y)
        column_id = self.complexity_tree.identify_column(event.x)
        if not row_id or column_id not in {"#1", "#2", "#3"}:
            return
        bbox = self.complexity_tree.bbox(row_id, column_id)
        if not bbox:
            return
        old_name = row_id
        field = {"#1": "name", "#2": "labor_hours_per_tonne", "#3": "labor_hours_per_piece"}[column_id]
        current = old_name if field == "name" else str(self.settings.complexity_rates.get(old_name, {}).get(field, 0.0))
        editor = ttk.Entry(self.complexity_tree)
        editor.insert(0, current)
        x, y, width, height = bbox
        editor.place(x=x, y=y, width=width, height=height)
        editor.focus_set()

        def commit(_event: tk.Event[Any] | None = None) -> None:
            value = editor.get().strip()
            editor.destroy()
            if field == "name" and value:
                self._rename_complexity_rate(old_name, value)
            elif field != "name":
                parsed = parse_number(value)
                if parsed is not None:
                    self.settings.complexity_rates.setdefault(old_name, {})[field] = parsed
                    self.status_var.set("Zmieniono slownik zlozonosci. Kliknij Przelicz, aby zastosowac stawki.")
            self.refresh_dictionary_tables()

        editor.bind("<Return>", commit)
        editor.bind("<FocusOut>", commit)
        editor.bind("<Escape>", lambda _event: editor.destroy())

    def add_complexity_rate(self) -> None:
        base = "Nowa złożoność"
        name = base
        counter = 2
        while name in self.settings.complexity_rates:
            name = f"{base} {counter}"
            counter += 1
        self.settings.complexity_rates[name] = {"labor_hours_per_tonne": 28.0, "labor_hours_per_piece": 0.3}
        self.refresh_dictionary_tables()
        self.status_var.set("Dodano poziom zlozonosci. Dwuklik pozwala zmienic nazwe i stawki.")

    def delete_complexity_rate(self) -> None:
        if self.complexity_tree is None:
            return
        selected = list(self.complexity_tree.selection())
        if not selected:
            return
        if len(self.settings.complexity_rates) <= len(selected):
            messagebox.showwarning("Slowniki", "Musi zostac przynajmniej jeden poziom zlozonosci.")
            return
        used = {item.complexity for item in self.items}
        for name in selected:
            if name in used:
                messagebox.showwarning("Slowniki", f"Poziom '{name}' jest uzywany w pozycjach.")
                return
        for name in selected:
            self.settings.complexity_rates.pop(name, None)
        self.refresh_dictionary_tables()
        self.status_var.set("Usunieto poziom zlozonosci.")

    def _rename_complexity_rate(self, old_name: str, new_name: str) -> None:
        if old_name == new_name:
            return
        if new_name in self.settings.complexity_rates:
            messagebox.showwarning("Slowniki", f"Poziom '{new_name}' juz istnieje.")
            return
        values = self.settings.complexity_rates.pop(old_name, {"labor_hours_per_tonne": 28.0, "labor_hours_per_piece": 0.3})
        self.settings.complexity_rates[new_name] = values
        for item in self.items:
            if item.complexity == old_name:
                item.complexity = new_name
        if self.bulk_complexity_var.get() == old_name:
            self.bulk_complexity_var.set(new_name)
        self.status_var.set("Zmieniono nazwe poziomu zlozonosci. Kliknij Przelicz, aby odswiezyc oferte.")

    def edit_weight_category_cell(self, event: tk.Event[Any]) -> None:
        if self.weight_category_tree is None:
            return
        row_id = self.weight_category_tree.identify_row(event.y)
        column_id = self.weight_category_tree.identify_column(event.x)
        if not row_id or column_id not in {"#1", "#2", "#3", "#4"}:
            return
        index = int(row_id)
        if index < 0 or index >= len(self.settings.weight_categories):
            return
        bbox = self.weight_category_tree.bbox(row_id, column_id)
        if not bbox:
            return
        field = {"#1": "name", "#2": "min_kg", "#3": "max_kg", "#4": "labor_multiplier"}[column_id]
        category = self.settings.weight_categories[index]
        current = "" if category.get(field) is None else str(category.get(field, ""))
        editor = ttk.Entry(self.weight_category_tree)
        editor.insert(0, current)
        x, y, width, height = bbox
        editor.place(x=x, y=y, width=width, height=height)
        editor.focus_set()

        def commit(_event: tk.Event[Any] | None = None) -> None:
            value = editor.get().strip()
            editor.destroy()
            if field == "name":
                category[field] = value or category.get(field, "")
            elif field == "max_kg" and value.lower() in {"", "bez limitu", "brak"}:
                category[field] = None
            else:
                parsed = parse_number(value)
                if parsed is not None:
                    category[field] = parsed
            self.refresh_dictionary_tables()
            self.status_var.set("Zmieniono klasy wagowe. Kliknij Przelicz, aby odswiezyc wycene.")

        editor.bind("<Return>", commit)
        editor.bind("<FocusOut>", commit)
        editor.bind("<Escape>", lambda _event: editor.destroy())

    def add_weight_category(self) -> None:
        self.settings.weight_categories.append(
            {"name": "Nowa klasa wagowa", "min_kg": 0.0, "max_kg": None, "labor_multiplier": 1.0}
        )
        self.refresh_dictionary_tables()
        self.status_var.set("Dodano klase wagowa. Dwuklik pozwala zmienic zakres i mnoznik.")

    def delete_weight_category(self) -> None:
        if self.weight_category_tree is None:
            return
        selected = sorted((int(iid) for iid in self.weight_category_tree.selection()), reverse=True)
        if not selected:
            return
        if len(self.settings.weight_categories) <= len(selected):
            messagebox.showwarning("Slowniki", "Musi zostac przynajmniej jedna klasa wagowa.")
            return
        for index in selected:
            if 0 <= index < len(self.settings.weight_categories):
                del self.settings.weight_categories[index]
        self.refresh_dictionary_tables()
        self.status_var.set("Usunieto klase wagowa. Kliknij Przelicz, aby odswiezyc wycene.")

    def edit_contract_size_cell(self, event: tk.Event[Any]) -> None:
        if self.contract_size_tree is None:
            return
        row_id = self.contract_size_tree.identify_row(event.y)
        column_id = self.contract_size_tree.identify_column(event.x)
        if not row_id or column_id not in {"#1", "#2", "#3", "#4"}:
            return
        index = int(row_id)
        if index < 0 or index >= len(self.settings.contract_size_categories):
            return
        bbox = self.contract_size_tree.bbox(row_id, column_id)
        if not bbox:
            return
        field = {"#1": "name", "#2": "min_t", "#3": "max_t", "#4": "labor_multiplier"}[column_id]
        category = self.settings.contract_size_categories[index]
        current = "" if category.get(field) is None else str(category.get(field, ""))
        editor = ttk.Entry(self.contract_size_tree)
        editor.insert(0, current)
        x, y, width, height = bbox
        editor.place(x=x, y=y, width=width, height=height)
        editor.focus_set()

        def commit(_event: tk.Event[Any] | None = None) -> None:
            value = editor.get().strip()
            editor.destroy()
            if field == "name":
                category[field] = value or category.get(field, "")
            elif field == "max_t" and value.lower() in {"", "bez limitu", "brak"}:
                category[field] = None
            else:
                parsed = parse_number(value)
                if parsed is not None:
                    category[field] = parsed
            self.refresh_dictionary_tables()
            self.status_var.set("Zmieniono zakresy kontraktu. Kliknij Przelicz, aby odswiezyc wycene.")

        editor.bind("<Return>", commit)
        editor.bind("<FocusOut>", commit)
        editor.bind("<Escape>", lambda _event: editor.destroy())

    def add_contract_size_category(self) -> None:
        self.settings.contract_size_categories.append(
            {"name": "Nowy zakres kontraktu", "min_t": 0.0, "max_t": None, "labor_multiplier": 1.0}
        )
        self.refresh_dictionary_tables()
        self.status_var.set("Dodano zakres kontraktu. Dwuklik pozwala zmienic zakres i mnoznik.")

    def delete_contract_size_category(self) -> None:
        if self.contract_size_tree is None:
            return
        selected = sorted((int(iid) for iid in self.contract_size_tree.selection()), reverse=True)
        if not selected:
            return
        if len(self.settings.contract_size_categories) <= len(selected):
            messagebox.showwarning("Slowniki", "Musi zostac przynajmniej jeden zakres kontraktu.")
            return
        for index in selected:
            if 0 <= index < len(self.settings.contract_size_categories):
                del self.settings.contract_size_categories[index]
        self.refresh_dictionary_tables()
        self.status_var.set("Usunieto zakres kontraktu. Kliknij Przelicz, aby odswiezyc wycene.")

    def edit_transport_rate_cell(self, event: tk.Event[Any]) -> None:
        if self.transport_rates_tree is None:
            return
        row_id = self.transport_rates_tree.identify_row(event.y)
        column_id = self.transport_rates_tree.identify_column(event.x)
        if not row_id or column_id not in {"#1", "#2"}:
            return
        bbox = self.transport_rates_tree.bbox(row_id, column_id)
        if not bbox:
            return
        old_name = row_id
        field = "type" if column_id == "#1" else "rate"
        current = old_name if field == "type" else str(self.settings.transport_rates.get(old_name, 0.0))
        editor = ttk.Entry(self.transport_rates_tree)
        editor.insert(0, current)
        x, y, width, height = bbox
        editor.place(x=x, y=y, width=width, height=height)
        editor.focus_set()

        def commit(_event: tk.Event[Any] | None = None) -> None:
            value = editor.get().strip()
            editor.destroy()
            if field == "rate":
                parsed = parse_number(value)
                if parsed is not None:
                    self.settings.transport_rates[old_name] = parsed
                    self.status_var.set("Zmieniono slownik transportu. Kliknij Przelicz, aby zastosowac stawki.")
            elif value:
                self._rename_transport_rate(old_name, value)
            self.refresh_dictionary_tables()

        editor.bind("<Return>", commit)
        editor.bind("<FocusOut>", commit)
        editor.bind("<Escape>", lambda _event: editor.destroy())

    def edit_transport_item_cell(self, event: tk.Event[Any]) -> None:
        if self.transport_items_tree is None:
            return
        row_id = self.transport_items_tree.identify_row(event.y)
        column_id = self.transport_items_tree.identify_column(event.x)
        if not row_id or column_id not in {"#1", "#2"}:
            return
        index = int(row_id)
        if index < 0 or index >= len(self.settings.transport_items):
            return
        bbox = self.transport_items_tree.bbox(row_id, column_id)
        if not bbox:
            return
        item = self.settings.transport_items[index]
        x, y, width, height = bbox
        if column_id == "#1":
            editor: ttk.Entry | ttk.Combobox = ttk.Combobox(
                self.transport_items_tree,
                values=list(transport_options(self.settings)),
                state="readonly",
            )
            editor.set(str(item.get("type", "")))
        else:
            editor = ttk.Entry(self.transport_items_tree)
            editor.insert(0, str(item.get("quantity", 1.0)))
        editor.place(x=x, y=y, width=width, height=height)
        editor.focus_set()

        def commit(_event: tk.Event[Any] | None = None) -> None:
            value = editor.get().strip()
            editor.destroy()
            if column_id == "#1" and value:
                item["type"] = value
                item["unit_cost"] = transport_options(self.settings).get(value, 0.0)
            elif column_id == "#2":
                parsed = parse_number(value)
                if parsed is not None:
                    item["quantity"] = parsed
            self.recalculate_offer()

        editor.bind("<Return>", commit)
        editor.bind("<FocusOut>", commit)
        editor.bind("<Escape>", lambda _event: editor.destroy())
        if isinstance(editor, ttk.Combobox):
            editor.bind("<<ComboboxSelected>>", commit)

    def add_transport_rate(self) -> None:
        base = "Nowy zakres"
        name = base
        counter = 2
        while name in self.settings.transport_rates:
            name = f"{base} {counter}"
            counter += 1
        self.settings.transport_rates[name] = 0.0
        self.refresh_dictionary_tables()
        self.status_var.set("Dodano zakres transportu. Dwuklik pozwala zmienic nazwe i stawke.")

    def delete_transport_rate(self) -> None:
        if self.transport_rates_tree is None:
            return
        selected = list(self.transport_rates_tree.selection())
        if not selected:
            return
        if len(self.settings.transport_rates) <= len(selected):
            messagebox.showwarning("Slowniki", "Musi zostac przynajmniej jeden zakres transportu.")
            return
        used = {str(item.get("type", "")) for item in self.settings.transport_items}
        for name in selected:
            if name in used:
                messagebox.showwarning("Slowniki", f"Zakres '{name}' jest uzywany w kosztach stalych.")
                return
        for name in selected:
            self.settings.transport_rates.pop(name, None)
        self.refresh_dictionary_tables()
        self.status_var.set("Usunieto zakres transportu.")

    def _rename_transport_rate(self, old_name: str, new_name: str) -> None:
        if new_name == old_name:
            return
        if new_name in self.settings.transport_rates:
            messagebox.showwarning("Slowniki", f"Zakres '{new_name}' juz istnieje.")
            return
        price = self.settings.transport_rates.pop(old_name, 0.0)
        self.settings.transport_rates[new_name] = price
        for item in self.settings.transport_items:
            if item.get("type") == old_name:
                item["type"] = new_name
                item["unit_cost"] = price
        self.status_var.set("Zmieniono nazwe zakresu transportu. Kliknij Przelicz, aby odswiezyc oferte.")

    def add_transport_item(self) -> None:
        options = transport_options(self.settings)
        if not options:
            return
        transport_type = next(iter(options))
        self.settings.transport_items.append(
            {
                "type": transport_type,
                "quantity": 1.0,
                "unit_cost": options.get(transport_type, 0.0),
            }
        )
        self.recalculate_offer()

    def delete_transport_item(self) -> None:
        if self.transport_items_tree is None:
            return
        selected = sorted((int(iid) for iid in self.transport_items_tree.selection()), reverse=True)
        for index in selected:
            if 0 <= index < len(self.settings.transport_items):
                del self.settings.transport_items[index]
        self.recalculate_offer()

    def _float_value(self, value: Any) -> float:
        parsed = parse_number(value)
        return parsed if parsed is not None else 0.0

    def add_corrosion_system(self) -> None:
        base = "Nowy system"
        name = base
        counter = 2
        while name in self.settings.corrosion_prices:
            name = f"{base} {counter}"
            counter += 1
        self.settings.corrosion_prices[name] = 0.0
        self.refresh_dictionary_tables()
        self._refresh_corrosion_combobox_values()
        self.status_var.set("Dodano system antykorozji. Dwuklik pozwala zmienic nazwe i cene.")

    def delete_corrosion_system(self) -> None:
        if self.corrosion_tree is None:
            return
        selected = self.corrosion_tree.selection()
        if not selected:
            return
        names = list(selected)
        if len(self.settings.corrosion_prices) <= len(names):
            messagebox.showwarning("Slowniki", "Musi zostac przynajmniej jeden system antykorozji.")
            return
        used = {item.corrosion for item in self.items}
        for name in names:
            if name == self.settings.default_corrosion or name in used:
                messagebox.showwarning("Slowniki", f"System '{name}' jest uzywany w ofercie. Zmien pozycje lub domyslny system przed usunieciem.")
                return
        for name in names:
            self.settings.corrosion_prices.pop(name, None)
        self.refresh_dictionary_tables()
        self._refresh_corrosion_combobox_values()
        self.status_var.set("Usunieto system antykorozji.")

    def _rename_corrosion_system(self, old_name: str, new_name: str) -> None:
        if new_name == old_name:
            return
        if new_name in self.settings.corrosion_prices:
            messagebox.showwarning("Slowniki", f"System '{new_name}' juz istnieje.")
            return
        price = self.settings.corrosion_prices.pop(old_name, 0.0)
        self.settings.corrosion_prices[new_name] = price
        if self.settings.default_corrosion == old_name:
            self.settings.default_corrosion = new_name
            if "default_corrosion" in self.setting_vars:
                self.setting_vars["default_corrosion"].set(new_name)
        for item in self.items:
            if item.corrosion == old_name:
                item.corrosion = new_name
        self.status_var.set("Zmieniono nazwe systemu. Kliknij Przelicz, aby odswiezyc ceny w pozycjach.")

    def edit_cell(self, event: tk.Event[Any]) -> None:
        if self.tree is None:
            return
        row_id = self.tree.identify_row(event.y)
        column_id = self.tree.identify_column(event.x)
        if not row_id or not column_id:
            return
        column_index = int(column_id.replace("#", "")) - 1
        columns = self._tree_columns()
        if column_index < 0 or column_index >= len(columns):
            return
        key, _label, _width, field = columns[column_index]
        if field is None:
            return
        item_index = int(row_id)
        item = self.items[item_index]
        bbox = self.tree.bbox(row_id, column_id)
        if not bbox:
            return
        x, y, width, height = bbox
        current = str(getattr(item, field))
        editor: ttk.Entry | ttk.Combobox
        if field == "corrosion":
            editor = ttk.Combobox(self.tree, values=list(corrosion_options(self.settings)), state="readonly")
            editor.set(current)
        elif field == "complexity":
            editor = ttk.Combobox(self.tree, values=list(complexity_options(self.settings)), state="readonly")
            editor.set(current)
        else:
            editor = ttk.Entry(self.tree)
            editor.insert(0, current)
        editor.place(x=x, y=y, width=width, height=height)
        editor.focus_set()

        def commit(_event: tk.Event[Any] | None = None) -> None:
            value = editor.get().strip()
            self._set_item_field(item, field, value)
            editor.destroy()
            self.refresh_all()

        def cancel(_event: tk.Event[Any] | None = None) -> None:
            editor.destroy()

        editor.bind("<Return>", commit)
        editor.bind("<Escape>", cancel)
        editor.bind("<FocusOut>", commit)
        if isinstance(editor, ttk.Combobox):
            editor.bind("<<ComboboxSelected>>", commit)

    def _set_item_field(self, item: OfferItem, field: str, value: str) -> None:
        numeric_fields = {
            "quantity",
            "length_m",
            "unit_weight_kg",
            "total_weight_kg",
            "labor_hours_per_tonne",
            "labor_hours_per_piece",
            "steel_price",
            "corrosion_price",
            "extra_cost",
        }
        if field in numeric_fields:
            parsed = parse_number(value)
            if parsed is not None:
                setattr(item, field, parsed)
            return
        if field == "complexity":
            item.complexity = display_complexity_for_settings(value, self.settings)
            item.labor_hours_per_tonne, item.labor_hours_per_piece = rates_for_complexity(value, self.settings)
            return
        if field == "corrosion":
            item.corrosion = value
            item.corrosion_price = corrosion_price(value, self.settings)
            return
        setattr(item, field, value)

    def import_list(self) -> None:
        self.refresh_all()
        initial_dir = Path.home() / "Desktop" / "LISTY STRUKTURALNE" / "LISTY STRUKTURALNE"
        if not initial_dir.exists():
            initial_dir = Path.home() / "Desktop"
        filename = filedialog.askopenfilename(
            title="Wczytaj liste strukturalna",
            initialdir=str(initial_dir),
            filetypes=[
                ("Listy i arkusze", "*.xlsx *.xlsm *.xls *.csv *.txt *.tsv *.pdf"),
                ("Excel", "*.xlsx *.xlsm *.xls"),
                ("PDF", "*.pdf"),
                ("Wszystkie pliki", "*.*"),
            ],
        )
        if not filename:
            return
        result = import_file(filename, self.settings)
        if result.items:
            if self.items:
                replace = messagebox.askyesno("Import", "Zastapic obecne pozycje? Wybierz 'Nie', aby dopisac nowe.")
                if replace:
                    self.items = []
            self.items.extend(result.items)
            self.status_var.set(f"Wczytano {len(result.items)} pozycji z {result.source_name}.")
        if result.warnings:
            messagebox.showwarning("Uwagi importu", "\n".join(result.warnings))
        elif not result.items:
            messagebox.showinfo("Import", "Nie wczytano zadnych pozycji.")
        self.refresh_all()

    def add_item(self) -> None:
        self.refresh_all()
        item = OfferItem(
            group=f"Poz. {len(self.items) + 1}",
            description="Nowa pozycja",
            profile_material="S355",
            quantity=1.0,
            unit_weight_kg=0.0,
            total_weight_kg=0.0,
            steel_price=self.settings.material_price,
            corrosion=self.settings.default_corrosion,
            corrosion_price=corrosion_price(self.settings.default_corrosion, self.settings),
        )
        self.items.append(item)
        self.refresh_all()

    def delete_selected(self) -> None:
        if self.tree is None:
            return
        selected = sorted((int(iid) for iid in self.tree.selection()), reverse=True)
        if not selected:
            return
        for index in selected:
            if 0 <= index < len(self.items):
                del self.items[index]
        self.refresh_all()

    def save_project(self) -> None:
        self.refresh_all()
        filename = filedialog.asksaveasfilename(
            title="Zapisz projekt oferty",
            defaultextension=".json",
            filetypes=[("Projekt oferty", "*.json")],
            initialfile=self._safe_stem() + ".json",
        )
        if not filename:
            return
        payload = offer_to_dict(self.meta, self.settings, self.items)
        Path(filename).write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        self.status_var.set(f"Zapisano projekt: {filename}")

    def load_project(self) -> None:
        filename = filedialog.askopenfilename(
            title="Wczytaj projekt oferty",
            filetypes=[("Projekt oferty", "*.json"), ("Wszystkie pliki", "*.*")],
        )
        if not filename:
            return
        payload = json.loads(Path(filename).read_text(encoding="utf-8"))
        self.meta, self.settings, self.items = offer_from_dict(payload)
        self._load_vars_from_state()
        self.refresh_all()
        self._save_last_settings()
        self.status_var.set(f"Wczytano projekt: {filename}")

    def export_offer(self) -> None:
        self.refresh_all()
        if not self.items:
            messagebox.showwarning("Eksport", "Dodaj lub wczytaj przynajmniej jedna pozycje przed eksportem.")
            return
        filename = filedialog.asksaveasfilename(
            title="Eksportuj oferte",
            defaultextension=".docx",
            filetypes=[("Word DOCX", "*.docx")],
            initialfile=self._safe_stem() + ".docx",
        )
        if not filename:
            return
        docx_path = Path(filename)
        pdf_path = docx_path.with_suffix(".pdf")
        try:
            export_docx(docx_path, self.meta, self.settings, self.items)
            export_pdf(pdf_path, self.meta, self.settings, self.items)
        except Exception as exc:
            messagebox.showerror("Eksport", f"Nie udalo sie wygenerowac oferty:\n{exc}")
            return
        messagebox.showinfo("Eksport", f"Wygenerowano:\n{docx_path}\n{pdf_path}")
        self.status_var.set(f"Wygenerowano oferte: {docx_path.name} + {pdf_path.name}")

    def _safe_stem(self) -> str:
        raw = self.meta.offer_no or self.meta.project_name or "oferta_konstrukcja_stalowa"
        raw = re.sub(r"[^A-Za-z0-9ąćęłńóśźżĄĆĘŁŃÓŚŹŻ_-]+", "_", raw, flags=re.UNICODE)
        return raw.strip("_") or "oferta_konstrukcja_stalowa"


def main() -> None:
    app = OfferApp()
    app.mainloop()


if __name__ == "__main__":
    main()
