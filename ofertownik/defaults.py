from __future__ import annotations

import unicodedata

from .models import PricingSettings


CORROSION_OPTIONS: dict[str, float] = {
    "Brak": 0.0,
    "Grunt czasowy": 0.8,
    "Malowanie C2": 1.2,
    "Malowanie C3": 1.8,
    "Malowanie C4": 2.5,
    "Malowanie C5": 3.5,
    "Ocynk ogniowy": 2.8,
    "Duplex: ocynk + malowanie": 4.5,
}


EXECUTION_CLASS_NDT: dict[str, dict[str, float | str]] = {
    "EXC1": {
        "vt_percent": 100.0,
        "pt_percent": 0.0,
        "ut_percent": 0.0,
        "rt_percent": 0.0,
        "description": "Podstawowa kontrola wizualna, niski poziom ryzyka wykonawczego.",
    },
    "EXC2": {
        "vt_percent": 100.0,
        "pt_percent": 10.0,
        "ut_percent": 10.0,
        "rt_percent": 0.0,
        "description": "Typowa konstrukcja stalowa z kontrola VT oraz wyrywkowym PT/UT.",
    },
    "EXC3": {
        "vt_percent": 100.0,
        "pt_percent": 20.0,
        "ut_percent": 20.0,
        "rt_percent": 5.0,
        "description": "Podwyzszone wymagania jakosciowe, wiekszy zakres badan powierzchniowych i objetosciowych.",
    },
    "EXC4": {
        "vt_percent": 100.0,
        "pt_percent": 40.0,
        "ut_percent": 40.0,
        "rt_percent": 10.0,
        "description": "Najwyzsze wymagania, konstrukcje krytyczne lub specjalne.",
    },
}


NDT_TESTS: dict[str, dict[str, float | str]] = {
    "VT": {"label": "Badania wizualne VT", "unit_cost": 20.0},
    "PT": {"label": "Badania penetracyjne PT", "unit_cost": 65.0},
    "UT": {"label": "Badania ultradzwiekowe UT", "unit_cost": 120.0},
    "RT": {"label": "Badania radiograficzne RT", "unit_cost": 280.0},
}


TRANSPORT_RATES: dict[str, float] = {
    "Lokalny < 100 km": 800.0,
    "Krajowy > 100 km": 1800.0,
    "Miedzynarodowy > 500 km": 4500.0,
    "Inne": 0.0,
}


COMPLEXITY_RATES: dict[str, tuple[float, float]] = {
    "Prosta": (18.0, 0.15),
    "Standard": (28.0, 0.30),
    "Zlozona": (34.0, 0.40),
    "Bardzo zlozona": (45.0, 0.60),
    "Nietypowa": (55.0, 0.80),
}


DISPLAY_COMPLEXITIES: dict[str, str] = {
    "Prosta": "Prosta",
    "Standard": "Standard",
    "Zlozona": "Złożona",
    "Bardzo zlozona": "Bardzo złożona",
    "Nietypowa": "Nietypowa",
}


def default_settings() -> PricingSettings:
    return PricingSettings()


def apply_execution_class_defaults(settings: PricingSettings, execution_class: str) -> None:
    profile = EXECUTION_CLASS_NDT.get(execution_class, EXECUTION_CLASS_NDT["EXC2"])
    settings.execution_class = execution_class if execution_class in EXECUTION_CLASS_NDT else "EXC2"
    settings.ndt_vt_percent = float(profile["vt_percent"])
    settings.ndt_pt_percent = float(profile["pt_percent"])
    settings.ndt_ut_percent = float(profile["ut_percent"])
    settings.ndt_rt_percent = float(profile["rt_percent"])


def execution_class_description(execution_class: str) -> str:
    return str(EXECUTION_CLASS_NDT.get(execution_class, EXECUTION_CLASS_NDT["EXC2"])["description"])


def corrosion_options(settings: PricingSettings | None = None) -> dict[str, float]:
    if settings is not None and settings.corrosion_prices:
        return settings.corrosion_prices
    return CORROSION_OPTIONS


def transport_options(settings: PricingSettings | None = None) -> dict[str, float]:
    if settings is not None and settings.transport_rates:
        return settings.transport_rates
    return TRANSPORT_RATES


def complexity_options(settings: PricingSettings | None = None) -> dict[str, dict[str, float]]:
    if settings is not None and settings.complexity_rates:
        return settings.complexity_rates
    return {
        DISPLAY_COMPLEXITIES[key]: {
            "labor_hours_per_tonne": values[0],
            "labor_hours_per_piece": values[1],
        }
        for key, values in COMPLEXITY_RATES.items()
    }


def weight_category_options(settings: PricingSettings | None = None) -> list[dict[str, object]]:
    if settings is not None and settings.weight_categories:
        return settings.weight_categories
    return [
        {"name": "Bardzo lekkie < 50 kg", "min_kg": 0.0, "max_kg": 49.99, "labor_multiplier": 1.35},
        {"name": "Lekkie 50-150 kg", "min_kg": 50.0, "max_kg": 149.99, "labor_multiplier": 1.15},
        {"name": "Średnie 150-399 kg", "min_kg": 150.0, "max_kg": 399.99, "labor_multiplier": 1.00},
        {"name": "Ciężkie 400-999 kg", "min_kg": 400.0, "max_kg": 999.99, "labor_multiplier": 1.20},
        {"name": "Bardzo ciężkie > 1000 kg", "min_kg": 1000.0, "max_kg": None, "labor_multiplier": 1.45},
    ]


def contract_size_options(settings: PricingSettings | None = None) -> list[dict[str, object]]:
    if settings is not None and settings.contract_size_categories:
        return settings.contract_size_categories
    return [
        {"name": "Do 1 t", "min_t": 0.0, "max_t": 1.0, "labor_multiplier": 1.25},
        {"name": "1-5 t", "min_t": 1.0, "max_t": 5.0, "labor_multiplier": 1.12},
        {"name": "5-20 t", "min_t": 5.0, "max_t": 20.0, "labor_multiplier": 1.00},
        {"name": "20-50 t", "min_t": 20.0, "max_t": 50.0, "labor_multiplier": 0.94},
        {"name": "50-100 t", "min_t": 50.0, "max_t": 100.0, "labor_multiplier": 0.90},
        {"name": "100-200 t", "min_t": 100.0, "max_t": 200.0, "labor_multiplier": 0.86},
        {"name": "200-500 t", "min_t": 200.0, "max_t": 500.0, "labor_multiplier": 0.82},
        {"name": "500-1000 t", "min_t": 500.0, "max_t": 1000.0, "labor_multiplier": 0.78},
        {"name": "Powyżej 1000 t", "min_t": 1000.0, "max_t": None, "labor_multiplier": 0.74},
    ]


def corrosion_price(name: str, settings: PricingSettings | None = None) -> float:
    options = corrosion_options(settings)
    return options.get(name, options.get("Malowanie C3", CORROSION_OPTIONS["Malowanie C3"]))


def rates_for_complexity(name: str, settings: PricingSettings | None = None) -> tuple[float, float]:
    normalized = normalize_text(name)
    for option_name, values in complexity_options(settings).items():
        if normalize_text(option_name) == normalized:
            return (
                float(values.get("labor_hours_per_tonne", 28.0)),
                float(values.get("labor_hours_per_piece", 0.3)),
            )
    return COMPLEXITY_RATES["Standard"]


def normalize_complexity(name: str) -> str:
    normalized = (name or "").strip().lower()
    if normalized in {"złożona", "zlozona"}:
        return "Zlozona"
    if normalized in {"bardzo złożona", "bardzo zlozona"}:
        return "Bardzo zlozona"
    if normalized == "prosta":
        return "Prosta"
    if normalized == "nietypowa":
        return "Nietypowa"
    return "Standard"


def display_complexity(name: str) -> str:
    return DISPLAY_COMPLEXITIES.get(normalize_complexity(name), "Standard")


def display_complexity_for_settings(name: str, settings: PricingSettings | None = None) -> str:
    normalized = normalize_text(name)
    for option_name in complexity_options(settings):
        if normalize_text(option_name) == normalized:
            return option_name
    return display_complexity(name)


def normalize_text(value: str) -> str:
    text = (value or "").translate(str.maketrans({"ł": "l", "Ł": "L"}))
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    return text.strip().lower()
