from __future__ import annotations

from dataclasses import asdict, dataclass, field
from datetime import date
from typing import Any


@dataclass
class OfferMeta:
    offer_no: str = ""
    project_name: str = ""
    client_name: str = ""
    prepared_by: str = ""
    calculation_date: str = field(default_factory=lambda: date.today().isoformat())
    currency: str = "PLN"
    scope: str = "Wykonanie konstrukcji stalowej zgodnie z dokumentacja i zalozeniami kalkulacji."
    notes: str = "Cena wymaga potwierdzenia po ostatecznej weryfikacji dokumentacji technicznej."


@dataclass
class PricingSettings:
    execution_class: str = "EXC2"
    material_price: float = 4.2
    labor_rate: float = 145.0
    overhead_percent: float = 12.0
    risk_percent: float = 5.0
    margin_percent: float = 18.0
    discount_percent: float = 0.0
    vat_percent: float = 23.0
    fixed_documentation: float = 3500.0
    fixed_workshop_design: float = 0.0
    fixed_transport: float = 0.0
    fixed_assembly: float = 0.0
    fixed_ndt: float = 0.0
    fixed_packaging: float = 0.0
    default_corrosion: str = "Malowanie C3"
    ndt_base_units: float = 0.0
    ndt_vt_percent: float = 100.0
    ndt_pt_percent: float = 10.0
    ndt_ut_percent: float = 10.0
    ndt_rt_percent: float = 0.0
    ndt_vt_enabled: bool = True
    ndt_pt_enabled: bool = True
    ndt_ut_enabled: bool = True
    ndt_rt_enabled: bool = True
    ndt_vt_unit_cost: float = 20.0
    ndt_pt_unit_cost: float = 65.0
    ndt_ut_unit_cost: float = 120.0
    ndt_rt_unit_cost: float = 280.0
    technology_enabled: bool = True
    technology_cost_per_grade: float = 2500.0
    technology_manual_cost: float = 0.0
    transport_rates: dict[str, float] = field(
        default_factory=lambda: {
            "Lokalny < 100 km": 800.0,
            "Krajowy > 100 km": 1800.0,
            "Miedzynarodowy > 500 km": 4500.0,
            "Inne": 0.0,
        }
    )
    transport_items: list[dict[str, Any]] = field(default_factory=list)
    complexity_rates: dict[str, dict[str, float]] = field(
        default_factory=lambda: {
            "Prosta": {"labor_hours_per_tonne": 18.0, "labor_hours_per_piece": 0.15},
            "Standard": {"labor_hours_per_tonne": 28.0, "labor_hours_per_piece": 0.30},
            "Złożona": {"labor_hours_per_tonne": 34.0, "labor_hours_per_piece": 0.40},
            "Bardzo złożona": {"labor_hours_per_tonne": 45.0, "labor_hours_per_piece": 0.60},
            "Nietypowa": {"labor_hours_per_tonne": 55.0, "labor_hours_per_piece": 0.80},
        }
    )
    weight_categories: list[dict[str, Any]] = field(
        default_factory=lambda: [
            {"name": "Bardzo lekkie < 50 kg", "min_kg": 0.0, "max_kg": 49.99, "labor_multiplier": 1.35},
            {"name": "Lekkie 50-150 kg", "min_kg": 50.0, "max_kg": 149.99, "labor_multiplier": 1.15},
            {"name": "Średnie 150-399 kg", "min_kg": 150.0, "max_kg": 399.99, "labor_multiplier": 1.00},
            {"name": "Ciężkie 400-999 kg", "min_kg": 400.0, "max_kg": 999.99, "labor_multiplier": 1.20},
            {"name": "Bardzo ciężkie > 1000 kg", "min_kg": 1000.0, "max_kg": None, "labor_multiplier": 1.45},
        ]
    )
    contract_size_categories: list[dict[str, Any]] = field(
        default_factory=lambda: [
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
    )
    corrosion_prices: dict[str, float] = field(
        default_factory=lambda: {
            "Brak": 0.0,
            "Grunt czasowy": 0.8,
            "Malowanie C2": 1.2,
            "Malowanie C3": 1.8,
            "Malowanie C4": 2.5,
            "Malowanie C5": 3.5,
            "Ocynk ogniowy": 2.8,
            "Duplex: ocynk + malowanie": 4.5,
        }
    )

    def fixed_costs(self) -> float:
        return (
            self.fixed_documentation
            + self.fixed_workshop_design
            + self.transport_cost()
            + self.fixed_transport
            + self.fixed_assembly
            + self.fixed_ndt
            + self.fixed_packaging
        )

    def transport_cost(self) -> float:
        total = 0.0
        for item in self.transport_items:
            try:
                quantity = float(item.get("quantity", 0.0))
                rate = float(item.get("unit_cost", 0.0))
            except (TypeError, ValueError, AttributeError):
                continue
            total += quantity * rate
        return total


@dataclass
class OfferItem:
    group: str = ""
    description: str = ""
    profile_material: str = ""
    quantity: float = 1.0
    length_m: float = 0.0
    unit_weight_kg: float = 0.0
    total_weight_kg: float = 0.0
    complexity: str = "Standard"
    labor_hours_per_tonne: float = 28.0
    labor_hours_per_piece: float = 0.3
    steel_price: float = 0.0
    corrosion: str = "Malowanie C3"
    corrosion_price: float = 1.8
    notes: str = ""
    extra_cost: float = 0.0
    source: str = ""

    def normalize_defaults(self, settings: PricingSettings) -> None:
        if self.quantity <= 0:
            self.quantity = 1.0
        if self.total_weight_kg <= 0 and self.unit_weight_kg > 0:
            self.total_weight_kg = self.quantity * self.unit_weight_kg
        if self.unit_weight_kg <= 0 and self.total_weight_kg > 0 and self.quantity:
            self.unit_weight_kg = self.total_weight_kg / self.quantity
        if self.steel_price <= 0:
            self.steel_price = settings.material_price
        if not self.corrosion:
            self.corrosion = settings.default_corrosion


@dataclass
class ItemCalculation:
    labor_hours: float
    material_cost: float
    corrosion_cost: float
    total_cost: float
    weight_category: str = ""
    labor_multiplier: float = 1.0


@dataclass
class OfferTotals:
    total_mass_kg: float = 0.0
    total_quantity: float = 0.0
    total_labor_hours: float = 0.0
    base_labor_hours_before_contract: float = 0.0
    contract_size_category: str = ""
    contract_labor_multiplier: float = 1.0
    material_cost: float = 0.0
    labor_cost: float = 0.0
    corrosion_cost: float = 0.0
    item_extra_cost: float = 0.0
    fixed_costs: float = 0.0
    transport_cost: float = 0.0
    ndt_base_units: float = 0.0
    ndt_vt_qty: float = 0.0
    ndt_pt_qty: float = 0.0
    ndt_ut_qty: float = 0.0
    ndt_rt_qty: float = 0.0
    ndt_vt_cost: float = 0.0
    ndt_pt_cost: float = 0.0
    ndt_ut_cost: float = 0.0
    ndt_rt_cost: float = 0.0
    ndt_cost: float = 0.0
    technology_grade_count: int = 0
    technology_cost: float = 0.0
    special_steel_grades: list[str] = field(default_factory=list)
    technical_cost: float = 0.0
    overhead_cost: float = 0.0
    risk_cost: float = 0.0
    cost_with_risk: float = 0.0
    margin_cost: float = 0.0
    net_before_discount: float = 0.0
    discount_value: float = 0.0
    net_price: float = 0.0
    vat_value: float = 0.0
    gross_price: float = 0.0
    net_per_kg: float = 0.0
    net_per_labor_hour: float = 0.0


@dataclass
class ImportResult:
    items: list[OfferItem]
    source_name: str
    warnings: list[str] = field(default_factory=list)


def offer_to_dict(meta: OfferMeta, settings: PricingSettings, items: list[OfferItem]) -> dict[str, Any]:
    return {
        "meta": asdict(meta),
        "settings": asdict(settings),
        "items": [asdict(item) for item in items],
    }


def offer_from_dict(payload: dict[str, Any]) -> tuple[OfferMeta, PricingSettings, list[OfferItem]]:
    meta = OfferMeta(**payload.get("meta", {}))
    settings = PricingSettings(**payload.get("settings", {}))
    items = [OfferItem(**row) for row in payload.get("items", [])]
    return meta, settings, items
