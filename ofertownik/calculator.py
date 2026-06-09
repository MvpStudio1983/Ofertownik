from __future__ import annotations

import math
import re

from .defaults import contract_size_options, weight_category_options
from .models import ItemCalculation, OfferItem, OfferTotals, PricingSettings


MATERIAL_TOKEN_RE = re.compile(
    r"\b(?:S\d{3}[A-Z0-9+.-]*|P\d{3}[A-Z0-9+.-]*|[0-9]{1,2}MO[0-9A-Z+.-]*|"
    r"[0-9]{1,2}CRMO[0-9A-Z+.-]*|C\d{2,3}|X\d+[A-Z0-9+.-]*|[0-9]\.\d{4})\b",
    re.IGNORECASE,
)
STANDARD_STEEL_PREFIXES = ("S235", "S275", "S355")
SPECIAL_STEEL_WORDS = {
    "NIERDZ": "stal nierdzewna",
    "STAINLESS": "stainless",
    "INOX": "inox",
    "HARDOX": "hardox",
    "DUPLEX": "duplex",
}


def calculate_item(item: OfferItem, settings: PricingSettings) -> ItemCalculation:
    item.normalize_defaults(settings)
    weight_category, labor_multiplier = weight_category_for_item(item, settings)
    base_labor_hours = item.total_weight_kg / 1000.0 * item.labor_hours_per_tonne + item.quantity * item.labor_hours_per_piece
    labor_hours = base_labor_hours * labor_multiplier
    material_cost = item.total_weight_kg * item.steel_price
    corrosion_cost = item.total_weight_kg * item.corrosion_price
    total_cost = material_cost + corrosion_cost + item.extra_cost
    return ItemCalculation(
        labor_hours=labor_hours,
        material_cost=material_cost,
        corrosion_cost=corrosion_cost,
        total_cost=total_cost,
        weight_category=weight_category,
        labor_multiplier=labor_multiplier,
    )


def calculate_totals(items: list[OfferItem], settings: PricingSettings) -> OfferTotals:
    totals = OfferTotals()
    for item in items:
        calc = calculate_item(item, settings)
        totals.total_mass_kg += item.total_weight_kg
        totals.total_quantity += item.quantity
        totals.total_labor_hours += calc.labor_hours
        totals.material_cost += calc.material_cost
        totals.corrosion_cost += calc.corrosion_cost
        totals.item_extra_cost += item.extra_cost

    totals.base_labor_hours_before_contract = totals.total_labor_hours
    totals.contract_size_category, totals.contract_labor_multiplier = contract_size_for_mass(totals.total_mass_kg, settings)
    totals.total_labor_hours *= totals.contract_labor_multiplier
    totals.labor_cost = totals.total_labor_hours * settings.labor_rate
    totals.transport_cost = settings.transport_cost()
    totals.fixed_costs = settings.fixed_costs()
    _apply_ndt_costs(totals, settings)
    _apply_technology_costs(totals, settings, items)
    totals.technical_cost = (
        totals.material_cost
        + totals.labor_cost
        + totals.corrosion_cost
        + totals.item_extra_cost
        + totals.fixed_costs
        + totals.ndt_cost
        + totals.technology_cost
    )
    totals.overhead_cost = totals.technical_cost * settings.overhead_percent / 100.0
    totals.risk_cost = (totals.technical_cost + totals.overhead_cost) * settings.risk_percent / 100.0
    totals.cost_with_risk = totals.technical_cost + totals.overhead_cost + totals.risk_cost
    totals.margin_cost = totals.cost_with_risk * settings.margin_percent / 100.0
    totals.net_before_discount = totals.cost_with_risk + totals.margin_cost
    totals.discount_value = totals.net_before_discount * settings.discount_percent / 100.0
    totals.net_price = totals.net_before_discount - totals.discount_value
    totals.vat_value = totals.net_price * settings.vat_percent / 100.0
    totals.gross_price = totals.net_price + totals.vat_value
    totals.net_per_kg = totals.net_price / totals.total_mass_kg if totals.total_mass_kg else 0.0
    totals.net_per_labor_hour = totals.net_price / totals.total_labor_hours if totals.total_labor_hours else 0.0
    return totals


def _apply_ndt_costs(totals: OfferTotals, settings: PricingSettings) -> None:
    base_units = settings.ndt_base_units if settings.ndt_base_units > 0 else totals.total_quantity
    totals.ndt_base_units = base_units
    totals.ndt_vt_qty = _ndt_qty(base_units, settings.ndt_vt_percent) if settings.ndt_vt_enabled else 0.0
    totals.ndt_pt_qty = _ndt_qty(base_units, settings.ndt_pt_percent) if settings.ndt_pt_enabled else 0.0
    totals.ndt_ut_qty = _ndt_qty(base_units, settings.ndt_ut_percent) if settings.ndt_ut_enabled else 0.0
    totals.ndt_rt_qty = _ndt_qty(base_units, settings.ndt_rt_percent) if settings.ndt_rt_enabled else 0.0
    totals.ndt_vt_cost = totals.ndt_vt_qty * settings.ndt_vt_unit_cost
    totals.ndt_pt_cost = totals.ndt_pt_qty * settings.ndt_pt_unit_cost
    totals.ndt_ut_cost = totals.ndt_ut_qty * settings.ndt_ut_unit_cost
    totals.ndt_rt_cost = totals.ndt_rt_qty * settings.ndt_rt_unit_cost
    totals.ndt_cost = totals.ndt_vt_cost + totals.ndt_pt_cost + totals.ndt_ut_cost + totals.ndt_rt_cost


def _apply_technology_costs(totals: OfferTotals, settings: PricingSettings, items: list[OfferItem]) -> None:
    grades = sorted({grade for item in items if (grade := special_steel_grade_for_item(item))})
    totals.special_steel_grades = grades
    totals.technology_grade_count = len(grades)
    if settings.technology_enabled:
        totals.technology_cost = len(grades) * settings.technology_cost_per_grade + settings.technology_manual_cost
    else:
        totals.technology_cost = 0.0


def _ndt_qty(base_units: float, percent: float) -> float:
    if base_units <= 0 or percent <= 0:
        return 0.0
    return float(math.ceil(base_units * percent / 100.0))


def special_steel_grade_for_item(item: OfferItem) -> str:
    text = f"{item.profile_material} {item.description}".upper()
    for marker, label in SPECIAL_STEEL_WORDS.items():
        if marker in text:
            return label
    tokens = MATERIAL_TOKEN_RE.findall(text)
    for token in tokens:
        normalized = token.upper().replace(" ", "")
        if normalized.startswith(STANDARD_STEEL_PREFIXES):
            continue
        return normalized
    return ""


def weight_category_for_item(item: OfferItem, settings: PricingSettings) -> tuple[str, float]:
    item_weight = item.unit_weight_kg
    if item_weight <= 0 and item.quantity > 0:
        item_weight = item.total_weight_kg / item.quantity
    if item_weight <= 0:
        item_weight = item.total_weight_kg

    categories = sorted(
        weight_category_options(settings),
        key=lambda row: _float_or_default(row.get("min_kg"), 0.0),
        reverse=True,
    )
    for category in categories:
        min_kg = _float_or_default(category.get("min_kg"), 0.0)
        max_value = category.get("max_kg")
        max_kg = None if max_value in {None, ""} else _float_or_default(max_value, 0.0)
        if item_weight >= min_kg and (max_kg is None or item_weight <= max_kg):
            return str(category.get("name", "")), _float_or_default(category.get("labor_multiplier"), 1.0)
    return "", 1.0


def contract_size_for_mass(total_mass_kg: float, settings: PricingSettings) -> tuple[str, float]:
    total_mass_t = total_mass_kg / 1000.0
    categories = sorted(
        contract_size_options(settings),
        key=lambda row: _float_or_default(row.get("min_t"), 0.0),
        reverse=True,
    )
    for category in categories:
        min_t = _float_or_default(category.get("min_t"), 0.0)
        max_value = category.get("max_t")
        max_t = None if max_value in {None, ""} else _float_or_default(max_value, 0.0)
        if total_mass_t >= min_t and (max_t is None or total_mass_t <= max_t):
            return str(category.get("name", "")), _float_or_default(category.get("labor_multiplier"), 1.0)
    return "", 1.0


def _float_or_default(value: object, default: float) -> float:
    try:
        return float(value)
    except (TypeError, ValueError):
        return default
