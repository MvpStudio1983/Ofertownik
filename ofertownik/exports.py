from __future__ import annotations

from pathlib import Path

from .calculator import calculate_item, calculate_totals
from .models import OfferItem, OfferMeta, PricingSettings


def money(value: float, currency: str = "PLN") -> str:
    return f"{value:,.2f} {currency}".replace(",", " ")


def number(value: float, suffix: str = "") -> str:
    return f"{value:,.2f}{suffix}".replace(",", " ")


def export_docx(path: str | Path, meta: OfferMeta, settings: PricingSettings, items: list[OfferItem]) -> Path:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Cm, Pt

    output = Path(path)
    totals = calculate_totals(items, settings)
    document = Document()
    section = document.sections[0]
    section.left_margin = Cm(1.8)
    section.right_margin = Cm(1.8)
    section.top_margin = Cm(1.6)
    section.bottom_margin = Cm(1.6)

    title = document.add_heading("Oferta wykonania konstrukcji stalowej", level=1)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle = document.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.add_run(meta.project_name or "Projekt bez nazwy").bold = True

    document.add_heading("Dane oferty", level=2)
    meta_table = document.add_table(rows=0, cols=4)
    meta_table.style = "Table Grid"
    for label, value, label2, value2 in [
        ("Nr oferty", meta.offer_no, "Data", meta.calculation_date),
        ("Klient", meta.client_name, "Waluta", meta.currency),
        ("Przygotowal/a", meta.prepared_by, "Projekt", meta.project_name),
    ]:
        row = meta_table.add_row().cells
        row[0].text = label
        row[1].text = value
        row[2].text = label2
        row[3].text = value2

    document.add_heading("Podsumowanie kalkulacji", level=2)
    summary = document.add_table(rows=1, cols=3)
    summary.style = "Table Grid"
    summary.rows[0].cells[0].text = "Pozycja"
    summary.rows[0].cells[1].text = "Jednostka"
    summary.rows[0].cells[2].text = "Wartosc"
    for label, unit, value in [
        ("Masa konstrukcji", "kg", number(totals.total_mass_kg)),
        ("Ilosc elementow", "szt.", number(totals.total_quantity)),
        ("Wielkosc kontraktu", "", totals.contract_size_category),
        ("Mnoznik kontraktu RBG", "", number(totals.contract_labor_multiplier)),
        ("Pracochlonnosc", "rbg", number(totals.total_labor_hours)),
        ("Klasa wykonania", "", settings.execution_class),
        ("Koszt materialu", meta.currency, money(totals.material_cost, meta.currency)),
        ("Koszt produkcji", meta.currency, money(totals.labor_cost, meta.currency)),
        ("Zabezpieczenie antykorozyjne", meta.currency, money(totals.corrosion_cost, meta.currency)),
        ("Badania NDT", meta.currency, money(totals.ndt_cost, meta.currency)),
        ("Technologie materialowe", meta.currency, money(totals.technology_cost, meta.currency)),
        ("Transport", meta.currency, money(totals.transport_cost, meta.currency)),
        ("Pozostale koszty dodatkowe i stale", meta.currency, money(totals.item_extra_cost + totals.fixed_costs - totals.transport_cost, meta.currency)),
        ("Cena ofertowa netto", meta.currency, money(totals.net_price, meta.currency)),
        ("VAT", meta.currency, money(totals.vat_value, meta.currency)),
        ("Cena brutto", meta.currency, money(totals.gross_price, meta.currency)),
        ("Cena netto za kg", f"{meta.currency}/kg", number(totals.net_per_kg)),
    ]:
        row = summary.add_row().cells
        row[0].text = label
        row[1].text = unit
        row[2].text = value

    document.add_heading("Zakres i zalozenia", level=2)
    document.add_paragraph(meta.scope)
    document.add_paragraph(meta.notes)
    document.add_paragraph(
        f"Klasa wykonania: {settings.execution_class}. Zakres NDT: "
        f"VT {number(totals.ndt_vt_qty)} pkt, PT {number(totals.ndt_pt_qty)} pkt, "
        f"UT {number(totals.ndt_ut_qty)} pkt, RT {number(totals.ndt_rt_qty)} pkt."
    )
    if totals.special_steel_grades and settings.technology_enabled:
        document.add_paragraph(
            "W kalkulacji uwzgledniono koszt uzyskania technologii dla gatunkow: "
            + ", ".join(totals.special_steel_grades)
            + "."
        )
    elif totals.special_steel_grades:
        document.add_paragraph(
            "Wykryto gatunki wymagajace technologii: "
            + ", ".join(totals.special_steel_grades)
            + ", ale koszt technologii nie zostal doliczony zgodnie z ustawieniem kalkulacji."
        )
    if settings.transport_items:
        document.add_paragraph("Transport: " + _transport_description(settings.transport_items) + ".")
    for text in [
        "Cena zostala skalkulowana na podstawie danych wprowadzonych do aplikacji oraz wczytanej listy strukturalnej.",
        "Oferta nie obejmuje prac projektowych, montazu ani transportu, jezeli nie wskazano ich w kosztach stalych.",
        "Zmiana masy, gatunku stali, zabezpieczenia lub zakresu moze wymagac rekalkulacji.",
        "Termin realizacji do potwierdzenia po akceptacji oferty i dokumentacji.",
    ]:
        document.add_paragraph(text, style="List Number")

    if items:
        document.add_heading("Pozycje kalkulacji", level=2)
        table = document.add_table(rows=1, cols=10)
        table.style = "Table Grid"
        for cell, header in zip(
            table.rows[0].cells,
            ["Lp", "Grupa", "Opis", "Profil/material", "Ilosc", "Masa kg", "Klasa wag.", "RBG", "Material", "Zabezp."],
        ):
            cell.text = header
        for index, item in enumerate(items, start=1):
            calc = calculate_item(item, settings)
            row = table.add_row().cells
            row[0].text = str(index)
            row[1].text = item.group
            row[2].text = item.description
            row[3].text = item.profile_material
            row[4].text = number(item.quantity)
            row[5].text = number(item.total_weight_kg)
            row[6].text = calc.weight_category
            row[7].text = number(calc.labor_hours)
            row[8].text = money(calc.material_cost, meta.currency)
            row[9].text = money(calc.corrosion_cost, meta.currency)

    document.add_paragraph("\nPodpis: ______________________________")
    for paragraph in document.paragraphs:
        for run in paragraph.runs:
            run.font.name = "Calibri"
            run.font.size = Pt(10)
    document.save(output)
    return output


def export_pdf(path: str | Path, meta: OfferMeta, settings: PricingSettings, items: list[OfferItem]) -> Path:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    output = Path(path)
    _register_pdf_font()
    font_name = "Arial" if "Arial" in pdfmetrics.getRegisteredFontNames() else "Helvetica"
    styles = getSampleStyleSheet()
    for style_name in ["Title", "Heading1", "Heading2", "Normal", "BodyText"]:
        styles[style_name].fontName = font_name

    totals = calculate_totals(items, settings)
    doc = SimpleDocTemplate(
        str(output),
        pagesize=A4,
        leftMargin=1.5 * cm,
        rightMargin=1.5 * cm,
        topMargin=1.4 * cm,
        bottomMargin=1.4 * cm,
    )
    story: list[Any] = []
    story.append(Paragraph("Oferta wykonania konstrukcji stalowej", styles["Title"]))
    story.append(Paragraph(meta.project_name or "Projekt bez nazwy", styles["Heading2"]))
    story.append(Spacer(1, 0.25 * cm))

    meta_data = [
        ["Nr oferty", meta.offer_no, "Data", meta.calculation_date],
        ["Klient", meta.client_name, "Waluta", meta.currency],
        ["Przygotowal/a", meta.prepared_by, "Projekt", meta.project_name],
    ]
    story.append(_styled_table(meta_data, font_name))
    story.append(Spacer(1, 0.35 * cm))

    story.append(Paragraph("Podsumowanie kalkulacji", styles["Heading2"]))
    summary_data = [["Pozycja", "Jednostka", "Wartosc"]]
    summary_data.extend(
        [
            ["Masa konstrukcji", "kg", number(totals.total_mass_kg)],
            ["Ilosc elementow", "szt.", number(totals.total_quantity)],
            ["Wielkosc kontraktu", "", totals.contract_size_category],
            ["Mnoznik kontraktu RBG", "", number(totals.contract_labor_multiplier)],
            ["Pracochlonnosc", "rbg", number(totals.total_labor_hours)],
            ["Klasa wykonania", "", settings.execution_class],
            ["Koszt materialu", meta.currency, money(totals.material_cost, meta.currency)],
            ["Koszt produkcji", meta.currency, money(totals.labor_cost, meta.currency)],
            ["Zabezpieczenie antykorozyjne", meta.currency, money(totals.corrosion_cost, meta.currency)],
            ["Badania NDT", meta.currency, money(totals.ndt_cost, meta.currency)],
            ["Technologie materialowe", meta.currency, money(totals.technology_cost, meta.currency)],
            ["Transport", meta.currency, money(totals.transport_cost, meta.currency)],
            ["Pozostale koszty dodatkowe i stale", meta.currency, money(totals.item_extra_cost + totals.fixed_costs - totals.transport_cost, meta.currency)],
            ["Cena ofertowa netto", meta.currency, money(totals.net_price, meta.currency)],
            ["VAT", meta.currency, money(totals.vat_value, meta.currency)],
            ["Cena brutto", meta.currency, money(totals.gross_price, meta.currency)],
            ["Cena netto za kg", f"{meta.currency}/kg", number(totals.net_per_kg)],
        ]
    )
    story.append(_styled_table(summary_data, font_name, header=True))
    story.append(Spacer(1, 0.35 * cm))

    story.append(Paragraph("Zakres i zalozenia", styles["Heading2"]))
    story.append(Paragraph(meta.scope, styles["BodyText"]))
    story.append(Paragraph(meta.notes, styles["BodyText"]))
    story.append(
        Paragraph(
            f"Klasa wykonania: {settings.execution_class}. Zakres NDT: "
            f"VT {number(totals.ndt_vt_qty)} pkt, PT {number(totals.ndt_pt_qty)} pkt, "
            f"UT {number(totals.ndt_ut_qty)} pkt, RT {number(totals.ndt_rt_qty)} pkt.",
            styles["BodyText"],
        )
    )
    if totals.special_steel_grades and settings.technology_enabled:
        story.append(
            Paragraph(
                "Uwzgledniono koszt uzyskania technologii dla gatunkow: "
                + ", ".join(totals.special_steel_grades)
                + ".",
                styles["BodyText"],
            )
        )
    elif totals.special_steel_grades:
        story.append(
            Paragraph(
                "Wykryto gatunki wymagajace technologii: "
                + ", ".join(totals.special_steel_grades)
                + ", ale koszt technologii nie zostal doliczony zgodnie z ustawieniem kalkulacji.",
                styles["BodyText"],
            )
        )
    if settings.transport_items:
        story.append(Paragraph("Transport: " + _transport_description(settings.transport_items) + ".", styles["BodyText"]))
    story.append(Spacer(1, 0.35 * cm))

    if items:
        story.append(Paragraph("Pozycje kalkulacji", styles["Heading2"]))
        rows = [["Lp", "Grupa", "Opis", "Ilosc", "Masa kg", "Klasa wag.", "RBG", "Material", "Zabezp."]]
        for index, item in enumerate(items, start=1):
            calc = calculate_item(item, settings)
            rows.append(
                [
                    str(index),
                    item.group[:20],
                    item.description[:32],
                    number(item.quantity),
                    number(item.total_weight_kg),
                    calc.weight_category[:24],
                    number(calc.labor_hours),
                    money(calc.material_cost, meta.currency),
                    money(calc.corrosion_cost, meta.currency),
                ]
            )
        table = Table(rows, repeatRows=1, colWidths=[0.6 * cm, 1.8 * cm, 3.2 * cm, 1.2 * cm, 1.5 * cm, 2.4 * cm, 1.2 * cm, 1.8 * cm, 1.8 * cm])
        table.setStyle(_table_style(font_name, header=True, small=True))
        story.append(table)

    story.append(Spacer(1, 0.5 * cm))
    story.append(Paragraph("Podpis: ______________________________", styles["BodyText"]))
    doc.build(story)
    return output


def _register_pdf_font() -> None:
    candidates = [
        Path(r"C:\Windows\Fonts\arial.ttf"),
        Path(r"C:\Windows\Fonts\calibri.ttf"),
        Path(r"C:\Windows\Fonts\DejaVuSans.ttf"),
    ]
    for candidate in candidates:
        if candidate.exists():
            try:
                pdfmetrics.registerFont(TTFont("Arial", str(candidate)))
                return
            except Exception:
                continue


def _transport_description(items: list[dict[str, object]]) -> str:
    parts: list[str] = []
    for item in items:
        transport_type = str(item.get("type", ""))
        quantity = item.get("quantity", 0)
        unit_cost = item.get("unit_cost", 0)
        try:
            quantity_value = float(quantity)
        except (TypeError, ValueError):
            quantity_value = 0.0
        try:
            unit_cost_value = float(unit_cost)
        except (TypeError, ValueError):
            unit_cost_value = 0.0
        parts.append(f"{number(quantity_value)} x {transport_type} ({number(unit_cost_value)} zl)")
    return "; ".join(parts)


def _styled_table(data: list[list[str]], font_name: str, header: bool = False) -> Table:
    from reportlab.platypus import Table

    table = Table(data, hAlign="LEFT")
    table.setStyle(_table_style(font_name, header=header))
    return table


def _table_style(font_name: str, header: bool = False, small: bool = False) -> TableStyle:
    from reportlab.lib import colors
    from reportlab.platypus import TableStyle

    size = 7 if small else 9
    commands: list[tuple[Any, ...]] = [
        ("FONTNAME", (0, 0), (-1, -1), font_name),
        ("FONTSIZE", (0, 0), (-1, -1), size),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#C8CDD6")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
    ]
    if header:
        commands.extend(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F3A5F")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), font_name),
            ]
        )
    return TableStyle(commands)
