"""Analyse et génération exécutées dans Pyodide."""
import json
import math
from collections import defaultdict
from copy import copy
from decimal import Decimal, ROUND_HALF_UP

from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

from workbook_schema import *  # Réexporte les helpers utilisés par les tests et Pyodide.


def analyse(master_path, source_path, selected_year=None, selected_month=None):
    master_workbook = load_workbook(master_path, data_only=False)
    source_workbook = load_workbook(source_path, data_only=True)
    master_sheet, source_sheet = master_workbook.active, source_workbook.active
    detected_year, detected_month = source_period(source_sheet)
    if selected_year is not None or selected_month is not None:
        year, month = int(selected_year), int(selected_month)
        if (year, month) != (detected_year, detected_month):
            raise ValueError(f"La période sélectionnée ({MONTH_NAMES[month].capitalize()} {year}) ne correspond pas à la date de l’export ({MONTH_NAMES[detected_month].capitalize()} {year}).")
    else:
        year, month = detected_year, detected_month

    periods = ensure_target_period(master_sheet, year, month)
    if (year - 1, month) not in periods:
        raise ValueError(f"La colonne {MONTH_NAMES[month]} {year - 1} est absente du fichier Mère.")

    masters, sources = read_master(master_sheet), read_source(source_sheet)
    target_columns = periods[(year, month)]
    populated_rows = [
        record for record in masters
        if master_sheet.cell(record["masterRow"], target_columns["clients"]).value is not None
        or master_sheet.cell(record["masterRow"], target_columns["revenue"]).value is not None
    ]
    if populated_rows:
        return {
            "year": year, "month": month, "periodLabel": f"{MONTH_NAMES[month].capitalize()} {year}",
            "periodStatus": "existing", "populatedRows": len(populated_rows),
            "summary": summary(masters, sources), "resolutions": [], "issues": [],
        }

    by_key, by_city = defaultdict(list), defaultdict(list)
    for source in sources:
        by_key[source["key"]].append(source)
        by_city[normalise(source["city"])].append(source)

    resolutions, issues = [], []
    for master in masters:
        exact = by_key[master["key"]]
        household_match = [candidate for candidate in exact if same_number(candidate["households"], master["households"])]
        if len(exact) == 1:
            resolutions.append({"masterRow": master["masterRow"], "type": "source", "sourceRow": exact[0]["sourceRow"]})
        elif len(household_match) == 1:
            resolutions.append({"masterRow": master["masterRow"], "type": "source", "sourceRow": household_match[0]["sourceRow"]})
        else:
            candidates = exact or by_city[normalise(master["city"])]
            issues.append({
                "masterRow": master["masterRow"], "city": master["city"], "zone": master["zone"],
                "masterHouseholds": master["households"], "type": "choice" if candidates else "manual",
                "reason": "Plusieurs lignes ont été trouvées : choisissez la bonne zone." if candidates else "Aucune ligne correspondante : saisissez les données à intégrer.",
                "candidates": [public_record(candidate) for candidate in candidates],
            })

    automatic_rows = {item["masterRow"] for item in resolutions}
    automatic_cities = {normalise(record["city"]) for record in masters if record["masterRow"] in automatic_rows}
    return {
        "year": year, "month": month, "periodLabel": f"{MONTH_NAMES[month].capitalize()} {year}",
        "periodStatus": "ready",
        "summary": summary(masters, sources, len(resolutions), len(issues), len(automatic_cities)),
        "resolutions": resolutions, "issues": issues,
    }


def summary(masters, sources, automatic=0, needs_review=0, automatic_cities=0):
    return {
        "masterZones": len(masters),
        "masterCities": len({normalise(record["city"]) for record in masters}),
        "sourceZones": len(sources),
        "automatic": automatic,
        "needsReview": needs_review,
        "automaticCities": automatic_cities,
    }


def whole_percentage(rate):
    """Arrondit le taux tel qu'il est affiché : dixième de % puis % entier."""
    value = as_number(rate)
    if value is None:
        return None
    decimal_value = Decimal(str(value))
    percentage = decimal_value * 100 if abs(decimal_value) <= 1 else decimal_value
    displayed_tenth = percentage.quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
    return int(displayed_tenth.quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def rounded_rate(rate):
    percentage = whole_percentage(rate)
    return None if percentage is None else percentage / 100


def rate_group(current_rate, previous_rate):
    current_percentage, previous_percentage = whole_percentage(current_rate), whole_percentage(previous_rate)
    if current_percentage is None or previous_percentage is None or current_percentage == previous_percentage:
        return 0
    return 1 if current_percentage > previous_percentage else 2


def rate_fill(current_rate, previous_rate):
    colors = {0: "FFFFFF", 1: "C6EFCE", 2: "FFC7CE"}
    return PatternFill(fill_type="solid", fgColor=colors[rate_group(current_rate, previous_rate)])


def comparable_rate(values_sheet, row, columns):
    rate = as_number(values_sheet.cell(row, columns["rate"]).value)
    if rate is not None:
        return rate
    clients = as_number(values_sheet.cell(row, columns["clients"]).value)
    households = as_number(values_sheet.cell(row, columns["households"]).value)
    return clients / households if clients is not None and households not in (None, 0) else None


def rate_sort_key(current_rate, previous_rate, city="", zone=""):
    percentage = whole_percentage(current_rate)
    return rate_group(current_rate, previous_rate), float("inf") if percentage is None else percentage, normalise(city), normalise(zone)


def clear_previous_year_fills(sheet, previous_year_columns):
    for record in read_master(sheet):
        for field in ("households", "clients", "revenue", "rate", "share"):
            sheet.cell(record["masterRow"], previous_year_columns[field]).fill = PatternFill(fill_type=None)


def sort_rows_by_rate_group(sheet, target_columns, comparison_sheet, previous_year_columns):
    records = read_master(sheet)
    ordered = sorted(records, key=lambda record: rate_sort_key(
        as_number(sheet.cell(record["masterRow"], target_columns["rate"]).value),
        comparable_rate(comparison_sheet, record["masterRow"], previous_year_columns),
        record["city"], record["zone"],
    ))
    if ordered == records:
        return

    snapshots = {
        record["masterRow"]: [
            (sheet.cell(record["masterRow"], column).value, copy(sheet.cell(record["masterRow"], column)._style),
             copy(sheet.cell(record["masterRow"], column).comment) if sheet.cell(record["masterRow"], column).comment else None,
             copy(sheet.cell(record["masterRow"], column).hyperlink) if sheet.cell(record["masterRow"], column).hyperlink else None)
            for column in range(1, sheet.max_column + 1)
        ]
        for record in records
    }
    for destination_record, source_record in zip(records, ordered):
        for column, (value, style, comment, hyperlink) in enumerate(snapshots[source_record["masterRow"]], start=1):
            destination = sheet.cell(destination_record["masterRow"], column)
            destination.value = Translator(value, origin=f"{get_column_letter(column)}{source_record['masterRow']}").translate_formula(destination.coordinate) if isinstance(value, str) and value.startswith("=") else value
            destination._style, destination.comment, destination._hyperlink = style, comment, hyperlink


def resolution_values(resolution, sources):
    if resolution.get("type") == "source":
        source_row = int(resolution.get("sourceRow", 0))
        if source_row not in sources:
            raise ValueError("Une ligne source sélectionnée n’existe plus dans le fichier importé.")
        return sources[source_row]
    if resolution.get("type") == "manual":
        values = {name: as_number(resolution.get(name)) for name in ("households", "clients", "revenue", "rate", "share")}
        if any(value is None for value in values.values()):
            raise ValueError("Toutes les valeurs manuelles doivent être renseignées.")
        return values
    raise ValueError("Une résolution est invalide.")


def generate(master_path, source_path, resolution_data, selected_year=None, selected_month=None, output_path=None):
    report = analyse(master_path, source_path, selected_year, selected_month)
    if report["periodStatus"] == "existing":
        raise ValueError("La génération est bloquée : cette période est déjà intégrée dans le fichier Mère.")
    master_workbook = load_workbook(master_path, data_only=False)
    master_values_workbook = load_workbook(master_path, data_only=True)
    source_workbook = load_workbook(source_path, data_only=True)
    master_sheet, master_values_sheet, source_sheet = master_workbook.active, master_values_workbook.active, source_workbook.active
    periods = ensure_target_period(master_sheet, report["year"], report["month"])
    target, previous_year_columns = periods[(report["year"], report["month"])], periods[(report["year"] - 1, report["month"])]
    clear_previous_year_fills(master_sheet, previous_year_columns)
    comparison_periods = master_periods(master_values_sheet)
    comparison_previous_year_columns = comparison_periods.get((report["year"] - 1, report["month"]), previous_year_columns)
    sources = {record["sourceRow"]: record for record in read_source(source_sheet)}
    resolutions = {int(item["masterRow"]): item for item in resolution_data}
    expected_rows = {item["masterRow"] for item in report["resolutions"]} | {item["masterRow"] for item in report["issues"]}
    if expected_rows - set(resolutions):
        raise ValueError("Certaines correspondances n’ont pas été renseignées.")

    for master_row in expected_rows:
        values = resolution_values(resolutions[master_row], sources)
        current_rate = rounded_rate(values["rate"])
        for field in ("households", "clients", "revenue"):
            master_sheet.cell(master_row, target[field]).value = values[field]
        master_sheet.cell(master_row, target["rate"]).value = current_rate
        master_sheet.cell(master_row, target["share"]).value = values["share"] / 100
        master_sheet.cell(master_row, target["change"]).value = f"={get_column_letter(target['clients'])}{master_row}-{get_column_letter(previous_year_columns['clients'])}{master_row}"
        master_sheet.cell(master_row, target["rate"]).fill = rate_fill(current_rate, comparable_rate(master_values_sheet, master_row, comparison_previous_year_columns))

    sort_rows_by_rate_group(master_sheet, target, master_values_sheet, comparison_previous_year_columns)
    try:
        master_workbook.calculation.fullCalcOnLoad = True
        master_workbook.calculation.forceFullCalc = True
    except AttributeError:
        pass
    output_path = output_path or "/tmp/gestion_clients_mis_a_jour.xlsx"
    master_workbook.save(output_path)
    return {"outputPath": output_path, "fileName": f"Gestion_clients_{MONTH_NAMES[report['month']]}_{report['year']}.xlsx", "written": len(expected_rows), "periodLabel": report["periodLabel"]}


def process_request(arguments_json):
    arguments = json.loads(arguments_json)
    action = arguments.pop("action")
    for received_name, expected_name in (("year", "selected_year"), ("month", "selected_month")):
        if received_name not in arguments:
            continue
        received_value = arguments.pop(received_name)
        if expected_name in arguments and arguments[expected_name] != received_value:
            raise ValueError("La période transmise est incohérente.")
        arguments[expected_name] = received_value
    if action == "analyse":
        result = analyse(**arguments)
    elif action == "generate":
        result = generate(**arguments)
    else:
        raise ValueError("Action inconnue.")
    return json.dumps(result, ensure_ascii=False)
