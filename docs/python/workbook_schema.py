"""Lecture et structuration générique des classeurs Excel."""
import math
import re
import unicodedata
from copy import copy

from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter


MONTHS = {
    "janvier": 1, "fevrier": 2, "mars": 3, "avril": 4, "mai": 5,
    "juin": 6, "juillet": 7, "aout": 8, "septembre": 9,
    "octobre": 10, "novembre": 11, "decembre": 12,
}
MONTH_NAMES = ["", "janvier", "février", "mars", "avril", "mai", "juin", "juillet", "août", "septembre", "octobre", "novembre", "décembre"]


def normalise(value):
    text = "" if value is None else str(value).strip().casefold()
    text = "".join(char for char in unicodedata.normalize("NFD", text) if unicodedata.category(char) != "Mn")
    return re.sub(r"[^a-z0-9]", "", text)


def as_number(value):
    if value is None or value == "":
        return None
    try:
        result = float(value)
        return int(result) if result.is_integer() else result
    except (TypeError, ValueError):
        return None


def same_number(left, right):
    left, right = as_number(left), as_number(right)
    return left is not None and right is not None and math.isclose(left, right, rel_tol=0, abs_tol=0.01)


def is_non_irisee(city, iris):
    return not iris or normalise(iris) == normalise(f"{city} (commune non irisée)")


def zone_key(city, iris):
    city_key = normalise(city)
    return city_key, city_key if is_non_irisee(city, iris) else normalise(iris)


def public_record(record):
    return {
        "sourceRow": record["sourceRow"], "city": record["city"], "zone": record["zone"],
        "households": record["households"], "clients": record["clients"],
        "revenue": record["revenue"], "rate": record["rate"], "share": record["share"],
    }


def merged_anchor(sheet, row, column):
    """Retourne la cellule porteuse d'une valeur dans une zone fusionnée."""
    for merged_range in sheet.merged_cells.ranges:
        if merged_range.min_row <= row <= merged_range.max_row and merged_range.min_col <= column <= merged_range.max_col:
            return sheet.cell(merged_range.min_row, merged_range.min_col)
    return sheet.cell(row, column)


def merged_value(sheet, row, column):
    return merged_anchor(sheet, row, column).value


def source_period(sheet):
    for row in sheet.iter_rows(min_row=1, max_row=min(sheet.max_row, 20), values_only=True):
        for value in row:
            text = normalise(value)
            match = re.search(r"(janvier|fevrier|mars|avril|mai|juin|juillet|aout|septembre|octobre|novembre|decembre)(20\d{2})", text)
            if match:
                return int(match.group(2)), MONTHS[match.group(1)]
    raise ValueError("Date introuvable dans le fichier de taux de pénétration.")


def source_columns(sheet):
    for row_index in range(1, min(sheet.max_row, 30) + 1):
        labels = {normalise(sheet.cell(row_index, column).value): column for column in range(1, sheet.max_column + 1)}
        if "commune" in labels and "nbclientsporteurs" in labels:
            return row_index, {
                "city": labels["commune"], "zone": labels.get("iris"), "clients": labels["nbclientsporteurs"],
                "revenue": labels.get("caporteursdelazone"), "share": labels.get("partducaporteursglobal"),
                "households": labels.get("nbmenages"), "rate": labels.get("tauxdepenetration"),
            }
    raise ValueError("Les colonnes attendues sont introuvables dans le fichier de taux de pénétration.")


def read_source(sheet):
    header_row, columns = source_columns(sheet)
    records = []
    for row in range(header_row + 1, sheet.max_row + 1):
        city = sheet.cell(row, columns["city"]).value
        if city is None or str(city).strip() == "":
            continue
        record = {"sourceRow": row, "city": str(city).strip(), "zone": sheet.cell(row, columns["zone"]).value if columns["zone"] else None}
        for name in ("clients", "revenue", "share", "households", "rate"):
            record[name] = as_number(sheet.cell(row, columns[name]).value) if columns[name] else None
        record["zone"] = "" if record["zone"] is None else str(record["zone"]).strip()
        record["key"] = zone_key(record["city"], record["zone"])
        records.append(record)
    return records


def master_periods(sheet):
    periods = {}
    for column in range(1, sheet.max_column + 1):
        if normalise(merged_value(sheet, 3, column)) != "nbremenages":
            continue
        month = normalise(merged_value(sheet, 1, column))
        year = as_number(merged_value(sheet, 2, column))
        if month in MONTHS and year:
            periods[(int(year), MONTHS[month])] = {
                "households": column, "clients": column + 1, "revenue": column + 2,
                "rate": column + 3, "share": column + 4, "change": column + 5,
            }
    return periods


def read_master(sheet):
    records = []
    for row in range(4, sheet.max_row + 1):
        city = sheet.cell(row, 1).value
        city_text = "" if city is None else str(city).strip()
        if not city_text or normalise(city_text) == "total" or normalise(city_text).startswith("evolution"):
            continue
        zone = sheet.cell(row, 2).value
        record = {"masterRow": row, "city": city_text, "zone": "" if zone is None else str(zone).strip(), "households": as_number(sheet.cell(row, 5).value)}
        record["key"] = zone_key(record["city"], record["zone"])
        records.append(record)
    return records


def previous_month(year, month):
    return (year - 1, 12) if month == 1 else (year, month - 1)


def next_month(year, month):
    return (year + 1, 1) if month == 12 else (year, month + 1)


def copy_column_layout(sheet, source_column, destination_column, data_rows, copy_data=False):
    """Copie présentation, formules et, si demandé, données du bloc N-1."""
    source_letter = get_column_letter(source_column)
    destination_letter = get_column_letter(destination_column)
    source_dimension = sheet.column_dimensions[source_letter]
    destination_dimension = sheet.column_dimensions[destination_letter]
    destination_dimension.width = source_dimension.width
    destination_dimension.hidden = source_dimension.hidden
    for row in range(1, sheet.max_row + 1):
        source = sheet.cell(row, source_column)
        destination = sheet.cell(row, destination_column)
        if source.has_style:
            destination._style = copy(source._style)
        if source.comment:
            destination.comment = copy(source.comment)
        if isinstance(source.value, str) and source.value.startswith("="):
            destination.value = Translator(source.value, origin=source.coordinate).translate_formula(destination.coordinate)
        elif copy_data and row in data_rows:
            destination.value = source.value


def copy_month_header_style(sheet, source_column, destination_column):
    """Réplique le cartouche du mois, même si la colonne source est dans une fusion."""
    source = merged_anchor(sheet, 1, source_column)
    destination = sheet.cell(1, destination_column)
    if source.has_style:
        destination._style = copy(source._style)
    if source.comment:
        destination.comment = copy(source.comment)
    alignment = copy(source.alignment)
    alignment.horizontal = "center"
    alignment.vertical = "center"
    destination.alignment = alignment


def append_period(sheet, periods, year, month):
    """Ajoute le prochain mois à droite, en reprenant la mise en forme du mois précédent."""
    latest_period = max(periods)
    if (year, month) != next_month(*latest_period):
        expected_year, expected_month = next_month(*latest_period)
        raise ValueError(
            f"La période {MONTH_NAMES[month]} {year} ne peut pas être ajoutée automatiquement : "
            f"le prochain mois attendu est {MONTH_NAMES[expected_month]} {expected_year}."
        )

    data_rows = {record["masterRow"] for record in read_master(sheet)}
    current_template = periods[latest_period]
    prior_year_period = (latest_period[0] - 1, latest_period[1])
    start_column = max(column for mapping in periods.values() for column in mapping.values()) + 1
    prior_year = year - 1
    prior_period = (prior_year, month)
    prior_exists = prior_period in periods
    prior_template = periods.get(prior_period, periods.get(prior_year_period, current_template))
    previous_fields = ("households", "clients", "revenue", "rate", "share")
    current_fields = (*previous_fields, "change")

    for offset, field in enumerate(previous_fields):
        copy_column_layout(sheet, prior_template[field], start_column + offset, data_rows, copy_data=prior_exists)
    current_start = start_column + len(previous_fields)
    for offset, field in enumerate(current_fields):
        copy_column_layout(sheet, current_template[field], current_start + offset, data_rows)

    for row in data_rows:
        clear_start = current_start if prior_exists else start_column
        for column in range(clear_start, current_start + len(current_fields)):
            sheet.cell(row, column).value = None

    month_title = MONTH_NAMES[month].upper()
    sheet.merge_cells(start_row=1, start_column=start_column, end_row=1, end_column=current_start + len(current_fields) - 1)
    copy_month_header_style(sheet, current_template["households"], start_column)
    sheet.cell(1, start_column).value = month_title
    sheet.merge_cells(start_row=2, start_column=start_column, end_row=2, end_column=current_start - 1)
    sheet.cell(2, start_column).value = prior_year
    for offset, label in enumerate(("Nbre ménages", "Nbre porteurs", "CA porteurs", "Taux de pénétration", "%CA")):
        sheet.cell(3, start_column + offset).value = label

    sheet.merge_cells(start_row=2, start_column=current_start, end_row=2, end_column=current_start + len(current_fields) - 1)
    sheet.cell(2, current_start).value = year
    for offset, label in enumerate(("Nbre ménages", "Nbre porteurs", "CA porteurs", "Taux de pénétration", "%CA", "Écart N-1")):
        sheet.cell(3, current_start + offset).value = label
    return master_periods(sheet)


def ensure_target_period(sheet, year, month):
    """Retourne les périodes du classeur, en ajoutant uniquement le prochain mois absent."""
    periods = master_periods(sheet)
    return periods if (year, month) in periods else append_period(sheet, periods, year, month)
