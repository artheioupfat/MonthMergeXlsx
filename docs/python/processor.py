"""Traitement Excel exécuté dans Pyodide, directement dans le navigateur."""
import json
import math
import re
import unicodedata
from collections import defaultdict
from copy import copy
from decimal import Decimal, ROUND_HALF_UP

from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.styles import PatternFill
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


def merged_value(sheet, row, column):
    return merged_anchor(sheet, row, column).value


def merged_anchor(sheet, row, column):
    """Retourne la cellule porteuse d'une valeur dans une zone fusionnée."""
    for merged_range in sheet.merged_cells.ranges:
        if merged_range.min_row <= row <= merged_range.max_row and merged_range.min_col <= column <= merged_range.max_col:
            return sheet.cell(merged_range.min_row, merged_range.min_col)
    return sheet.cell(row, column)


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
        raise ValueError(
            f"La période {MONTH_NAMES[month]} {year} ne peut pas être ajoutée automatiquement : "
            f"le prochain mois attendu est {MONTH_NAMES[next_month(*latest_period)[1]]} {next_month(*latest_period)[0]}."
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

    # Chaque mois est toujours ajouté sous la forme N-1 / N, dans cet ordre.
    # Lorsqu'il existe déjà, N-1 est repris dans le nouveau couple mensuel.
    for offset, field in enumerate(previous_fields):
        copy_column_layout(sheet, prior_template[field], start_column + offset, data_rows, copy_data=prior_exists)
    current_start = start_column + len(previous_fields)

    for offset, field in enumerate(current_fields):
        copy_column_layout(sheet, current_template[field], current_start + offset, data_rows)

    # Le mois N est toujours vide. Si N-1 n'existait pas, son bloc créé reste vide lui aussi.
    for row in data_rows:
        clear_start = current_start if prior_exists else start_column
        for column in range(clear_start, current_start + len(current_fields)):
            sheet.cell(row, column).value = None

    month_title = MONTH_NAMES[month].upper()
    sheet.merge_cells(start_row=1, start_column=start_column, end_row=1, end_column=current_start + len(current_fields) - 1)
    # La couleur de la ligne 1 provient toujours du cartouche de mois existant.
    # Le titre est centré au-dessus des deux blocs : année N-1 puis année N.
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
    if (year, month) in periods:
        return periods
    return append_period(sheet, periods, year, month)


def analyse(master_path, source_path, selected_year=None, selected_month=None):
    master_workbook = load_workbook(master_path, data_only=False)
    source_workbook = load_workbook(source_path, data_only=True)
    master_sheet, source_sheet = master_workbook.active, source_workbook.active
    detected_year, detected_month = source_period(source_sheet)
    if selected_year is not None or selected_month is not None:
        year, month = int(selected_year), int(selected_month)
        if (year, month) != (detected_year, detected_month):
            raise ValueError(f"La période sélectionnée ({MONTH_NAMES[month].capitalize()} {year}) ne correspond pas à la date de l’export ({MONTH_NAMES[detected_month].capitalize()} {detected_year}).")
    else:
        year, month = detected_year, detected_month
    periods = ensure_target_period(master_sheet, year, month)
    if (year - 1, month) not in periods:
        raise ValueError(f"La colonne {MONTH_NAMES[month]} {year - 1} est absente du fichier Mère.")

    masters, sources = read_master(master_sheet), read_source(source_sheet)
    populated_rows = [
        record for record in masters
        if master_sheet.cell(record["masterRow"], periods[(year, month)]["clients"]).value is not None
        or master_sheet.cell(record["masterRow"], periods[(year, month)]["revenue"]).value is not None
    ]
    if populated_rows:
        return {
            "year": year, "month": month, "periodLabel": f"{MONTH_NAMES[month].capitalize()} {year}",
            "periodStatus": "existing", "populatedRows": len(populated_rows),
            "summary": {"masterZones": len(masters), "masterCities": len({normalise(record["city"]) for record in masters}), "sourceZones": len(sources), "automatic": 0, "needsReview": 0, "automaticCities": 0},
            "resolutions": [], "issues": [],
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
            continue
        if len(household_match) == 1:
            resolutions.append({"masterRow": master["masterRow"], "type": "source", "sourceRow": household_match[0]["sourceRow"]})
            continue
        candidates = exact or by_city[normalise(master["city"])]
        issues.append({
            "masterRow": master["masterRow"], "city": master["city"], "zone": master["zone"],
            "masterHouseholds": master["households"], "type": "choice" if candidates else "manual",
            "reason": "Plusieurs lignes ont été trouvées : choisissez la bonne zone." if candidates else "Aucune ligne correspondante : saisissez les données à intégrer.",
            "candidates": [public_record(candidate) for candidate in candidates],
        })

    automatic_cities = {next(record["city"] for record in masters if record["masterRow"] == item["masterRow"]) for item in resolutions}
    return {
        "year": year, "month": month, "periodLabel": f"{MONTH_NAMES[month].capitalize()} {year}",
        "periodStatus": "ready",
        "summary": {"masterZones": len(masters), "masterCities": len({normalise(record["city"]) for record in masters}), "sourceZones": len(sources), "automatic": len(resolutions), "needsReview": len(issues), "automaticCities": len({normalise(city) for city in automatic_cities})},
        "resolutions": resolutions, "issues": issues,
    }


def whole_percentage(rate):
    """Arrondit le taux tel qu'il est affiché : dixième de % puis % entier."""
    value = as_number(rate)
    if value is None:
        return None
    decimal_value = Decimal(str(value))
    # Les exports rencontrés peuvent fournir un ratio (0,0247) ou un pourcentage (2,47).
    percentage = decimal_value * 100 if abs(decimal_value) <= 1 else decimal_value
    displayed_tenth = percentage.quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
    return int(displayed_tenth.quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def rounded_rate(rate):
    """Convertit un taux source en pourcentage entier stocké dans le fichier Mère."""
    percentage = whole_percentage(rate)
    return None if percentage is None else percentage / 100


def rate_group(current_rate, previous_rate):
    """Ordre demandé pour la restitution : blanc, vert, puis rouge."""
    current_percentage, previous_percentage = whole_percentage(current_rate), whole_percentage(previous_rate)
    if current_percentage is None or previous_percentage is None or current_percentage == previous_percentage:
        return 0
    return 1 if current_percentage > previous_percentage else 2


def rate_fill(current_rate, previous_rate):
    group = rate_group(current_rate, previous_rate)
    if group == 0:
        return PatternFill(fill_type="solid", fgColor="FFFFFF")
    if group == 1:
        return PatternFill(fill_type="solid", fgColor="C6EFCE")
    return PatternFill(fill_type="solid", fgColor="FFC7CE")


def comparable_rate(values_sheet, row, columns):
    """Lit le taux calculé ; si nécessaire, le reconstitue depuis porteurs/ménages."""
    rate = as_number(values_sheet.cell(row, columns["rate"]).value)
    if rate is not None:
        return rate
    clients = as_number(values_sheet.cell(row, columns["clients"]).value)
    households = as_number(values_sheet.cell(row, columns["households"]).value)
    return clients / households if clients is not None and households not in (None, 0) else None


def rate_sort_key(current_rate, previous_rate, city="", zone=""):
    """Classe par couleur, puis par taux entier croissant, puis par libellé."""
    percentage = whole_percentage(current_rate)
    return (
        rate_group(current_rate, previous_rate),
        float("inf") if percentage is None else percentage,
        normalise(city),
        normalise(zone),
    )


def clear_previous_year_fills(sheet, previous_year_columns):
    """Supprime les fonds de couleur des données du bloc N-1, sans toucher aux en-têtes."""
    for record in read_master(sheet):
        for field in ("households", "clients", "revenue", "rate", "share"):
            sheet.cell(record["masterRow"], previous_year_columns[field]).fill = PatternFill(fill_type=None)


def sort_rows_by_rate_group(sheet, target_columns, comparison_sheet, previous_year_columns):
    """Place les zones blanches, vertes puis rouges, chacune par taux croissant."""
    records = read_master(sheet)
    ordered = sorted(
        records,
        key=lambda record: rate_sort_key(
            as_number(sheet.cell(record["masterRow"], target_columns["rate"]).value),
            comparable_rate(comparison_sheet, record["masterRow"], previous_year_columns),
            record["city"],
            record["zone"],
        ),
    )
    if [record["masterRow"] for record in ordered] == [record["masterRow"] for record in records]:
        return

    snapshots = {}
    for record in records:
        row = record["masterRow"]
        snapshots[row] = [
            (sheet.cell(row, column).value, copy(sheet.cell(row, column)._style),
             copy(sheet.cell(row, column).comment) if sheet.cell(row, column).comment else None,
             copy(sheet.cell(row, column).hyperlink) if sheet.cell(row, column).hyperlink else None)
            for column in range(1, sheet.max_column + 1)
        ]

    for destination_record, source_record in zip(records, ordered):
        destination_row, source_row = destination_record["masterRow"], source_record["masterRow"]
        for column, (value, style, comment, hyperlink) in enumerate(snapshots[source_row], start=1):
            destination = sheet.cell(destination_row, column)
            if isinstance(value, str) and value.startswith("="):
                value = Translator(value, origin=f"{get_column_letter(column)}{source_row}").translate_formula(destination.coordinate)
            destination.value = value
            destination._style = style
            destination.comment = comment
            destination._hyperlink = hyperlink


def generate(master_path, source_path, resolution_data, selected_year=None, selected_month=None, output_path=None):
    report = analyse(master_path, source_path, selected_year, selected_month)
    if report["periodStatus"] == "existing":
        raise ValueError("La génération est bloquée : cette période est déjà intégrée dans le fichier Mère.")
    master_workbook = load_workbook(master_path, data_only=False)
    master_values_workbook = load_workbook(master_path, data_only=True)
    source_workbook = load_workbook(source_path, data_only=True)
    master_sheet, master_values_sheet, source_sheet = master_workbook.active, master_values_workbook.active, source_workbook.active
    periods = ensure_target_period(master_sheet, report["year"], report["month"])
    target = periods[(report["year"], report["month"])]
    previous_year_columns = periods[(report["year"] - 1, report["month"])]
    clear_previous_year_fills(master_sheet, previous_year_columns)
    comparison_periods = master_periods(master_values_sheet)
    comparison_previous_year_columns = comparison_periods.get((report["year"] - 1, report["month"]), previous_year_columns)
    sources = {record["sourceRow"]: record for record in read_source(source_sheet)}
    resolutions = {int(item["masterRow"]): item for item in resolution_data}
    expected_rows = {item["masterRow"] for item in report["resolutions"]} | {item["masterRow"] for item in report["issues"]}
    missing = expected_rows - set(resolutions)
    if missing:
        raise ValueError("Certaines correspondances n’ont pas été renseignées.")

    written = 0
    for master_row in expected_rows:
        resolution = resolutions[master_row]
        if resolution.get("type") == "source":
            source_row = int(resolution.get("sourceRow", 0))
            if source_row not in sources:
                raise ValueError("Une ligne source sélectionnée n’existe plus dans le fichier importé.")
            values = sources[source_row]
        elif resolution.get("type") == "manual":
            values = {name: as_number(resolution.get(name)) for name in ("households", "clients", "revenue", "rate", "share")}
            if any(values[name] is None for name in ("households", "clients", "revenue", "rate", "share")):
                raise ValueError("Toutes les valeurs manuelles doivent être renseignées.")
        else:
            raise ValueError("Une résolution est invalide.")

        master_sheet.cell(master_row, target["households"]).value = values["households"]
        master_sheet.cell(master_row, target["clients"]).value = values["clients"]
        master_sheet.cell(master_row, target["revenue"]).value = values["revenue"]
        current_rate = rounded_rate(values["rate"])
        master_sheet.cell(master_row, target["rate"]).value = current_rate
        # L'export source exprime cette part en points de pourcentage (ex. 0,18 = 0,18 %).
        master_sheet.cell(master_row, target["share"]).value = values["share"] / 100
        # Dans le fichier Mère, « Écart N-1 » compare le mois N avec le même mois de l'année N-1.
        master_sheet.cell(master_row, target["change"]).value = f"={get_column_letter(target['clients'])}{master_row}-{get_column_letter(previous_year_columns['clients'])}{master_row}"
        master_sheet.cell(master_row, target["rate"]).fill = rate_fill(current_rate, comparable_rate(master_values_sheet, master_row, comparison_previous_year_columns))
        written += 1

    sort_rows_by_rate_group(master_sheet, target, master_values_sheet, comparison_previous_year_columns)

    try:
        master_workbook.calculation.fullCalcOnLoad = True
        master_workbook.calculation.forceFullCalc = True
    except AttributeError:
        pass
    output_path = output_path or "/tmp/gestion_clients_mis_a_jour.xlsx"
    master_workbook.save(output_path)
    return {"outputPath": output_path, "fileName": f"Gestion_clients_{MONTH_NAMES[report['month']]}_{report['year']}.xlsx", "written": written, "periodLabel": report["periodLabel"]}


def process_request(arguments_json):
    arguments = json.loads(arguments_json)
    action = arguments.pop("action")
    if action == "analyse":
        result = analyse(**arguments)
    elif action == "generate":
        result = generate(**arguments)
    else:
        raise ValueError("Action inconnue.")
    return json.dumps(result, ensure_ascii=False)
