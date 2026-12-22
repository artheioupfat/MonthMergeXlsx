"""Statistiques historiques du fichier Gestion clients, exécutées dans Pyodide."""
import json
from collections import defaultdict

from openpyxl import load_workbook

from workbook_schema import MONTH_NAMES, as_number, is_non_irisee, master_periods, normalise, read_master


def statistics(master_path):
    workbook = load_workbook(master_path, data_only=True)
    sheet = workbook.active
    period_columns = master_periods(sheet)
    periods = sorted(period_columns)
    if not periods:
        raise ValueError("Aucune période exploitable n’a été trouvée dans le fichier Gestion clients.")

    metric_fields = {"clients": "clients", "revenue": "revenue"}
    entity_values = {metric: {} for metric in metric_fields}
    entity_labels = {}
    for record in read_master(sheet):
        city_key, zone_key = normalise(record["city"]), normalise(record["zone"])
        if not city_key:
            continue
        entity_key = f"{city_key}::{zone_key}"
        label = record["city"] if is_non_irisee(record["city"], record["zone"]) else f"{record['city']} · {record['zone']}"
        entity_labels.setdefault(entity_key, label)
        for metric, field in metric_fields.items():
            entity_values[metric].setdefault(entity_key, [0] * len(periods))
            for index, period in enumerate(periods):
                value = as_number(sheet.cell(record["masterRow"], period_columns[period][field]).value)
                entity_values[metric][entity_key][index] += 0 if value is None else value

    metrics = {}
    for metric, values_by_entity in entity_values.items():
        cities = [
            {"key": key, "city": entity_labels[key], "values": values}
            for key, values in values_by_entity.items()
            if any(values)
        ]
        cities.sort(key=lambda item: normalise(item["city"]))
        metrics[metric] = {
            "cities": cities,
            "totals": [sum(city["values"][index] for city in cities) for index in range(len(periods))],
        }

    if not metrics["clients"]["cities"]:
        raise ValueError("Aucun nombre de porteurs n’a été trouvé dans les périodes du fichier Gestion clients.")
    return {
        "periods": [{"year": year, "month": month, "label": f"{MONTH_NAMES[month].capitalize()} {year}"} for year, month in periods],
        "metrics": metrics,
        "summary": {
            "cityCount": len(metrics["clients"]["cities"]),
            "periodCount": len(periods),
            "latestLabel": f"{MONTH_NAMES[periods[-1][1]].capitalize()} {periods[-1][0]}",
        },
    }


def dashboard_request(arguments_json):
    arguments = json.loads(arguments_json)
    return json.dumps(statistics(**arguments), ensure_ascii=False)
