import json
import sys
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, PatternFill


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "docs" / "python"))

import processor  # noqa: E402
import dashboard  # noqa: E402


HEADER_FILL = PatternFill(fill_type="solid", fgColor="FEF2CB")
HEADER_ALIGNMENT = Alignment(horizontal="center", vertical="center")
FIELDS = ("Nbre ménages", "Nbre porteurs", "CA porteurs", "Taux de pénétration", "%CA")
MASTER_ROWS = [
    ("Bravo", "Zone B", 100, 10, 0.03),
    ("Alpha", "Zone A", 100, 10, 0.03),
    ("Charlie", "Zone C", 100, 10, 0.03),
]


def add_period(sheet, start_column, month, year, include_change=False, values=MASTER_ROWS):
    width = 6 if include_change else 5
    sheet.merge_cells(start_row=1, start_column=start_column, end_row=1, end_column=start_column + width - 1)
    header = sheet.cell(1, start_column)
    header.value = month.upper()
    header.fill = HEADER_FILL
    header.alignment = HEADER_ALIGNMENT
    sheet.merge_cells(start_row=2, start_column=start_column, end_row=2, end_column=start_column + width - 1)
    sheet.cell(2, start_column).value = year
    sheet.cell(2, start_column).alignment = HEADER_ALIGNMENT
    labels = (*FIELDS, "Écart N-1") if include_change else FIELDS
    for offset, label in enumerate(labels):
        sheet.cell(3, start_column + offset).value = label
        sheet.cell(3, start_column + offset).alignment = HEADER_ALIGNMENT
    for row, (_, _, households, clients, rate) in enumerate(values, start=4):
        sheet.cell(row, start_column).value = households
        sheet.cell(row, start_column + 1).value = clients
        sheet.cell(row, start_column + 2).value = clients * 100
        sheet.cell(row, start_column + 3).value = rate
        sheet.cell(row, start_column + 3).number_format = "0%"
        sheet.cell(row, start_column + 4).value = 0.1


def create_master(path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Gestion clients"
    for row, (city, zone, households, _, _) in enumerate(MASTER_ROWS, start=4):
        sheet.cell(row, 1).value = city
        sheet.cell(row, 2).value = zone
        sheet.cell(row, 5).value = households

    # Juin N-1 est déjà présent : il sert à créer le couple Juin 2025 / Juin 2026.
    add_period(sheet, 6, "Juin", 2025)
    for row in range(4, 7):
        sheet.cell(row, 9).fill = PatternFill(fill_type="solid", fgColor="C6EFCE")
    add_period(sheet, 11, "Mai", 2025)
    add_period(sheet, 16, "Mai", 2026, include_change=True)
    for row in range(4, 7):
        sheet.cell(row, 21).value = f"=(Q{row}-L{row})"
    workbook.save(path)


def create_source(path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Taux de pénétration"
    sheet.cell(1, 1).value = "Export juin 2026"
    headers = ("Commune", "IRIS", "Nb clients porteurs", "CA porteurs de la zone", "Part du CA porteurs global", "Nb ménages", "Taux de pénétration")
    for column, header in enumerate(headers, start=1):
        sheet.cell(2, column).value = header
    source_rows = [
        ("Bravo", "Zone B", 14, 1400, 0.2, 100, 0.04),
        ("Alpha", "Zone A", 12, 1200, 0.2, 100, 0.031),
        ("Charlie", "Zone C", 8, 800, 0.2, 100, 0.02),
    ]
    for row, values in enumerate(source_rows, start=3):
        for column, value in enumerate(values, start=1):
            sheet.cell(row, column).value = value
    workbook.save(path)


@pytest.fixture
def workbook_paths(tmp_path):
    master_path, source_path = tmp_path / "gestion_clients.xlsx", tmp_path / "taux_penetration.xlsx"
    create_master(master_path)
    create_source(source_path)
    return master_path, source_path


def selected_period(source_path):
    return processor.source_period(load_workbook(source_path, data_only=True, read_only=True).active)


@pytest.fixture
def empty_target_month_master(workbook_paths):
    master_path, source_path = workbook_paths
    workbook = load_workbook(master_path)
    sheet = workbook.active
    period = selected_period(source_path)
    columns = processor.ensure_target_period(sheet, *period)[period]
    for record in processor.read_master(sheet):
        for column in columns.values():
            sheet.cell(record["masterRow"], column).value = None
    workbook.save(master_path)
    return master_path, source_path, period


@pytest.fixture
def populated_target_month_master(empty_target_month_master):
    master_path, source_path, period = empty_target_month_master
    workbook = load_workbook(master_path)
    sheet = workbook.active
    columns = processor.master_periods(sheet)[period]
    sheet.cell(processor.read_master(sheet)[0]["masterRow"], columns["clients"]).value = 1
    workbook.save(master_path)
    return master_path, source_path, period


def test_rejects_selected_period_that_differs_from_source_date(workbook_paths):
    master_path, source_path = workbook_paths
    year, month = selected_period(source_path)
    different_month = 1 if month == 12 else month + 1
    with pytest.raises(ValueError, match="ne correspond pas à la date de l’export"):
        processor.analyse(master_path, source_path, year, different_month)


def test_request_accepts_browser_period_keys(empty_target_month_master):
    master_path, source_path, (year, month) = empty_target_month_master
    report = json.loads(processor.process_request(json.dumps({
        "action": "analyse", "master_path": str(master_path), "source_path": str(source_path),
        "year": year, "month": month,
    })))

    assert report["periodStatus"] == "ready"


def test_prevents_overwrite_of_an_already_integrated_month(populated_target_month_master):
    master_path, source_path, period = populated_target_month_master
    report = processor.analyse(master_path, source_path, *period)
    assert report["periodStatus"] == "existing"
    assert report["populatedRows"] == 1


def test_matches_all_master_zones_when_month_is_empty(empty_target_month_master):
    master_path, source_path, period = empty_target_month_master
    report = processor.analyse(master_path, source_path, *period)
    assert report["summary"]["masterZones"] == len(MASTER_ROWS)
    assert report["summary"]["automatic"] == len(MASTER_ROWS)
    assert report["issues"] == []


def test_dashboard_aggregates_historical_clients_by_city(workbook_paths):
    master_path, _ = workbook_paths
    report = dashboard.statistics(master_path)

    assert [(period["year"], period["month"]) for period in report["periods"]] == [(2025, 5), (2025, 6), (2026, 5)]
    assert report["summary"]["cityCount"] == len(MASTER_ROWS)
    assert report["metrics"]["clients"]["totals"] == [30, 30, 30]
    assert report["metrics"]["revenue"]["totals"] == [3000, 3000, 3000]
    assert next(city for city in report["metrics"]["clients"]["cities"] if city["city"] == "Alpha · Zone A")["values"] == [10, 10, 10]


def test_dashboard_keeps_city_subsets_from_column_b_separate(workbook_paths):
    master_path, _ = workbook_paths
    workbook = load_workbook(master_path)
    sheet = workbook.active
    sheet.cell(7, 1).value = "Alpha"
    sheet.cell(7, 2).value = "Zone D"
    sheet.cell(7, 5).value = 100
    for columns in processor.master_periods(sheet).values():
        sheet.cell(7, columns["clients"]).value = 5
        sheet.cell(7, columns["revenue"]).value = 500
    workbook.save(master_path)

    report = dashboard.statistics(master_path)
    entities = report["metrics"]["clients"]["cities"]
    assert {entity["city"] for entity in entities if entity["city"].startswith("Alpha")} == {"Alpha · Zone A", "Alpha · Zone D"}
    assert report["summary"]["cityCount"] == 4


def test_appended_month_keeps_its_coloured_centered_header(workbook_paths):
    master_path, source_path = workbook_paths
    workbook = load_workbook(master_path)
    sheet = workbook.active
    period = selected_period(source_path)
    existing_periods = processor.master_periods(sheet)
    template_header = processor.merged_anchor(sheet, 1, existing_periods[max(existing_periods)]["households"])

    columns = processor.ensure_target_period(sheet, *period)[period]
    month_start = columns["households"] - 5
    month_header = sheet.cell(1, month_start)

    assert month_header.fill.fill_type == template_header.fill.fill_type
    assert month_header.fill.fgColor.rgb == template_header.fill.fgColor.rgb
    assert month_header.alignment.horizontal == "center"
    assert processor.merged_anchor(sheet, 1, columns["households"]).coordinate == month_header.coordinate
    assert sheet.cell(2, month_start).value == period[0] - 1
    assert sheet.cell(2, columns["households"]).value == period[0]


def test_generates_current_month_and_n1_formula_against_same_month_last_year(empty_target_month_master, tmp_path):
    master_path, source_path, period = empty_target_month_master
    report = processor.analyse(master_path, source_path, *period)
    output = tmp_path / "gestion_clients_final.xlsx"
    result = processor.generate(master_path, source_path, report["resolutions"], *period, output_path=output)

    sheet = load_workbook(output, data_only=False).active
    columns = processor.master_periods(sheet)[period]
    previous_columns = processor.master_periods(sheet)[(period[0] - 1, period[1])]
    alpha_row = next(record["masterRow"] for record in processor.read_master(sheet) if record["city"] == "Alpha")

    assert sheet.cell(alpha_row, columns["households"]).value == 100
    assert sheet.cell(alpha_row, columns["clients"]).value == 12
    assert sheet.cell(alpha_row, columns["rate"]).value == 0.03
    assert sheet.cell(alpha_row, columns["change"]).value == (
        f"={processor.get_column_letter(columns['clients'])}{alpha_row}-"
        f"{processor.get_column_letter(previous_columns['clients'])}{alpha_row}"
    )
    assert result["written"] == len(MASTER_ROWS)


def test_generated_n1_block_has_no_data_cell_fill(empty_target_month_master, tmp_path):
    master_path, source_path, period = empty_target_month_master
    report = processor.analyse(master_path, source_path, *period)
    output = tmp_path / "gestion_clients_sans_fond_n1.xlsx"
    processor.generate(master_path, source_path, report["resolutions"], *period, output_path=output)

    sheet = load_workbook(output, data_only=False).active
    previous_columns = processor.master_periods(sheet)[(period[0] - 1, period[1])]
    for record in processor.read_master(sheet):
        for field in ("households", "clients", "revenue", "rate", "share"):
            assert sheet.cell(record["masterRow"], previous_columns[field]).fill.fill_type is None


def test_existing_n1_formula_compares_the_same_month_of_previous_year(workbook_paths):
    master_path, _ = workbook_paths
    sheet = load_workbook(master_path, data_only=False).active
    periods = processor.master_periods(sheet)
    latest = max(periods)
    previous_year = (latest[0] - 1, latest[1])
    first_row = processor.read_master(sheet)[0]["masterRow"]
    assert sheet.cell(first_row, periods[latest]["change"]).value == (
        f"=({processor.get_column_letter(periods[latest]['clients'])}{first_row}-"
        f"{processor.get_column_letter(periods[previous_year]['clients'])}{first_row})"
    )


def test_generated_rows_are_sorted_white_then_green_then_red(empty_target_month_master, tmp_path):
    master_path, source_path, period = empty_target_month_master
    report = processor.analyse(master_path, source_path, *period)
    output = tmp_path / "gestion_clients_trie.xlsx"
    processor.generate(master_path, source_path, report["resolutions"], *period, output_path=output)
    sheet = load_workbook(output, data_only=False).active
    rate_column = processor.master_periods(sheet)[period]["rate"]
    colours = {"00FFFFFF": 0, "00C6EFCE": 1, "00FFC7CE": 2}
    groups = [colours[sheet.cell(record["masterRow"], rate_column).fill.fgColor.rgb] for record in processor.read_master(sheet)]
    assert groups == [0, 1, 2]


def test_rate_sort_key_sorts_each_colour_group_by_increasing_rate():
    rates = [
        ("green-4", 0.04, 0.02),
        ("white-3", 0.03, 0.03),
        ("red-2", 0.02, 0.03),
        ("white-2", 0.02, 0.02),
        ("green-3", 0.03, 0.02),
        ("red-1", 0.01, 0.03),
    ]

    ordered = sorted(rates, key=lambda item: processor.rate_sort_key(item[1], item[2], item[0]))

    assert [item[0] for item in ordered] == ["white-2", "white-3", "green-3", "green-4", "red-1", "red-2"]


@pytest.mark.parametrize(
    ("current", "comparison", "colour"),
    [(0.2, 0.2, "00FFFFFF"), (0.3, 0.2, "00C6EFCE"), (0.1, 0.2, "00FFC7CE"), (0.029, 0.03, "00FFFFFF"), (0.035, 0.03, "00C6EFCE"), (0.024, 0.03, "00FFC7CE")],
)
def test_rate_colours_compare_the_displayed_whole_percentage(current, comparison, colour):
    assert processor.rate_fill(current, comparison).fgColor.rgb == colour


@pytest.mark.parametrize(
    ("source_rate", "stored_rate"),
    [(0.025, 0.03), (0.0247160988643955, 0.03), (2.47160988643955, 0.03), (0.023, 0.02), (0.03, 0.03)],
)
def test_rate_is_stored_as_a_whole_percentage(source_rate, stored_rate):
    assert processor.rounded_rate(source_rate) == stored_rate
