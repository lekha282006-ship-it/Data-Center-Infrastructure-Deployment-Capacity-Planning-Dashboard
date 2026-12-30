"""Validate synthetic CSV business rules and the Excel-calculated portfolio workbook."""

from __future__ import annotations

import csv
import math
import sys
import warnings
from collections import defaultdict
from datetime import date
from pathlib import Path

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
WORKBOOK = ROOT / "Data_Center_Infrastructure_Management.xlsx"
REPORT_DATE = date(2027, 3, 31)
CLASSIFICATION = "SIMULATED - EDUCATIONAL PORTFOLIO ONLY; NO REAL FACILITY DATA"
EXPECTED_SHEETS = {
    "Project Overview", "Master Project Schedule", "Gantt Chart", "Budget Tracker",
    "Resource Tracker", "Risk Register", "Procurement Tracker", "Capacity Planning",
    "Milestone Tracker", "Issue and Escalation Log", "Testing and Commissioning",
    "Correction of Errors (COE)", "Executive Dashboard",
}


def read_rows(filename: str) -> list[dict[str, str]]:
    with (DATA / filename).open(newline="", encoding="utf-8-sig") as source:
        return list(csv.DictReader(source))


def require(condition: bool, explanation: str) -> None:
    if not condition:
        raise AssertionError(explanation)


def verify_csv_datasets() -> None:
    files = sorted(DATA.glob("*.csv"))
    require(len(files) == 15, f"Expected 14 model CSVs and one manifest; found {len(files)}.")
    for path in files:
        rows = read_rows(path.name)
        require(rows, f"{path.name} has no rows.")
        require(
            all(row.get("Data Classification") == CLASSIFICATION for row in rows),
            f"{path.name} contains an absent/incorrect synthetic-data label.",
        )

    grains = {
        "project_schedule.csv": (("Task ID",), {"Actual Start Date", "Actual Completion Date", "Dependencies"}),
        "budget_tracker.csv": (("Department", "Month"), set()),
        "resource_tracker.csv": (("Resource ID",), set()),
        "risk_register.csv": (("Risk ID",), set()),
        "procurement_tracker.csv": (("Purchase Order ID",), {"Actual Delivery Date"}),
        "capacity_planning.csv": (("Availability Zone",), set()),
        "milestone_tracker.csv": (("Milestone ID",), {"Actual Date"}),
        "issue_log.csv": (("Issue ID",), {"Actual Resolution Date"}),
        "testing_commissioning.csv": (("Test ID",), {"Actual Test Date"}),
        "correction_of_errors.csv": (("Incident ID",), set()),
        "date_dimension.csv": (("Date",), set()),
        "availability_zone_dimension.csv": (("Availability Zone",), set()),
        "department_dimension.csv": (("Department",), set()),
        "project_parameters.csv": (("Parameter",), set()),
        "dataset_manifest.csv": (("Dataset File",), set()),
    }
    for filename, (key_fields, optional_fields) in grains.items():
        rows = read_rows(filename)
        keys = [tuple(row[field] for field in key_fields) for row in rows]
        require(len(set(keys)) == len(keys), f"Duplicate key in {filename}: {key_fields}.")
        required_fields = set(rows[0]) - optional_fields
        for row_number, row in enumerate(rows, 2):
            blanks = [field for field in required_fields if not row.get(field, "").strip()]
            require(not blanks, f"Missing {blanks} in {filename} row {row_number}.")

    tasks = read_rows("project_schedule.csv")
    task_ids = [row["Task ID"] for row in tasks]
    require(len(tasks) == 63 and len(set(task_ids)) == 63, "Schedule must have 63 unique task IDs.")
    valid_ids = set(task_ids)
    tasks_by_id = {row["Task ID"]: row for row in tasks}
    for row in tasks:
        planned_start = date.fromisoformat(row["Planned Start Date"])
        planned_end = date.fromisoformat(row["Planned End Date"])
        require(planned_start <= planned_end, f"Planned dates are reversed in {row['Task ID']}.")
        actual_start = date.fromisoformat(row["Actual Start Date"]) if row["Actual Start Date"] else None
        actual_end = date.fromisoformat(row["Actual Completion Date"]) if row["Actual Completion Date"] else None
        require(not actual_start or actual_start <= REPORT_DATE, f"Actual start is after cut-off in {row['Task ID']}.")
        require(not actual_end or (actual_start is not None and actual_start <= actual_end <= REPORT_DATE), f"Invalid actual completion dates in {row['Task ID']}.")
        require(0 <= float(row["Completion Percentage"]) <= 1, f"Completion is outside 0..1 in {row['Task ID']}.")
        for predecessor in filter(None, row["Dependencies"].split("; ")):
            require(predecessor in valid_ids, f"Unknown predecessor {predecessor!r}.")
            require(
                date.fromisoformat(tasks_by_id[predecessor]["Planned End Date"]) <= planned_start,
                f"Dependency dates overlap: {predecessor} -> {row['Task ID']}.",
            )

    budget = read_rows("budget_tracker.csv")
    require(len(budget) == 72, "Budget must contain 12 departments x 6 months.")
    budget_total = sum(float(row["Planned Budget"]) for row in budget)
    require(abs(budget_total - 400_000_000) < 1, f"Budget does not reconcile: {budget_total}.")
    department_months = [(row["Department"], row["Month"]) for row in budget]
    require(len(set(department_months)) == 72, "Department-month budget grain is duplicated.")
    for row in budget:
        month = date.fromisoformat(row["Month"])
        actual = float(row["Actual Expenditure"])
        committed = float(row["Committed Expenditure"])
        planned = float(row["Planned Budget"])
        expected_forecast = actual if month <= date(2027, 3, 1) else round(planned * 1.08, 2)
        require(abs(float(row["Remaining Budget"]) - (planned - actual - committed)) < 0.02, "Remaining budget formula does not reconcile.")
        require(abs(float(row["Forecast Final Cost"]) - expected_forecast) < 0.02, "Forecast cost rule changed without updating validation.")

    resources = read_rows("resource_tracker.csv")
    require(sum(float(row["Resource Shortage (FTE)"]) for row in resources) > 0, "The resource example must include a simulated shortage.")
    risks = read_rows("risk_register.csv")
    require(len(risks) == 22 and len({row["Risk ID"] for row in risks}) == 22, "Expected 22 unique risks.")
    for row in risks:
        score = int(row["Probability (1-5)"]) * int(row["Impact (1-5)"])
        require(score == int(row["Risk Score"]), f"Risk score is inconsistent for {row['Risk ID']}.")
        expected_severity = "Critical" if score >= 16 else "High" if score >= 10 else "Medium" if score >= 5 else "Low"
        require(row["Severity"] == expected_severity, f"Risk severity is inconsistent for {row['Risk ID']}.")

    capacity = read_rows("capacity_planning.csv")
    require(len(capacity) == 2 and {row["Availability Zone"] for row in capacity} == {"AZ-01", "AZ-02"}, "Expected one snapshot per availability zone.")
    for row in capacity:
        installed = int(row["Installed Racks"])
        commissioned = int(row["Commissioned Racks"])
        operational = int(row["Operational Racks"])
        rack_load = int(row["Assumed IT Load per Rack (kW)"])
        usable = min(
            commissioned,
            math.floor(float(row["Available Power Capacity (kW)"]) / rack_load),
            math.floor(float(row["Available Cooling Capacity (kW)"]) / rack_load),
        )
        require(operational <= commissioned <= installed <= int(row["Planned Rack Capacity"]), f"Rack capacity hierarchy fails in {row['Availability Zone']}.")
        require(usable == int(row["Usable Rack Capacity (Racks)"]) and operational <= usable, f"Rack-ready capacity is inconsistent in {row['Availability Zone']}.")
    require(sum(int(row["Planned Rack Capacity"]) for row in capacity) == 200, "Planned racks do not total 200.")
    require(sum(float(row["Target IT Load (kW)"]) for row in read_rows("availability_zone_dimension.csv")) == 1200, "Planned load does not total 1,200 kW.")

    require(len(read_rows("procurement_tracker.csv")) == 21, "Expected 21 purchase orders.")
    require(len(read_rows("milestone_tracker.csv")) == 14, "Expected 14 zone milestones.")
    require(len(read_rows("issue_log.csv")) == 14, "Expected 14 issues.")
    require(len(read_rows("testing_commissioning.csv")) == 16, "Expected 16 zone-specific readiness checks.")
    require(len(read_rows("correction_of_errors.csv")) == 6, "Expected 6 synthetic COE incidents.")
    print("CSV validation passed: labels, grains, unique IDs, dates/dependencies, budget, risk formulas, and capacity constraints.")


def verify_excel_workbook() -> None:
    require(WORKBOOK.is_file(), "The Excel workbook is missing.")
    with warnings.catch_warnings():
        warnings.filterwarnings("ignore", message="Slicer List extension is not supported")
        formulas = load_workbook(WORKBOOK, data_only=False)
        calculated = load_workbook(WORKBOOK, data_only=True)
    try:
        visible = {sheet.title for sheet in formulas.worksheets if sheet.sheet_state == "visible"}
        require(EXPECTED_SHEETS.issubset(visible), f"Missing requested worksheets: {EXPECTED_SHEETS - visible}.")
        require("Pivot Tables" in visible and "Lookup Lists" in formulas.sheetnames, "Excel helper sheets are missing.")
        require(formulas["Lookup Lists"].sheet_state == "hidden", "Lookup Lists should be hidden.")
        require(sum(len(sheet.tables) for sheet in formulas.worksheets) == 10, "Expected ten Excel native tables.")
        require(sum(len(sheet._charts) for sheet in formulas.worksheets) >= 2, "Executive dashboard charts are missing.")
        require(formulas["Master Project Schedule"]["O5"].value.startswith("="), "Schedule variance formula is missing.")
        require(formulas["Risk Register"]["F5"].value.startswith("="), "Risk-score formula is missing.")
        require(formulas["Capacity Planning"]["P5"].value.startswith("="), "Usable-capacity formula is missing.")
        gantt_extension = formulas["Gantt Chart"]["A68"].value
        gantt_extension_text = getattr(gantt_extension, "text", gantt_extension)
        require(
            "INDEX(tblProjectSchedule[Task ID]" in gantt_extension_text,
            "Reserved Gantt task rows are not linked to the expanding schedule table.",
        )
        require(len(formulas["Executive Dashboard"].data_validations.dataValidation) >= 2, "Dashboard filter dropdowns are missing.")

        overview = calculated["Project Overview"]
        tasks = read_rows("project_schedule.csv")
        budget = read_rows("budget_tracker.csv")
        risks = read_rows("risk_register.csv")
        milestones = read_rows("milestone_tracker.csv")
        source_kpis = {
            "A5": sum(float(row["Completion Percentage"]) for row in tasks) / len(tasks),
            "D5": sum(float(row["Planned Budget"]) for row in budget) / 10_000_000,
            "G5": sum(float(row["Actual Expenditure"]) for row in budget) / 10_000_000,
            "J5": sum(float(row["Budget Variance"]) for row in budget) / 10_000_000,
            "M5": sum(int(row["Operational Racks"]) for row in read_rows("capacity_planning.csv")),
            "L9": len(tasks),
            "L10": sum(row["Task Status"] == "Delayed" for row in tasks),
            "L11": sum(
                row["Severity"] in {"High", "Critical"} and row["Current Status"] != "Resolved"
                for row in risks
            ),
            "L12": sum(row["Milestone Status"] == "Completed" for row in milestones),
            "L13": sum(float(row["Forecast Final Cost"]) for row in budget) / 10_000_000,
        }
        for cell, value in source_kpis.items():
            actual = overview[cell].value
            require(isinstance(actual, (int, float)) and abs(actual - value) < 0.00001, f"{cell} does not reconcile with the CSV sources: {actual!r} vs {value!r}.")
        expected = {
            "A5": 0.540952380952381,
            "D5": 40.0,
            "G5": 20.88,
            "J5": -2.48,
            "M5": 17,
            "L9": 63,
            "L10": 8,
            "L11": 12,
            "L12": 2,
            "L13": 42.48,
        }
        for cell, value in expected.items():
            actual = overview[cell].value
            require(isinstance(actual, (int, float)) and abs(actual - value) < 0.00001, f"{cell} cached KPI: expected {value}, got {actual!r}.")
        require(isinstance(overview["L14"].value, (date,)), "The cached handover forecast should be a date.")

        formula_errors = []
        for sheet in calculated.worksheets:
            for row in sheet.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and cell.value.startswith("#"):
                        formula_errors.append(f"{sheet.title}!{cell.coordinate}={cell.value}")
        require(not formula_errors, "Excel cached error(s): " + ", ".join(formula_errors[:10]))
    finally:
        formulas.close()
        calculated.close()
    print("Excel validation passed: formulas calculated in Excel; 10 tables; 3 PivotTables/3 slicers verified by the Excel build; KPIs reconcile.")

    required_assets = (
        ROOT / "powerbi" / "measures.dax",
        ROOT / "powerbi" / "DATA_MODEL_RELATIONSHIPS.md",
        ROOT / "powerbi" / "POWER_BI_BUILD_GUIDE.md",
        ROOT / "docs" / "data_model.svg",
        ROOT / "docs" / "DATA_DICTIONARY.md",
        ROOT / "docs" / "DEMONSTRATION_SCRIPT.md",
        ROOT / "docs" / "EXECUTIVE_STATUS_REPORT.md",
        ROOT / "docs" / "INTERVIEW_QUESTIONS_AND_ANSWERS.md",
        ROOT / "RESUME_BULLETS.md",
    )
    for path in required_assets:
        require(path.is_file(), f"Required documentation/model asset is missing: {path.name}.")
    dax_text = (ROOT / "powerbi" / "measures.dax").read_text(encoding="utf-8")
    for name in (
        "Overall Project Completion", "Budget Variance", "High-Severity Risks",
        "Procurement Delivery Performance", "Operational Rack Capacity",
        "Capacity Shortfall", "Testing Pass Percentage", "Handover Readiness",
    ):
        require(f"{name} :=" in dax_text, f"DAX measure is missing: {name}.")

def main() -> int:
    verify_csv_datasets()
    verify_excel_workbook()
    print("All available portfolio validations passed.")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (AssertionError, OSError, KeyError, ValueError) as exc:
        print(f"VALIDATION FAILED: {exc}", file=sys.stderr)
        raise SystemExit(1) from exc
