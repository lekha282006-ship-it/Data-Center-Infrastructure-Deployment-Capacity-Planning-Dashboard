"""Validate synthetic CSV business rules and the Excel-calculated portfolio workbook."""

from __future__ import annotations

import csv
import math
import re
import struct
import sys
import warnings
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
    departments = {row["Department"] for row in read_rows("department_dimension.csv")}
    for row in risks:
        require(row["Risk Owner Department"] in departments, f"Unknown risk-owner department for {row['Risk ID']}.")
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
        require(formulas["Risk Register"]["G5"].value.startswith("="), "Risk-score formula is missing.")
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
        ROOT / "powerbi" / "PowerQuery" / "README.md",
        ROOT / "powerbi" / "PowerQuery" / "DataFolder.m",
        ROOT / "powerbi" / "PowerQuery" / "ReadCsvFile.m",
        ROOT / "docs" / "data_model.svg",
        ROOT / "docs" / "DATA_DICTIONARY.md",
        ROOT / "docs" / "DEMONSTRATION_SCRIPT.md",
        ROOT / "docs" / "EXECUTIVE_STATUS_REPORT.md",
    )
    for path in required_assets:
        require(path.is_file(), f"Required documentation/model asset is missing: {path.name}.")
    dax_text = (ROOT / "powerbi" / "measures.dax").read_text(encoding="utf-8")
    for name in (
        "Overall Project Completion", "Budget Variance", "High-Severity Risks",
        "Procurement Delivery Performance", "Operational Rack Capacity",
        "Capacity Shortfall", "Testing Pass Percentage", "Handover Readiness",
        "Overdue Open Risk Actions", "Planned Gantt Bar", "Actual Gantt Bar",
        "Actual Expenditure (reporting date)",
    ):
        require(f"{name} :=" in dax_text, f"DAX measure is missing: {name}.")

    query_dir = ROOT / "powerbi" / "PowerQuery"
    query_specs = {
        "Project Schedule": ("Project_Schedule.m", "project_schedule.csv"),
        "Budget Tracker": ("Budget_Tracker.m", "budget_tracker.csv"),
        "Resource Tracker": ("Resource_Tracker.m", "resource_tracker.csv"),
        "Risk Register": ("Risk_Register.m", "risk_register.csv"),
        "Procurement Tracker": ("Procurement_Tracker.m", "procurement_tracker.csv"),
        "Capacity Planning": ("Capacity_Planning.m", "capacity_planning.csv"),
        "Milestone Tracker": ("Milestone_Tracker.m", "milestone_tracker.csv"),
        "Issue and Escalation Log": ("Issue_and_Escalation_Log.m", "issue_log.csv"),
        "Testing and Commissioning": ("Testing_and_Commissioning.m", "testing_commissioning.csv"),
        "Correction of Errors": ("Correction_of_Errors.m", "correction_of_errors.csv"),
        "Date Dimension": ("Date_Dimension.m", "date_dimension.csv"),
        "Availability Zone Dimension": ("Availability_Zone_Dimension.m", "availability_zone_dimension.csv"),
        "Department Dimension": ("Department_Dimension.m", "department_dimension.csv"),
        "Project Parameters": ("Project_Parameters.m", "project_parameters.csv"),
    }
    expected_m_files = {
        "DataFolder.m", "ReadCsvFile.m",
        *(filename for filename, _ in query_specs.values()),
    }
    actual_m_files = {path.name for path in query_dir.glob("*.m")}
    require(actual_m_files == expected_m_files, "Power Query inputs do not match the documented source tables.")
    require(
        "Csv.Document" in (query_dir / "ReadCsvFile.m").read_text(encoding="utf-8")
        and 'Encoding = 65001' in (query_dir / "ReadCsvFile.m").read_text(encoding="utf-8"),
        "Shared Power Query loader must parse the UTF-8 CSV files.",
    )
    source_csv_by_table = {}
    for query_name, (filename, csv_filename) in query_specs.items():
        source_csv_by_table[query_name] = csv_filename
        query_text = (query_dir / filename).read_text(encoding="utf-8")
        for column in read_rows(csv_filename)[0]:
            escaped_column = re.escape(column)
            typed_column = re.search(
                r'\{"' + escaped_column + r'",\s*(?:type text|type number|type date|Int64\.Type)\}',
                query_text,
            )
            require(typed_column is not None, f"Power Query omits the type for {query_name}[{column}].")
        require(
            f'ReadCsvFile("{csv_filename}"' in query_text,
            f"{filename} is not linked to its source CSV.",
        )

    dax_tables = {
        **{table_name: csv_filename for table_name, csv_filename in source_csv_by_table.items()},
    }
    for table_name, column in re.findall(r"'([^']+)'\[([^\]]+)\]", dax_text):
        require(table_name in dax_tables, f"DAX references unexpected model table {table_name!r}.")
        require(
            column in read_rows(dax_tables[table_name])[0],
            f"DAX references missing source field {table_name}[{column}].",
        )
    measure_names = {
        name.strip()
        for name in re.findall(r"^([^\n/:][^\n]*?)\s+:=$", dax_text, flags=re.MULTILINE)
    }
    dax_expressions = re.sub(r"'[^']+'\[[^\]]+\]", "", dax_text)
    measure_references = set(re.findall(r"\[([A-Za-z][A-Za-z0-9 _().%-]*)\]", dax_expressions))
    unresolved_measures = measure_references - measure_names
    require(not unresolved_measures, f"DAX references undefined measures: {sorted(unresolved_measures)}.")

    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    require(
        "not yet built" in readme and "Power BI screenshots are not included" in readme,
        "README must disclose the unfinished Power BI pages and PBIX limitation.",
    )
    for screenshot in (
        "screenshots/01-project-overview.png",
        "screenshots/02-executive-dashboard.png",
        "screenshots/03-gantt-chart.png",
    ):
        require(screenshot in readme, f"README does not embed {screenshot}.")
        screenshot_path = ROOT / screenshot
        require(screenshot_path.is_file(), f"Missing real Excel screenshot {screenshot}.")
        header = screenshot_path.read_bytes()[:24]
        require(
            header[:8] == b"\x89PNG\r\n\x1a\n"
            and struct.unpack(">II", header[16:24])[0] >= 1200
            and struct.unpack(">I", header[20:24])[0] >= 700,
            f"Expected a high-resolution PNG screenshot: {screenshot}.",
        )

    documentation = (
        ROOT / "README.md",
        *ROOT.glob("docs/*.md"),
        *ROOT.glob("powerbi/*.md"),
        *query_dir.glob("*.md"),
    )
    broken_links = []
    for document in documentation:
        content = document.read_text(encoding="utf-8")
        for match in re.finditer(r"\]\(([^)]+)\)", content):
            target = match.group(1)
            if target.startswith(("https://", "http://", "mailto:")):
                continue
            destination = target.split("#", 1)[0]
            if not destination:
                continue
            local_path = (document.parent / destination.replace("/", "\\")).resolve()
            if not local_path.exists():
                broken_links.append(f"{document.relative_to(ROOT)} -> {target}")
    require(not broken_links, "Broken documentation links: " + "; ".join(broken_links))
    print("Power BI assets passed: 14 explicitly typed M queries, DAX field/measure references, documentation and linked Excel screenshots.")


def verify_powerbi_reconciliation() -> None:
    tasks = read_rows("project_schedule.csv")
    budgets = read_rows("budget_tracker.csv")
    risks = read_rows("risk_register.csv")
    procurement = read_rows("procurement_tracker.csv")
    resources = read_rows("resource_tracker.csv")
    capacity = read_rows("capacity_planning.csv")
    milestones = read_rows("milestone_tracker.csv")
    tests = read_rows("testing_commissioning.csv")
    issues = read_rows("issue_log.csv")
    total_budget = sum(float(row["Planned Budget"]) for row in budgets)
    actual_spend = sum(float(row["Actual Expenditure"]) for row in budgets)
    forecast_cost = sum(float(row["Forecast Final Cost"]) for row in budgets)
    due_pos = [
        row for row in procurement
        if row["Expected Delivery Date"] <= REPORT_DATE.isoformat()
    ]
    on_time_due_pos = [
        row for row in due_pos
        if int(row["Delivered Quantity"]) >= int(row["Ordered Quantity"])
        and int(row["Delivery Delay (Days)"]) == 0
    ]
    completed_milestones = [
        row for row in milestones if row["Actual Date"]
    ]
    usable_racks = sum(int(row["Usable Rack Capacity (Racks)"]) for row in capacity)
    operational_racks = sum(int(row["Operational Racks"]) for row in capacity)
    commissioned_racks = sum(int(row["Commissioned Racks"]) for row in capacity)
    installed_racks = sum(int(row["Installed Racks"]) for row in capacity)
    planned_racks = sum(int(row["Planned Rack Capacity"]) for row in capacity)
    test_completion = sum(float(row["Completion %"]) for row in tests) / len(tests)
    completed_milestone_fraction = sum(
        row["Milestone Status"] == "Completed" for row in milestones
    ) / len(milestones)
    commissioned_fraction = commissioned_racks / planned_racks
    risk_closure_fraction = sum(row["Current Status"] == "Resolved" for row in risks) / len(risks)
    handover_readiness = (
        0.5 * test_completion + 0.3 * commissioned_fraction
        + 0.2 * completed_milestone_fraction
    )
    forecast_handover = max(
        date.fromisoformat(row["Forecast Handover Date"]) for row in capacity
    )
    need_by = min(date.fromisoformat(row["Need-By Date"]) for row in capacity)

    expected = {
        "Total Planned Budget": total_budget,
        "Total Actual Expenditure": actual_spend,
        "Forecast Final Cost": forecast_cost,
        "Budget Variance": total_budget - forecast_cost,
        "Budget Utilization": actual_spend / total_budget,
        "Total Tasks": len({row["Task ID"] for row in tasks}),
        "Completed Tasks": sum(row["Task Status"] == "Complete" for row in tasks),
        "Overall Project Completion": sum(float(row["Completion Percentage"]) for row in tasks) / len(tasks),
        "Delayed Tasks": sum(row["Task Status"] == "Delayed" for row in tasks),
        "Late Completed Tasks": sum(
            row["Task Status"] == "Complete" and int(row["Schedule Variance (Days)"]) > 0
            for row in tasks
        ),
        "On-Time Milestone Percentage": (
            sum(row["Actual Date"] <= row["Baseline Date"] for row in completed_milestones)
            / len(completed_milestones)
            if completed_milestones else 0
        ),
        "Open Risks": sum(row["Current Status"] != "Resolved" for row in risks),
        "High Severity Risks": sum(
            row["Severity"] in {"High", "Critical"} and row["Current Status"] != "Resolved"
            for row in risks
        ),
        "Risk Closure Percentage": risk_closure_fraction,
        "Procurement POs Due by Reporting Date": len(due_pos),
        "Procurement Delivery Performance": len(on_time_due_pos) / len(due_pos) if due_pos else 0,
        "Resource Utilization": (
            sum(float(row["Actual Allocation (FTE)"]) for row in resources)
            / sum(float(row["Available Capacity (FTE)"]) for row in resources)
        ),
        "Installed Rack Capacity": installed_racks,
        "Commissioned Rack Capacity": commissioned_racks,
        "Operational Rack Capacity": operational_racks,
        "Usable Rack Capacity": usable_racks,
        "Capacity Utilization": operational_racks / usable_racks if usable_racks else 0,
        "Capacity Shortfall": max(
            0,
            sum(int(row["Forecast Demand (Racks)"]) for row in capacity) - usable_racks,
        ),
        "Testing Completion Percentage": test_completion,
        "Testing Pass Percentage": (
            sum(row["Test Status"] == "Passed" for row in tests)
            / sum(row["Test Status"] in {"Passed", "Failed"} for row in tests)
        ),
        "Handover Readiness": handover_readiness,
        "Overdue Open Risk Actions": sum(
            row["Current Status"] != "Resolved"
            and row["Target Resolution Date"] < REPORT_DATE.isoformat()
            for row in risks
        ),
        "Open Issues": sum(row["Issue Status"] != "Resolved" for row in issues),
        "Overdue Open Issues": sum(
            row["Issue Status"] != "Resolved"
            and row["Target Resolution Date"] < REPORT_DATE.isoformat()
            for row in issues
        ),
    }
    expected.update({
        "Forecast Handover Date": forecast_handover,
        "Need-By Variance (Days)": (forecast_handover - need_by).days,
    })

    assertions = {
        "Total Planned Budget": 400_000_000,
        "Total Actual Expenditure": 208_800_000,
        "Forecast Final Cost": 424_800_000,
        "Budget Variance": -24_800_000,
        "Overall Project Completion": 0.540952380952381,
        "Delayed Tasks": 8,
        "Open Risks": 20,
        "High Severity Risks": 12,
        "Procurement POs Due by Reporting Date": 8,
        "Operational Rack Capacity": 17,
        "Usable Rack Capacity": 23,
        "Testing Completion Percentage": 0.40625,
        "Testing Pass Percentage": 0.6,
    }
    for name, target in assertions.items():
        require(abs(float(expected[name]) - target) < 1e-8, f"Independent Power BI/source reconciliation changed for {name}.")
    print(
        f"Power BI/DAX source reconciliation passed: "
        f"INR {actual_spend:,.0f} actual / INR {forecast_cost:,.0f} forecast, "
        f"{len(due_pos)} due POs, {operational_racks}/{usable_racks} operational/usable racks, "
        f"{test_completion:.2%} testing completion."
    )


def main() -> int:
    verify_csv_datasets()
    verify_excel_workbook()
    verify_powerbi_reconciliation()
    print("All available portfolio validations passed.")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (AssertionError, OSError, KeyError, ValueError) as exc:
        print(f"VALIDATION FAILED: {exc}", file=sys.stderr)
        raise SystemExit(1) from exc
