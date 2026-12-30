"""Build the deterministic, synthetic data-center deployment portfolio assets."""

from __future__ import annotations

import calendar
import csv
import html
import math
import re
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter


ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
DOCS = ROOT / "docs"
POWERBI = ROOT / "powerbi"
WORKBOOK = ROOT / "Data_Center_Infrastructure_Management.xlsx"
REPORT_DATE = date(2027, 3, 31)
PROJECT_START = date(2027, 1, 1)
PROJECT_END = date(2027, 6, 30)
REPORT_CURRENCY = "INR"
RUPEE = "\u20b9"
LOAD_PER_RACK_KW = 6

NAVY = "17365D"
BLUE = "1F4E78"
TEAL = "007F86"
WHITE = "FFFFFF"
LIGHT_GREY = "F1F4F8"
MID_GREY = "D9E1F2"
GREEN = "70AD47"
GREEN_LIGHT = "E2F0D9"
AMBER = "FFC000"
AMBER_LIGHT = "FFF2CC"
RED = "C00000"
RED_LIGHT = "FCE4D6"
DARK_GREY = "404B5A"

DEPARTMENTS = [
    "Planning", "Finance", "Procurement", "Construction",
    "Electrical Engineering", "Mechanical Engineering", "Controls",
    "Fiber and Network", "Commissioning", "Operations",
    "Supply Chain", "Quality Assurance",
]
DEPARTMENT_OWNERS = {
    "Planning": "A. Mehta", "Finance": "R. Nair",
    "Procurement": "S. Iyer", "Construction": "K. Rao",
    "Electrical Engineering": "P. Shah", "Mechanical Engineering": "N. Das",
    "Controls": "V. Menon", "Fiber and Network": "D. Kulkarni",
    "Commissioning": "M. Joshi", "Operations": "T. Singh",
    "Supply Chain": "L. Reddy", "Quality Assurance": "G. Kapoor",
}

PHASES = [
    (
        "Requirements and capacity planning", date(2027, 1, 5), date(2027, 1, 31),
        "Planning",
        [
            "Confirm rack count and growth assumptions",
            "Validate six-kilowatt rack design envelope",
            "Baseline AZ-01 demand and need-by date",
            "Baseline AZ-02 demand and need-by date",
            "Approve power and cooling capacity targets",
            "Map long-lead equipment requirements",
            "Document customer handover criteria",
            "Approve six-month delivery baseline",
            "Publish capacity planning assumptions",
        ],
    ),
    (
        "Infrastructure design", date(2027, 1, 20), date(2027, 3, 15),
        "Electrical Engineering",
        [
            "Approve electrical single-line diagrams",
            "Complete UPS and distribution design",
            "Review cooling plant and airflow design",
            "Approve rack layout and white-space design",
            "Finalize fiber pathways and network topology",
            "Review controls and monitoring architecture",
            "Complete safety and quality design review",
            "Release coordinated construction drawings",
            "Secure multidisciplinary design approval",
        ],
    ),
    (
        "Procurement", date(2027, 1, 20), date(2027, 4, 20),
        "Procurement",
        [
            "Release server-rack purchase orders",
            "Order UPS modules and battery strings",
            "Order power distribution units",
            "Order cooling units and spare filters",
            "Order core and top-of-rack network switches",
            "Order fiber-optic cable and patch panels",
            "Order monitoring and environmental sensors",
            "Track supplier quality and factory tests",
            "Reconcile long-lead delivery commitments",
        ],
    ),
    (
        "Construction and installation", date(2027, 2, 1), date(2027, 5, 15),
        "Construction",
        [
            "Prepare AZ-01 site and safe work permits",
            "Prepare AZ-02 site and safe work permits",
            "Install containment and raised-floor systems",
            "Install server racks in AZ-01",
            "Install server racks in AZ-02",
            "Install mechanical plant and cooling units",
            "Complete earthing and bonding inspections",
            "Close civil-work quality observations",
            "Sign off construction completion by zone",
        ],
    ),
    (
        "Electrical and network integration", date(2027, 3, 1), date(2027, 6, 1),
        "Electrical Engineering",
        [
            "Terminate and label electrical feeders",
            "Install AZ-01 rack power distribution",
            "Install AZ-02 rack power distribution",
            "Energize UPS and downstream switchgear",
            "Install and test fiber backbone pathways",
            "Configure redundant network switching",
            "Integrate alarms with site monitoring",
            "Complete integrated power and cooling review",
            "Declare infrastructure ready for commissioning",
        ],
    ),
    (
        "Testing and commissioning", date(2027, 5, 1), date(2027, 6, 20),
        "Commissioning",
        [
            "Execute electrical protection and breaker tests",
            "Perform UPS load-bank and bypass tests",
            "Validate cooling performance under design load",
            "Run network failover and reachability tests",
            "Verify controls alarms and trend capture",
            "Complete safety and quality inspections",
            "Close defects and repeat failed test cases",
            "Certify AZ-01 commissioning readiness",
            "Certify AZ-02 commissioning readiness",
        ],
    ),
    (
        "Customer handover", date(2027, 6, 1), date(2027, 6, 30),
        "Operations",
        [
            "Prepare as-built drawings and test records",
            "Complete operations training and access review",
            "Approve AZ-01 handover documentation",
            "Approve AZ-02 handover documentation",
            "Confirm support contacts and warranty records",
            "Accept commissioned rack inventory",
            "Sign AZ-01 customer handover",
            "Sign AZ-02 customer handover",
            "Close project and capture lessons learned",
        ],
    ),
]

PROJECT_TASKS: list[dict] = []
MILESTONES: list[dict] = []
TABLES: dict[str, list[dict]] = {}


def as_iso(value: date | None) -> str:
    return value.isoformat() if value else ""


def month_end(year: int, month: int) -> date:
    return date(year, month, calendar.monthrange(year, month)[1])


def day_offset(base: date, days: int) -> date:
    return base + timedelta(days=days)


def write_csv(filename: str, rows: list[dict]) -> None:
    if not rows:
        raise ValueError(f"Refusing to create an empty dataset: {filename}")
    path = DATA / filename
    with path.open("w", newline="", encoding="utf-8-sig") as target:
        classification = "SIMULATED - EDUCATIONAL PORTFOLIO ONLY; NO REAL FACILITY DATA"
        writer = csv.DictWriter(target, fieldnames=list(rows[0]) + ["Data Classification"])
        writer.writeheader()
        for row in rows:
            output = {**row, "Data Classification": classification}
            writer.writerow({key: as_iso(value) if isinstance(value, date) else value for key, value in output.items()})


def make_task_rows() -> list[dict]:
    tasks: list[dict] = []
    delayed_indexes = {5, 10, 17, 23, 27, 34, 39, 45, 50, 56, 61}
    task_index = 0

    for phase_index, (phase, phase_start, phase_end, default_team, names) in enumerate(PHASES):
        phase_span = (phase_end - phase_start).days
        for position, name in enumerate(names):
            task_index += 1
            zone = "AZ-01" if position % 2 == 0 else "AZ-02"
            start = phase_start + timedelta(days=round(phase_span * position / 10))
            duration = 7 + (task_index * 3) % 7
            finish = min(start + timedelta(days=duration), phase_end)
            if finish < start:
                finish = start + timedelta(days=1)
            task_id = f"T{task_index:03}"

            responsible = default_team
            if "network" in name.lower() or "fiber" in name.lower():
                responsible = "Fiber and Network"
            elif "cooling" in name.lower() or "mechanical" in name.lower():
                responsible = "Mechanical Engineering"
            elif "safety" in name.lower() or "quality" in name.lower() or "defect" in name.lower():
                responsible = "Quality Assurance"
            elif "power" in name.lower() or "electrical" in name.lower() or "ups" in name.lower():
                responsible = "Electrical Engineering"
            elif "controls" in name.lower() or "monitoring" in name.lower() or "alarm" in name.lower():
                responsible = "Controls"
            elif "supplier" in name.lower() or "purchase" in name.lower() or "order" in name.lower():
                responsible = "Supply Chain"
            elif phase_index == 0:
                responsible = "Planning"
            elif phase_index == 6:
                responsible = "Operations"

            earlier_tasks = [
                candidate
                for candidate in tasks
                if candidate["Availability Zone"] == zone and candidate["Planned End Date"] <= start
            ]
            same_phase_predecessors = [
                candidate for candidate in earlier_tasks if candidate["Project Phase"] == phase
            ]
            eligible_predecessors = same_phase_predecessors or earlier_tasks
            dependency_ids = [
                max(eligible_predecessors, key=lambda candidate: candidate["Planned End Date"])["Task ID"]
            ] if eligible_predecessors else []

            is_delayed = task_index in delayed_indexes
            completion_date = None
            actual_start = None
            if finish <= REPORT_DATE and task_index % 4 != 0:
                actual_start = max(PROJECT_START, start + timedelta(days=task_index % 3))
                delay_days = 3 + task_index % 8 if is_delayed else task_index % 3
                completion_date = min(finish + timedelta(days=delay_days), REPORT_DATE)
                completion_date = max(completion_date, actual_start)
                completion = 1.0
                status = "Complete"
                forecast_finish = completion_date
            elif start <= REPORT_DATE:
                actual_start = min(start + timedelta(days=1 if is_delayed else 0), REPORT_DATE)
                progress_days = max(0, min((REPORT_DATE - actual_start).days, (finish - actual_start).days))
                completion = round(min(0.9, max(0.12, progress_days / max(1, (finish - actual_start).days))), 2)
                delay_days = (7 + task_index % 8) if is_delayed else task_index % 4
                forecast_finish = finish + timedelta(days=delay_days)
                status = "Delayed" if is_delayed or forecast_finish < REPORT_DATE else "In Progress"
            else:
                completion = 0.0
                delay_days = (7 + task_index % 8) if is_delayed else (task_index % 3)
                forecast_finish = finish + timedelta(days=delay_days)
                status = "Not Started"

            if status == "In Progress" and forecast_finish < REPORT_DATE:
                forecast_finish = REPORT_DATE + timedelta(days=2 + task_index % 6)
                status = "Delayed"

            variance = ((completion_date or forecast_finish) - finish).days
            task = {
                "Task ID": task_id,
                "Availability Zone": zone,
                "Project Phase": phase,
                "Task Name": name,
                "Responsible Department": responsible,
                "Task Owner": DEPARTMENT_OWNERS[responsible],
                "Planned Start Date": start,
                "Planned End Date": finish,
                "Actual Start Date": actual_start,
                "Actual Completion Date": completion_date,
                "Forecast Completion Date": forecast_finish,
                "Dependencies": "; ".join(dependency_ids),
                "Completion Percentage": completion,
                "Priority": ("High" if task_index % 6 == 0 else "Critical" if task_index % 17 == 0 else "Medium"),
                "Schedule Variance (Days)": variance,
                "Task Status": status,
            }
            tasks.append(task)

    return tasks


def make_budget_rows() -> list[dict]:
    allocation_weights = [0.045, 0.04, 0.105, 0.155, 0.18, 0.14, 0.07, 0.075, 0.075, 0.04, 0.045, 0.03]
    monthly_weights = [0.12, 0.18, 0.20, 0.20, 0.18, 0.12]
    monthly_factors = [0.96, 1.06, 1.08, 1.10, 1.12, 1.10]
    rows = []
    start_year, start_month = 2027, 1
    for department, weight in zip(DEPARTMENTS, allocation_weights):
        department_budget = round(400_000_000 * weight, 2)
        for month_index, weight_in_month in enumerate(monthly_weights):
            month = start_month + month_index
            planned = round(department_budget * weight_in_month, 2)
            actual = round(planned * monthly_factors[month_index], 2) if month <= REPORT_DATE.month else 0
            committed = round(planned * 0.55, 2) if month > REPORT_DATE.month else 0
            rows.append(
                {
                    "Department": department,
                    "Month": date(start_year, month, 1),
                    "Planned Budget": planned,
                    "Actual Expenditure": actual,
                    "Committed Expenditure": committed,
                    "Remaining Budget": None,
                    "Forecast Final Cost": None,
                    "Budget Variance": None,
                    "Cost Utilization %": None,
                }
            )
    return rows


def make_resources() -> list[dict]:
    planned = [7, 3, 8, 18, 20, 16, 8, 10, 11, 9, 9, 8]
    actual = [7, 3, 9, 19, 22, 15, 7, 12, 8, 7, 10, 8]
    available = [8, 4, 10, 20, 18, 18, 9, 12, 9, 8, 12, 9]
    resource_types = [
        "Planner", "Cost analyst", "Buyer", "Construction engineer",
        "Electrical engineer", "Mechanical engineer", "Controls engineer",
        "Network engineer", "Commissioning engineer", "Operations engineer",
        "Logistics coordinator", "Quality inspector",
    ]
    return [
        {
            "Resource ID": f"RES-{index:03}",
            "Department": department,
            "Resource Type": resource_types[index - 1],
            "Planned Allocation (FTE)": planned[index - 1],
            "Actual Allocation (FTE)": actual[index - 1],
            "Utilization %": None,
            "Available Capacity (FTE)": available[index - 1],
            "Resource Shortage (FTE)": None,
        }
        for index, department in enumerate(DEPARTMENTS, 1)
    ]


def make_risks() -> list[dict]:
    records = [
        ("Supplier delivery slippage for server racks", "Supply Chain", 4, 4, "S. Iyer", "Expedite weekly factory updates; reserve a second transport slot.", date(2027, 4, 15), "In Progress"),
        ("Long-lead UPS battery shipment arrives late", "Procurement", 3, 5, "P. Shah", "Track customs milestones and hold a tested replacement module.", date(2027, 4, 10), "Open"),
        ("Construction access constraints reduce installation shifts", "Construction", 3, 4, "K. Rao", "Sequence work areas and agree two-shift permits in advance.", date(2027, 4, 5), "In Progress"),
        ("Unplanned feeder work delays energization", "Electrical Engineering", 3, 5, "P. Shah", "Complete isolation review and daily feeder-readiness checks.", date(2027, 4, 20), "Open"),
        ("Cooling performance misses design-day target", "Mechanical Engineering", 2, 5, "N. Das", "Run staged load testing and confirm corrective valve settings.", date(2027, 5, 15), "Open"),
        ("Fiber installation pathway congestion in AZ-02", "Fiber and Network", 4, 4, "D. Kulkarni", "Reserve documented alternate tray routes and inspect fill rates.", date(2027, 4, 18), "In Progress"),
        ("Budget pressure from expedited freight", "Finance", 3, 4, "R. Nair", "Approve expedite spend against contingency before release.", date(2027, 4, 7), "Open"),
        ("Controls alarm points omitted from test scripts", "Controls", 2, 4, "V. Menon", "Cross-check the point list against commissioning procedures.", date(2027, 5, 5), "Open"),
        ("Skilled commissioning coverage overlaps AZ work", "Commissioning", 3, 4, "M. Joshi", "Publish a zone-based test roster with named backup coverage.", date(2027, 5, 1), "In Progress"),
        ("Safety permit closes a planned installation work area", "Quality Assurance", 2, 5, "G. Kapoor", "Verify permits in the daily planning huddle and audit work boundaries.", date(2027, 4, 12), "Open"),
        ("Late design change affects rack row clearance", "Planning", 2, 3, "A. Mehta", "Freeze layout changes after multidisciplinary approval.", date(2027, 3, 10), "Resolved"),
        ("Network switch software fails acceptance validation", "Fiber and Network", 2, 4, "D. Kulkarni", "Qualify the approved release in the lab before site cutover.", date(2027, 5, 12), "Open"),
        ("Sensor supply shortfall leaves monitoring gaps", "Supply Chain", 3, 3, "L. Reddy", "Confirm allocation by zone and hold compatible spare sensors.", date(2027, 4, 24), "Open"),
        ("Quality records incomplete at construction sign-off", "Quality Assurance", 3, 3, "G. Kapoor", "Use a daily evidence register linked to each inspection point.", date(2027, 4, 30), "In Progress"),
        ("Site utility capacity confirmation misses energization gate", "Electrical Engineering", 2, 5, "P. Shah", "Obtain signed utility capacity evidence and escalation contacts.", date(2027, 4, 2), "Open"),
        ("Rack power distribution units arrive short of quantity", "Procurement", 2, 4, "S. Iyer", "Check supplier packing lists before dispatch and maintain spare units.", date(2027, 4, 16), "Open"),
        ("Operations handover materials are not approved on time", "Operations", 2, 3, "T. Singh", "Review the handover checklist weekly with document owners.", date(2027, 6, 15), "Open"),
        ("Repeated UPS load-bank test failure", "Commissioning", 2, 5, "M. Joshi", "Analyze protection settings and repeat with OEM support present.", date(2027, 5, 20), "Open"),
        ("Workforce availability falls during public holidays", "Construction", 2, 3, "K. Rao", "Confirm leave coverage and critical-path crew allocations.", date(2027, 4, 8), "Monitoring"),
        ("Late purchase-order approval delays cooling-unit release", "Finance", 2, 4, "R. Nair", "Set a purchase approval SLA and pre-review budget authority.", date(2027, 3, 5), "Resolved"),
        ("AZ-01 and AZ-02 test evidence uses inconsistent naming", "Quality Assurance", 2, 2, "G. Kapoor", "Use a single controlled evidence naming convention.", date(2027, 5, 8), "Open"),
        ("Handover demand assumption exceeds available capacity", "Planning", 3, 5, "A. Mehta", "Review need-by forecast with the customer and stage rack releases.", date(2027, 5, 20), "Open"),
    ]
    return [
        {
            "Risk ID": f"R-{index:03}",
            "Description": description,
            "Category": category,
            "Risk Owner Department": category,
            "Probability (1-5)": probability,
            "Impact (1-5)": impact,
            "Risk Score": None,
            "Severity": None,
            "Risk Owner": owner,
            "Mitigation Strategy": mitigation,
            "Target Resolution Date": resolution,
            "Current Status": status,
        }
        for index, (description, category, probability, impact, owner, mitigation, resolution, status) in enumerate(records, 1)
    ]


def make_procurement() -> list[dict]:
    purchase_orders = [
        ("Server racks", "Rackworks India", 50, 650_000, date(2027, 2, 8), 35, 3),
        ("Server racks", "Rackworks India", 50, 650_000, date(2027, 3, 25), 20, 8),
        ("UPS systems", "PowerGrid Systems", 8, 2_500_000, date(2027, 3, 12), 8, 6),
        ("UPS battery strings", "PowerGrid Systems", 16, 800_000, date(2027, 4, 15), 0, 0),
        ("Power distribution units", "ElectroWorks", 200, 135_000, date(2027, 4, 10), 120, 5),
        ("Power distribution units", "ElectroWorks", 200, 135_000, date(2027, 5, 4), 0, 0),
        ("Cooling units", "ThermalCore India", 16, 1_450_000, date(2027, 3, 22), 12, 4),
        ("Cooling units", "ThermalCore India", 16, 1_450_000, date(2027, 4, 22), 0, 0),
        ("Network switches", "NetAxis Solutions", 48, 320_000, date(2027, 4, 8), 28, 4),
        ("Network switches", "NetAxis Solutions", 48, 320_000, date(2027, 5, 12), 0, 0),
        ("Fiber-optic cables", "FiberLink India", 60, 85_000, date(2027, 3, 18), 42, 10),
        ("Fiber-optic cables", "FiberLink India", 60, 85_000, date(2027, 4, 25), 0, 0),
        ("Monitoring sensors", "SignalSense", 120, 16_000, date(2027, 4, 18), 70, 8),
        ("Monitoring sensors", "SignalSense", 120, 16_000, date(2027, 5, 15), 0, 0),
        ("Raised-floor containment", "SiteBuild Materials", 80, 105_000, date(2027, 2, 25), 80, 2),
        ("Electrical switchgear", "ElectroWorks", 4, 1_800_000, date(2027, 3, 30), 3, 7),
        ("Patch panels", "FiberLink India", 60, 34_000, date(2027, 4, 3), 40, 6),
        ("Leak detection sensors", "SignalSense", 36, 42_500, date(2027, 5, 3), 0, 0),
        ("Cable trays and supports", "SiteBuild Materials", 120, 55_000, date(2027, 3, 27), 110, 3),
        ("Cooling pipework kits", "ThermalCore India", 32, 280_000, date(2027, 4, 27), 0, 0),
        ("Commissioning load banks", "PowerGrid Systems", 4, 360_000, date(2027, 5, 8), 0, 0),
    ]
    rows = []
    for index, (item, supplier, quantity, unit_cost, expected, delivered, delay) in enumerate(purchase_orders, 1):
        actual = expected + timedelta(days=max(0, delay)) if delivered >= quantity else (
            min(REPORT_DATE, expected + timedelta(days=delay)) if delivered > 0 and expected <= REPORT_DATE else None
        )
        if delivered == quantity and actual and actual > REPORT_DATE:
            actual = REPORT_DATE
        zone = "AZ-01" if index % 2 else "AZ-02"
        rows.append(
            {
                "Purchase Order ID": f"PO-{index:04}",
                "Availability Zone": zone,
                "Equipment": item,
                "Supplier": supplier,
                "Ordered Quantity": quantity,
                "Delivered Quantity": delivered,
                "Expected Delivery Date": expected,
                "Actual Delivery Date": actual,
                "Delivery Delay (Days)": None,
                "Procurement Cost": quantity * unit_cost,
                "Delivery Status": None,
            }
        )
    return rows


def make_capacity() -> list[dict]:
    return [
        {
            "Availability Zone": "AZ-01",
            "Planned Rack Capacity": 100,
            "Installed Racks": 24,
            "Commissioned Racks": 14,
            "Operational Racks": 10,
            "Power Capacity (kW)": 600,
            "Power Requirements (kW)": 600,
            "Forecast Demand (Racks)": 100,
            "Capacity Utilization %": None,
            "Remaining Usable Capacity (Racks)": None,
            "Need-By Date": date(2027, 5, 15),
            "Forecast Handover Date": date(2027, 6, 25),
            "Available Power Capacity (kW)": 102,
            "Available Cooling Capacity (kW)": 90,
            "Assumed IT Load per Rack (kW)": LOAD_PER_RACK_KW,
            "Usable Rack Capacity (Racks)": None,
            "Power Utilization %": None,
        },
        {
            "Availability Zone": "AZ-02",
            "Planned Rack Capacity": 100,
            "Installed Racks": 18,
            "Commissioned Racks": 9,
            "Operational Racks": 7,
            "Power Capacity (kW)": 600,
            "Power Requirements (kW)": 600,
            "Forecast Demand (Racks)": 100,
            "Capacity Utilization %": None,
            "Remaining Usable Capacity (Racks)": None,
            "Need-By Date": date(2027, 5, 22),
            "Forecast Handover Date": date(2027, 6, 30),
            "Available Power Capacity (kW)": 84,
            "Available Cooling Capacity (kW)": 72,
            "Assumed IT Load per Rack (kW)": LOAD_PER_RACK_KW,
            "Usable Rack Capacity (Racks)": None,
            "Power Utilization %": None,
        },
    ]


def make_milestones() -> list[dict]:
    definitions = [
        ("Design approval", "P. Shah", date(2027, 2, 10), date(2027, 2, 20), date(2027, 2, 18)),
        ("Procurement completion", "S. Iyer", date(2027, 4, 15), date(2027, 4, 24), None),
        ("Construction completion", "K. Rao", date(2027, 5, 15), date(2027, 5, 24), None),
        ("Electrical readiness", "P. Shah", date(2027, 5, 25), date(2027, 6, 2), None),
        ("Network readiness", "D. Kulkarni", date(2027, 5, 28), date(2027, 6, 5), None),
        ("Commissioning completion", "M. Joshi", date(2027, 6, 20), date(2027, 6, 25), None),
        ("Customer handover", "T. Singh", date(2027, 6, 30), date(2027, 6, 30), None),
    ]
    rows = []
    milestone_number = 0
    for name, owner, baseline, forecast, actual in definitions:
        for zone in ("AZ-01", "AZ-02"):
            milestone_number += 1
            if name == "Design approval" and zone == "AZ-02":
                actual_date = date(2027, 2, 22)
            else:
                actual_date = actual
            if actual_date and actual_date <= REPORT_DATE:
                status = "Completed"
            elif baseline < REPORT_DATE:
                status = "Overdue"
            elif baseline <= REPORT_DATE + timedelta(days=14):
                status = "At Risk"
            else:
                status = "Upcoming"
            rows.append(
                {
                    "Milestone ID": f"MS-{milestone_number:03}",
                    "Availability Zone": zone,
                    "Milestone": name,
                    "Owner": owner,
                    "Baseline Date": baseline,
                    "Forecast Date": forecast,
                    "Actual Date": actual_date,
                    "Milestone Status": status,
                    "Variance (Days)": None,
                }
            )
    return rows


def make_issues() -> list[dict]:
    records = [
        ("AZ-02 fiber tray congestion blocks cable pull", "Network", "High", "Fiber and Network", "Re-route through approved west-side tray and verify bend radius.", date(2027, 4, 7), "In Progress"),
        ("UPS test script missing bypass transfer evidence", "Testing", "High", "Commissioning", "Add witnessed bypass test steps and OEM sign-off.", date(2027, 5, 12), "Open"),
        ("Server rack delivery short by 30 units", "Supply Chain", "Critical", "Procurement", "Agree partial shipment schedule and reserve alternate stock.", date(2027, 4, 15), "In Progress"),
        ("Cooling valve actuator alarms intermittently", "Mechanical", "High", "Mechanical Engineering", "Replace suspect actuator and repeat integrated functional test.", date(2027, 4, 14), "Open"),
        ("Feeder termination inspection awaiting records", "Electrical", "Medium", "Electrical Engineering", "Upload signed torque and insulation-resistance records.", date(2027, 4, 5), "Open"),
        ("Design approval evidence missing one discipline signature", "Governance", "Medium", "Planning", "Obtain final design review signature and baseline change record.", date(2027, 3, 10), "Resolved"),
        ("Two monitoring points have mismatched sensor tags", "Controls", "Medium", "Controls", "Reconcile point list and re-run end-to-end alarm test.", date(2027, 5, 18), "Open"),
        ("Purchase order approval exceeds finance turnaround target", "Finance", "High", "Finance", "Escalate the approval queue and publish contingency thresholds.", date(2027, 4, 3), "In Progress"),
        ("Raised-floor inspection record not attached to turnover pack", "Quality", "Low", "Quality Assurance", "Attach approved inspection evidence to the controlled folder.", date(2027, 4, 11), "Open"),
        ("Cooling unit shipment misses AZ-02 booking window", "Supply Chain", "High", "Supply Chain", "Reserve the next carrier slot and verify unloading access.", date(2027, 4, 22), "Open"),
        ("Network failover test fails on one redundant link", "Network", "Critical", "Fiber and Network", "Correct port configuration and repeat witnessed failover.", date(2027, 5, 20), "Open"),
        ("Holiday coverage leaves one work permit unassigned", "Safety", "Medium", "Construction", "Assign an approved permit deputy before the work shift.", date(2027, 4, 6), "In Progress"),
        ("Handover operations-training evidence outstanding", "Handover", "Low", "Operations", "Schedule zone-based training and file attendance records.", date(2027, 6, 12), "Open"),
        ("Budget contingency request awaits review", "Finance", "High", "Finance", "Submit the evidence-based forecast and cost-to-complete.", date(2027, 4, 8), "Open"),
    ]
    return [
        {
            "Issue ID": f"I-{index:03}",
            "Availability Zone": "AZ-01" if index % 2 else "AZ-02",
            "Problem Description": description,
            "Category": category,
            "Escalation Priority": priority,
            "Responsible Team": team,
            "Corrective Action": action,
            "Target Resolution Date": due,
            "Issue Status": status,
            "Actual Resolution Date": date(2027, 3, 20) if status == "Resolved" else None,
        }
        for index, (description, category, priority, team, action, due, status) in enumerate(records, 1)
    ]


def make_commissioning() -> list[dict]:
    tests = [
        ("Electrical system testing", "Electrical Engineering", date(2027, 5, 8)),
        ("UPS load and bypass testing", "Commissioning", date(2027, 5, 10)),
        ("Cooling system performance testing", "Mechanical Engineering", date(2027, 5, 12)),
        ("Network connectivity validation", "Fiber and Network", date(2027, 5, 15)),
        ("Safety inspection", "Quality Assurance", date(2027, 5, 18)),
        ("Quality verification", "Quality Assurance", date(2027, 5, 20)),
        ("Commissioning readiness review", "Commissioning", date(2027, 6, 20)),
        ("Handover approval", "Operations", date(2027, 6, 30)),
    ]
    outcomes = [
        [("AZ-01", "In Progress", None), ("AZ-02", "Blocked", None)],
        [("AZ-01", "Failed", date(2027, 3, 27)), ("AZ-02", "Not Started", None)],
        [("AZ-01", "In Progress", None), ("AZ-02", "Not Started", None)],
        [("AZ-01", "Passed", date(2027, 3, 16)), ("AZ-02", "Failed", date(2027, 3, 24))],
        [("AZ-01", "Passed", date(2027, 3, 11)), ("AZ-02", "Passed", date(2027, 3, 18))],
        [("AZ-01", "In Progress", None), ("AZ-02", "Not Started", None)],
        [("AZ-01", "Not Started", None), ("AZ-02", "Not Started", None)],
        [("AZ-01", "Not Started", None), ("AZ-02", "Not Started", None)],
    ]
    rows = []
    for test_index, (name, owner, planned_date) in enumerate(tests):
        for zone, status, actual_date in outcomes[test_index]:
            rows.append(
                {
                    "Test ID": f"TC-{len(rows) + 1:03}",
                    "Availability Zone": zone,
                    "Test or Readiness Check": name,
                    "Responsible Department": owner,
                    "Planned Test Date": planned_date,
                    "Actual Test Date": actual_date,
                    "Test Status": status,
                    "Test Result": "Pass" if status == "Passed" else "Fail" if status == "Failed" else "Pending",
                    "Completion %": 1 if status in ("Passed", "Failed") else 0.5 if status == "In Progress" else 0,
                    "Evidence Reference": f"SIM-{zone.replace('-', '')}-TC{len(rows) + 1:03}",
                    "Readiness Notes": (
                        "Simulated failed test; corrective action required before retest."
                        if status == "Failed"
                        else "Passed during the simulated reporting period."
                        if status == "Passed"
                        else "Synthetic planning status; update after witnessed execution."
                    ),
                }
            )
    return rows


def make_coe() -> list[dict]:
    incidents = [
        ("AZ-02 fiber pull obstructed by an unrecorded tray branch", "Latest field routing sketch was not included in the pull plan.", "Cable installation slipped by 8 simulated days; network retest moved.", "Re-routed through an inspected tray branch and repeated continuity testing.", "Use signed, revision-controlled route walkdowns before cable-pull release.", "Fiber and Network", "Add route walkdown evidence to the pre-pull readiness review."),
        ("UPS bypass acceptance test failed on the first attempt", "Test script and control interlock sequence were not aligned.", "One synthetic UPS test failed and commissioning retest was required.", "Updated the sequence with the OEM; repeated and recorded witnessed checks.", "Perform an independent script-to-control logic review before factory and site tests.", "Commissioning", "Treat test-script review as a formal acceptance hold point."),
        ("Thirty server racks were absent from a partial supplier dispatch", "Transport loading evidence was not reconciled to the purchase order.", "Installation work fronts had reduced simulated rack availability.", "Agreed a tracked second shipment and reserved an alternate transport window.", "Reconcile serialised packing lists before dispatch release.", "Supply Chain", "Track delivered quantities separately from estimated ship dates."),
        ("Cooling alarms appeared during simulated staged commissioning", "Control-point mapping had not been validated against the equipment schedule.", "Cooling performance sign-off remained blocked until alarm mapping was corrected.", "Corrected sensor mapping and repeated the integrated alarm and trend test.", "Apply peer review and end-to-end point-to-point testing to each zone.", "Controls", "Include the point-list revision in each test evidence pack."),
        ("A work area was paused because a permit approver was unavailable", "Holiday roster did not identify an authorised permit deputy.", "A construction work window was lost in the synthetic schedule.", "Assigned an approved deputy and re-sequenced the crew to a permitted zone.", "Maintain a named, shift-by-shift permit coverage roster.", "Construction", "Confirm permit coverage during the daily look-ahead meeting."),
        ("AZ-01 inspection evidence was missing at a turnover review", "Inspection records were stored outside the controlled evidence register.", "Simulated acceptance review required rework before document closure.", "Moved signed records to the controlled register and repeated the evidence check.", "Use one indexed evidence log with named record owners.", "Quality Assurance", "Make evidence completeness a closure gate, not a handover clean-up activity."),
    ]
    return [
        {
            "Incident ID": f"COE-{index:03}",
            "Problem Description": problem,
            "Root Cause": cause,
            "Impact": impact,
            "Corrective Action": correction,
            "Preventive Action": prevention,
            "Responsible Team": team,
            "Lessons Learned": lesson,
            "Incident Date": date(2027, 2, 12) + timedelta(days=index * 7),
        }
        for index, (problem, cause, impact, correction, prevention, team, lesson) in enumerate(incidents, 1)
    ]


def make_dimensions() -> tuple[list[dict], list[dict], list[dict]]:
    dimension_dates = []
    cursor = date(2027, 1, 1)
    while cursor <= date(2027, 12, 31):
        dimension_dates.append(
            {
                "Date": cursor,
                "Year": cursor.year,
                "Quarter": f"Q{(cursor.month - 1) // 3 + 1}",
                "Month Number": cursor.month,
                "Month": calendar.month_name[cursor.month],
                "Year-Month": cursor.strftime("%Y-%m"),
                "Week Commencing": cursor - timedelta(days=cursor.weekday()),
            }
        )
        cursor += timedelta(days=1)
    zones = [
        {"Availability Zone": "AZ-01", "Country": "India (simulated)", "Planned Racks": 100, "Target IT Load (kW)": 600},
        {"Availability Zone": "AZ-02", "Country": "India (simulated)", "Planned Racks": 100, "Target IT Load (kW)": 600},
    ]
    departments = [
        {"Department": department, "Department Owner": DEPARTMENT_OWNERS[department], "Team Type": "Cross-functional delivery"}
        for department in DEPARTMENTS
    ]
    return dimension_dates, zones, departments


def make_project_parameters() -> list[dict]:
    return [
        {"Parameter": "Reporting Date", "Value": as_iso(REPORT_DATE), "Unit": "ISO date"},
        {"Parameter": "Project Start Date", "Value": as_iso(PROJECT_START), "Unit": "ISO date"},
        {"Parameter": "Project End Date", "Value": as_iso(PROJECT_END), "Unit": "ISO date"},
        {"Parameter": "Planned Budget", "Value": "400000000", "Unit": "INR"},
        {"Parameter": "Planned Racks", "Value": "200", "Unit": "racks"},
        {"Parameter": "Planned Racks per Availability Zone", "Value": "100", "Unit": "racks"},
        {"Parameter": "Assumed IT Load per Rack", "Value": "6", "Unit": "kW"},
        {"Parameter": "Total Planned IT Load", "Value": "1200", "Unit": "kW"},
        {"Parameter": "Data Classification", "Value": "SYNTHETIC; NOT REAL INFRASTRUCTURE DATA", "Unit": "label"},
    ]


def populate_datasets() -> None:
    tasks = make_task_rows()
    budget = make_budget_rows()
    resources = make_resources()
    risks = make_risks()
    procurement = make_procurement()
    capacity = make_capacity()
    milestones = make_milestones()
    issues = make_issues()
    commissioning = make_commissioning()
    corrections = make_coe()
    dates, zones, departments = make_dimensions()
    parameters = make_project_parameters()

    tables = {
        "Project Schedule": tasks,
        "Budget Tracker": budget,
        "Resource Tracker": resources,
        "Risk Register": risks,
        "Procurement Tracker": procurement,
        "Capacity Planning": capacity,
        "Milestone Tracker": milestones,
        "Issue and Escalation Log": issues,
        "Testing and Commissioning": commissioning,
        "Correction of Errors": corrections,
        "Date Dimension": dates,
        "Availability Zone Dimension": zones,
        "Department Dimension": departments,
        "Project Parameters": parameters,
    }
    for item in budget:
        item["Remaining Budget"] = item["Planned Budget"] - item["Actual Expenditure"] - item["Committed Expenditure"]
        item["Forecast Final Cost"] = (
            item["Actual Expenditure"]
            if item["Month"] <= date(2027, REPORT_DATE.month, 1)
            else round(item["Planned Budget"] * 1.08, 2)
        )
        item["Budget Variance"] = item["Planned Budget"] - item["Forecast Final Cost"]
        item["Cost Utilization %"] = item["Actual Expenditure"] / item["Planned Budget"] if item["Planned Budget"] else 0
    for item in resources:
        item["Utilization %"] = item["Actual Allocation (FTE)"] / item["Available Capacity (FTE)"]
        item["Resource Shortage (FTE)"] = max(0, item["Planned Allocation (FTE)"] - item["Available Capacity (FTE)"])
    for item in risks:
        item["Risk Score"] = item["Probability (1-5)"] * item["Impact (1-5)"]
        score = item["Risk Score"]
        item["Severity"] = "Critical" if score >= 16 else "High" if score >= 10 else "Medium" if score >= 5 else "Low"
    for item in procurement:
        expected = item["Expected Delivery Date"]
        actual = item["Actual Delivery Date"]
        if item["Delivered Quantity"] >= item["Ordered Quantity"]:
            item["Delivery Status"] = "Delivered"
            item["Delivery Delay (Days)"] = max(0, ((actual or expected) - expected).days)
        elif item["Delivered Quantity"]:
            item["Delivery Status"] = "Partial"
            item["Delivery Delay (Days)"] = max(0, ((actual or REPORT_DATE) - expected).days) if expected <= REPORT_DATE else 0
        elif expected < REPORT_DATE:
            item["Delivery Status"] = "Overdue"
            item["Delivery Delay (Days)"] = (REPORT_DATE - expected).days
        else:
            item["Delivery Status"] = "In Transit"
            item["Delivery Delay (Days)"] = 0
    for item in capacity:
        item["Power Requirements (kW)"] = item["Forecast Demand (Racks)"] * item["Assumed IT Load per Rack (kW)"]
        usable = min(
            item["Commissioned Racks"],
            item["Available Power Capacity (kW)"] // item["Assumed IT Load per Rack (kW)"],
            item["Available Cooling Capacity (kW)"] // item["Assumed IT Load per Rack (kW)"],
        )
        item["Usable Rack Capacity (Racks)"] = usable
        item["Capacity Utilization %"] = item["Operational Racks"] / usable if usable else 0
        item["Remaining Usable Capacity (Racks)"] = max(0, usable - item["Operational Racks"])
        item["Power Utilization %"] = (
            item["Operational Racks"] * item["Assumed IT Load per Rack (kW)"] / item["Available Power Capacity (kW)"]
            if item["Available Power Capacity (kW)"]
            else 0
        )
    for item in milestones:
        item["Variance (Days)"] = ((item["Actual Date"] or item["Forecast Date"]) - item["Baseline Date"]).days
    for item in commissioning:
        status = item["Test Status"]
        item["Completion %"] = 1 if status in ("Passed", "Failed") else 0.5 if status == "In Progress" else 0
    file_names = {
        "Project Schedule": "project_schedule.csv",
        "Budget Tracker": "budget_tracker.csv",
        "Resource Tracker": "resource_tracker.csv",
        "Risk Register": "risk_register.csv",
        "Procurement Tracker": "procurement_tracker.csv",
        "Capacity Planning": "capacity_planning.csv",
        "Milestone Tracker": "milestone_tracker.csv",
        "Issue and Escalation Log": "issue_log.csv",
        "Testing and Commissioning": "testing_commissioning.csv",
        "Correction of Errors": "correction_of_errors.csv",
        "Date Dimension": "date_dimension.csv",
        "Availability Zone Dimension": "availability_zone_dimension.csv",
        "Department Dimension": "department_dimension.csv",
        "Project Parameters": "project_parameters.csv",
    }
    for key, rows in tables.items():
        write_csv(file_names[key], rows)
    manifest = [
        {
            "Dataset File": filename,
            "Dataset Grain": {
                "Project Schedule": "One delivery activity",
                "Budget Tracker": "One department per project month",
                "Resource Tracker": "One department capacity snapshot",
                "Risk Register": "One simulated risk",
                "Procurement Tracker": "One purchase order",
                "Capacity Planning": "One availability-zone readiness snapshot",
                "Milestone Tracker": "One milestone per availability zone",
                "Issue and Escalation Log": "One simulated project issue",
                "Testing and Commissioning": "One readiness check per availability zone",
                "Correction of Errors": "One simulated learning incident",
                "Date Dimension": "One calendar date in 2027",
                "Availability Zone Dimension": "One hypothetical availability zone",
                "Department Dimension": "One cross-functional delivery department",
                "Project Parameters": "One project-level planning assumption",
            }[key],
            "Primary Key": {
                "Project Schedule": "Task ID",
                "Budget Tracker": "Department + Month",
                "Resource Tracker": "Resource ID",
                "Risk Register": "Risk ID",
                "Procurement Tracker": "Purchase Order ID",
                "Capacity Planning": "Availability Zone",
                "Milestone Tracker": "Milestone ID",
                "Issue and Escalation Log": "Issue ID",
                "Testing and Commissioning": "Test ID",
                "Correction of Errors": "Incident ID",
                "Date Dimension": "Date",
                "Availability Zone Dimension": "Availability Zone",
                "Department Dimension": "Department",
                "Project Parameters": "Parameter",
            }[key],
            "Classification": "SIMULATED TRAINING DATA - NOT REAL FACILITY DATA",
            "Reporting Date": REPORT_DATE,
        }
        for key, filename in file_names.items()
    ]
    write_csv("dataset_manifest.csv", manifest)

    global TABLES, PROJECT_TASKS, MILESTONES
    TABLES = tables
    PROJECT_TASKS = tasks
    MILESTONES = milestones


def workbook_formula_data(table_name: str) -> list[dict]:
    return TABLES[table_name]


def write_table_sheet(wb: Workbook, name: str, title: str, subtitle: str, data_table: str, excel_table_name: str | None = None):
    ws = wb.create_sheet(name)
    rows = workbook_formula_data(data_table)
    headers = list(rows[0].keys())
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    title_cell = ws.cell(1, 1, title)
    title_cell.font = Font(name="Aptos Display", size=17, bold=True, color=WHITE)
    title_cell.fill = PatternFill("solid", fgColor=NAVY)
    title_cell.alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 31
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    subtitle_cell = ws.cell(2, 1, subtitle)
    subtitle_cell.font = Font(name="Aptos", size=10, italic=True, color=DARK_GREY)
    subtitle_cell.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[2].height = 27
    header_row = 4
    first_data_row = header_row + 1
    for col, header in enumerate(headers, 1):
        cell = ws.cell(header_row, col, header)
        cell.fill = PatternFill("solid", fgColor=BLUE)
        cell.font = Font(name="Aptos", size=10, bold=True, color=WHITE)
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[header_row].height = 32
    for row_index, item in enumerate(rows, first_data_row):
        for col_index, header in enumerate(headers, 1):
            value = item.get(header)
            cell = ws.cell(row_index, col_index, value)
            cell.font = Font(name="Aptos", size=10, color="20252B")
            cell.alignment = Alignment(vertical="top", wrap_text=header in {
                "Task Name", "Dependencies", "Description", "Mitigation Strategy",
                "Problem Description", "Root Cause", "Impact", "Corrective Action",
                "Preventive Action", "Lessons Learned", "Readiness Notes", "Equipment",
            })
            if row_index % 2 == 1:
                cell.fill = PatternFill("solid", fgColor="F6F8FB")
            if isinstance(value, date):
                cell.number_format = "dd-mmm-yyyy"
            if header.endswith("%"):
                cell.number_format = "0%"
            if "Budget" in header or "Expenditure" in header or "Cost" in header or "Variance" in header:
                if header not in {"Schedule Variance (Days)", "Variance (Days)"}:
                    cell.number_format = f'"{RUPEE}"#,##0'
            if "FTE" in header:
                cell.number_format = "0.0"
    last_row = first_data_row + len(rows) - 1
    ref = f"A{header_row}:{get_column_letter(len(headers))}{last_row}"
    ws.freeze_panes = f"A{first_data_row}"
    ws.sheet_view.showGridLines = False
    ws.auto_filter.ref = ref
    for col, header in enumerate(headers, 1):
        sample = [len(str(header))] + [min(45, len(str(rows[i].get(header, "") or ""))) for i in range(min(15, len(rows)))]
        width = max(12, min(36, max(sample, default=12) + 2))
        if header in {"Description", "Mitigation Strategy", "Problem Description", "Root Cause", "Impact", "Corrective Action", "Preventive Action", "Lessons Learned", "Readiness Notes"}:
            width = 50
        elif header in {"Task Name", "Project Phase", "Responsible Department", "Department", "Test or Readiness Check", "Supplier", "Equipment"}:
            width = max(width, 26 if header != "Task Name" else 39)
        elif "Date" in header:
            width = max(width, 16)
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "1:4"
    return ws, first_data_row, last_row


def set_formula(ws, row: int, header: str, headers: list[str], formula: str, percent: bool = False, numeric_format: str | None = None):
    cell = ws.cell(row, headers.index(header) + 1, formula)
    if percent:
        cell.number_format = "0%"
    elif numeric_format:
        cell.number_format = numeric_format


def configure_workbook_formulas(wb: Workbook, sheet_ranges: dict[str, tuple[int, int, list[str]]]) -> None:
    ws = wb["Master Project Schedule"]
    first, last, headers = sheet_ranges["Master Project Schedule"]
    for row in range(first, last + 1):
        set_formula(ws, row, "Schedule Variance (Days)", headers, f'=IF(J{row}<>"",J{row}-H{row},K{row}-H{row})', numeric_format="0")
        ws.cell(row, 13).number_format = "0%"
    ws.conditional_formatting.add(
        f"O{first}:O104",
        CellIsRule(operator="greaterThan", formula=["0"], fill=PatternFill("solid", fgColor=RED_LIGHT), font=Font(color=RED)),
    )
    ws.conditional_formatting.add(
        f"P{first}:P104",
        FormulaRule(formula=[f'$P{first}="Complete"'], fill=PatternFill("solid", fgColor=GREEN_LIGHT)),
    )
    ws.conditional_formatting.add(
        f"P{first}:P104",
        FormulaRule(formula=[f'$P{first}="Delayed"'], fill=PatternFill("solid", fgColor=RED_LIGHT)),
    )
    ws.conditional_formatting.add(
        f"P{first}:P104",
        FormulaRule(formula=[f'$P{first}="In Progress"'], fill=PatternFill("solid", fgColor=AMBER_LIGHT)),
    )

    ws = wb["Budget Tracker"]
    first, last, headers = sheet_ranges["Budget Tracker"]
    for row in range(first, last + 1):
        set_formula(ws, row, "Remaining Budget", headers, f"=C{row}-D{row}-E{row}", numeric_format=f'"{RUPEE}"#,##0')
        set_formula(ws, row, "Forecast Final Cost", headers, f'=IF(B{row}<=DATE(YEAR(DATE(2027,3,31)),MONTH(DATE(2027,3,31)),1),D{row},C{row}*1.08)', numeric_format=f'"{RUPEE}"#,##0')
        set_formula(ws, row, "Budget Variance", headers, f"=C{row}-G{row}", numeric_format=f'"{RUPEE}"#,##0')
        set_formula(ws, row, "Cost Utilization %", headers, f'=IFERROR(D{row}/C{row},0)', percent=True)
    ws.conditional_formatting.add(
        f"G{first}:G{last}",
        CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", fgColor=RED_LIGHT), font=Font(color=RED)),
    )

    ws = wb["Resource Tracker"]
    first, last, headers = sheet_ranges["Resource Tracker"]
    for row in range(first, last + 1):
        set_formula(ws, row, "Utilization %", headers, f"=IFERROR(E{row}/G{row},0)", percent=True)
        set_formula(ws, row, "Resource Shortage (FTE)", headers, f"=MAX(0,D{row}-G{row})", numeric_format="0.0")
    ws.conditional_formatting.add(
        f"H{first}:H{last}",
        CellIsRule(operator="greaterThan", formula=["0"], fill=PatternFill("solid", fgColor=AMBER_LIGHT)),
    )

    ws = wb["Risk Register"]
    first, last, headers = sheet_ranges["Risk Register"]
    probability_col = get_column_letter(headers.index("Probability (1-5)") + 1)
    impact_col = get_column_letter(headers.index("Impact (1-5)") + 1)
    score_col = get_column_letter(headers.index("Risk Score") + 1)
    severity_col = get_column_letter(headers.index("Severity") + 1)
    for row in range(first, last + 1):
        set_formula(ws, row, "Risk Score", headers, f"={probability_col}{row}*{impact_col}{row}", numeric_format="0")
        set_formula(ws, row, "Severity", headers, f'=IF({score_col}{row}>=16,"Critical",IF({score_col}{row}>=10,"High",IF({score_col}{row}>=5,"Medium","Low")))')
    ws.conditional_formatting.add(
        f"{severity_col}{first}:{severity_col}{last}",
        FormulaRule(formula=[f'${severity_col}{first}="Critical"'], fill=PatternFill("solid", fgColor=RED_LIGHT), font=Font(color=RED, bold=True)),
    )
    ws.conditional_formatting.add(
        f"{severity_col}{first}:{severity_col}{last}",
        FormulaRule(formula=[f'${severity_col}{first}="High"'], fill=PatternFill("solid", fgColor=AMBER_LIGHT)),
    )

    ws = wb["Procurement Tracker"]
    first, last, headers = sheet_ranges["Procurement Tracker"]
    for row in range(first, last + 1):
        set_formula(ws, row, "Delivery Delay (Days)", headers, f'=IF(F{row}>=E{row},MAX(0,H{row}-G{row}),IF(G{row}<DATE(2027,3,31),MAX(0,DATE(2027,3,31)-G{row}),0))', numeric_format="0")
        set_formula(ws, row, "Delivery Status", headers, f'=IF(F{row}>=E{row},"Delivered",IF(F{row}>0,"Partial",IF(G{row}<DATE(2027,3,31),"Overdue","In Transit")))')
    ws.conditional_formatting.add(
        f"K{first}:K{last}",
        FormulaRule(formula=[f'$K{first}="Overdue"'], fill=PatternFill("solid", fgColor=RED_LIGHT)),
    )
    ws.conditional_formatting.add(
        f"I{first}:I{last}",
        CellIsRule(operator="greaterThan", formula=["0"], fill=PatternFill("solid", fgColor=AMBER_LIGHT)),
    )

    ws = wb["Capacity Planning"]
    first, last, headers = sheet_ranges["Capacity Planning"]
    for row in range(first, last + 1):
        set_formula(ws, row, "Power Requirements (kW)", headers, f"=H{row}*O{row}", numeric_format="#,##0")
        set_formula(ws, row, "Usable Rack Capacity (Racks)", headers, f"=MIN(D{row},ROUNDDOWN(M{row}/O{row},0),ROUNDDOWN(N{row}/O{row},0))", numeric_format="#,##0")
        set_formula(ws, row, "Capacity Utilization %", headers, f"=IFERROR(E{row}/P{row},0)", percent=True)
        set_formula(ws, row, "Remaining Usable Capacity (Racks)", headers, f"=MAX(0,P{row}-E{row})", numeric_format="#,##0")
        set_formula(ws, row, "Power Utilization %", headers, f"=IFERROR(E{row}*O{row}/M{row},0)", percent=True)

    ws = wb["Milestone Tracker"]
    first, last, headers = sheet_ranges["Milestone Tracker"]
    for row in range(first, last + 1):
        set_formula(ws, row, "Variance (Days)", headers, f'=IF(G{row}<>"",G{row}-E{row},F{row}-E{row})', numeric_format="0")
    ws.conditional_formatting.add(
        f"I{first}:I{last}",
        CellIsRule(operator="greaterThan", formula=["0"], fill=PatternFill("solid", fgColor=RED_LIGHT)),
    )

    # The testing readiness field is a formula so the workbook stays consistent as results are updated.
    ws = wb["Testing and Commissioning"]
    first, last, headers = sheet_ranges["Testing and Commissioning"]
    for row in range(first, last + 1):
        set_formula(ws, row, "Completion %", headers, f'=IF(G{row}="Passed",1,IF(G{row}="Failed",1,IF(G{row}="In Progress",0.5,0)))', percent=True)
    ws.conditional_formatting.add(
        f"G{first}:G{last}",
        FormulaRule(formula=[f'$G{first}="Failed"'], fill=PatternFill("solid", fgColor=RED_LIGHT)),
    )
    ws.conditional_formatting.add(
        f"G{first}:G{last}",
        FormulaRule(formula=[f'$G{first}="Passed"'], fill=PatternFill("solid", fgColor=GREEN_LIGHT)),
    )


def add_dropdown(ws, cell_range: str, formula: str, prompt: str, title: str) -> None:
    validation = DataValidation(type="list", formula1=formula, allow_blank=True)
    validation.errorTitle = "Select a listed value"
    validation.error = "Choose an item from the approved list."
    validation.promptTitle = title
    validation.prompt = prompt
    ws.add_data_validation(validation)
    validation.add(cell_range)


def add_list_name(wb: Workbook, name: str, reference: str) -> None:
    from openpyxl.workbook.defined_name import DefinedName

    wb.defined_names.add(DefinedName(name, attr_text=reference))


def configure_data_validation(wb: Workbook, sheet_ranges: dict[str, tuple[int, int, list[str]]]) -> None:
    lists = wb.create_sheet("Lookup Lists")
    values = {
        "A": ("Task Status", ["Complete", "In Progress", "Delayed", "Not Started"]),
        "B": ("Priority", ["Low", "Medium", "High", "Critical"]),
        "C": ("Risk Status", ["Open", "In Progress", "Monitoring", "Resolved"]),
        "D": ("Delivery Status", ["Delivered", "Partial", "Overdue", "In Transit"]),
        "E": ("Issue Status", ["Open", "In Progress", "Blocked", "Resolved"]),
        "F": ("Test Status", ["Not Started", "In Progress", "Passed", "Failed", "Blocked"]),
        "G": ("Escalation Priority", ["Low", "Medium", "High", "Critical"]),
        "H": ("Availability Zone", ["AZ-01", "AZ-02"]),
        "I": ("Department", DEPARTMENTS),
    }
    for column, (heading, options) in values.items():
        lists[f"{column}1"] = heading
        for row, option in enumerate(options, 2):
            lists[f"{column}{row}"] = option
    add_list_name(wb, "TaskStatuses", "'Lookup Lists'!$A$2:$A$5")
    add_list_name(wb, "TaskPriorities", "'Lookup Lists'!$B$2:$B$5")
    add_list_name(wb, "RiskStatuses", "'Lookup Lists'!$C$2:$C$5")
    add_list_name(wb, "DeliveryStatuses", "'Lookup Lists'!$D$2:$D$5")
    add_list_name(wb, "IssueStatuses", "'Lookup Lists'!$E$2:$E$5")
    add_list_name(wb, "TestStatuses", "'Lookup Lists'!$F$2:$F$6")
    add_list_name(wb, "EscalationPriorities", "'Lookup Lists'!$G$2:$G$5")
    add_list_name(wb, "AvailabilityZones", "'Lookup Lists'!$H$2:$H$3")
    add_list_name(wb, "Departments", "'Lookup Lists'!$I$2:$I$13")
    add_list_name(wb, "DashboardZoneFilters", "'Lookup Lists'!$J$2:$J$4")
    add_list_name(wb, "DashboardDepartmentFilters", "'Lookup Lists'!$K$2:$K$14")
    lists.sheet_state = "hidden"

    task_first, task_last, _ = sheet_ranges["Master Project Schedule"]
    ws = wb["Master Project Schedule"]
    add_dropdown(ws, f"N{task_first}:N104", "=TaskPriorities", "Choose task priority", "Priority")
    add_dropdown(ws, f"P{task_first}:P104", "=TaskStatuses", "Choose task status", "Task status")
    risk_first, risk_last, _ = sheet_ranges["Risk Register"]
    risk_ws = wb["Risk Register"]
    add_dropdown(risk_ws, f"D{risk_first}:D{risk_last}", "=Departments", "Select the accountable risk owner department", "Risk owner department")
    add_dropdown(risk_ws, f"L{risk_first}:L{risk_last}", "=RiskStatuses", "Choose risk status", "Risk status")
    procurement_first, procurement_last, _ = sheet_ranges["Procurement Tracker"]
    procurement_ws = wb["Procurement Tracker"]
    add_dropdown(procurement_ws, f"K{procurement_first}:K{procurement_last}", "=DeliveryStatuses", "Choose delivery status", "Delivery status")
    issue_first, issue_last, _ = sheet_ranges["Issue and Escalation Log"]
    issue_ws = wb["Issue and Escalation Log"]
    add_dropdown(issue_ws, f"E{issue_first}:E{issue_last}", "=EscalationPriorities", "Choose escalation priority", "Priority")
    add_dropdown(issue_ws, f"I{issue_first}:I{issue_last}", "=IssueStatuses", "Choose issue status", "Issue status")
    commissioning_first, commissioning_last, _ = sheet_ranges["Testing and Commissioning"]
    commissioning_ws = wb["Testing and Commissioning"]
    add_dropdown(commissioning_ws, f"G{commissioning_first}:G{commissioning_last}", "=TestStatuses", "Update after an executed check", "Test status")
    capacity_first, capacity_last, _ = sheet_ranges["Capacity Planning"]
    capacity_ws = wb["Capacity Planning"]
    add_dropdown(capacity_ws, f"A{capacity_first}:A{capacity_last}", "=AvailabilityZones", "Choose an availability zone", "Availability Zone")


def add_overview(wb: Workbook, sheet_ranges: dict[str, tuple[int, int, list[str]]]) -> None:
    ws = wb.create_sheet("Project Overview", 0)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    for col in range(1, 16):
        ws.column_dimensions[get_column_letter(col)].width = 14
    ws.column_dimensions["A"].width = 21
    ws.merge_cells("A1:O1")
    ws["A1"] = "DATA CENTER INFRASTRUCTURE | DELIVERY CONTROL"
    ws["A1"].font = Font(name="Aptos Display", size=19, bold=True, color=WHITE)
    ws["A1"].fill = PatternFill("solid", fgColor=NAVY)
    ws["A1"].alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 37
    ws.merge_cells("A2:O2")
    ws["A2"] = "SYNTHETIC TRAINING SIMULATION | India | AZ-01 + AZ-02 | Reporting date: 31 March 2027 | No real facility data"
    ws["A2"].font = Font(name="Aptos", size=10, bold=True, color=RED)
    ws["A2"].alignment = Alignment(vertical="center")
    ws.row_dimensions[2].height = 24
    labels = [
        ("Overall project completion", f'=IFERROR(AVERAGE(\'Master Project Schedule\'!M5:M{sheet_ranges["Master Project Schedule"][1]}),0)', "0%"),
        ("Planned project budget", f'=SUM(\'Budget Tracker\'!C5:C{sheet_ranges["Budget Tracker"][1]})/10000000', f'"{RUPEE}"0.00" Cr"'),
        ("Actual expenditure", f'=SUM(\'Budget Tracker\'!D5:D{sheet_ranges["Budget Tracker"][1]})/10000000', f'"{RUPEE}"0.00" Cr"'),
        ("Budget variance (favorable +)", f'=SUM(\'Budget Tracker\'!H5:H{sheet_ranges["Budget Tracker"][1]})/10000000', f'"{RUPEE}"0.00" Cr"'),
        ("Operational racks", f'=SUM(\'Capacity Planning\'!E5:E{sheet_ranges["Capacity Planning"][1]})', '0 "racks"'),
    ]
    for index, (heading, formula, number_format) in enumerate(labels):
        start_col = 1 + 3 * index
        end_col = start_col + 2
        letter_start = get_column_letter(start_col)
        letter_end = get_column_letter(end_col)
        ws.merge_cells(f"{letter_start}4:{letter_end}4")
        ws.merge_cells(f"{letter_start}5:{letter_end}6")
        title_cell = ws[f"{letter_start}4"]
        title_cell.value = heading
        title_cell.font = Font(name="Aptos", size=10, bold=True, color=WHITE)
        title_cell.fill = PatternFill("solid", fgColor=BLUE)
        title_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        value_cell = ws[f"{letter_start}5"]
        value_cell.value = formula
        value_cell.number_format = number_format
        value_cell.font = Font(name="Aptos Display", size=17, bold=True, color=NAVY)
        value_cell.fill = PatternFill("solid", fgColor=LIGHT_GREY)
        value_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws[f"{letter_start}6"].fill = PatternFill("solid", fgColor=LIGHT_GREY)
    ws.row_dimensions[4].height = 28
    ws.row_dimensions[5].height = 30
    ws.row_dimensions[6].height = 19

    ws["A8"] = "PROJECT BASELINE"
    ws["A8"].font = Font(bold=True, color=WHITE)
    ws["A8"].fill = PatternFill("solid", fgColor=TEAL)
    assumptions = [
        ("Project duration", "01 Jan 2027 - 30 Jun 2027 (six months)"),
        ("Availability Zones", "AZ-01 and AZ-02; India (hypothetical locations)"),
        ("Rack target", "200 total; 100 per Availability Zone"),
        ("IT load assumption", "6 kW per rack; 600 kW per zone; 1,200 kW total"),
        ("Simulated budget", f"{RUPEE}40 crore (INR 400,000,000); synthetic planning assumption"),
        ("Reporting date", REPORT_DATE),
        ("Lifecycle", "Requirements > Design > Procurement > Construction > Integration > Commissioning > Handover"),
    ]
    for index, (label, value) in enumerate(assumptions, 9):
        ws.cell(index, 1, label).font = Font(bold=True, color=NAVY)
        ws.merge_cells(start_row=index, start_column=2, end_row=index, end_column=7)
        value_cell = ws.cell(index, 2, value)
        if isinstance(value, date):
            value_cell.number_format = "dd-mmm-yyyy"
        value_cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[index].height = 24 if index < 15 else 34
    ws["I8"] = "EXECUTIVE CHECKS"
    ws["I8"].font = Font(bold=True, color=WHITE)
    ws["I8"].fill = PatternFill("solid", fgColor=TEAL)
    checks = [
        ("Total schedule tasks", f'=COUNTA(\'Master Project Schedule\'!A5:A{sheet_ranges["Master Project Schedule"][1]})', "0"),
        ("Tasks forecast late", f'=COUNTIF(\'Master Project Schedule\'!P5:P{sheet_ranges["Master Project Schedule"][1]},"Delayed")', "0"),
        ("High / critical open risks", f'=COUNTIFS(\'Risk Register\'!H5:H{sheet_ranges["Risk Register"][1]},"Critical",\'Risk Register\'!L5:L{sheet_ranges["Risk Register"][1]},"<>Resolved")+COUNTIFS(\'Risk Register\'!H5:H{sheet_ranges["Risk Register"][1]},"High",\'Risk Register\'!L5:L{sheet_ranges["Risk Register"][1]},"<>Resolved")', "0"),
        ("Completed milestones", f'=COUNTIF(\'Milestone Tracker\'!H5:H{sheet_ranges["Milestone Tracker"][1]},"Completed")', "0"),
        ("Forecast final cost", f'=SUM(\'Budget Tracker\'!G5:G{sheet_ranges["Budget Tracker"][1]})/10000000', f'"{RUPEE}"0.00" Cr"'),
        ("Forecast AZ-02 handover", f'=MAX(\'Milestone Tracker\'!F5:F{sheet_ranges["Milestone Tracker"][1]})', "dd-mmm-yyyy"),
    ]
    for row, (label, formula, number_format) in enumerate(checks, 9):
        ws.merge_cells(start_row=row, start_column=9, end_row=row, end_column=11)
        ws.merge_cells(start_row=row, start_column=12, end_row=row, end_column=15)
        label_cell = ws.cell(row, 9, label)
        label_cell.font = Font(bold=True, color=NAVY)
        value_cell = ws.cell(row, 12, formula)
        value_cell.number_format = number_format
        value_cell.font = Font(bold=True, color=BLUE)
        ws.row_dimensions[row].height = 24
    ws.merge_cells("A22:O22")
    ws["A22"] = "HOW TO USE THIS WORKBOOK"
    ws["A22"].font = Font(bold=True, color=WHITE)
    ws["A22"].fill = PatternFill("solid", fgColor=TEAL)
    ws.merge_cells("A23:O25")
    ws["A23"] = (
        "Update the blue-header tables with synthetic project events, keeping IDs unique and dates valid. "
        "Calculated fields update in Excel. Use the Executive Dashboard dropdown filters for AZ and department. "
        "The Gantt tab shows weekly planned and actual timelines. Refresh Excel PivotTables with Data > Refresh All. "
        "Follow powerbi/POWER_BI_BUILD_GUIDE.md to build the optional Power BI report."
    )
    ws["A23"].alignment = Alignment(wrap_text=True, vertical="top")
    ws["A23"].fill = PatternFill("solid", fgColor=LIGHT_GREY)
    ws["A23"].font = Font(size=10, color=DARK_GREY)
    ws.row_dimensions[23].height = 29
    ws.row_dimensions[24].height = 27
    ws.row_dimensions[25].height = 20
    ws.freeze_panes = "A4"


def add_gantt(wb: Workbook, sheet_ranges: dict[str, tuple[int, int, list[str]]]) -> None:
    ws = wb.create_sheet("Gantt Chart", 2)
    tasks = TABLES["Project Schedule"]
    ws.sheet_view.showGridLines = False
    first = 5
    gantt_capacity = 100
    fixed_headers = [
        "Task ID", "Availability Zone", "Project Phase", "Task Name",
        "Responsible Department", "Task Status", "Planned Start Date",
        "Planned End Date", "Actual Start Date", "Actual Completion Date", "Forecast Completion Date",
        "Completion Percentage", "Dependencies",
    ]
    for index, header in enumerate(fixed_headers, 1):
        ws.cell(4, index, header)
    weeks = [date(2027, 1, 4) + timedelta(days=7 * i) for i in range(26)]
    timeline_start_col = len(fixed_headers) + 1
    for index, week in enumerate(weeks):
        ws.cell(4, timeline_start_col + index, week)
        ws.cell(4, timeline_start_col + index).number_format = "dd mmm"
        ws.column_dimensions[get_column_letter(timeline_start_col + index)].width = 12
    last_col = timeline_start_col + len(weeks) - 1
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    ws.cell(1, 1, "WEEKLY INFRASTRUCTURE DELIVERY GANTT | SIMULATED")
    ws.cell(1, 1).font = Font(name="Aptos Display", size=17, bold=True, color=WHITE)
    ws.cell(1, 1).fill = PatternFill("solid", fgColor=NAVY)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
    ws.cell(2, 1, "Filled cells compare baseline plan with observed actual progress. Reporting cut-off: 31-Mar-2027.")
    ws.cell(2, 1).font = Font(italic=True, color=DARK_GREY)
    for col in range(1, last_col + 1):
        ws.cell(4, col).fill = PatternFill("solid", fgColor=BLUE)
        ws.cell(4, col).font = Font(bold=True, color=WHITE, size=9)
        ws.cell(4, col).alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[4].height = 35
    for offset in range(gantt_capacity):
        row = first + offset
        schedule_row = sheet_ranges["Master Project Schedule"][0] + offset
        for col, key in enumerate(fixed_headers, 1):
            source_col = list(tasks[0].keys()).index(key) + 1
            source_letter = get_column_letter(source_col)
            if "Date" in key:
                formula = (
                    f'=IF(\'Master Project Schedule\'!$A${schedule_row}="","",'
                    f'IF(\'Master Project Schedule\'!{source_letter}{schedule_row}="","",'
                    f'\'Master Project Schedule\'!{source_letter}{schedule_row}))'
                )
            else:
                formula = f'=IF(\'Master Project Schedule\'!$A${schedule_row}="","",\'Master Project Schedule\'!{source_letter}{schedule_row})'
            ws.cell(row, col, formula)
            if key == "Completion Percentage":
                ws.cell(row, col).number_format = "0%"
            if "Date" in key:
                ws.cell(row, col).number_format = "dd-mmm-yyyy"
        for week_index in range(len(weeks)):
            col = timeline_start_col + week_index
            letter = get_column_letter(col)
            formula = (
                f'=IF($A{row}="","",IF(AND($G{row}<={letter}$4+6,$H{row}>={letter}$4),"Planned",'
                f'IF(AND($I{row}<>"",$I{row}<={letter}$4+6,'
                f'IF($J{row}<>"",$J{row},DATE(2027,3,31))>={letter}$4),"Actual","")))'
            )
            ws.cell(row, col, formula)
            ws.cell(row, col).alignment = Alignment(horizontal="center")
    last = first + gantt_capacity - 1
    ws.conditional_formatting.add(
        f"{get_column_letter(timeline_start_col)}{first}:{get_column_letter(last_col)}{last}",
        FormulaRule(formula=[f'{get_column_letter(timeline_start_col)}{first}="Planned"'], fill=PatternFill("solid", fgColor=MID_GREY)),
    )
    for col in range(timeline_start_col + 1, last_col + 1):
        letter = get_column_letter(col)
        ws.conditional_formatting.add(
            f"{letter}{first}:{letter}{last}",
            FormulaRule(formula=[f'{letter}{first}="Planned"'], fill=PatternFill("solid", fgColor=MID_GREY)),
        )
        ws.conditional_formatting.add(
            f"{letter}{first}:{letter}{last}",
            FormulaRule(formula=[f'{letter}{first}="Actual"'], fill=PatternFill("solid", fgColor=GREEN)),
        )
    ws.conditional_formatting.add(f"F{first}:F{last}", FormulaRule(formula=[f'$F{first}="Delayed"'], fill=PatternFill("solid", fgColor=RED_LIGHT)))
    for col, width in enumerate([12, 13, 34, 41, 25, 16, 17, 17, 17, 18, 21, 17, 18], 1):
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.auto_filter.ref = f"A4:M{last}"
    ws.freeze_panes = "G5"
    ws.row_dimensions[1].height = 31
    ws.row_dimensions[2].height = 23


def add_dashboard(wb: Workbook, sheet_ranges: dict[str, tuple[int, int, list[str]]]) -> None:
    ws = wb.create_sheet("Executive Dashboard")
    ws.sheet_view.showGridLines = False
    for col in range(1, 17):
        ws.column_dimensions[get_column_letter(col)].width = 14
    ws.merge_cells("A1:P1")
    ws["A1"] = "EXECUTIVE DELIVERY DASHBOARD | SYNTHETIC SIMULATION"
    ws["A1"].font = Font(name="Aptos Display", size=18, bold=True, color=WHITE)
    ws["A1"].fill = PatternFill("solid", fgColor=NAVY)
    ws.row_dimensions[1].height = 37
    ws.merge_cells("A2:P2")
    ws["A2"] = "Reporting date: 31-Mar-2027 | Use the dropdowns to filter AZ-specific and department-specific schedule KPIs."
    ws["A2"].font = Font(italic=True, color=DARK_GREY)
    ws["A4"] = "Availability Zone filter"
    ws["A4"].font = Font(bold=True, color=NAVY)
    ws["B4"] = "All"
    ws["D4"] = "Department filter"
    ws["D4"].font = Font(bold=True, color=NAVY)
    ws["E4"] = "All"
    validation_az = DataValidation(type="list", formula1="=DashboardZoneFilters", allow_blank=False)
    validation_az.error = "Choose All, AZ-01, or AZ-02."
    ws.add_data_validation(validation_az)
    ws["B4"] = "All"
    validation_az.add("B4")
    validation_dept = DataValidation(type="list", formula1="=DashboardDepartmentFilters", allow_blank=False)
    ws.add_data_validation(validation_dept)
    ws["E4"] = "All"
    validation_dept.add("E4")
    data_validations = {
        "A": "All",
        "H": "All",
    }
    lookup_lists = wb["Lookup Lists"]
    lookup_lists["H1"] = "Availability Zone Filter"
    lookup_lists["H2"] = "AZ-01"
    lookup_lists["H3"] = "AZ-02"
    lookup_lists["H4"] = "All"
    # Use separate inclusive filter ranges so the dashboard starts in an unfiltered state.
    validation_az.formula1 = "=DashboardZoneFilters"
    lookup_lists["J1"] = "Availability Zone Filter"
    lookup_lists["J2"] = "All"
    lookup_lists["J3"] = "AZ-01"
    lookup_lists["J4"] = "AZ-02"
    lookup_lists["K1"] = "Department Filter"
    lookup_lists["K2"] = "All"
    for row, department in enumerate(DEPARTMENTS, 3):
        lookup_lists[f"K{row}"] = department
    validation_dept.formula1 = "=DashboardDepartmentFilters"
    ws["B4"].fill = PatternFill("solid", fgColor=LIGHT_GREY)
    ws["E4"].fill = PatternFill("solid", fgColor=LIGHT_GREY)
    ws["B4"].alignment = Alignment(horizontal="center")
    ws["E4"].alignment = Alignment(horizontal="center")

    schedule_first, schedule_last, _ = sheet_ranges["Master Project Schedule"]
    cards = [
        ("Completion", f'=IFERROR(SUMIFS(\'Master Project Schedule\'!M{schedule_first}:M{schedule_last},\'Master Project Schedule\'!B{schedule_first}:B{schedule_last},IF($B$4="All","*",$B$4),\'Master Project Schedule\'!E{schedule_first}:E{schedule_last},IF($E$4="All","*",$E$4))/COUNTIFS(\'Master Project Schedule\'!B{schedule_first}:B{schedule_last},IF($B$4="All","*",$B$4),\'Master Project Schedule\'!E{schedule_first}:E{schedule_last},IF($E$4="All","*",$E$4)),0)', "0%"),
        ("Tasks", f'=COUNTIFS(\'Master Project Schedule\'!B{schedule_first}:B{schedule_last},IF($B$4="All","*",$B$4),\'Master Project Schedule\'!E{schedule_first}:E{schedule_last},IF($E$4="All","*",$E$4))', "0"),
        ("Delayed tasks", f'=COUNTIFS(\'Master Project Schedule\'!B{schedule_first}:B{schedule_last},IF($B$4="All","*",$B$4),\'Master Project Schedule\'!E{schedule_first}:E{schedule_last},IF($E$4="All","*",$E$4),\'Master Project Schedule\'!P{schedule_first}:P{schedule_last},"Delayed")', "0"),
        ("Open high / critical risks", f'=COUNTIFS(\'Risk Register\'!H5:H{sheet_ranges["Risk Register"][1]},"Critical",\'Risk Register\'!L5:L{sheet_ranges["Risk Register"][1]},"<>Resolved")+COUNTIFS(\'Risk Register\'!H5:H{sheet_ranges["Risk Register"][1]},"High",\'Risk Register\'!L5:L{sheet_ranges["Risk Register"][1]},"<>Resolved")', "0"),
        ("Forecast final cost", f'=SUM(\'Budget Tracker\'!G5:G{sheet_ranges["Budget Tracker"][1]})/10000000', f'"{RUPEE}"0.00" Cr"'),
        ("Operational racks", f'=SUM(\'Capacity Planning\'!E5:E{sheet_ranges["Capacity Planning"][1]})', "0"),
    ]
    for index, (label, formula, number_format) in enumerate(cards):
        start_col = 1 + (index % 3) * 2
        top_row = 6 if index < 3 else 9
        col = get_column_letter(start_col)
        end = get_column_letter(start_col + 1)
        ws.merge_cells(f"{col}{top_row}:{end}{top_row}")
        ws.merge_cells(f"{col}{top_row+1}:{end}{top_row+2}")
        title = ws[f"{col}{top_row}"]
        title.value = label
        title.fill = PatternFill("solid", fgColor=BLUE)
        title.font = Font(bold=True, color=WHITE, size=9)
        title.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        value = ws[f"{col}{top_row+1}"]
        value.value = formula
        value.number_format = number_format
        value.fill = PatternFill("solid", fgColor=LIGHT_GREY)
        value.font = Font(size=15, bold=True, color=NAVY)
        value.alignment = Alignment(horizontal="center", vertical="center")
    summary_start = 14
    ws.cell(summary_start, 1, "Department")
    ws.cell(summary_start, 2, "Completion")
    for col in (1, 2):
        ws.cell(summary_start, col).fill = PatternFill("solid", fgColor=BLUE)
        ws.cell(summary_start, col).font = Font(bold=True, color=WHITE)
    for index, department in enumerate(DEPARTMENTS, summary_start + 1):
        ws.cell(index, 1, department)
        ws.cell(index, 2, f'=IFERROR(AVERAGEIF(\'Master Project Schedule\'!E{schedule_first}:E{schedule_last},A{index},\'Master Project Schedule\'!M{schedule_first}:M{schedule_last}),0)')
        ws.cell(index, 2).number_format = "0%"
    for row in range(summary_start + 1, summary_start + 1 + len(DEPARTMENTS)):
        ws.cell(row, 1).fill = PatternFill("solid", fgColor=LIGHT_GREY if row % 2 else WHITE)
        ws.cell(row, 2).fill = PatternFill("solid", fgColor=LIGHT_GREY if row % 2 else WHITE)
    chart = BarChart()
    chart.type = "bar"
    chart.style = 10
    chart.title = "Average task completion by department"
    chart.y_axis.title = "Completion %"
    chart.x_axis.title = "Department"
    chart.x_axis.delete = False
    chart.x_axis.tickLblPos = "nextTo"
    chart.height = 8
    chart.width = 16
    chart.add_data(Reference(ws, min_col=2, min_row=summary_start, max_row=summary_start + len(DEPARTMENTS)), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=summary_start + 1, max_row=summary_start + len(DEPARTMENTS)))
    chart.legend = None
    ws.add_chart(chart, "G6")

    budget_start, budget_last, _ = sheet_ranges["Budget Tracker"]
    monthly_summary_row = 31
    ws.cell(monthly_summary_row, 1, "Month")
    ws.cell(monthly_summary_row, 2, "Planned")
    ws.cell(monthly_summary_row, 3, "Actual")
    for col in range(1, 4):
        ws.cell(monthly_summary_row, col).font = Font(bold=True, color=WHITE)
        ws.cell(monthly_summary_row, col).fill = PatternFill("solid", fgColor=BLUE)
    for index in range(6):
        row = monthly_summary_row + index + 1
        month_start = date(2027, index + 1, 1)
        ws.cell(row, 1, month_start)
        ws.cell(row, 1).number_format = "mmm"
        ws.cell(row, 2, f'=SUMIF(\'Budget Tracker\'!B{budget_start}:B{budget_last},A{row},\'Budget Tracker\'!C{budget_start}:C{budget_last})/10000000')
        ws.cell(row, 3, f'=SUMIF(\'Budget Tracker\'!B{budget_start}:B{budget_last},A{row},\'Budget Tracker\'!D{budget_start}:D{budget_last})/10000000')
        ws.cell(row, 2).number_format = f'"{RUPEE}"0.00" Cr"'
        ws.cell(row, 3).number_format = f'"{RUPEE}"0.00" Cr"'
    financial_chart = LineChart()
    financial_chart.title = "Monthly planned versus actual expenditure"
    financial_chart.style = 13
    financial_chart.y_axis.title = "INR crore"
    financial_chart.x_axis.title = "2027"
    financial_chart.height = 7
    financial_chart.width = 15
    financial_chart.add_data(Reference(ws, min_col=2, max_col=3, min_row=monthly_summary_row, max_row=monthly_summary_row + 6), titles_from_data=True)
    financial_chart.set_categories(Reference(ws, min_col=1, min_row=monthly_summary_row + 1, max_row=monthly_summary_row + 6))
    financial_chart.legend.position = "b"
    ws.add_chart(financial_chart, "G22")
    ws.freeze_panes = "A6"


def add_validation_sheet_checks(wb: Workbook, sheet_ranges: dict[str, tuple[int, int, list[str]]]) -> None:
    ws = wb["Project Overview"]
    ws["I16"] = "Integrity checks"
    ws["I16"].font = Font(bold=True, color=WHITE)
    ws["I16"].fill = PatternFill("solid", fgColor=TEAL)
    checks = [
        ("Budget planned matches INR 40 crore", f'=IF(ABS(SUM(\'Budget Tracker\'!C5:C{sheet_ranges["Budget Tracker"][1]})-400000000)<1,"PASS","CHECK")'),
        ("Task IDs are unique", f'=IF(COUNTA(\'Master Project Schedule\'!A5:A{sheet_ranges["Master Project Schedule"][1]})=SUMPRODUCT(1/COUNTIF(\'Master Project Schedule\'!A5:A{sheet_ranges["Master Project Schedule"][1]},\'Master Project Schedule\'!A5:A{sheet_ranges["Master Project Schedule"][1]})),"PASS","CHECK")'),
        ("Operational <= commissioned", f'=IF(SUM(\'Capacity Planning\'!E5:E{sheet_ranges["Capacity Planning"][1]})<=SUM(\'Capacity Planning\'!D5:D{sheet_ranges["Capacity Planning"][1]}),"PASS","CHECK")'),
        ("Commissioned <= installed", f'=IF(SUM(\'Capacity Planning\'!D5:D{sheet_ranges["Capacity Planning"][1]})<=SUM(\'Capacity Planning\'!C5:C{sheet_ranges["Capacity Planning"][1]}),"PASS","CHECK")'),
    ]
    for index, (label, formula) in enumerate(checks, 17):
        ws.merge_cells(start_row=index, start_column=9, end_row=index, end_column=12)
        ws.merge_cells(start_row=index, start_column=13, end_row=index, end_column=15)
        ws.cell(index, 9, label)
        cell = ws.cell(index, 13, formula)
        cell.font = Font(bold=True, color=GREEN)
        cell.alignment = Alignment(horizontal="center")


def create_workbook() -> dict[str, tuple[int, int, list[str]]]:
    wb = Workbook()
    wb.remove(wb.active)
    sheet_map = [
        ("Master Project Schedule", "Project Schedule", "MASTER DELIVERY SCHEDULE", "63 simulated delivery activities across seven phases and both availability zones.", "tblProjectSchedule"),
        ("Budget Tracker", "Budget Tracker", "BUDGET TRACKER", "Monthly department allocations; expenditure is reported through 31-Mar-2027. Remaining budget is after actual and committed spend.", "tblBudget"),
        ("Resource Tracker", "Resource Tracker", "RESOURCE PLAN", "Planned and deployed cross-functional capacity (FTE). Shortage = required planned FTE less available capacity.", "tblResources"),
        ("Risk Register", "Risk Register", "RISK REGISTER", "Synthetic probability (1-5) x impact (1-5) scoring. Severity is formula-derived.", "tblRisks"),
        ("Procurement Tracker", "Procurement Tracker", "PROCUREMENT TRACKER", "Simulated purchase orders, supplier deliveries and calculated days late as of the project reporting date.", "tblProcurement"),
        ("Capacity Planning", "Capacity Planning", "CAPACITY PLANNING", "Usable racks are capped by commissioned racks, available rack-ready power and available cooling; installation alone is not readiness.", "tblCapacity"),
        ("Milestone Tracker", "Milestone Tracker", "MILESTONE TRACKER", "Baseline, forecast and actual milestone dates for both zones.", "tblMilestones"),
        ("Issue and Escalation Log", "Issue and Escalation Log", "ISSUE & ESCALATION LOG", "Synthetic technical and delivery blockers with accountable teams and planned resolution.", "tblIssues"),
        ("Testing and Commissioning", "Testing and Commissioning", "TESTING & COMMISSIONING", "Zone-level electrical, UPS, mechanical, network, safety, quality and handover acceptance evidence.", "tblCommissioning"),
        ("Correction of Errors (COE)", "Correction of Errors", "CORRECTION OF ERRORS | LEARNING LOG", "Synthetic examples show root cause, corrective action, preventive action and reusable lessons.", "tblCOE"),
    ]
    ranges: dict[str, tuple[int, int, list[str]]] = {}
    for sheet_name, table_key, title, subtitle, excel_table_name in sheet_map:
        ws, first, last = write_table_sheet(wb, sheet_name, title, subtitle, table_key, excel_table_name)
        headers = list(TABLES[table_key][0])
        ranges[sheet_name] = (first, last, headers)

    ranges["Gantt Chart"] = (5, 4 + 100, [])

    add_overview(wb, ranges)
    add_gantt(wb, ranges)
    configure_workbook_formulas(wb, ranges)
    configure_data_validation(wb, ranges)
    add_dashboard(wb, ranges)
    add_validation_sheet_checks(wb, ranges)
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    wb.properties.title = "Data Center Infrastructure Deployment and Capacity Planning (Synthetic)"
    wb.properties.subject = "Two-zone, six-month, fictional infrastructure delivery portfolio exercise"
    wb.properties.creator = "Synthetic portfolio project generator"
    wb.properties.description = "All locations, costs, schedules, risks, suppliers and events are invented for educational use."
    wb.save(WORKBOOK)
    return ranges


def create_data_model_diagram() -> None:
    nodes = [
        ("Date Dimension", 560, 35, "Dimension: date (2027)"),
        ("Availability Zone Dimension", 50, 35, "Dimension: AZ-01 / AZ-02"),
        ("Department Dimension", 320, 35, "Dimension: 12 teams"),
        ("Project Parameters", 810, 35, "Disconnected: reporting-date assumptions"),
        ("Project Schedule", 45, 205, "Fact: 63 tasks | active date: planned start"),
        ("Budget Tracker", 290, 205, "Fact: 72 department-months | planned budget"),
        ("Risk Register", 535, 205, "Fact: 22 scored risks | target resolution"),
        ("Procurement Tracker", 780, 205, "Fact: 21 purchase orders | expected delivery"),
        ("Capacity Planning", 45, 380, "Fact: 2 AZ snapshot rows | one row per zone"),
        ("Milestone Tracker", 290, 380, "Fact: 14 zone milestones | baseline date"),
        ("Resource Tracker", 535, 380, "Fact: 12 department capacity snapshots"),
        ("Issue and Escalation Log", 780, 380, "Fact: 14 issues | resolution target"),
        ("Testing and Commissioning", 165, 555, "Fact: 16 acceptance checks | planned test date"),
        ("Correction of Errors", 570, 555, "Fact: 6 training incidents | incident date"),
    ]
    width, height = 1040, 700
    boxes = {name: (x, y, 220, 96) for name, x, y, _ in nodes}
    links = [
        ("Date Dimension", "Project Schedule"), ("Date Dimension", "Budget Tracker"),
        ("Date Dimension", "Risk Register"), ("Date Dimension", "Procurement Tracker"),
        ("Date Dimension", "Milestone Tracker"), ("Date Dimension", "Capacity Planning"),
        ("Date Dimension", "Issue and Escalation Log"),
        ("Date Dimension", "Testing and Commissioning"), ("Date Dimension", "Correction of Errors"),
        ("Availability Zone Dimension", "Project Schedule"), ("Availability Zone Dimension", "Procurement Tracker"),
        ("Availability Zone Dimension", "Capacity Planning"), ("Availability Zone Dimension", "Milestone Tracker"),
        ("Availability Zone Dimension", "Issue and Escalation Log"), ("Availability Zone Dimension", "Testing and Commissioning"),
        ("Department Dimension", "Project Schedule"), ("Department Dimension", "Budget Tracker"),
        ("Department Dimension", "Risk Register"), ("Department Dimension", "Resource Tracker"),
        ("Department Dimension", "Issue and Escalation Log"), ("Department Dimension", "Testing and Commissioning"),
    ]
    chunks = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{height}" viewBox="0 0 {width} {height}">',
        '<rect width="100%" height="100%" fill="#F4F7FB"/>',
        '<text x="24" y="25" fill="#17365D" font-family="Arial" font-size="16" font-weight="bold">Star-schema data model | 1:* single-direction relationships</text>',
        '<defs><marker id="arrow" markerWidth="7" markerHeight="7" refX="6" refY="3" orient="auto"><path d="M0,0 L0,6 L6,3 z" fill="#718096"/></marker></defs>',
    ]
    for source, target in links:
        sx, sy, sw, sh = boxes[source]
        tx, ty, tw, th = boxes[target]
        start = (sx + sw / 2, sy + sh)
        end = (tx + tw / 2, ty)
        if ty < sy:
            start, end = (sx, sy + sh / 2), (tx + tw, ty + th / 2)
        chunks.append(
            f'<line x1="{start[0]}" y1="{start[1]}" x2="{end[0]}" y2="{end[1]}" stroke="#9AA8B8" stroke-width="1.2" marker-end="url(#arrow)"/>'
        )
    for name, x, y, detail in nodes:
        dimension = name in {"Date Dimension", "Availability Zone Dimension", "Department Dimension"}
        fill = "#17365D" if dimension else "#FFFFFF" if name != "Project Parameters" else "#FFF2CC"
        fg = "#FFFFFF" if dimension else "#17365D"
        chunks.append(
            f'<rect x="{x}" y="{y}" width="220" height="96" rx="8" fill="{fill}" stroke="#1F4E78" stroke-width="2"/>'
        )
        chunks.append(
            f'<text x="{x + 10}" y="{y + 28}" fill="{fg}" font-family="Arial" font-size="12" font-weight="bold">{html.escape(name)}</text>'
        )
        chunks.append(
            f'<text x="{x + 10}" y="{y + 51}" fill="{fg}" font-family="Arial" font-size="10">{html.escape(detail)}</text>'
        )
    chunks.append(
        '<text x="28" y="679" fill="#404B5A" font-family="Arial" font-size="11">Power BI: keep filters flowing dimension-to-fact; do not relate fact tables to one another. Project Parameters intentionally has no relationship.</text>'
    )
    chunks.append("</svg>")
    (DOCS / "data_model.svg").write_text("\n".join(chunks), encoding="utf-8")


def create_power_query_assets() -> None:
    query_dir = POWERBI / "PowerQuery"
    query_dir.mkdir(parents=True, exist_ok=True)
    (query_dir / "DataFolder.m").write_text(
        '// Change this one value to the absolute path of your local data folder.\n'
        '"C:\\Portfolio\\Data Center Infrastructure Deployment Capacity Planning Dashboard\\data"\n',
        encoding="utf-8",
    )
    read_csv_function = r'''// Shared UTF-8 CSV loader; the DataFolder query is configured locally.
(FileName as text, ColumnTypes as list) as table =>
let
    Source = Binary.Buffer(
        File.Contents(DataFolder & "\" & FileName)
    ),
    Csv = Csv.Document(
        Source,
        [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]
    ),
    Promoted = Table.PromoteHeaders(Csv, [PromoteAllScalars = true]),
    CleanHeaders = Table.TransformColumnNames(
        Promoted,
        each Text.Trim(Text.Clean(Text.Replace(_, Character.FromNumber(65279), "")))
    ),
    Typed = Table.TransformColumnTypes(CleanHeaders, ColumnTypes, "en-US")
in
    Typed
'''
    (query_dir / "ReadCsvFile.m").write_text(read_csv_function, encoding="utf-8")

    date_columns = {
        "Actual Completion Date", "Actual Delivery Date", "Actual Resolution Date",
        "Actual Start Date", "Actual Test Date", "Baseline Date", "Date",
        "Expected Delivery Date", "Forecast Completion Date", "Forecast Date",
        "Forecast Handover Date", "Incident Date", "Month", "Need-By Date",
        "Planned End Date", "Planned Start Date", "Planned Test Date",
        "Reporting Date", "Target Resolution Date", "Week Commencing",
    }
    integer_columns = {
        "Available Cooling Capacity (kW)", "Available Power Capacity (kW)",
        "Available Capacity (FTE)", "Commissioned Racks", "Delivered Quantity",
        "Forecast Demand (Racks)", "Impact (1-5)", "Installed Racks",
        "Month Number", "Operational Racks", "Ordered Quantity",
        "Planned Rack Capacity", "Planned Racks", "Power Capacity (kW)",
        "Power Requirements (kW)", "Probability (1-5)", "Remaining Usable Capacity (Racks)",
        "Risk Score", "Schedule Variance (Days)", "Target IT Load (kW)",
        "Usable Rack Capacity (Racks)", "Variance (Days)", "Year",
    }

    def power_query_type(column: str) -> str:
        if column in date_columns:
            return "type date"
        if column in integer_columns:
            return "Int64.Type"
        if (
            column.endswith("%")
            or "Budget" in column
            or "Expenditure" in column
            or "Cost" in column
            or "FTE" in column
        ):
            return "type number"
        return "type text"

    query_sources = [
        ("Project Schedule", "project_schedule.csv"),
        ("Budget Tracker", "budget_tracker.csv"),
        ("Resource Tracker", "resource_tracker.csv"),
        ("Risk Register", "risk_register.csv"),
        ("Procurement Tracker", "procurement_tracker.csv"),
        ("Capacity Planning", "capacity_planning.csv"),
        ("Milestone Tracker", "milestone_tracker.csv"),
        ("Issue and Escalation Log", "issue_log.csv"),
        ("Testing and Commissioning", "testing_commissioning.csv"),
        ("Correction of Errors", "correction_of_errors.csv"),
        ("Date Dimension", "date_dimension.csv"),
        ("Availability Zone Dimension", "availability_zone_dimension.csv"),
        ("Department Dimension", "department_dimension.csv"),
        ("Project Parameters", "project_parameters.csv"),
    ]
    for query_name, filename in query_sources:
        columns = list(TABLES[query_name][0]) + ["Data Classification"]
        types = ",\n        ".join(
            f'{{"{column}", {power_query_type(column)}}}' for column in columns
        )
        query = (
            f"let\n"
            f'    Result = ReadCsvFile("{filename}", {{\n'
            f"        {types}\n"
            f"    }})\n"
            f"in\n"
            f"    Result\n"
        )
        file_stem = re.sub(r"[^A-Za-z0-9]+", "_", query_name).strip("_")
        (query_dir / f"{file_stem}.m").write_text(query, encoding="utf-8")

    guide = r'''# Power Query source scripts

These are executable Power Query M scripts for all **14** model tables, with explicit, per-column date/numeric/text types. They read the repository's UTF-8, BOM-labelled CSVs and remove any residual UTF-8 BOM from a promoted header. `dataset_manifest.csv` is documentation and is deliberately not loaded as a fact table.

## Import and configure

1. In Power BI Desktop open **Home > Transform data > Transform data**.
2. For each `.m` file below, choose **Home > New Source > Blank Query > Advanced Editor**; paste the file content and rename the query to the filename stem. Each `.m` file is a **separate named Power Query**, not an all-in-one M program.
3. First create the `DataFolder` query using `DataFolder.m`; replace `C:\Portfolio\Data Center Infrastructure Deployment Capacity Planning Dashboard\data` with the full path to your local `data` directory. Keep this one path ending in `\data`.
4. Create `ReadCsvFile` using `ReadCsvFile.m`; set **Enable load** off for this helper function.
5. Create the remaining 14 named table queries using their matching `.m` files. Keep **Enable load** on for these model tables.
6. Select **Close & Apply**. Column types are explicit in each query: IDs/descriptions/statuses are text; dates are Date; counts are whole numbers; spend, decimal completion/ratios and FTE are numbers. Format `%` columns as Percentage in Model view so `0.25` displays as 25%. Display monetary measures in INR.
7. Create the relationships in `../DATA_MODEL_RELATIONSHIPS.md`; the scripts load no auto-generated relationships.

## Query files

| Power BI query name | M script |
|---|---|
| DataFolder | `DataFolder.m` (configure once) |
| ReadCsvFile | `ReadCsvFile.m` (disable load) |
| Project Schedule | `Project_Schedule.m` |
| Budget Tracker | `Budget_Tracker.m` |
| Resource Tracker | `Resource_Tracker.m` |
| Risk Register | `Risk_Register.m` |
| Procurement Tracker | `Procurement_Tracker.m` |
| Capacity Planning | `Capacity_Planning.m` |
| Milestone Tracker | `Milestone_Tracker.m` |
| Issue and Escalation Log | `Issue_and_Escalation_Log.m` |
| Testing and Commissioning | `Testing_and_Commissioning.m` |
| Correction of Errors | `Correction_of_Errors.m` |
| Date Dimension | `Date_Dimension.m` |
| Availability Zone Dimension | `Availability_Zone_Dimension.m` |
| Department Dimension | `Department_Dimension.m` |
| Project Parameters | `Project_Parameters.m` |

`DataFolder.m` contains a generic example path; replace it locally with the repository `data` path before refresh. Do not commit a personal machine path. Because budget rows are monthly and use the first day of each month, use `Date Dimension[Year-Month]` for financial time slicing. A daily date selection filters rows through their month-start key, not as if the source were a daily transaction table.
'''
    (query_dir / "README.md").write_text(guide, encoding="utf-8")


def create_powerbi_assets() -> None:
    create_power_query_assets()
    dax = r'''// All amounts are INR. Percentages in the CSV are decimals (0.0 to 1.0).
// Capture the reporting date once; do not use TODAY() for historical status reports.

Total Planned Budget :=
SUM ( 'Budget Tracker'[Planned Budget] )

Total Actual Expenditure :=
SUM ( 'Budget Tracker'[Actual Expenditure] )

Forecast Final Cost :=
SUM ( 'Budget Tracker'[Forecast Final Cost] )

Budget Variance :=
[Total Planned Budget] - [Forecast Final Cost]

Budget Utilization :=
DIVIDE ( [Total Actual Expenditure], [Total Planned Budget], 0 )

Total Tasks :=
DISTINCTCOUNT ( 'Project Schedule'[Task ID] )

Completed Tasks :=
CALCULATE ( [Total Tasks], 'Project Schedule'[Task Status] = "Complete" )

Overall Project Completion :=
DIVIDE (
    SUMX (
        VALUES ( 'Project Schedule'[Task ID] ),
        CALCULATE ( MAX ( 'Project Schedule'[Completion Percentage] ) )
    ),
    [Total Tasks],
    0
)

Delayed Tasks :=
CALCULATE (
    [Total Tasks],
    'Project Schedule'[Task Status] = "Delayed"
)

Late Completed Tasks :=
CALCULATE (
    [Total Tasks],
    'Project Schedule'[Task Status] = "Complete",
    'Project Schedule'[Schedule Variance (Days)] > 0
)

On-Time Milestone Percentage :=
VAR CompletedMilestones =
    FILTER ( 'Milestone Tracker', NOT ISBLANK ( 'Milestone Tracker'[Actual Date] ) )
VAR OnTimeCount =
    COUNTROWS (
        FILTER ( CompletedMilestones, 'Milestone Tracker'[Actual Date] <= 'Milestone Tracker'[Baseline Date] )
    )
RETURN
    DIVIDE ( OnTimeCount, COUNTROWS ( CompletedMilestones ), 0 )

Open Risks :=
CALCULATE (
    DISTINCTCOUNT ( 'Risk Register'[Risk ID] ),
    'Risk Register'[Current Status] <> "Resolved"
)

High-Severity Risks :=
CALCULATE (
    DISTINCTCOUNT ( 'Risk Register'[Risk ID] ),
    'Risk Register'[Severity] IN { "High", "Critical" },
    'Risk Register'[Current Status] <> "Resolved"
)

Risk Closure Percentage :=
DIVIDE (
    CALCULATE ( DISTINCTCOUNT ( 'Risk Register'[Risk ID] ), 'Risk Register'[Current Status] = "Resolved" ),
    DISTINCTCOUNT ( 'Risk Register'[Risk ID] ),
    0
)

Procurement POs Due by Reporting Date :=
VAR ReportingDate = DATE ( 2027, 3, 31 )
RETURN
    CALCULATE (
        DISTINCTCOUNT ( 'Procurement Tracker'[Purchase Order ID] ),
        KEEPFILTERS ( 'Procurement Tracker'[Expected Delivery Date] <= ReportingDate )
    )

Procurement Delivery Performance :=
VAR ReportingDate = DATE ( 2027, 3, 31 )
VAR POsDeliveredOnTime =
    CALCULATE (
        DISTINCTCOUNT ( 'Procurement Tracker'[Purchase Order ID] ),
        KEEPFILTERS ( 'Procurement Tracker'[Expected Delivery Date] <= ReportingDate ),
        FILTER (
            'Procurement Tracker',
            'Procurement Tracker'[Delivered Quantity] >= 'Procurement Tracker'[Ordered Quantity]
                && 'Procurement Tracker'[Delivery Delay (Days)] = 0
        )
    )
RETURN
    DIVIDE ( POsDeliveredOnTime, [Procurement POs Due by Reporting Date], 0 )

Open Issues :=
CALCULATE (
    DISTINCTCOUNT ( 'Issue and Escalation Log'[Issue ID] ),
    'Issue and Escalation Log'[Issue Status] <> "Resolved"
)

Overdue Open Issues :=
VAR ReportingDate = DATE ( 2027, 3, 31 )
RETURN
    CALCULATE (
        [Open Issues],
        KEEPFILTERS ( 'Issue and Escalation Log'[Target Resolution Date] < ReportingDate )
    )

Overdue Open Risk Actions :=
VAR ReportingDate = DATE ( 2027, 3, 31 )
RETURN
    CALCULATE (
        [Open Risks],
        KEEPFILTERS ( 'Risk Register'[Target Resolution Date] < ReportingDate )
    )

Resource Utilization :=
DIVIDE (
    SUM ( 'Resource Tracker'[Actual Allocation (FTE)] ),
    SUM ( 'Resource Tracker'[Available Capacity (FTE)] ),
    0
)

Installed Rack Capacity :=
SUM ( 'Capacity Planning'[Installed Racks] )

Commissioned Rack Capacity :=
SUM ( 'Capacity Planning'[Commissioned Racks] )

Operational Rack Capacity :=
SUM ( 'Capacity Planning'[Operational Racks] )

Usable Rack Capacity :=
SUM ( 'Capacity Planning'[Usable Rack Capacity (Racks)] )

Capacity Utilization :=
DIVIDE ( [Operational Rack Capacity], [Usable Rack Capacity], 0 )

Capacity Shortfall :=
MAX (
    0,
    SUM ( 'Capacity Planning'[Forecast Demand (Racks)] ) - [Usable Rack Capacity]
)

Testing Completion Percentage :=
DIVIDE (
    SUM ( 'Testing and Commissioning'[Completion %] ),
    DISTINCTCOUNT ( 'Testing and Commissioning'[Test ID] ),
    0
)

Testing Pass Percentage :=
DIVIDE (
    CALCULATE (
        DISTINCTCOUNT ( 'Testing and Commissioning'[Test ID] ),
        'Testing and Commissioning'[Test Status] = "Passed"
    ),
    CALCULATE (
        DISTINCTCOUNT ( 'Testing and Commissioning'[Test ID] ),
        'Testing and Commissioning'[Test Status] IN { "Passed", "Failed" }
    ),
    0
)

Handover Readiness :=
VAR CompletedTests = [Testing Completion Percentage]
VAR CommissionedOfPlan =
    DIVIDE ( [Commissioned Rack Capacity], SUM ( 'Capacity Planning'[Planned Rack Capacity] ), 0 )
VAR CompletedMilestones =
    DIVIDE (
        CALCULATE (
            DISTINCTCOUNT ( 'Milestone Tracker'[Milestone ID] ),
            'Milestone Tracker'[Milestone Status] = "Completed"
        ),
        DISTINCTCOUNT ( 'Milestone Tracker'[Milestone ID] ),
        0
    )
RETURN
    0.5 * CompletedTests + 0.3 * CommissionedOfPlan + 0.2 * CompletedMilestones

Forecast Handover Date :=
MAX ( 'Capacity Planning'[Forecast Handover Date] )

Need-By Date :=
MIN ( 'Capacity Planning'[Need-By Date] )

Need-By Variance (Days) :=
VAR NeedBy = [Need-By Date]
VAR HandoverForecast = [Forecast Handover Date]
RETURN
    IF ( ISBLANK ( NeedBy ) || ISBLANK ( HandoverForecast ), BLANK (), HandoverForecast - NeedBy )

Completed Milestones :=
CALCULATE (
    DISTINCTCOUNT ( 'Milestone Tracker'[Milestone ID] ),
    'Milestone Tracker'[Milestone Status] = "Completed"
)

Risk Heatmap Count :=
DISTINCTCOUNT ( 'Risk Register'[Risk ID] )

Planned Gantt Bar :=
VAR WeekStart = SELECTEDVALUE ( 'Date Dimension'[Week Commencing] )
VAR WeekEnd = WeekStart + 6
VAR TaskStart =
    CALCULATE (
        MIN ( 'Project Schedule'[Planned Start Date] ),
        REMOVEFILTERS ( 'Date Dimension' )
    )
VAR TaskEnd =
    CALCULATE (
        MAX ( 'Project Schedule'[Planned End Date] ),
        REMOVEFILTERS ( 'Date Dimension' )
    )
RETURN
    IF ( NOT ISBLANK ( WeekStart ) && TaskStart <= WeekEnd && TaskEnd >= WeekStart, 1 )

Actual Gantt Bar :=
VAR WeekStart = SELECTEDVALUE ( 'Date Dimension'[Week Commencing] )
VAR WeekEnd = WeekStart + 6
VAR ActualStart =
    CALCULATE (
        MIN ( 'Project Schedule'[Actual Start Date] ),
        REMOVEFILTERS ( 'Date Dimension' )
    )
VAR ActualFinish =
    CALCULATE (
        MAX ( 'Project Schedule'[Actual Completion Date] ),
        REMOVEFILTERS ( 'Date Dimension' )
    )
VAR ActualEnd =
    IF ( ISBLANK ( ActualFinish ), DATE ( 2027, 3, 31 ), ActualFinish )
RETURN
    IF ( NOT ISBLANK ( ActualStart ) && ActualStart <= WeekEnd && ActualEnd >= WeekStart, 1 )

Planned Gantt Color :=
IF ( NOT ISBLANK ( [Planned Gantt Bar] ), "#D9E1F2" )

Actual Gantt Color :=
IF ( NOT ISBLANK ( [Actual Gantt Bar] ), "#70AD47" )

Actual Expenditure (reporting date) :=
VAR ReportingDate = DATE ( 2027, 3, 31 )
RETURN
    CALCULATE (
        [Total Actual Expenditure],
        FILTER ( ALL ( 'Date Dimension' ), 'Date Dimension'[Date] <= ReportingDate )
    )

Tasks Planned to Start by Reporting Date :=
VAR ReportingDate = DATE ( 2027, 3, 31 )
RETURN
    CALCULATE (
        [Total Tasks],
        FILTER ( ALL ( 'Date Dimension' ), 'Date Dimension'[Date] <= ReportingDate )
    )
'''
    (POWERBI / "measures.dax").write_text(dax, encoding="utf-8")

    guide = r'''# Power BI Desktop implementation guide

## Current status and prerequisites

Power BI Desktop is **not installed** in the environment used to generate and validate this repository. Consequently no `.pbix`, completed Power BI report screenshot, or Power BI rendering test is supplied. The repository includes fourteen executable, explicitly typed Power Query M table queries, their shared CSV loader, the complete DAX library, verified source data, exact relationships, seven page specifications and the reconciliation checklist. Create the PBIX and its genuine screenshots locally after installing Power BI Desktop.

Use the runnable-per-query instructions in `PowerQuery/README.md`. Do not paste the complete data folder as one loosely typed, auto-detected table. Preserve CSV `Data Classification` columns; do not import `dataset_manifest.csv` as a fact table.

## 1. Load and type the data

Create the `DataFolder`, `ReadCsvFile` and fourteen table queries from `PowerQuery/`. Set `DataFolder` to the full local repository `data` path; `ReadCsvFile` is a disabled-load helper; enable load for each model table. The scripts remove a possible UTF-8 BOM from the first heading and set dates, counts, decimal amounts, ratios, FTE, IDs and labels to explicit types. `Project Parameters[Value]` deliberately remains text because each row has different units. Select **Close & Apply**.

## 2. Build the semantic model

Create the single-direction, one-to-many relationships listed in [`DATA_MODEL_RELATIONSHIPS.md`](DATA_MODEL_RELATIONSHIPS.md) and shown in [`../docs/data_model.svg`](../docs/data_model.svg). `Date Dimension[Date]` is marked as the model's date table. Use **Manage relationships** and disable auto-detected fact-to-fact relationships.

Use `Availability Zone Dimension[Availability Zone]` and `Department Dimension[Department]` for shared slicers. Department filters schedule, finance, team resources, issues, test and risk-owner data. Availability Zone filters zoned facility facts, but not budgets or resources where the CSV has no AZ allocation. `Project Schedule[Project Phase]` filters schedule visuals only. There is no shared status key across tasks, purchase orders, issues and tests: use an appropriately named page/fact status slicer rather than imply that unrelated statuses cross-filter each other. Keep all relationships one way from dimension to fact.

For financial trend visuals, use `Date Dimension[Year-Month]` and sort it by `Date Dimension[Month Number]` (or add a numeric Year-Month sort key in the model). Budget is department-month grain: only the first date of each month exists as a budget key. A **year/month slicer** correctly selects month-start rows; a daily date slicer is not a day-level spend axis. Other fact tables use the one documented active date role. Use separate role-playing date dimensions if the report needs simultaneous actual/baseline/forecast date slicers.

## 3. Add measures

Open `measures.dax`. Create each named item using **Modeling > New measure**; copy its formula after `:=` and before the next measure name. Format percentage results as Percentage, `Reporting Date` as a date, variance as INR and date differences as whole calendar days. `DIVIDE` uses explicit safe defaults. The source schedule is already a snapshot at **31-Mar-2027**. Do not substitute `TODAY()`. The future-month 108%-of-plan cost estimate is a scenario assumption, not a formal estimate at completion.

`Procurement Delivery Performance` counts fully delivered, on-time purchase orders whose expected dates are due by the fixed reporting date; not-yet-due orders do not artificially dilute performance. The Gantt bar measures compare each selected week with planned dates or actual dates (for work still in progress, actual duration ends at the reporting cut-off). Use the companion `Planned Gantt Color` and `Actual Gantt Color` field-value measures for cell background formatting.

## 4. Configure the seven report pages

Use **Format page > Canvas settings > 16:9** on all seven tabs. Use a white/light-grey background, navy `#17365D` headings, restrained green/amber/red health status and a small **SIMULATED SCENARIO | data through 31-Mar-2027** label in every page header. Prefer native Power BI cards, tables, clustered columns and matrices; the instructions do not require downloading an uncertified AppSource visual.

| Page | Suggested layout and exact field wells |
|---|---|
| **1. Executive Overview** | Top: Cards for `[Overall Project Completion]`, `[Total Planned Budget]`, `[Actual Expenditure (reporting date)]`, `[Budget Variance]`, `[Delayed Tasks]`, `[High-Severity Risks]`, `[Operational Rack Capacity]`, `[Forecast Handover Date]`. Middle: clustered column — `Availability Zone` / `Operational Rack Capacity` and `Usable Rack Capacity`. Bottom: a milestone table with `Availability Zone`, `Milestone`, `Baseline Date`, `Forecast Date`, `Actual Date`, `Milestone Status`; red-format positive variance. Page slicers: AZ and Department; use Year-Month only on visuals that support its date role. |
| **2. Schedule Management** | Matrix rows: Schedule `Project Phase`, `Task Name`, `Task ID`; columns: `Date Dimension[Week Commencing]`; values: `[Planned Gantt Bar]`, `[Actual Gantt Bar]`. For each value use **Conditional formatting > Background color > Format by: Field value**, choosing its corresponding Gantt Color measure; set custom display format `;;;`, turn off subtotals, keep column headers chronological and sort week by date. Add a phase-progress bar using Task `Project Phase` and `[Overall Project Completion]`; a table with task, AZ, department, priority, forecast finish, variance and owner; and an upcoming milestone table. Slicers: AZ, department, phase, `Task Status`; week slicers act on the timeline. |
| **3. Financial Management** | Monthly clustered columns: `Date Dimension[Year-Month]`, `[Total Planned Budget]`, `[Total Actual Expenditure]`. Department clustered bar: `Department Dimension[Department]`, `[Total Planned Budget]`, `[Total Actual Expenditure]`, `[Forecast Final Cost]`. Cards: `[Budget Utilization]`, `[Forecast Final Cost]`, `[Budget Variance]`, `[Actual Expenditure (reporting date)]`. Keep actual and forecast labels distinct; months after March have zero actuals. Slicers: Year-Month and Department; do not add an AZ slicer to this page. |
| **4. Capacity Planning** | Clustered columns with `Availability Zone` and the installed, commissioned, operational and usable rack measures; a demand-vs-usable clustered column; power-utilization card and AZ table with planned capacity, operational/usable racks, kW capacity, `[Need-By Date]`, `[Forecast Handover Date]`, `[Need-By Variance (Days)]`. Slicer: AZ. Never use installed racks as operational supply. |
| **5. Risk and Issue Management** | Heatmap **Matrix**: Risk `Probability (1-5)` rows (1–5), `Impact (1-5)` columns (1–5), `[Risk Heatmap Count]` values; add conditional background-color scale to count. A separate severity bar uses `Severity` and distinct risk count; an open risk detail table includes description, probability, impact, severity, owner department, mitigation, status and target date. Add cards `[Overdue Open Risk Actions]`, `[Open Issues]`, `[Overdue Open Issues]`; issue bar uses `Responsible Team`, issue ID count and priority. Use separate risk-owner-department and risk/issue-status slicers. No AZ is supplied on risk rows: an AZ slicer cross-filters the zone-specific issue visuals, while risk cards/heatmap remain program-wide. |
| **6. Procurement and Resource Management** | PO clustered bar compares ordered vs delivered quantities by supplier/equipment; status column uses PO `Delivery Status`; table shows PO ID, supplier, equipment, quantities, expected/actual date and delay. Cards: `[Procurement POs Due by Reporting Date]`, `[Procurement Delivery Performance]`. Resource clustered bar uses Department, planned allocation, actual allocation and capacity; cards `[Resource Utilization]` and `[Resource Shortage (FTE)]`. AZ/department slicers only affect tables with those relationships; clearly label the uncategorized supplier counts. |
| **7. Commissioning and Handover** | Cards: `[Testing Completion Percentage]`, `[Testing Pass Percentage]`, `[Commissioned Rack Capacity]`, `[Handover Readiness]`, `[Forecast Handover Date]`. A matrix has `Availability Zone`, `Test or Readiness Check`, `Test Status`, `Evidence Reference`; conditionally color passed/failed/in-progress. A milestone baseline/forecast/actual table uses `[On-Time Milestone Percentage]` and date variance. Slicers: AZ, responsible department, test status and planned-test month. Explain handover readiness as a weighted scenario indicator—not approval. |

Keep phase, date and status slicers on pages where their model relationship applies; do not enable bidirectional cross-filtering to make unrelated facts react. In **Format > Edit interactions**, verify every slicer and chart cross-filters its related page visuals; use the filter icon where exclusion is not intended. On risk and issue pages, keep record-level details in a table for selection-driven investigation.

## 5. Check the imported measures against Excel

At the unfiltered, fixed 31-March-2027 snapshot the supplied workbook/CSV data must reconcile to:

| Reconciliation check | Expected value |
|---|---:|
| Task IDs / distinct tasks | 63 |
| Average task completion | 54.095238% (about 54.1%) |
| Planned budget | INR 400,000,000 (₹40.00 crore) |
| Actual expenditure through reporting date | INR 208,800,000 (₹20.88 crore) |
| Forecast final cost | INR 424,800,000 (₹42.48 crore; simulated 108% forecast convention) |
| Budget variance (planned − forecast) | INR −24,800,000 (−₹2.48 crore) |
| Currently delayed/incomplete task labels | 8 |
| Open High/Critical risks | 12 |
| Milestones completed | 2 of 14 |
| Operational / usable racks | 17 / 23 |
| Installed / commissioned racks | 42 / 23 |
| Failed/passed executed checks | 2 failed; 3 passed |

The completed milestone dates are both later than their baseline dates; on-time milestone percentage is **0%**. A page-specific date, zone or department filter changes the appropriate fact only. Risk and procurement supplier relationships do not supply a real supplier dimension. Compare the reporting-date measure with the Excel Overview; do not sum row percentages or join facts to reproduce totals.

## 6. Save and produce authentic report screenshots

After creating the model and all seven pages, save the real Power BI report as `Data_Center_Infrastructure_Management.pbix` in the repository root. Refresh it from the delivered CSVs, save, close and reopen it, verify every page and slicer after reopen, and rerun the reconciliation table above.

Create `screenshots/powerbi/` and export/capture one genuine Power BI Desktop image for each of the seven saved pages, plus the Excel `Executive Dashboard` screenshot. Verify every image displays its page title, simulated-data label and actual report canvas before committing. The existing `screenshots/01-project-overview.png`, `02-executive-dashboard.png` and `03-gantt-chart.png` are genuine **Excel** images only; they must not be relabelled as Power BI screenshots.
'''
    (POWERBI / "POWER_BI_BUILD_GUIDE.md").write_text(guide, encoding="utf-8")

    relationships = r'''# Power BI data-model relationships

Use the supplied SVG image [`../docs/data_model.svg`](../docs/data_model.svg) as the model diagram. The model follows a star-schema pattern: descriptive dimensions filter transaction/snapshot tables; no fact table filters another fact table.

| One side (dimension) | One key | Many side (fact) | Foreign key / active date role |
|---|---|---|---|
| Date Dimension | Date | Project Schedule | Planned Start Date (active) |
| Date Dimension | Date | Budget Tracker | Month (active) |
| Date Dimension | Date | Risk Register | Target Resolution Date (active) |
| Date Dimension | Date | Procurement Tracker | Expected Delivery Date (active) |
| Date Dimension | Date | Milestone Tracker | Baseline Date (active) |
| Date Dimension | Date | Capacity Planning | Need-By Date (active) |
| Date Dimension | Date | Issue and Escalation Log | Target Resolution Date (active) |
| Date Dimension | Date | Testing and Commissioning | Planned Test Date (active) |
| Date Dimension | Date | Correction of Errors | Incident Date (active) |
| Availability Zone Dimension | Availability Zone | Project Schedule | Availability Zone |
| Availability Zone Dimension | Availability Zone | Procurement Tracker | Availability Zone |
| Availability Zone Dimension | Availability Zone | Capacity Planning | Availability Zone |
| Availability Zone Dimension | Availability Zone | Milestone Tracker | Availability Zone |
| Availability Zone Dimension | Availability Zone | Issue and Escalation Log | Availability Zone |
| Availability Zone Dimension | Availability Zone | Testing and Commissioning | Availability Zone |
| Department Dimension | Department | Project Schedule | Responsible Department |
| Department Dimension | Department | Budget Tracker | Department |
| Department Dimension | Department | Resource Tracker | Department |
| Department Dimension | Department | Risk Register | Risk Owner Department |
| Department Dimension | Department | Issue and Escalation Log | Responsible Team |
| Department Dimension | Department | Testing and Commissioning | Responsible Department |

`Risk Register[Risk Owner Department]` is the team accountable for the response. `Category` remains the risk's scenario classification and is not used as an owner-department filter.

**Filter direction:** one-way from each dimension (1) to each fact (*). Do not relate Schedule to Budget, Resource to Schedule, or any other pair of facts. Budget has no AZ-level allocation in the synthetic source, so an AZ filter should not be expected to change finance totals. `Project Parameters` is a tiny disconnected assumptions table.

Each fact has one active date role to avoid ambiguous paths. The other date fields on that fact remain regular attributes. Budget rows have month-start grain; use `Date Dimension[Year-Month]` for financial trends rather than interpreting a daily date slicer as daily spend. To slice by planned and actual dates simultaneously, duplicate Date Dimension with distinct names (role-playing dimensions), each related to one date column. Do not activate multiple date relationships between one Date Dimension and the same fact at once. Dates for an inactive role can be evaluated using `USERELATIONSHIP` in a dedicated measure.

**Avoiding double counting:** Budget tracker has one row per department per month, not one row per purchase order or task. Capacity is a two-row snapshot, one row per AZ; do not join it to task-level detail. Milestones are copied per AZ intentionally, with distinct milestone IDs. Resource allocation has one department snapshot per row. Use distinct-count measures for IDs, and sum money/count fields only from their own fact table.
'''
    (POWERBI / "DATA_MODEL_RELATIONSHIPS.md").write_text(relationships, encoding="utf-8")


def validate_source_data() -> None:
    tasks = TABLES["Project Schedule"]
    ids = [task["Task ID"] for task in tasks]
    assert len(tasks) == 63 and len(set(ids)) == len(ids), "Schedule must contain 63 unique task IDs."
    known = set(ids)
    for task in tasks:
        for dependency in task["Dependencies"].split("; "):
            if dependency:
                assert dependency in known, f"Unknown dependency {dependency!r}."
                predecessor = next(item for item in tasks if item["Task ID"] == dependency)
                assert predecessor["Planned End Date"] <= task["Planned Start Date"], (
                    f"Planned dependency dates overlap: {dependency} -> {task['Task ID']}."
                )
        start = task["Planned Start Date"]
        end = task["Planned End Date"]
        actual_start = task["Actual Start Date"]
        actual_end = task["Actual Completion Date"]
        assert start <= end, f"Planned date inversion in {task['Task ID']}."
        if actual_start and actual_end:
            assert actual_start <= actual_end, f"Actual date inversion in {task['Task ID']}."
        assert 0 <= task["Completion Percentage"] <= 1

    budget = TABLES["Budget Tracker"]
    assert abs(sum(item["Planned Budget"] for item in budget) - 400_000_000) < 1
    for capacity in TABLES["Capacity Planning"]:
        assert capacity["Operational Racks"] <= capacity["Commissioned Racks"] <= capacity["Installed Racks"]
        usable = min(
            capacity["Commissioned Racks"],
            capacity["Available Power Capacity (kW)"] // LOAD_PER_RACK_KW,
            capacity["Available Cooling Capacity (kW)"] // LOAD_PER_RACK_KW,
        )
        assert usable >= capacity["Operational Racks"], f"Operational racks exceed usable capacity in {capacity['Availability Zone']}."
    for risk in TABLES["Risk Register"]:
        assert 1 <= risk["Probability (1-5)"] <= 5 and 1 <= risk["Impact (1-5)"] <= 5
    assert sum(item["Planned Rack Capacity"] for item in TABLES["Capacity Planning"]) == 200
    assert sum(item["Target IT Load (kW)"] for item in TABLES["Availability Zone Dimension"]) == 1200
    print(
        "Source data checks passed: 63 unique tasks; valid dependencies and dates; "
        "INR 400,000,000 baseline; operational <= commissioned <= installed <= capacity readiness."
    )


def verify_workbook() -> None:
    formula_book = load_workbook(WORKBOOK, data_only=False)
    assert len(formula_book.sheetnames) == 14, formula_book.sheetnames
    visible_names = {ws.title for ws in formula_book.worksheets if ws.sheet_state == "visible"}
    required = {
        "Project Overview", "Master Project Schedule", "Gantt Chart", "Budget Tracker",
        "Resource Tracker", "Risk Register", "Procurement Tracker", "Capacity Planning",
        "Milestone Tracker", "Issue and Escalation Log", "Testing and Commissioning",
        "Correction of Errors (COE)", "Executive Dashboard",
    }
    assert visible_names == required, visible_names
    assert "Lookup Lists" in formula_book.sheetnames and formula_book["Lookup Lists"].sheet_state == "hidden"
    assert formula_book["Master Project Schedule"].max_row == 67
    assert formula_book["Risk Register"].max_row == len(TABLES["Risk Register"]) + 4
    assert formula_book["Master Project Schedule"]["O5"].value.startswith("=")
    assert formula_book["Risk Register"]["G5"].value.startswith("=")
    assert formula_book["Capacity Planning"]["P5"].value.startswith("=")
    assert formula_book["Gantt Chart"]["N5"].value.startswith("=")
    assert any(isinstance(chart, BarChart) for chart in formula_book["Executive Dashboard"]._charts)
    for sheet in (
        "Master Project Schedule", "Budget Tracker", "Resource Tracker", "Risk Register",
        "Procurement Tracker", "Capacity Planning", "Milestone Tracker",
        "Issue and Escalation Log", "Testing and Commissioning", "Correction of Errors (COE)",
    ):
        assert formula_book[sheet].auto_filter.ref is not None, f"Expected a filterable data range in {sheet}."
    formula_book.close()
    print("Workbook structure checks passed: all 13 deliverable sheets, filterable data ranges, formulas, chart and hidden validation lists.")


def main() -> None:
    DATA.mkdir(parents=True, exist_ok=True)
    DOCS.mkdir(parents=True, exist_ok=True)
    POWERBI.mkdir(parents=True, exist_ok=True)
    populate_datasets()
    validate_source_data()
    ranges = create_workbook()
    configure_rerun_safe_workbook_formulas(ranges)
    create_data_model_diagram()
    create_powerbi_assets()
    verify_workbook()
    csv_files = sorted(DATA.glob("*.csv"))
    print(f"Created {len(csv_files)} UTF-8 CSV datasets and {WORKBOOK.name}.")


def configure_rerun_safe_workbook_formulas(ranges) -> None:
    """Reopen only after workbook serialization; in-memory formulas are already populated."""
    # The separate round-trip confirms that Office-compatible formula and validation
    # records survived writing rather than being left only in temporary Python objects.
    reopened = load_workbook(WORKBOOK, data_only=False)
    if reopened.calculation.calcMode != "auto":
        reopened.calculation.calcMode = "auto"
    reopened.save(WORKBOOK)
    reopened.close()


if __name__ == "__main__":
    main()
