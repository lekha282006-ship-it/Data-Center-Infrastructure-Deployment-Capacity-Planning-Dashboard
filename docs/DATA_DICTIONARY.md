# Data dictionary

All rows are invented for this educational project. Every CSV includes a `Data Classification` column; `dataset_manifest.csv` lists its file, grain, key and reporting date. Dates use ISO `YYYY-MM-DD`; CSV percentages are decimal fractions (`0.5` = 50%); costs are INR (rupees), not crores. Do not load the manifest as a transaction fact.

## Fact and snapshot datasets

| File | Grain / key | Important fields and interpretation |
|---|---|---|
| `project_schedule.csv` | One task; key `Task ID` (`T001`–`T063`) | `Availability Zone`; `Project Phase`; `Task Name`; `Responsible Department`; `Task Owner`; `Planned Start Date`; `Planned End Date`; optional `Actual Start Date` / `Actual Completion Date`; `Forecast Completion Date`; `Dependencies` (semicolon-separated task IDs); decimal `Completion Percentage`; `Priority`; `Schedule Variance (Days)`; `Task Status`. Variance compares actual finish if present, otherwise forecast finish, with planned finish. |
| `budget_tracker.csv` | One department-month; composite key `Department` + `Month`; 72 rows | `Planned Budget`, `Actual Expenditure`, `Committed Expenditure`, `Remaining Budget`, `Forecast Final Cost`, `Budget Variance`, `Cost Utilization %`. Actual is reported for January–March only. For later months the synthetic forecast uses 108% of plan. `Remaining Budget = plan - actual - commitment`; `Variance = plan - forecast`. |
| `resource_tracker.csv` | One cross-functional team snapshot; key `Resource ID` | `Department`, `Resource Type`, planned and actual allocated FTE, decimal `Utilization % = actual allocation / available capacity`, available FTE and non-negative `Resource Shortage (FTE) = planned allocation - available capacity`. |
| `risk_register.csv` | One risk; key `Risk ID` (`R-001`–`R-022`) | Description, scenario category, explicit `Risk Owner Department`, probability and impact (1–5), `Risk Score = probability × impact`, formula-derived severity, owner, mitigation, target date and current status. Resolved items remain visible for learning. Department slicing uses the dedicated owner-department field, never the category. |
| `procurement_tracker.csv` | One purchase order; key `Purchase Order ID` | Zone, equipment, invented supplier, order/delivery quantities, expected/actual delivery dates, calculated delivery delay, estimated PO procurement cost and delivery status. Partial quantities are not counted as fully delivered. |
| `capacity_planning.csv` | One current readiness snapshot per AZ; key `Availability Zone` | Planned, installed, commissioned and operational racks; design/forecast power need; planned demand; current power/cooling available for usable racks; need-by and forecast handover dates; load assumption; calculated usable racks, utilization and remaining rack-ready capacity. |
| `milestone_tracker.csv` | One named milestone per AZ; key `Milestone ID` (`MS-001`–`MS-014`) | Milestone, owner, baseline, forecast, optional actual, status and variance in calendar days. Seven milestone types are represented once per zone. |
| `issue_log.csv` | One technical or delivery issue; key `Issue ID` | AZ, issue description/category, escalation priority, responsible team, corrective action, target and actual resolution dates, status. |
| `testing_commissioning.csv` | One check per zone; key `Test ID` (`TC-001`–`TC-016`) | Check name/team, planned and optional actual test date, status (`Not Started`, `In Progress`, `Passed`, `Failed`, `Blocked`), result, completion fraction, a **simulated** evidence reference and readiness notes. References do not identify real evidence. |
| `correction_of_errors.csv` | One synthetic incident; key `Incident ID` (`COE-001`–`COE-006`) | Problem, root cause, simulated impact, correction, prevention, responsible team, lesson and date. |

## Model dimensions and parameters

| File | Grain / key | Important fields and interpretation |
|---|---|---|
| `date_dimension.csv` | One calendar day in 2027; key `Date`; 365 rows | Year, quarter, month number/name, year-month and week commencement. |
| `availability_zone_dimension.csv` | One hypothetical zone; key `Availability Zone` | Simulated country label, planned racks and target IT load. |
| `department_dimension.csv` | One team; key `Department`; 12 rows | Team owner (synthetic initials only) and team type. |
| `project_parameters.csv` | One assumption; key `Parameter` | Fixed reporting date, start/end, budget, rack counts, rack IT load, project IT load and a conspicuous synthetic-data label. `Value` is text because values have different units. |
| `dataset_manifest.csv` | One model source file | Filename, grain, primary-key description, simulation classification and reporting date. Documentation only; do not import as a Power BI fact. |

## Reference domains

### Seven lifecycle phases

1. Requirements and capacity planning
2. Infrastructure design
3. Procurement
4. Construction and installation
5. Electrical and network integration
6. Testing and commissioning
7. Customer handover

The schedule contains nine tasks for each phase (63 unique IDs total).

### Twelve functional departments

Planning; Finance; Procurement; Construction; Electrical Engineering; Mechanical Engineering; Controls; Fiber and Network; Commissioning; Operations; Supply Chain; Quality Assurance.

### Status conventions

Task statuses are a point-in-time snapshot, not a live feed. `Complete` has an actual finish date; `In Progress` has started but is not labelled currently late; `Delayed` has an incomplete late forecast; `Not Started` has no actual start. Completed late tasks stay `Complete`, but retain a positive variance. Procurement distinguishes full `Delivered`, `Partial`, currently `Overdue`, and `In Transit`. Risk and issue status is recorded independently.

## Reconciliation and safe-counting rules

- Schedule ID is unique; dependency values refer to existing task IDs.
- Planned project-budget allocations total INR 400,000,000 across 12 departments and six months.
- Each AZ plans 100 racks and 600 kW, for 200 racks and 1,200 kW total.
- `Operational Racks <= Commissioned Racks <= Installed Racks <= Planned Rack Capacity`.
- `Usable Rack Capacity` is bounded by commissioned rack count and whole-rack equivalents available from both power and cooling.
- `Budget Tracker` has monthly allocation grain, not purchase-order grain. Add expenditure only from that table.
- Capacity is a two-row zone snapshot. Do not join it to task-level facts to calculate rack totals.
- Milestone rows are deliberately zone-specific; use distinct milestone IDs for counts.
