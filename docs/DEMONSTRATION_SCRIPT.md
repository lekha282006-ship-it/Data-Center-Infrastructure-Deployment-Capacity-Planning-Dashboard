# Project demonstration walkthrough

**Suggested length:** 5–7 minutes. Keep the workbook open; open Power BI Desktop only if you have actually built the report. All displayed data is a fictional engineering scenario.

## 1. Set the context (30 seconds)

> “I built a synthetic infrastructure delivery and capacity-planning project. It models two hypothetical Indian availability zones over January–June 2027, with a 200-rack target, 6 kW per rack, a 1.2 MW total planning envelope, and a ₹40 crore simulated budget. The status date is March 31, 2027. No real data-center or company data is used.”

## 2. Walk through the Excel overview (45 seconds)

Open `Project Overview`. Point to the red simulated-data notice, reporting cut-off, assumptions and executive KPI cards.

> “This workbook makes the cut-off explicit so task status and actual spend don’t move just because the date changes. The budget tracker records actuals only through March; subsequent spend is an estimate, not recorded actual expenditure.”

Point out the integrity checks near the lower-right area. Explain the named-sheet set plus the hidden dropdown lookup list.

## 3. Explain how the schedule works (60 seconds)

Open `Master Project Schedule` and filter `Availability Zone`, `Project Phase` or status.

> “There are 63 unique tasks across seven phases. Each row keeps the baseline dates, actual start/finish, forecast finish, a valid dependency reference, an accountable team and percent complete. Schedule variance is actual finish minus baseline when complete; otherwise it is forecast finish minus baseline.”

Open `Gantt Chart`. Show the 26 weekly periods and planned/actual color bands; explain that it is deliberately a weekly management view, while the source retains exact dates. Mention that a completed-late task remains complete but has positive variance.

## 4. Demonstrate cost, resources and risk (60 seconds)

Open `Budget Tracker`, `Resource Tracker` and `Risk Register`.

> “Planned budget adds to exactly ₹40 crore. Remaining budget subtracts spend and outstanding commitments. For a simple classroom forecast, future unreported months use 108% of plan; the forecast is not a formal estimate at completion. Resource utilization above 100% indicates allocated capacity above availability. Risk score is probability times impact, with severity thresholds shown in the README.”

Show conditional formatting and the issue/procurement tables. Explain how a partial delivery is different from a fully delivered PO and how the reporting date is used to calculate currently overdue days.

## 5. Explain readiness instead of counting installs (60 seconds)

Open `Capacity Planning`.

> “This is the key engineering distinction: installing a rack does not make it safe, cooled or commissioned. Usable rack capacity is the minimum of commissioned count and whole-rack capacity supported by available power and cooling. I keep installed, commissioned and operational counts separate, and the operational count cannot exceed commissioning.”

Open `Testing and Commissioning`, and identify the simulated passed, failed and pending checks. Show the COE learning example if asked how a failure informs prevention.

## 6. Show Excel interactivity (30 seconds)

Open `Executive Dashboard`. Use the AZ or department dropdown filters, then click the native Excel slicers to filter the PivotTables on the dashboard. Open `Pivot Tables` and explain the three live summaries: task progress by phase, monthly departmental spend, and risk severity.

> “The formulas power the immediate KPI cards; the PivotTables and slicers provide the interactive drill-in. I use separate source tables so unrelated fact grains aren’t merged and double-counted.”

## 7. Describe the Power BI build (60–90 seconds)

If a real report has been created on your computer, show its seven pages. Otherwise show [`powerbi/POWER_BI_BUILD_GUIDE.md`](../powerbi/POWER_BI_BUILD_GUIDE.md), [`powerbi/measures.dax`](../powerbi/measures.dax) and [`docs/data_model.svg`](data_model.svg) instead.

> “I documented how to load the labelled CSVs, type the fields in Power Query, create date, AZ and department dimensions, and relate them one-to-many to the appropriate fact tables. DAX uses safe division and the same fixed reporting cut-off. Each fact has one active date role, and the budget fact intentionally has no AZ allocation.”

**Be transparent:** Power BI Desktop was unavailable in the build environment, so this folder does not contain a PBIX. Do not say that a report was published or deployed if you have not built it locally.

## 8. Close with the main result (30 seconds)

> “At the simulated cut-off the workbook calculates 54.1% average task completion, ₹20.88 crore of actual expenditure, and a ₹42.48 crore final-cost estimate versus the ₹40 crore plan. There are 17 operational racks at that point, even though the long-term plan is 200. Those are scenario outputs, not real delivery results. The next work would be validating the forecast rules with stakeholders, improving critical-path logic, and building/testing the actual Power BI report.”

## Technical review checklist

- **Why separate operational and installed capacity?** Only commissioned racks with adequate available power and cooling are treated as usable; rack installation alone is not readiness.
- **How do you avoid double-counting spend?** Sum only the monthly budget fact for expenditure. Don’t join task or purchase-order rows into that fact.
- **What does a negative budget variance mean?** Plan minus forecast is negative, so forecast cost exceeds the simulated budget.
- **What would change for a real programme?** Obtain approved baselines, confirm definitions with Finance/Engineering, establish source ownership and access controls, validate safety and commissioning gates, and build auditability before decision use.
