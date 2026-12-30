# Twenty interview questions and answer prompts

Use your own words and point to the corresponding workbook, CSV or measure. These answers describe a portfolio simulation, not real employment or a deployed facility.

### 1. What problem does this project address?

Infrastructure delivery information is spread across schedules, cost, supply chain, readiness and risk lists. I used a fixed-cut-off portfolio workbook and a documented Power BI model to show how a manager can compare those workstreams without mixing their data grains.

### 2. What did you build yourself?

I created deterministic synthetic data, an Excel management workbook with 13 requested management tabs, formulas, a weekly Gantt view, dropdowns, charts and validation. The Windows Excel automation adds native tables, PivotTables and slicers. I documented Power Query, a relational model, DAX and seven Power BI page layouts; I did not create a PBIX in this environment.

### 3. How did you ensure the data is not confidential?

All rows, locations, dates, costs, suppliers, risks and test incidents are invented; every CSV has a synthetic-data classification and a manifest. The workbook and README state the same limitation. I did not use real facility or company information.

### 4. Why choose March 31, 2027 as the reporting date?

It gives the six-month project one consistent, reproducible status cut-off after the first three months. Actual spend and task progress stay pinned to that snapshot instead of changing with `TODAY()`.

### 5. How did you calculate schedule variance?

For completed work, actual completion minus planned finish; for incomplete work, forecast finish minus planned finish. A positive value means later than baseline. This preserves late completion information after the task becomes complete.

### 6. How are dependencies represented and checked?

Each task has a semicolon-separated list of predecessor IDs. The generator checks that all referenced task IDs exist and that IDs are unique. A production plan would also need to validate dependency logic and critical-path dates with planners.

### 7. How is the forecast different from actual expenditure?

Actual expenditure is recorded only for January–March. Later months use an explicit 108%-of-plan classroom estimate. The forecast is not money paid and not a formal estimate at completion; the workbook and README make that distinction visible.

### 8. What does budget variance mean in this dashboard?

Planned budget minus forecast final cost. Positive is favourable. In this scenario, the ₹42.48 crore forecast against ₹40 crore is ₹2.48 crore unfavourable.

### 9. Why not join costs directly to tasks?

Budget is at department-month grain, tasks are activity grain and POs are order grain. A direct join repeats amounts across matching rows. The Power BI model keeps these as separate facts and connects each only to descriptive dimensions.

### 10. What makes the data model a star schema?

Date, Department and Availability Zone are lookup dimensions that filter relevant project facts one-to-many. Facts have no direct relationships to other facts, which makes aggregation and slicers safer.

### 11. Why does budget have no AZ relationship?

The synthetic cost source allocates the ₹40 crore only by department and month; it contains no defensible zone split. I intentionally leave it unrelated to AZ rather than invent a financial breakdown.

### 12. How is risk severity calculated?

Risk score is probability (1–5) times impact (1–5): 16–25 is Critical, 10–15 High, 5–9 Medium, and 1–4 Low. The score and severity are formulas; mitigation and status remain project-owner inputs.

### 13. What does “resource shortage” mean here?

Planned FTE requirement minus available capacity, with a floor of zero. Utilization uses actual allocated FTE divided by availability. The scenario deliberately contains overbooked engineering/commissioning capacity, so utilization can exceed 100%.

### 14. How do you distinguish installed from operational racks?

Installed means physically in place; commissioned means required tests have passed; operational means available to serve the assumed IT load. Usable capacity is also capped by ready power and cooling. I never report the installed count as operational capacity.

### 15. How do you compute usable capacity?

For each AZ, take the minimum of commissioned racks, floor(available kW / 6 kW per rack) for power, and floor(available cooling kW / 6 kW per rack) for cooling.

### 16. What is the difference between test completion and pass rate?

Completion gives passed and failed checks full completion credit and in-progress checks half credit; unstarted checks receive none. Pass rate is passed tests divided by tests that were actually passed or failed, so an unexecuted test is not treated as a pass.

### 17. How could procurement delivery performance be improved?

Track due dates, receipts and complete order quantities, then compare confirmed supplier commitment dates with actual receipts. In a real programme I would also define supplier-specific lead times, quality acceptance, partial shipment handling and the responsible escalation owner.

### 18. What does Power Query do in this solution?

Power Query loads and types repeatable CSV inputs, cleans headers and makes refresh steps reproducible. It does not replace the model: the typed dimension/fact relationships and DAX are configured separately in Power BI.

### 19. Why is there no PBIX file?

Power BI Desktop is unavailable in the generation environment. I supplied actual source data, model relationships, measures and page instructions instead of generating or claiming to have a fake `.pbix`.

### 20. What would you improve next?

I would validate business definitions and baselines with stakeholders, add critical-path and earned-value logic, use evidence-controlled milestone gates, improve forecast uncertainty, and build and test the actual Power BI report locally before presenting it as completed.
