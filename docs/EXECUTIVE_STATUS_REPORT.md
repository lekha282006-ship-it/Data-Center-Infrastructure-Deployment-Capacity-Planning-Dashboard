# Executive project status report

| Report field | Value |
|---|---|
| As of | 31 March 2027 (fixed simulation reporting date) |
| Project | Two-zone data-center build, AZ-01 + AZ-02, India (hypothetical) |
| Classification | Entirely synthetic training scenario; no actual facility data |
| Reporting currency | INR; crore = ₹10,000,000 |

## Executive summary

The six-month programme is **AMBER / needs active recovery management** in this invented snapshot. Overall average task completion is **54.1%**, against a six-month duration with three months elapsed. The simulated forecast final cost is **₹42.48 crore**, ₹2.48 crore above the ₹40 crore baseline. Material delivery, schedule and commissioning issues remain. Only 17 racks are operational at the cut-off; neither zone's current usable capacity is yet close to its eventual 100-rack target. The largest technical constraint is readiness, not installed-rack count.

These numbers describe a deterministic learning example. They are not a financial commitment, a safety finding, or a claim about any real project.

## KPI snapshot

| Indicator | Simulated result at 31-Mar-2027 | Interpretation |
|---|---:|---|
| Planned budget | ₹40.00 crore | INR 400,000,000 approved scenario baseline |
| Actual expenditure | ₹20.88 crore | Reported January–March spend only |
| Forecast final cost | ₹42.48 crore | March actuals plus 108% of plan for April–June |
| Forecast budget variance | **-₹2.48 crore** | Plan minus forecast; negative is unfavourable |
| Cost utilization | 52.2% | Actual spend / total planned budget |
| Average task completion | 54.1% | Mean of 63 task completion fractions |
| Tasks with `Delayed` status | 8 | Currently late/incomplete snapshot labels; completed-late work retains a separate positive variance |
| High or Critical open risks | 12 of 22 | Score thresholds 10–25; resolved risks excluded from this count |
| Completed milestones | 2 of 14 | Both design approvals have actual dates |
| Completed milestones on baseline | 0% | Both simulated design approvals finished after their baseline date |
| Installed racks | 42 of 200 | Physical installation count |
| Commissioned racks | 23 of 200 | Commissioning-readiness count |
| Operational racks | 17 of 200 | 10 in AZ-01; 7 in AZ-02 |
| Current usable capacity | 23 racks | Capped by commissioning, available rack-ready power and cooling |
| Remaining usable rack slots | 6 | Current usable capacity less operational racks |
| Forecast handover | 30-Jun-2027 | Latest AZ forecast date; this is not an actual handover |

## Zone-level capacity snapshot

| Measure | AZ-01 | AZ-02 | Total |
|---|---:|---:|---:|
| Planned racks | 100 | 100 | 200 |
| Installed | 24 | 18 | 42 |
| Commissioned | 14 | 9 | 23 |
| Operational | 10 | 7 | 17 |
| Available power | 102 kW | 84 kW | 186 kW |
| Available cooling | 90 kW | 72 kW | 162 kW |
| Formula-derived usable racks | 14 | 9 | 23 |
| Need-by date | 15-May-2027 | 22-May-2027 | — |
| Forecast handover | 25-Jun-2027 | 30-Jun-2027 | 30-Jun-2027 |

The formula is `MIN(commissioned racks, ROUNDDOWN(available power / 6 kW, 0), ROUNDDOWN(available cooling / 6 kW, 0))`. Current usable capacity does not equal the later demand/target of 100 racks per zone.

## Delivery and commissioning observations

- Procurement contains 21 invented purchase orders, including partial rack, cooling, switchgear, power-distribution and fiber deliveries. Delivery delay uses the reporting date for incomplete past-due orders.
- Three tests are marked Passed and two are marked Failed; remaining checks are pending or in progress. Completion is not the same measure as pass rate.
- The test-completion calculation is 40.6%, with a 60% pass rate among the five tests that have either passed or failed. A failed test is executed but still needs corrective action before acceptance.
- The 12 open high/critical risks span supplier lead time, energization, cooling, network, commissioning coverage, budget pressure and readiness. Owners and mitigations are synthetic examples.
- Current resource assumptions show a total 5 FTE planned shortage across Electrical Engineering (2), Commissioning (2) and Operations (1). Validate units, workload and crew assumptions before using them in a real staffing plan.

## Decisions a programme review could ask for

1. Confirm the agreed rack/power/cooling need-by assumptions with the hypothetical customer.
2. Review the cost-to-complete and contingency trigger with the simulated Finance lead; the 108% scenario factor is not a validated estimate.
3. Confirm recovery dates and escalation owners for partial long-lead deliveries and test failures.
4. Confirm power and cooling evidence is available before declaring racks usable.
5. Reconcile milestone baselines and agree what qualifies as customer-ready before publishing a handover forecast.

## Basis and caveats

All figures are calculated from the labelled synthetic CSVs and formula-enabled Excel workbook. The report date is fixed at March 31, 2027. The forecast uses reported monthly actuals through March and a mechanical 108% plan multiplier for future months. It does not use earned value, supplier-specific price changes, tax, contingency rules, or probability-weighted scenarios. The workbook includes actual Excel formulas/tables/PivotTables/slicers; the Power BI model, measures and page instructions are supplied, but a `.pbix` has not been created because Power BI Desktop is unavailable in the build environment.
