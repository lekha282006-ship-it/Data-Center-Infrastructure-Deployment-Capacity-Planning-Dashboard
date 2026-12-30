# Power BI data-model relationships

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
