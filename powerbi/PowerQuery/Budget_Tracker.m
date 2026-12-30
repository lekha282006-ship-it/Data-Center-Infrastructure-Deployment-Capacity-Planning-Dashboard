let
    Result = ReadCsvFile("budget_tracker.csv", {
        {"Department", type text},
        {"Month", type date},
        {"Planned Budget", type number},
        {"Actual Expenditure", type number},
        {"Committed Expenditure", type number},
        {"Remaining Budget", type number},
        {"Forecast Final Cost", type number},
        {"Budget Variance", type number},
        {"Cost Utilization %", type number},
        {"Data Classification", type text}
    })
in
    Result
