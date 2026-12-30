let
    Result = ReadCsvFile("milestone_tracker.csv", {
        {"Milestone ID", type text},
        {"Availability Zone", type text},
        {"Milestone", type text},
        {"Owner", type text},
        {"Baseline Date", type date},
        {"Forecast Date", type date},
        {"Actual Date", type text},
        {"Milestone Status", type text},
        {"Variance (Days)", Int64.Type},
        {"Data Classification", type text}
    })
in
    Result
