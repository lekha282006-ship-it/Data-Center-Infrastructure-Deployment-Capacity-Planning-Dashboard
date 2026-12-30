let
    Result = ReadCsvFile("resource_tracker.csv", {
        {"Resource ID", type text},
        {"Department", type text},
        {"Resource Type", type text},
        {"Planned Allocation (FTE)", type number},
        {"Actual Allocation (FTE)", type number},
        {"Utilization %", type number},
        {"Available Capacity (FTE)", Int64.Type},
        {"Resource Shortage (FTE)", type number},
        {"Data Classification", type text}
    })
in
    Result
