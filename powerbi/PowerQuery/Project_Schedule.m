let
    Result = ReadCsvFile("project_schedule.csv", {
        {"Task ID", type text},
        {"Availability Zone", type text},
        {"Project Phase", type text},
        {"Task Name", type text},
        {"Responsible Department", type text},
        {"Task Owner", type text},
        {"Planned Start Date", type date},
        {"Planned End Date", type date},
        {"Actual Start Date", type date},
        {"Actual Completion Date", type date},
        {"Forecast Completion Date", type date},
        {"Dependencies", type text},
        {"Completion Percentage", type text},
        {"Priority", type text},
        {"Schedule Variance (Days)", Int64.Type},
        {"Task Status", type text},
        {"Data Classification", type text}
    })
in
    Result
