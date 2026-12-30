let
    Result = ReadCsvFile("issue_log.csv", {
        {"Issue ID", type text},
        {"Availability Zone", type text},
        {"Problem Description", type text},
        {"Category", type text},
        {"Escalation Priority", type text},
        {"Responsible Team", type text},
        {"Corrective Action", type text},
        {"Target Resolution Date", type date},
        {"Issue Status", type text},
        {"Actual Resolution Date", type date},
        {"Data Classification", type text}
    })
in
    Result
