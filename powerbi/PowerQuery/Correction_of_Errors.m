let
    Result = ReadCsvFile("correction_of_errors.csv", {
        {"Incident ID", type text},
        {"Problem Description", type text},
        {"Root Cause", type text},
        {"Impact", type text},
        {"Corrective Action", type text},
        {"Preventive Action", type text},
        {"Responsible Team", type text},
        {"Lessons Learned", type text},
        {"Incident Date", type date},
        {"Data Classification", type text}
    })
in
    Result
