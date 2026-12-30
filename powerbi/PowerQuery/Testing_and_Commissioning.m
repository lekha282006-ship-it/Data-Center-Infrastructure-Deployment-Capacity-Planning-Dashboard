let
    Result = ReadCsvFile("testing_commissioning.csv", {
        {"Test ID", type text},
        {"Availability Zone", type text},
        {"Test or Readiness Check", type text},
        {"Responsible Department", type text},
        {"Planned Test Date", type date},
        {"Actual Test Date", type date},
        {"Test Status", type text},
        {"Test Result", type text},
        {"Completion %", type number},
        {"Evidence Reference", type text},
        {"Readiness Notes", type text},
        {"Data Classification", type text}
    })
in
    Result
