let
    Result = ReadCsvFile("project_parameters.csv", {
        {"Parameter", type text},
        {"Value", type text},
        {"Unit", type text},
        {"Data Classification", type text}
    })
in
    Result
