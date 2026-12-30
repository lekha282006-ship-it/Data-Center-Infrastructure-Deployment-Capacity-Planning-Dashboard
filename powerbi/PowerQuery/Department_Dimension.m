let
    Result = ReadCsvFile("department_dimension.csv", {
        {"Department", type text},
        {"Department Owner", type text},
        {"Team Type", type text},
        {"Data Classification", type text}
    })
in
    Result
