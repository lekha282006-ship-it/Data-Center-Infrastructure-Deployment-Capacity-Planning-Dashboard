let
    Result = ReadCsvFile("date_dimension.csv", {
        {"Date", type date},
        {"Year", Int64.Type},
        {"Quarter", type text},
        {"Month Number", Int64.Type},
        {"Month", type date},
        {"Year-Month", type text},
        {"Week Commencing", type date},
        {"Data Classification", type text}
    })
in
    Result
