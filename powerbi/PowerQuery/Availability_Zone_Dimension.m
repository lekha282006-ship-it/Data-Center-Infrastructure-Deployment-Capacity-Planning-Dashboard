let
    Result = ReadCsvFile("availability_zone_dimension.csv", {
        {"Availability Zone", type text},
        {"Country", type text},
        {"Planned Racks", Int64.Type},
        {"Target IT Load (kW)", Int64.Type},
        {"Data Classification", type text}
    })
in
    Result
