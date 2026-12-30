let
    Result = ReadCsvFile("risk_register.csv", {
        {"Risk ID", type text},
        {"Description", type text},
        {"Category", type text},
        {"Risk Owner Department", type text},
        {"Probability (1-5)", Int64.Type},
        {"Impact (1-5)", Int64.Type},
        {"Risk Score", Int64.Type},
        {"Severity", type text},
        {"Risk Owner", type text},
        {"Mitigation Strategy", type text},
        {"Target Resolution Date", type date},
        {"Current Status", type text},
        {"Data Classification", type text}
    })
in
    Result
