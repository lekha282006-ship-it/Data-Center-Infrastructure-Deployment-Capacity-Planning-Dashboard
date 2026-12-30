let
    Result = ReadCsvFile("capacity_planning.csv", {
        {"Availability Zone", type text},
        {"Planned Rack Capacity", Int64.Type},
        {"Installed Racks", Int64.Type},
        {"Commissioned Racks", Int64.Type},
        {"Operational Racks", Int64.Type},
        {"Power Capacity (kW)", Int64.Type},
        {"Power Requirements (kW)", Int64.Type},
        {"Forecast Demand (Racks)", Int64.Type},
        {"Capacity Utilization %", type number},
        {"Remaining Usable Capacity (Racks)", Int64.Type},
        {"Need-By Date", type date},
        {"Forecast Handover Date", type date},
        {"Available Power Capacity (kW)", Int64.Type},
        {"Available Cooling Capacity (kW)", Int64.Type},
        {"Assumed IT Load per Rack (kW)", type text},
        {"Usable Rack Capacity (Racks)", Int64.Type},
        {"Power Utilization %", type number},
        {"Data Classification", type text}
    })
in
    Result
