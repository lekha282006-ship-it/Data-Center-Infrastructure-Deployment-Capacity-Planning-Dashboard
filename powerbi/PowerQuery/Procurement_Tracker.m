let
    Result = ReadCsvFile("procurement_tracker.csv", {
        {"Purchase Order ID", type text},
        {"Availability Zone", type text},
        {"Equipment", type text},
        {"Supplier", type text},
        {"Ordered Quantity", Int64.Type},
        {"Delivered Quantity", Int64.Type},
        {"Expected Delivery Date", type date},
        {"Actual Delivery Date", type date},
        {"Delivery Delay (Days)", type text},
        {"Procurement Cost", type number},
        {"Delivery Status", type text},
        {"Data Classification", type text}
    })
in
    Result
