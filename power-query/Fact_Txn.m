let
    Typed = Table.TransformColumns(raw_Transactions, {
        {"Txn_ID", each Text.Upper(Text.Trim(_)), type text},
        {"Customer_ID", fnCustomer, type text},
        {"Timestamp", fnTimestamp, type datetime},
        {"Amount", each Number.FromText(Text.Select(_, {"0".."9", "."}), "en-GB"), type number},
        {"City", fnCity, type text},
        {"Channel", each Text.Trim(_), type text},
        {"Merchant", each Text.Proper(Text.Trim(_)), type text},
        {"Status", each if Text.StartsWith(Text.Upper(Text.Trim(_)), "S") then "Success" else "Failed", type text}}),
    Unique = Table.Distinct(Typed, {"Txn_ID"}),

    // Customer context
    Customers = Table.ExpandTableColumn(Table.NestedJoin(Unique, "Customer_ID", Dim_Customer, "Customer_ID", "c", JoinKind.Inner),
        "c", {"Home_City", "Segment"}),

    // Distance from the same customer's previous transaction, for the impossible-travel rule
    Ordered = Table.Buffer(Table.Sort(Customers, {{"Customer_ID", Order.Ascending}, {"Timestamp", Order.Ascending}, {"Txn_ID", Order.Ascending}})),
    Indexed = Table.AddIndexColumn(Ordered, "i", 1, 1, Int64.Type),
    Shifted = Table.TransformColumns(Table.SelectColumns(Indexed, {"i", "Customer_ID", "Timestamp", "City"}), {{"i", each _ + 1, Int64.Type}}),
    WithPrev = Table.ExpandTableColumn(Table.NestedJoin(Indexed, {"i", "Customer_ID"}, Shifted, {"i", "Customer_ID"}, "p", JoinKind.LeftOuter),
        "p", {"Timestamp", "City"}, {"Prev_Time", "Prev_City"}),
    Coord = Record.FromTable(Table.FromRecords(Table.TransformRows(raw_Cities, each
        [Name = [City], Value = {Number.FromText([Lat], "en-GB"), Number.FromText([Lon], "en-GB")}]))),
    Km = (a as nullable text, b as text) as number =>
        if a = null or a = b then 0 else
        let
            p = Record.Field(Coord, a), q = Record.Field(Coord, b), r = Number.PI / 180,
            h = Number.Power(Number.Sin((q{0} - p{0}) * r / 2), 2)
                + Number.Cos(p{0} * r) * Number.Cos(q{0} * r) * Number.Power(Number.Sin((q{1} - p{1}) * r / 2), 2)
        in 2 * 6371 * Number.Asin(Number.Sqrt(h)),
    Distance = Table.AddColumn(WithPrev, "Km_From_Previous", each Number.Round(Km([Prev_City], [City])), type number),
    Hours = Table.AddColumn(Distance, "Hours_Since_Previous", each
        if [Prev_Time] = null then null else Duration.TotalHours([Timestamp] - [Prev_Time]), type number),
    Month = Table.AddColumn(Hours, "Month", each Date.StartOfMonth(DateTime.Date([Timestamp])), type date),
    Hour = Table.AddColumn(Month, "Hour", each Time.Hour([Timestamp]), Int64.Type),
    Final = Table.SelectColumns(Table.Sort(Hour, {"i"}), {"Txn_ID", "Customer_ID", "Timestamp", "Amount", "City", "Channel", "Merchant",
        "Status", "Segment", "Home_City", "Month", "Hour", "Km_From_Previous", "Hours_Since_Previous"})
in
    Final
