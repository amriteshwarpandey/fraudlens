// What the cleaning steps repaired, recomputed on every refresh.
let
    T = raw_Transactions,
    Rows = (f) => Table.RowCount(Table.SelectRows(T, f)),
    Log = #table(type table [Check = text, Rows = Int64.Type], {
        {"Transaction rows received", Table.RowCount(T)},
        {"Duplicate transactions removed", Table.RowCount(T) - Table.RowCount(Table.Distinct(T, {"Txn_ID"}))},
        {"Customer IDs standardised", Rows(each [Customer_ID] <> fnCustomer([Customer_ID]))},
        {"Old city names or wrong case corrected", Rows(each [City] <> fnCity([City]))},
        {"Timestamps in day-first format", Rows(each Text.Contains([Timestamp], "/"))},
        {"Amounts with currency signs or commas", Rows(each Text.Length(Text.Select([Amount], {"0".."9", "."})) <> Text.Length([Amount]))},
        {"Clean transactions loaded", Table.RowCount(Fact_Txn)}})
in
    Log
