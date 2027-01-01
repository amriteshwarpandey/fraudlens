let
    Typed = Table.TransformColumns(raw_Customers, {
        {"Customer_ID", fnCustomer, type text}, {"Home_City", fnCity, type text}, {"Segment", Text.Trim, type text}}),
    Unique = Table.Sort(Table.Distinct(Typed, {"Customer_ID"}), {"Customer_ID"})
in
    Unique
