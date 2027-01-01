// Labels of the planted cases. Used only on the Model_Test sheet, never by the risk score.
let
    Typed = Table.TransformColumnTypes(raw_KnownFraud, {{"Txn_ID", type text}, {"Scenario", type text}})
in
    Typed
