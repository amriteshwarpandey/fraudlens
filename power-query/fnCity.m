(t as nullable text) as text =>
    let
        x = Text.Proper(Text.Trim(t ?? "")),
        Alias = [Bangalore = "Bengaluru", Bombay = "Mumbai", Calcutta = "Kolkata", Madras = "Chennai"]
    in
        Record.FieldOrDefault(Alias, x, x)
