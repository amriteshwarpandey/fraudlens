// The source mixes 2026-07-03 14:22:10 and 03/07/2026 14:22:10 (day first)
(t as text) as datetime =>
    let
        x = Text.Trim(t),
        f = if Text.Contains(x, "/") then "dd/MM/yyyy HH:mm:ss" else "yyyy-MM-dd HH:mm:ss"
    in
        DateTime.FromText(x, [Format = f, Culture = "en-GB"])
