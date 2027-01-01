// "c0012", "C-0012" and " C0012 " are the same customer
(t as nullable text) as text => Text.Replace(Text.Upper(Text.Trim(t ?? "")), "-", "")
