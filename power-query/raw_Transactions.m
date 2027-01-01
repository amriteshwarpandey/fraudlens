let
    Source = Csv.Document(File.Contents(Excel.CurrentWorkbook(){[Name = "DataFolder"]}[Content]{0}[Column1] & "transactions.csv"), [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars = true])
in
    Headers
