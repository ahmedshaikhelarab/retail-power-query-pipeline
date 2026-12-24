// جدول الأسواق: السوق -> المنطقة -> العملة
let
    Source = Csv.Document(File.Contents(pReferencePath & "\markets.csv"), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Typed = Table.TransformColumnTypes(Promoted, {{"Country", type text}, {"Region", type text}, {"Currency", type text}})
in
    Typed
