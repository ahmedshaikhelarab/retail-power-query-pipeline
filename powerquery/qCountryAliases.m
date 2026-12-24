// كل طريقة كتابة لاسم السوق بترجع لاسم واحد
let
    Source = Csv.Document(File.Contents(pReferencePath & "\country_aliases.csv"), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Typed = Table.TransformColumnTypes(Promoted, {{"Alias", type text}, {"Country", type text}})
in
    Typed
