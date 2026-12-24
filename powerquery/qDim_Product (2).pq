// جدول الأصناف: الكود -> الاسم -> نوع السطر (سلعة / بريد / خصم ...)
let
    Source = Csv.Document(File.Contents(pReferencePath & "\products.csv"), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Typed = Table.TransformColumnTypes(Promoted, {{"StockCode", type text}, {"Description", type text}, {"LineType", type text}}),
    UpperCode = Table.TransformColumns(Typed, {{"StockCode", Text.Upper, type text}})
in
    UpperCode
