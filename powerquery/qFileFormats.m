// قراءة جدول صيغ التواريخ: كل ملف وليه صيغته
let
    Source = Csv.Document(File.Contents(pReferencePath & "\file_formats.csv"), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Typed = Table.TransformColumnTypes(Promoted, {{"File", type text}, {"DateFormat", type text}, {"Culture", type text}})
in
    Typed
