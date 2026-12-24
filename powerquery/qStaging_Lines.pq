// دمج كل ملفات الشهور من الفولدر في جدول واحد، وكل صف شايل اسم الملف اللي جاي منه
let
    Source = Folder.Files(pFolderPath),
    SalesOnly = Table.SelectRows(Source, each [Extension] = ".csv" and Text.StartsWith([Name], "sales_")),
    NoTemp = Table.SelectRows(SalesOnly, each not Text.StartsWith([Name], "~")),
    AsTable = Table.AddColumn(NoTemp, "AsTable", each Csv.Document([Content], [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv])),
    WithHeaders = Table.AddColumn(AsTable, "WithHeaders", each Table.PromoteHeaders([AsTable], [PromoteAllScalars=true])),
    Wanted = {"Invoice", "StockCode", "Description", "Quantity", "InvoiceDate", "Price", "Customer ID", "Country"},
    Kept = Table.AddColumn(WithHeaders, "Rows", each Table.SelectColumns([WithHeaders], Wanted, MissingField.UseNull)),
    Tagged = Table.AddColumn(Kept, "Tagged", (r) => Table.AddColumn(r[Rows], "SourceFile", each r[Name])),
    Combined = Table.Combine(Tagged[Tagged]),
    AllText = Table.TransformColumnTypes(Combined, {
        {"Invoice", type text}, {"StockCode", type text}, {"Description", type text},
        {"Quantity", type text}, {"InvoiceDate", type text}, {"Price", type text},
        {"Customer ID", type text}, {"Country", type text}, {"SourceFile", type text}
    })
in
    AllText
