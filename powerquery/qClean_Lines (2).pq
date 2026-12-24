// القلب بتاع المشروع: من 24 ملف وسخ لجدول سطور نضيف
let
    Staged = qStaging_Lines,

    // 1) الصفوف الفاضية
    NoBlank = Table.SelectRows(Staged, each Text.Trim(Text.From([Invoice] ?? "")) <> ""),

    // 2) صف الإجمالي اللي بعض الملفات بتنتهي بيه
    NoFooter = Table.SelectRows(NoBlank, each not Text.StartsWith(Text.Lower(Text.Trim([Invoice])), "total")),

    // 3) صفوف من غير كود صنف مالهاش لازمة
    NoKeyless = Table.SelectRows(NoFooter, each Text.Trim(Text.From([StockCode] ?? "")) <> ""),

    // 4) تنضيف المسافات
    Trimmed = Table.TransformColumns(NoKeyless, {
        {"Invoice", Text.Trim, type text}, {"StockCode", Text.Trim, type text},
        {"Description", Text.Trim, type text}, {"Country", Text.Trim, type text}
    }),

    // 5) التاريخ بصيغة الملف نفسه (مش صيغة واحدة للكل)
    WithFormat = Table.NestedJoin(Trimmed, {"SourceFile"}, qFileFormats, {"File"}, "fmt", JoinKind.LeftOuter),
    AddFormat = Table.AddColumn(WithFormat, "DateFormat", each if Table.RowCount([fmt]) = 0 then "dd/MM/yyyy" else [fmt]{0}[DateFormat], type text),
    WithDate = Table.AddColumn(AddFormat, "Date", each try Date.FromText([InvoiceDate], [DateFormat]) otherwise null, type date),
    NoBadDate = Table.SelectRows(WithDate, each [Date] <> null),

    // 6) الأرقام المكتوبة نص: مسافات، فواصل آلاف، (24) يعني سالب
    WithQty = Table.AddColumn(NoBadDate, "Qty", each fnToNumber([Quantity]), Int64.Type),
    WithPrice = Table.AddColumn(WithQty, "UnitPrice", each fnToNumber([Price]), type number),
    NoBadQty = Table.SelectRows(WithPrice, each [Qty] <> null),

    // 7) كود الصنف بحروف كبيرة
    UpperCode = Table.TransformColumns(NoBadQty, {{"StockCode", Text.Upper, type text}}),

    // 8) أسماء الأسواق ترجع لاسم واحد
    WithAlias = Table.NestedJoin(UpperCode, {"Country"}, qCountryAliases, {"Alias"}, "al", JoinKind.LeftOuter),
    Market = Table.AddColumn(WithAlias, "Market", each if Table.RowCount([al]) = 0 then "Unspecified" else [al]{0}[Country], type text),

    // 9) السعر الناقص: السطر بيفضل، الإيراد مبيتخمنش
    PriceMissing = Table.AddColumn(Market, "PriceMissing", each [UnitPrice] = null, type logical),
    PriceFilled = Table.TransformColumns(PriceMissing, {{"UnitPrice", each if _ = null then 0 else _, type number}}),

    // 10) السطور المكررة اللي المورد باعتها تاني
    Deduped = Table.Distinct(PriceFilled, {"Invoice", "StockCode", "Qty", "Date", "UnitPrice", "Customer ID", "Market"}),

    // 11) الأبعاد
    WithProduct = Table.NestedJoin(Deduped, {"StockCode"}, qDim_Product, {"StockCode"}, "pr", JoinKind.LeftOuter),
    ProductName = Table.AddColumn(WithProduct, "ProductName", each if Table.RowCount([pr]) = 0 then [Description] else [pr]{0}[Description], type text),
    LineType = Table.AddColumn(ProductName, "LineType", each if Table.RowCount([pr]) = 0 then "Merchandise" else [pr]{0}[LineType], type text),
    WithMarket = Table.NestedJoin(LineType, {"Market"}, qDim_Market, {"Country"}, "mk", JoinKind.LeftOuter),
    Region = Table.AddColumn(WithMarket, "Region", each if Table.RowCount([mk]) = 0 then "Rest of World" else [mk]{0}[Region], type text),
    Currency = Table.AddColumn(Region, "Currency", each if Table.RowCount([mk]) = 0 then "GBP" else [mk]{0}[Currency], type text),

    // 12) الوقت والمبالغ
    AddMonth = Table.AddColumn(Currency, "Month", each Date.ToText([Date], "yyyy-MM"), type text),
    AddYear = Table.AddColumn(AddMonth, "Year", each Date.Year([Date]), Int64.Type),
    Amount = Table.AddColumn(AddYear, "Amount", each [Qty] * [UnitPrice], type number),
    IsCredit = Table.AddColumn(Amount, "IsCredit", each Text.StartsWith(Text.Upper([Invoice]), "C"), type logical),
    IsReturn = Table.AddColumn(IsCredit, "IsReturn", each [Qty] < 0 or [IsCredit], type logical),
    GrossAmount = Table.AddColumn(IsReturn, "GrossAmount", each if [IsReturn] then 0 else [Amount], type number),
    ReturnAmount = Table.AddColumn(GrossAmount, "ReturnAmount", each if [IsReturn] then -[Amount] else 0, type number),

    // 13) الأعمدة النهائية
    Selected = Table.SelectColumns(ReturnAmount, {
        "Invoice", "StockCode", "ProductName", "LineType", "Qty", "UnitPrice", "Amount",
        "Date", "Month", "Year", "Market", "Region", "Currency", "Customer ID",
        "PriceMissing", "IsReturn", "GrossAmount", "ReturnAmount", "SourceFile"
    })
in
    Selected
