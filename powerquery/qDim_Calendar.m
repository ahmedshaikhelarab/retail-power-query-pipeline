// جدول تقويم كامل + علامة الشهور القابلة للمقارنة
let
    Start = #date(2010, 1, 1),
    End = #date(2011, 12, 31),
    Dates = List.Dates(Start, Duration.Days(End - Start) + 1, #duration(1, 0, 0, 0)),
    ToTable = Table.FromList(Dates, Splitter.SplitByNothing(), {"Date"}),
    Typed = Table.TransformColumnTypes(ToTable, {{"Date", type date}}),
    AddMonth = Table.AddColumn(Typed, "Month", each Date.ToText([Date], "yyyy-MM"), type text),
    AddYear = Table.AddColumn(AddMonth, "Year", each Date.Year([Date]), Int64.Type),
    AddQuarter = Table.AddColumn(AddYear, "Quarter", each "Q" & Text.From(Date.QuarterOfYear([Date])), type text),
    AddWeekday = Table.AddColumn(AddQuarter, "DayOfWeek", each Date.DayOfWeekName([Date]), type text),
    AddComparable = Table.AddColumn(AddWeekday, "ComparableMonth", each if [Month] = "2010-12" or [Month] = "2011-12" then 0 else 1, Int64.Type)
in
    AddComparable
