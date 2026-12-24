// السطور اللي مش سلع (بريد، خصم، رسوم) — بتتعرض لوحدها بدل ما تتخلط في المبيعات
let
    Lines = qClean_Lines,
    Other = Table.SelectRows(Lines, each [LineType] <> "Merchandise"),
    Grouped = Table.Group(Other, {"Month", "LineType"}, {
        {"NetSales", each List.Sum([Amount]), type number},
        {"Lines", each Table.RowCount(_), Int64.Type}
    })
in
    Grouped
