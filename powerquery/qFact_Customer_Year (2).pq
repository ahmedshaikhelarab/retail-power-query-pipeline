// العميل × السنة + هل اشترى السنة اللي بعدها
let
    Lines = qClean_Lines,
    Merch = Table.SelectRows(Lines, each [LineType] = "Merchandise"),
    WithId = Table.SelectRows(Merch, each [Customer ID] <> null and Text.Trim([Customer ID]) <> ""),
    Grouped = Table.Group(WithId, {"Year", "Customer ID"}, {
        {"NetSales", each List.Sum([GrossAmount]) - List.Sum([ReturnAmount]), type number},
        {"Orders", each List.Count(List.Distinct([Invoice])), Int64.Type},
        {"Units", each List.Sum([Qty]), type number},
        {"FirstMonth", each List.Min([Month]), type text},
        {"LastMonth", each List.Max([Month]), type text}
    }),
    Years = Table.Group(Grouped, {"Customer ID"}, {{"Years", each List.Buffer([Year]), type list}}),
    Joined = Table.NestedJoin(Grouped, {"Customer ID"}, Years, {"Customer ID"}, "cy", JoinKind.LeftOuter),
    Flag = Table.AddColumn(Joined, "OrderedNextYear", each if List.Contains([cy]{0}[Years], [Year] + 1) then 1 else 0, Int64.Type),
    Selected = Table.SelectColumns(Flag, {"Year", "Customer ID", "NetSales", "Orders", "Units", "FirstMonth", "LastMonth", "OrderedNextYear"})
in
    Selected
