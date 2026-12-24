// أعلى N صنف × الشهر
let
    Lines = qClean_Lines,
    Merch = Table.SelectRows(Lines, each [LineType] = "Merchandise"),
    Totals = Table.Group(Merch, {"StockCode"}, {{"Total", each List.Sum([GrossAmount]) - List.Sum([ReturnAmount]), type number}}),
    Ranked = Table.Sort(Totals, {{"Total", Order.Descending}}),
    TopN = Table.FirstN(Ranked, pTopNProducts),
    Scope = Table.Join(Merch, "StockCode", TopN, "StockCode", JoinKind.Inner),
    Grouped = Table.Group(Scope, {"Month", "StockCode", "ProductName"}, {
        {"Units", each List.Sum([Qty]), type number},
        {"Invoices", each List.Count(List.Distinct([Invoice])), Int64.Type},
        {"GrossSales", each List.Sum([GrossAmount]), type number},
        {"Returns", each List.Sum([ReturnAmount]), type number}
    }),
    Net = Table.AddColumn(Grouped, "NetSales", each [GrossSales] - [Returns], type number),
    Sorted = Table.Sort(Net, {{"StockCode", Order.Ascending}, {"Month", Order.Ascending}})
in
    Sorted
