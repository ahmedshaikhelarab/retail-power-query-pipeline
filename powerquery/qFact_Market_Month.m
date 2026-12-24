// السوق × الشهر — الجدول اللي الداشبورد بيقرأ منه
let
    Lines = qClean_Lines,
    Merch = Table.SelectRows(Lines, each [LineType] = "Merchandise"),
    Grouped = Table.Group(Merch, {"Month", "Year", "Market", "Region"}, {
        {"Lines", each Table.RowCount(_), Int64.Type},
        {"Units", each List.Sum([Qty]), type number},
        {"Invoices", each List.Count(List.Distinct([Invoice])), Int64.Type},
        {"Customers", each List.Count(List.Distinct(List.Select([Customer ID], each _ <> null and _ <> ""))), Int64.Type},
        {"GrossSales", each List.Sum([GrossAmount]), type number},
        {"Returns", each List.Sum([ReturnAmount]), type number},
        {"MissingPriceLines", each List.Count(List.Select([PriceMissing], each _ = true)), Int64.Type}
    }),
    Net = Table.AddColumn(Grouped, "NetSales", each [GrossSales] - [Returns], type number),
    Comparable = Table.AddColumn(Net, "ComparableMonth", each if [Month] = "2010-12" or [Month] = "2011-12" then 0 else 1, Int64.Type),
    Sorted = Table.Sort(Comparable, {{"Market", Order.Ascending}, {"Month", Order.Ascending}})
in
    Sorted
