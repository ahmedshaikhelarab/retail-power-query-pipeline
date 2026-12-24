// عدّاد التنضيف — بيتقرأ في شيت DataQuality
let
    Staged = qStaging_Lines,
    Clean = qClean_Lines,
    NonMerch = Table.SelectRows(Clean, each [LineType] <> "Merchandise"),
    MissingPrice = Table.SelectRows(Clean, each [PriceMissing]),
    Measures = #table(type table [Rule = text, Rows = number], {
        {"Rows read from the folder", Table.RowCount(Staged)},
        {"Rows after cleaning", Table.RowCount(Clean)},
        {"Rows dropped by the rules", Table.RowCount(Staged) - Table.RowCount(Clean)},
        {"Lines kept with no price", Table.RowCount(MissingPrice)},
        {"Non-merchandise lines", Table.RowCount(NonMerch)},
        {"Distinct markets", List.Count(List.Distinct(Clean[Market]))},
        {"Months covered", List.Count(List.Distinct(Clean[Month]))}
    })
in
    Measures
