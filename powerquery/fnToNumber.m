// رقم مكتوب كنص -> رقم: بيشيل المسافات والفاصلة، و(brackets) = سالب
let
    fnToNumber = (value as any) as nullable number =>
        let
            text = Text.Trim(Text.From(value)),
            bracketed = Text.StartsWith(text, "(") and Text.EndsWith(text, ")"),
            core = if bracketed then Text.Middle(text, 1, Text.Length(text) - 2) else text,
            cleaned = Text.Remove(core, {",", " ", "£"}),
            number = if cleaned = "" then null else try Number.FromText(cleaned) otherwise null
        in
            if number = null then null
            else if bracketed then -Number.Abs(number)
            else number
in
    fnToNumber
