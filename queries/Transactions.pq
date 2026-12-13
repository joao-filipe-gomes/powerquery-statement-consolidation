// Query name: Transactions
// Reads every bank-statement .xlsx in the input folder (file name starts with the 3-letter currency code),
// stacks them, classifies each line from rule tables, and resolves the ISIN from a security map.
// Nothing is guessed: anything ambiguous becomes "To Check".
let
    WB = Excel.CurrentWorkbook(),
    Get = (n as text) as table => WB{[Name=n]}[Content],
    Txt = (x as any) as text => if x = null then "" else Text.Trim(Text.From(x)),
    Norm = (x as any) as text => Text.Upper(Txt(x)),
    Settings = Get("InputSettings"),
    Param = (n as text) as text => Txt(Table.SelectRows(Settings, each [Parameter] = n){0}[Value]),
    FolderPath = Param("Input Folder"),
    Currencies = List.Transform(Text.Split(Param("Currencies"), ","), each Norm(_)),
    Overrides = Table.Buffer(Get("TransactionOverrides")),
    Rules = Table.Buffer(Table.Sort(Get("TypeRules"), {{"Priority", Order.Ascending}})),
    RawMap = Table.SelectRows(Get("SecurityMap"), each Txt([Bank Security Text]) <> "" and Txt([ISIN]) <> "" and Norm([ISIN]) <> "TO CHECK" and Norm([Status]) = "ACTIVE"),
    Map = Table.Buffer(Table.AddColumn(RawMap, "Key", each Norm([Bank Security Text]), type text)),

    // 1. Files: only .xlsx whose name starts with a configured currency code
    Source = Folder.Contents(FolderPath),
    Files = Table.SelectRows(Source, each Text.Lower([Extension]) = ".xlsx" and not Text.StartsWith([Name], "~$") and List.Contains(Currencies, Norm(Text.Start([Name], 3)))),
    CheckedFiles = if Table.IsEmpty(Files) then error "No eligible .xlsx statement found in the input folder. Check InputSettings." else Files,

    // 2. Read each statement, validate headers, tag with currency
    WithData = Table.AddColumn(CheckedFiles, "Data", each
        let
            Ccy = Norm(Text.Start([Name], 3)),
            Book = Excel.Workbook([Content], null, true),
            Sheets = Table.SelectRows(Book, each [Kind] = "Sheet"),
            Raw = if Table.IsEmpty(Sheets) then error "Statement has no data sheet." else Sheets{0}[Data],
            Promoted = Table.PromoteHeaders(Raw, [PromoteAllScalars = true]),
            Required = {"Value Date", "Order Id", "Text", "Debit amount", "Amount credited", "Balance"},
            Validated = if List.ContainsAll(Table.ColumnNames(Promoted), Required) then Promoted else error "Invalid statement headers; check the source file.",
            Selected = Table.SelectColumns(Validated, {"Value Date", "Order Id", "Text", "Beneficiary/payer", "Debit amount", "Amount credited", "Balance"}, MissingField.UseNull),
            NonBlank = Table.SelectRows(Selected, each [Value Date] <> null and Txt([Order Id]) <> ""),
            Added = Table.AddColumn(NonBlank, "Currency", each Ccy, type text)
        in Added),
    Combined = Table.Combine(WithData[Data]),
    Types = Table.TransformColumnTypes(Combined, {{"Value Date", type date}, {"Order Id", type text}, {"Text", type text}, {"Debit amount", type number}, {"Amount credited", type number}, {"Balance", type number}, {"Currency", type text}}, "en-GB"),

    // 3. Duplicate guard: stop instead of silently de-duplicating
    Keys = Table.Group(Types, {"Order Id", "Currency", "Text", "Debit amount", "Amount credited"}, {{"N", each Table.RowCount(_), Int64.Type}}),
    UniqueInput = if Table.RowCount(Table.SelectRows(Keys, each [N] > 1)) > 0 then error "Repeated transactions in the statements. Remove copies or overlapping files from the input folder." else Types,

    // 4. Type: approved override by Order Id first, then the first matching rule by priority
    Classify = (r as record) as text =>
        let
            ID = Txt(r[Order Id]), T = Norm(r[Text]),
            O = Table.SelectRows(Overrides, each Txt([Order Id]) = ID),
            Matches = Table.SelectRows(Rules, each let method = Norm([Match method]), pattern = Norm([Pattern]) in if method = "STARTS WITH" then Text.StartsWith(T, pattern) else if method = "CONTAINS" then Text.Contains(T, pattern) else method = "FALLBACK")
        in if Table.RowCount(O) > 1 then "To Check" else if Table.RowCount(O) = 1 then Txt(O{0}[Type]) else if Table.IsEmpty(Matches) then "To Check" else Txt(Matches{0}[Type]),
    AddType = Table.AddColumn(UniqueInput, "Type", each Classify(_), type text),

    // 5. Quantity (only for security trades) and security text, both parsed from the bank text
    AddQuantity = Table.AddColumn(AddType, "Quantity", each
        let Tokens = List.Select(Text.Split(Txt([Text]), " "), each _ <> ""), First = List.First(Tokens, ""), Token = if List.Contains(Currencies, Norm(First)) then (if List.Count(Tokens) > 1 then Tokens{1} else "") else First
        in if [Type] = "Security Transaction" then (try Number.FromText(Text.Replace(Token, ",", ""), "en-US") otherwise null) else null, type number),
    AddSecurity = Table.AddColumn(AddQuantity, "Security", each
        let T = Txt([Text]), U = Norm(T), Tokens = List.Select(Text.Split(T, " "), each _ <> "") in
        if Text.StartsWith(U, "REDEMPTION ") then Text.Trim(Text.Range(T, 11))
        else if [Type] = "Dividend Cash" then Text.Trim(Text.Range(T, 13))
        else if [Type] = "Interest" then Text.Trim(Text.Range(T, 8))
        else if [Type] = "FX Spot" then (try Text.BeforeDelimiter(Text.AfterDelimiter(T, "("), " ") otherwise "FX Spot")
        else if [Type] = "Security Transaction" and [Quantity] <> null then Text.Combine(List.Skip(Tokens, if List.Contains(Currencies, Norm(Tokens{0})) then 2 else 1), " ")
        else if [Type] = "Security Transaction" then T else null, type text),

    // 6. ISIN: exact key, else longest key contained in the text; two different ISINs -> "To Check"
    ResolveISIN = (security as any) as nullable text =>
        let K = Norm(security), Exact = Table.SelectRows(Map, each [Key] = K),
            Candidates = if K = "" then Table.FirstN(Map, 0) else if not Table.IsEmpty(Exact) then Exact else Table.SelectRows(Map, each Text.Contains(K, [Key])),
            Lengths = Table.AddColumn(Candidates, "Len", each Text.Length([Key]), Int64.Type),
            MaxLen = if Table.IsEmpty(Lengths) then 0 else List.Max(Lengths[Len]),
            Best = Table.SelectRows(Lengths, each [Len] = MaxLen),
            ISINs = List.Distinct(List.Transform(Best[ISIN], each Txt(_)))
        in if List.IsEmpty(ISINs) then null else if List.Count(ISINs) = 1 then ISINs{0} else "To Check",
    AddISIN = Table.AddColumn(AddSecurity, "ISIN", each ResolveISIN([Security]), type text),
    Reorder = Table.ReorderColumns(AddISIN, {"Value Date", "Order Id", "Text", "Beneficiary/payer", "Debit amount", "Amount credited", "Balance", "Type", "Security", "Quantity", "Currency", "ISIN"}),
    Result = Table.Sort(Reorder, {{"Value Date", Order.Descending}, {"Order Id", Order.Descending}, {"Currency", Order.Ascending}})
in
    Result
