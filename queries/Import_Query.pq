// Query name: Import_Query
// Turns the classified Transactions table into an import-ready table.
// Rules: never invent an ID or unit; unresolved items stay "To Check"; the redundant FX leg is marked "DELETE".
let
    Source = Transactions,
    WB = Excel.CurrentWorkbook(),
    Get = (n as text) as table => WB{[Name=n]}[Content],
    Txt = (x as any) as text => if x = null then "" else Text.Trim(Text.From(x)),
    Present = (x as any) as logical => x <> null and Txt(x) <> "",
    Num = (x as any) as logical => x <> null and Value.Is(x, type number),
    Master = Table.Buffer(Get("PortfolioMaster")),
    Cash = Table.Buffer(Get("CashAccounts")),
    PortfolioTable = Get("PortfolioConfig"),
    Portfolio = if Table.RowCount(PortfolioTable) = 1 then PortfolioTable{0} else error "PortfolioConfig must contain exactly one portfolio.",
    Overrides = Table.Buffer(Get("TransactionOverrides")),
    FX = Table.Buffer(Get("FXOverrides")),
    Unresolved = [Name = "To Check", ID = "To Check", Asset = "To Check", Divisor = 1],

    CashRec = (ccy as any) as record =>
        let rows = Table.SelectRows(Cash, each Txt([Currency]) = Txt(ccy))
        in if Table.RowCount(rows) = 1 and Num(rows{0}[Entity ID]) then [Name = rows{0}[Cash Account], ID = rows{0}[Entity ID], Asset = "Currency", Divisor = 1] else Unresolved,

    // Holding: by ISIN; if several rows match, only the highest Priority wins, and it must be unique
    Holding = (key as any) as record =>
        let Found = Table.SelectRows(Master, each Txt([Lookup Key]) = Txt(key) and Txt(key) <> "" and Txt(key) <> "To Check"),
            Top = if Table.IsEmpty(Found) then Found else Table.SelectRows(Found, each [Priority] = List.Max(Found[Priority])),
            IDs = List.Distinct(Top[Entity ID]),
            Chosen = if List.Count(IDs) = 1 then Top{0} else null
        in if Chosen = null then Unresolved else [Name = Chosen[Name], ID = Chosen[Entity ID], Asset = Chosen[Asset Type], Divisor = Chosen[Unit Divisor]],

    Build = (r as record) as record =>
        let
            ID = Txt(r[Order Id]), Tx = Txt(r[Type]), Ccy = Txt(r[Currency]),
            O = Table.SelectRows(Overrides, each Txt([Order Id]) = ID),
            Pending = if Table.RowCount(O) = 1 then Text.Contains(Text.Upper(Txt(O{0}[Scope])), "PENDING") else false,
            IsFX = Tx = "FX Spot",
            IsCash = List.Contains({"FX Spot", "Interest Expense", "Interest Income", "Fee", "Cash Transfer"}, Tx),
            H = if Pending then Unresolved else if IsCash then CashRec(Ccy) else Holding(r[ISIN]),
            Type =
                if Tx = "Security Transaction" then (if Present(r[Debit amount]) then "Buy" else if Present(r[Amount credited]) then "Sell" else "To Check")
                else if IsFX then "Foreign Exchange"
                else if Tx = "Dividend Cash" then "Dividend"
                else if Tx = "Interest" then (if List.Contains({"Bond", "Fund"}, H[Asset]) then "Dividend" else "Interest Income")
                else if Tx = "Fee" then "Account Fee"
                else if List.Contains({"Buy", "Sell", "Interest Expense", "Interest Income", "Account Fee"}, Tx) then Tx
                else "To Check",
            Debits = Table.SelectRows(Source, each Txt([Order Id]) = ID and Present([Debit amount])),
            Credits = Table.SelectRows(Source, each Txt([Order Id]) = ID and Present([Amount credited])),
            F = Table.SelectRows(FX, each Txt([Order Id]) = ID), HasFX = Table.RowCount(F) = 1,
            Amount = Number.Abs(if IsFX and Table.RowCount(Debits) = 1 then Debits{0}[Debit amount] else if Present(r[Debit amount]) then r[Debit amount] else if Present(r[Amount credited]) then r[Amount credited] else 0),
            // FX: one row per swap. The debit leg carries the trade; the credit leg is marked DELETE.
            OtherCcy = if not IsFX then "" else if not Present(r[Debit amount]) then (if Table.RowCount(Debits) = 1 then "DELETE" else "To Check") else if Table.RowCount(Credits) = 1 then Txt(Credits{0}[Currency]) else if HasFX then Txt(F{0}[Other Currency]) else "To Check",
            OtherCash = if OtherCcy = "DELETE" then "DELETE" else if not IsFX then "" else CashRec(OtherCcy)[Name],
            OtherUnits = if not IsFX then "" else if OtherCcy = "DELETE" then "DELETE" else if OtherCash = "To Check" then "To Check" else if Table.RowCount(Credits) = 1 then Number.Abs(Credits{0}[Amount credited]) else if HasFX then Number.Abs(F{0}[Other Units]) else "To Check",
            Units = if IsFX then Amount else if Pending and List.Contains({"Buy", "Sell"}, Type) then "To Check" else if Present(r[Quantity]) then Number.Abs(r[Quantity]) / H[Divisor] else if List.Contains({"Buy", "Sell"}, Type) then "To Check" else ""
        in [Portfolio = Portfolio[Name], #"Portfolio ID" = Portfolio[Entity ID], Instrument = H[Name], #"Instrument ID" = H[ID], #"Instrument Type" = H[Asset], Type = Type, Date = r[Value Date], Amount = Amount, Units = Units, #"Cash Account" = CashRec(Ccy)[Name], Currency = Ccy, Comments = r[Text], #"Other Units" = OtherUnits, #"Other Cash Account" = OtherCash, #"Other Currency" = OtherCcy, Fee = 0],

    Columns = {"Portfolio", "Portfolio ID", "Instrument", "Instrument ID", "Instrument Type", "Type", "Date", "Amount", "Units", "Cash Account", "Currency", "Comments", "Other Units", "Other Cash Account", "Other Currency", "Fee"},
    Result = Table.FromRecords(List.Transform(Table.ToRecords(Source), each Build(_)), Columns, MissingField.UseNull),
    Typed = Table.TransformColumnTypes(Result, {{"Date", type date}, {"Amount", type number}, {"Fee", type number}})
in
    Typed
