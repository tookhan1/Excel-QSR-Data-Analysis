// Power Query (M): QSR_Checked  (staging query, not loaded to a sheet)
// Source: Excel Table tbl_RawData on Raw_Data
// Cleans the text, then compares every price with the usual price for that product.
// It only labels rows. Clean_QSR and Price_Exceptions decide what to do with them.

let
    Source = Excel.CurrentWorkbook(){[Name="tbl_RawData"]}[Content],

    // Cost is left out on purpose: the source dataset has no cost data.
    Selected = Table.SelectColumns(
        Source,
        {"Order ID", "Date", "Product", "Price", "Quantity", "City", "Country/Region",
         "Purchase Type", "Payment Method", "Manager"}
    ),
    Typed = Table.TransformColumnTypes(
        Selected,
        {
            {"Order ID", type text},
            {"Date", type date},
            {"Product", type text},
            {"Price", Currency.Type},
            {"Quantity", Int64.Type},
            {"City", type text},
            {"Country/Region", type text},
            {"Purchase Type", type text},
            {"Payment Method", type text},
            {"Manager", type text}
        }
    ),
    Numbered = Table.AddIndexColumn(Typed, "Raw Row", 1, 1, Int64.Type),

    // 1. Trim spaces and use one spelling per category ("Online " and "online" become "Online")
    CleanText = (val as nullable text) as nullable text =>
        if val = null then null else Text.Trim(Text.Clean(val)),
    CleanLabel = (val as nullable text) as nullable text =>
        if val = null then null else Text.Proper(CleanText(val)),
    Trimmed = Table.TransformColumns(
        Numbered,
        {
            {"Order ID", CleanText, type text},
            {"Product", CleanLabel, type text},
            {"City", CleanText, type text},
            {"Country/Region", CleanText, type text},
            {"Purchase Type", CleanLabel, type text},
            {"Payment Method", CleanLabel, type text},
            {"Manager", CleanText, type text}
        }
    ),

    // 2. The usual price of a product is the price that appears most often
    UsualPrices = Table.Group(
        Trimmed, {"Product"}, {{"Usual Price", each List.Mode([Price]), Currency.Type}}
    ),
    JoinedPrices = Table.NestedJoin(Trimmed, {"Product"}, UsualPrices, {"Product"}, "p", JoinKind.LeftOuter),
    WithUsualPrice = Table.ExpandTableColumn(JoinedPrices, "p", {"Usual Price"}),

    // 3. Does the same order, product and quantity also exist at the usual price?
    AtUsualPrice = Table.Group(
        Table.SelectRows(WithUsualPrice, each [Price] = [Usual Price]),
        {"Order ID", "Product", "Quantity"},
        {{"Good Rows", each Table.RowCount(_), Int64.Type}}
    ),
    JoinedRepeats = Table.NestedJoin(
        WithUsualPrice, {"Order ID", "Product", "Quantity"},
        AtUsualPrice, {"Order ID", "Product", "Quantity"}, "r", JoinKind.LeftOuter
    ),
    WithRepeats = Table.ExpandTableColumn(JoinedRepeats, "r", {"Good Rows"}),

    // 4. Label each row
    WithAction = Table.AddColumn(
        WithRepeats,
        "Action",
        each
            if [Price] = [Usual Price] then "Keep"
            else if [Good Rows] <> null then "Remove repeat row"
            else "Reset to usual price",
        type text
    ),
    Sorted = Table.Sort(WithAction, {{"Raw Row", Order.Ascending}}),
    Result = Table.RemoveColumns(Sorted, {"Good Rows"})
in
    Result
