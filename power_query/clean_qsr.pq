// Power Query (M): Clean_QSR  (loads to Power_Query_Clean as tbl_CleanQSR)
// One row per order, at the usual price.

let
    Source = QSR_Checked,
    Kept = Table.SelectRows(Source, each [Action] <> "Remove repeat row"),
    WithPriceCheck = Table.AddColumn(
        Kept, "Price Check", each if [Action] = "Keep" then "As received" else [Action], type text
    ),

    // Usual Price equals Price on every kept row except the ones being reset
    Repriced = Table.RenameColumns(
        Table.RemoveColumns(WithPriceCheck, {"Price", "Action", "Raw Row"}), {{"Usual Price", "Price"}}
    ),
    WithRevenue = Table.AddColumn(
        Repriced, "Revenue", each Number.Round([Quantity] * [Price], 2), Currency.Type
    ),
    WithMonth = Table.AddColumn(WithRevenue, "Order Month", each Date.ToText([Date], "yyyy-MM"), type text),
    Result = Table.SelectColumns(
        WithMonth,
        {"Order ID", "Date", "Order Month", "City", "Country/Region", "Manager", "Product",
         "Purchase Type", "Payment Method", "Price", "Quantity", "Revenue", "Price Check"}
    )
in
    Result
