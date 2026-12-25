// Power Query (M): Price_Exceptions  (loads to Data_Checks as tbl_PriceExceptions)
// Every row whose price was changed or removed, with its effect on revenue.

let
    Source = QSR_Checked,
    Flagged = Table.SelectRows(Source, each [Action] <> "Keep"),
    Renamed = Table.RenameColumns(Flagged, {{"Price", "Price Received"}}),
    WithMultiple = Table.AddColumn(
        Renamed, "Times Usual", each Number.Round(Number.From([Price Received]) / Number.From([Usual Price]), 1), type number
    ),
    WithReceived = Table.AddColumn(
        WithMultiple, "Revenue Received", each Number.Round([Quantity] * [Price Received], 2), Currency.Type
    ),
    WithFixed = Table.AddColumn(
        WithReceived, "Revenue After Fix",
        each if [Action] = "Remove repeat row" then 0 else Number.Round([Quantity] * [Usual Price], 2), Currency.Type
    ),
    WithImpact = Table.AddColumn(
        WithFixed, "Revenue Impact", each [Revenue After Fix] - [Revenue Received], Currency.Type
    ),
    Result = Table.SelectColumns(
        WithImpact,
        {"Order ID", "Action", "City", "Product", "Date", "Quantity", "Price Received", "Usual Price",
         "Times Usual", "Revenue Received", "Revenue After Fix", "Revenue Impact"}
    )
in
    Result
