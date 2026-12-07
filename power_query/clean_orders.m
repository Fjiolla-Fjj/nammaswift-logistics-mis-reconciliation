// ============================================================================
// NammaSwift Karnataka MIS: Power Query (M) version of the order cleaning
//
// STATUS: written to mirror scripts/mis_pipeline.py step for step, but NOT tested
// in Excel or Power BI. The verified implementation is the Python pipeline.
//
// How to try it: Data > Get Data > From Other Sources > Blank Query > Advanced
// Editor, paste this, and change FilePath to where orders_raw.csv is saved.
// ============================================================================
let
    FilePath = "C:\NammaSwift\data\raw\orders_raw.csv",
    SlaDays = 2,
    Source = Csv.Document(File.Contents(FilePath), [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),
    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
    // 1. Remove exact duplicate rows (all columns identical)
    Deduped = Table.Distinct(Promoted),
    // 2. City: trim, collapse double spaces, proper case, map legacy names
    CityTrim = Table.TransformColumns(Deduped, {{"city", each Text.Proper(Text.Combine(List.Select(Text.Split(Text.Trim(_), " "), each _ <> ""), " ")), type text}}),
    CityMap = Table.ReplaceValue(
        Table.ReplaceValue(
            Table.ReplaceValue(
                Table.ReplaceValue(
                    Table.ReplaceValue(CityTrim, "Bangalore", "Bengaluru", Replacer.ReplaceValue, {"city"}),
                    "Mysore", "Mysuru", Replacer.ReplaceValue, {"city"}),
                "Hubli", "Hubballi", Replacer.ReplaceValue, {"city"}),
            "Mangalore", "Mangaluru", Replacer.ReplaceValue, {"city"}),
        "Belgaum", "Belagavi", Replacer.ReplaceValue, {"city"}),
    // 3. Amount: strip "INR" and thousands commas, convert to number
    AmountClean = Table.TransformColumns(CityMap, {{"amount", each Number.From(Text.Trim(Text.Remove(Text.Replace(_, "INR", ""), {","}))), type number}}),
    // 4. Dates (blank delivery date becomes null)
    Dates = Table.TransformColumns(AmountClean, {
        {"order_date", each Date.FromText(_, [Format = "yyyy-MM-dd"]), type date},
        {"delivery_date", each if _ = "" or _ = null then null else Date.FromText(_, [Format = "yyyy-MM-dd"]), type nullable date}}),
    AddMonth = Table.AddColumn(Dates, "Month", each Date.ToText([order_date], [Format = "yyyy-MM"]), type text),
    // 5. TAT only when delivered and delivery date is not before order date
    AddTat = Table.AddColumn(AddMonth, "TAT_Days", each
        if [status] = "Delivered" and [delivery_date] <> null and [delivery_date] >= [order_date]
        then Duration.Days([delivery_date] - [order_date]) else null, Int64.Type),
    // 6. Revenue flag: delivered with a positive amount (zero/negative are quarantined)
    AddRevenueFlag = Table.AddColumn(AddTat, "Revenue_Flag", each if [status] = "Delivered" and [amount] > 0 then 1 else 0, Int64.Type),
    AddSla = Table.AddColumn(AddRevenueFlag, "SLA_Flag", each
        if [status] <> "Delivered" then "n/a"
        else if [TAT_Days] = null then "Unverified"
        else if [TAT_Days] <= SlaDays then "On-Time" else "Late", type text),
    Renamed = Table.RenameColumns(AddSla, {{"order_id", "Order_ID"}, {"order_date", "Order_Date"}, {"delivery_date", "Delivery_Date"},
                                           {"city", "City"}, {"status", "Status"}, {"amount", "Amount_INR"}})
in
    Renamed
