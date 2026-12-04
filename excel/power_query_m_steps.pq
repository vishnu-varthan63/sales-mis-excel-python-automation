// Power Query (M) Transformation Script — Automated Sales MIS Ingestion
// Update FolderPath below to your local clone folder before running inside Excel -> Data -> Get Data -> Blank Query

let
    FolderPath = "F:\resume\BA\sales-mis-excel-python-automation",

    // 1. Load Raw Multi-Region Sales CSV
    RawSource = Csv.Document(
        File.Contents(FolderPath & "\data\raw_sales_mis.csv"),
        [Delimiter=",", Columns=7, Encoding=65001, QuoteStyle=QuoteStyle.None]
    ),
    PromotedHeaders = Table.PromoteHeaders(RawSource, [PromoteAllScalars=true]),
    TypedSales = Table.TransformColumnTypes(PromotedHeaders, {
        {"tx_id", type text},
        {"tx_date", type date},
        {"region", type text},
        {"sku_id", type text},
        {"units_sold", Int64.Type},
        {"unit_selling_price", type number},
        {"revenue", type number}
    }),

    // 2. Remove Missing SKUs & Negative/Zero Pricing Errors
    FilteredValid = Table.SelectRows(
        TypedSales,
        each [sku_id] <> null and [sku_id] <> "" and [unit_selling_price] > 0
    ),

    // 3. Deduplicate on Transaction ID
    DeduplicatedSales = Table.Distinct(FilteredValid, {"tx_id"}),

    // 4. Load SKU Master & Left-Join (Equivalent to XLOOKUP enrichment)
    SkuSource = Csv.Document(
        File.Contents(FolderPath & "\data\sku_master.csv"),
        [Delimiter=",", Columns=6, Encoding=65001, QuoteStyle=QuoteStyle.None]
    ),
    SkuMaster = Table.PromoteHeaders(SkuSource, [PromoteAllScalars=true]),
    MergedSKU = Table.NestedJoin(DeduplicatedSales, {"sku_id"}, SkuMaster, {"sku_id"}, "SKU", JoinKind.LeftOuter),
    ExpandedSKU = Table.ExpandTableColumn(MergedSKU, "SKU", {"category", "list_price", "unit_cost", "lead_time_days"}),

    // 5. Quarantine Extreme Pricing Outliers (> 2.5x List Price) & Compute Gross Margin
    TypedEnriched = Table.TransformColumnTypes(ExpandedSKU, {
        {"list_price", type number},
        {"unit_cost", type number},
        {"lead_time_days", Int64.Type}
    }),
    NoOutliers = Table.SelectRows(TypedEnriched, each [unit_selling_price] <= ([list_price] * 2.5)),
    AddedMargin = Table.AddColumn(NoOutliers, "gross_margin", each Number.Round([revenue] - ([units_sold] * [unit_cost]), 2), type number),
    AddedMonth = Table.AddColumn(AddedMargin, "tx_month", each Date.ToText([tx_date], "yyyy-MM"), type text)
in
    AddedMonth
