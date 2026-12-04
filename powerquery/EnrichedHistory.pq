// FILE: powerquery/EnrichedHistory.pq
// Copy this complete M query into Power Query's Advanced Editor.
// Data source: TWO synthetic Excel tables created by SetupFullDemo:
//   tblHistorical(Varenr,POL,Incoterms,FreightRate,VolumePerUnit,UoMQuality)
//   tblLogistics(POL,TransitDays,Forwarding Agent,DefaultIncoterms,RouteSurcharge)
// Load the result to a NEW worksheet. It is not a live SAP/Datasphere connector.
// Enable 'Refresh data when opening the file' in the query/connection properties.

let
    HistoricalSource = Excel.CurrentWorkbook(){[Name="tblHistorical"]}[Content],
    LogisticsSource = Excel.CurrentWorkbook(){[Name="tblLogistics"]}[Content],

    Historical = Table.TransformColumnTypes(
        HistoricalSource,
        {
            {"Varenr", type text},
            {"POL", type text},
            {"Incoterms", type text},
            {"FreightRate", type number},
            {"VolumePerUnit", type number},
            {"UoMQuality", type text}
        }
    ),
    Logistics = Table.TransformColumnTypes(
        LogisticsSource,
        {
            {"POL", type text},
            {"TransitDays", Int64.Type},
            {"Forwarding Agent", type text},
            {"DefaultIncoterms", type text},
            {"RouteSurcharge", type number}
        }
    ),
    JoinByPort = Table.NestedJoin(
        Historical, {"POL"}, Logistics, {"POL"},
        "LogisticsLookup", JoinKind.LeftOuter
    ),
    Expanded = Table.ExpandTableColumn(
        JoinByPort,
        "LogisticsLookup",
        {"TransitDays", "Forwarding Agent", "DefaultIncoterms", "RouteSurcharge"},
        {"TransitDays", "Forwarding Agent", "DefaultIncoterms", "RouteSurcharge"}
    ),
    Resolved = Table.AddColumn(
        Expanded,
        "SuggestedIncoterms",
        each
            if [Incoterms] <> null and Text.Trim([Incoterms]) <> ""
            then [Incoterms]
            else [DefaultIncoterms],
        type text
    ),
    QualityWarning = Table.AddColumn(
        Resolved,
        "ContainerValidation",
        each if [UoMQuality] = "UNVERIFIED"
             then "REVIEW MASTERDATA"
             else "ESTIMATE ONLY",
        type text
    )
in
    QualityWarning
