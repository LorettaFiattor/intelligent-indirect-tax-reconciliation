let
    Source = Table.NestedJoin(ERP_Aggregated, {"Invoice ID"}, TaxEngine_Aggregated, {"Invoice ID"}, "TaxEngine_Aggregated", JoinKind.FullOuter),
    #"Expanded TaxEngine_Aggregated" = Table.ExpandTableColumn(Source, "TaxEngine_Aggregated", {"Invoice ID", "Tax Engine Tax"}, {"Invoice ID.1", "Tax Engine Tax"}),
    #"Added Custom" = Table.AddColumn(#"Expanded TaxEngine_Aggregated", "Consolidated Invoice ID", each if [Invoice ID] = null then [Invoice ID.1] else [Invoice ID]),
    #"Changed Type" = Table.TransformColumnTypes(#"Added Custom",{{"Consolidated Invoice ID", type text}}),
    #"Added Custom1" = Table.AddColumn(#"Changed Type", "Difference", each if [ERP Tax] = null or [Tax Engine Tax] = null
then null
else Number.Round([ERP Tax] - [Tax Engine Tax], 2)),
    #"Changed Type1" = Table.TransformColumnTypes(#"Added Custom1",{{"Difference", type number}}),
    #"Added Custom2" = Table.AddColumn(#"Changed Type1", "Status", each if [Invoice ID] = null then "Missing in ERP"
else if [Invoice ID.1] = null then "Missing in Tax Engine"
else if [Difference] = 0 then "Matched"
else "Exception"),
    #"Changed Type2" = Table.TransformColumnTypes(#"Added Custom2",{{"Status", type text}}),
    #"Removed Other Columns" = Table.SelectColumns(#"Changed Type2",{"Status", "Difference", "Consolidated Invoice ID", "Tax Engine Tax", "ERP Tax"}),
    #"Renamed Columns" = Table.RenameColumns(#"Removed Other Columns",{{"Consolidated Invoice ID", "Invoice ID"}, {"Tax Engine Tax", "Engine Tax"}}),
    #"Reordered Columns" = Table.ReorderColumns(#"Renamed Columns",{"Invoice ID", "ERP Tax", "Engine Tax", "Difference", "Status"})
in
    #"Reordered Columns"
