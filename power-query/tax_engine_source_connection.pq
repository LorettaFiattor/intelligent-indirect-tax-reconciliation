
let
    Source = Excel.Workbook(File.Contents("C:\ProjectFolder\data\tax_engine_results.xlsx"), null, true),
    TaxEngine_Aggregated_Sheet = Source{[Item="TaxEngine_Aggregated",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(TaxEngine_Aggregated_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"Invoice ID", type text}, {"Tax Engine Tax", type number}})
in
    #"Changed Type"

