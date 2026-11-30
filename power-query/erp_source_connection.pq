
let
    Source = Excel.Workbook(File.Contents("C:\ProjectFolder\data\erp_transactions.xlsx"), null, true),
    ERP_Aggregated_Sheet = Source{[Item="ERP_Aggregated",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(ERP_Aggregated_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"Invoice ID", type text}, {"ERP Tax", type number}})
in
    #"Changed Type"

