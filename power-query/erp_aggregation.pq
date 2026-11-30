let
    Source = Excel.CurrentWorkbook(){[Name="tblERPTransactions"]}[Content],
    #"Changed Type" = Table.TransformColumnTypes(Source,{{"Invoice ID", type text}, {"Taxable Amount", type number}, {"ERP Tax", type number}, {"Transaction Date", type datetime}, {"State", type text}, {"Line Number", Int64.Type}}),
    #"Grouped Rows" = Table.Group(#"Changed Type", {"Invoice ID"}, {{"ERP Tax", each List.Sum([ERP Tax]), type nullable number}}),
    #"Filtered Rows" = Table.SelectRows(#"Grouped Rows", each ([Invoice ID] <> "Total"))
in
    #"Filtered Rows"
