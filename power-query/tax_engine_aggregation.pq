let
    Source = Excel.CurrentWorkbook(){[Name="tblTaxEngineTransactions"]}[Content],
    #"Changed Type" = Table.TransformColumnTypes(Source,{{"Invoice ID", type text}, {"Tax Engine Tax", type number}, {"Transaction Date", type datetime}, {"State", type text}, {"Taxable Amount", type number}, {"Line Number", Int64.Type}}),
    #"Grouped Rows" = Table.Group(#"Changed Type", {"Invoice ID"}, {{"Tax Engine Tax", each List.Sum([Tax Engine Tax]), type nullable number}})
in
    #"Grouped Rows"
