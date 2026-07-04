# LenPlanAt
:LenPlanAt()<br>
Retorna a quantidade total de planilhas (abas) do arquivo

***
### Parâmetros
Não possui parâmetros

### Retorno
Numérico - quantidade de planilhas existentes

### Exemplo
```advpl
Local nPlan
Local oExcel := custom.excel.Xlsx():New(cFileOpen="C:\temp\dados.xlsx") //Abre arquivo existente
For nPlan := 1 to oExcel:LenPlanAt()
	oExcel:SetPlanAt(nPlan)
	ConOut( "Planilha: " + oExcel:GetPlanAt("2") )
Next
oExcel:Close()
```

### Obs
Útil para percorrer todas as abas de um arquivo aberto para edição/leitura.<br>
Veja também [SetPlanAt](https://github.com/saulogm/advpl-excel/wiki/method-SetPlanAt) e [GetPlanAt](https://github.com/saulogm/advpl-excel/wiki/method-GetPlanAt).
