# SetPrintTitles
:SetPrintTitles(nLinha,nLinha2,cRefPar,cPlanilha)<br>
Define as linhas que serão repetidas no topo de cada página na impressão

***
### Parâmetros
| Parâmetro | Tipo | Descrição | Obrigatório | Obs |
|-----------|------|-----------|-------------|-----|
| nLinha | numérico | Linha inicial | X | |
| nLinha2 | numérico | Linha final | | Default = nLinha |
| cRefPar | caractere | Referência pronta em vez de linha/coluna | | |
| cPlanilha | caractere | Nome da planilha | | Default = planilha atual |

### Retorno
Nulo

### Exemplo
```advpl
Local nCont
Local oExcel := custom.excel.Xlsx():New(cNomeFile="TstYExcel",cTipo="A")
oExcel:ADDPlan("Tabela")
oExcel:SetPrintTitles(nLinha=1,nLinha2=1) //A linha 1 (cabeçalho) repete em todas as páginas impressas
oExcel:Pos(1,1):SetValue("Item")
For nCont:=2 to 200
	oExcel:Pos(nCont,1):SetValue(nCont)
Next
oExcel:Save(GetTempPath())
oExcel:OpenApp()
oExcel:Close()
```

### Obs
Veja também [SetPrintArea](https://github.com/saulogm/advpl-excel/wiki/method-SetPrintArea), [SetHeader](https://github.com/saulogm/advpl-excel/wiki/method-SetHeader) e [SetPagOrientation](https://github.com/saulogm/advpl-excel/wiki/method-SetPagOrientation).
