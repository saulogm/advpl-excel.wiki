# AddPane
:AddPane(nySplit,nxSplit)<br>
Congela painéis da planilha atual (linhas e/ou colunas fixas na rolagem)

***
### Parâmetros
| Parâmetro | Tipo | Descrição | Obrigatório | Obs |
|-----------|------|-----------|-------------|-----|
| nySplit | numérico | Quantidade de linhas congeladas | | Default 0 |
| nxSplit | numérico | Quantidade de colunas congeladas | | Default 0 |

### Retorno
Numérico - posição do painel criado

### Exemplo
```advpl
Local nCont
Local oExcel := custom.excel.Xlsx():New(cNomeFile="TstYExcel",cTipo="A")
oExcel:ADDPlan()
oExcel:Pos(1,1):SetValue("Linha")
oExcel:Pos(1,2):SetValue("Descrição")
For nCont:=2 to 100
	oExcel:Pos(nCont,1):SetValue(nCont)
	oExcel:Pos(nCont,2):SetValue("Item "+cValToChar(nCont))
Next
oExcel:AddPane(nySplit=1,nxSplit=1) //Congela a primeira linha e a primeira coluna
oExcel:Save(GetTempPath())
oExcel:OpenApp()
oExcel:Close()
```

### Obs
`AddPane(1,0)` congela apenas a primeira linha; `AddPane(0,1)` congela apenas a primeira coluna.
