# AddTamCol
:AddTamCol(nMin,nMax,nWidth,lbestFit,lcustomWidth)<br>
Define a largura de uma coluna ou de um intervalo de colunas da planilha atual

***
### Parâmetros
| Parâmetro | Tipo | Descrição | Obrigatório | Obs |
|-----------|------|-----------|-------------|-----|
| nMin | numérico | Coluna inicial | X | |
| nMax | numérico | Coluna final | | Default = nMin |
| nWidth | numérico | Largura da coluna | | Default 12 |
| lbestFit | lógico | Melhor ajuste (ajuste automático ao conteúdo numérico) | | Default .T. |
| lcustomWidth | lógico | Largura customizada | | Default .T. |

### Retorno
Nulo

### Exemplo
```advpl
Local oExcel := custom.excel.Xlsx():New(cNomeFile="TstYExcel",cTipo="A")
oExcel:ADDPlan()
oExcel:AddTamCol(nMin=1,nMax=1,nWidth=15.00)  //Coluna A com 15
oExcel:AddTamCol(nMin=2,nMax=2,nWidth=20.00)  //Coluna B com 20
oExcel:AddTamCol(nMin=3,nMax=5,nWidth=15.00)  //Colunas C a E com 15
oExcel:Pos(1,1):SetValue("Olá Mundo")
oExcel:Save(GetTempPath())
oExcel:OpenApp()
oExcel:Close()
```

### Obs
Deve ser chamado após o [ADDPlan](https://github.com/saulogm/advpl-excel/wiki/method-ADDPlan) da planilha desejada.<br>
Veja também [ColHidden](https://github.com/saulogm/advpl-excel/wiki/method-ColHidden) para ocultar colunas e [SetRowH](https://github.com/saulogm/advpl-excel/wiki/method-SetRowH) para altura de linhas.
