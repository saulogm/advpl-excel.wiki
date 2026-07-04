# FlushBulk
:FlushBulk()<br>
Grava na planilha todos os dados acumulados no preenchimento em massa (bulk). Deve ser chamado ao final do preenchimento, antes do [Save](https://github.com/saulogm/advpl-excel/wiki/method-Save).

***
### Parâmetros
Não possui parâmetros

### Retorno
Nulo

### Exemplo
```advpl
oExcel:DefBulkLine(aCampos)
For nLinha:=1 to 1000
	oExcel:SetValueBulk("Linha "+cValToChar(nLinha))
	oExcel:SetValueBulk(nLinha)
	oExcel:SetBulkLine()
Next
oExcel:FlushBulk() //Grava todos os dados na planilha
oExcel:Save(GetTempPath())
oExcel:OpenApp()
oExcel:Close()
```

### Obs
Veja o [Exemplo Preenchimento em massa (bulk)](https://github.com/saulogm/advpl-excel/wiki/Exemplo-bulk) com o fluxo completo.
