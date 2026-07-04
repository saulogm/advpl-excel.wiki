# SetBulkLine
:SetBulkLine()<br>
Finaliza a linha atual do preenchimento em massa (bulk) e prepara a próxima. Deve ser chamado após informar os valores das colunas com [SetValueBulk](https://github.com/saulogm/advpl-excel/wiki/method-SetValueBulk).

***
### Parâmetros
Não possui parâmetros

### Retorno
Nulo

### Exemplo
```advpl
For nLinha:=1 to 1000
	oExcel:SetValueBulk("Linha "+cValToChar(nLinha))
	oExcel:SetValueBulk(nLinha)
	oExcel:SetBulkLine() //Fecha a linha e prepara a próxima
Next
oExcel:FlushBulk()
```

### Obs
Veja o [Exemplo Preenchimento em massa (bulk)](https://github.com/saulogm/advpl-excel/wiki/Exemplo-bulk) com o fluxo completo.
