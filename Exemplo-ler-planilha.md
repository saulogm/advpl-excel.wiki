# Ler xlsx
Exemplo de leitura de um arquivo do excel

```advpl
Local aTamLin
Local nContP,nContL,nContC
Local xValor
Local oExcel	:= custom.excel.Xlsx():New(cFileOpen="C:\temp\TstYExcel.xlsx")

For nContP:=1 to oExcel:LenPlanAt()	//Ler as Planilhas
	oExcel:SetPlanAt(nContP)	//Informa qual a planilha atual
	ConOut("Planilha:"+oExcel:GetPlanAt("2"))	//Nome da Planilha
	aTamLin	:= oExcel:LinTam() 			//Linha inicio e fim da linha
	For nContL:=aTamLin[1] to aTamLin[2]
		aTamCol	:= oExcel:ColTam(nContL)	 //Coluna inicio e fim
		If aTamCol[1]>0	//Se a linha tem algum valor
			For nContC:=aTamCol[1] to aTamCol[2]
				xValor	:= oExcel:GetValue(nContL,nContC)	//Conteúdo 
				If ValType(xValor)=="O"
					ConOut(oExcel:Ref(nContL,nContC)+"["+cValToChar(xValor:GetDate())+"]["+cValToChar(xValor:GetTime())+"]")
					//VarInfo(oExcel:Ref(nContL,nContC),xValor,,.F.)
				Else
					ConOut(oExcel:Ref(nContL,nContC)+"["+cValToChar(xValor)+"]")
				EndIf
			Next
		EndIf
	Next
Next
oExcel:Close()
```

### Métodos utilizados
[LenPlanAt](https://github.com/saulogm/advpl-excel/wiki/method-LenPlanAt) - [SetPlanAt](https://github.com/saulogm/advpl-excel/wiki/method-SetPlanAt) - [GetPlanAt](https://github.com/saulogm/advpl-excel/wiki/method-GetPlanAt) - [LinTam](https://github.com/saulogm/advpl-excel/wiki/method-LinTam) - [ColTam](https://github.com/saulogm/advpl-excel/wiki/method-ColTam) - [GetValue](https://github.com/saulogm/advpl-excel/wiki/method-getvalue) - [Ref](https://github.com/saulogm/advpl-excel/wiki/method-Ref)
