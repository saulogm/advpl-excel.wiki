# Ler xlsx
Exemplo de leitura de um arquivo do excel

```advpl
Local aTamLin
Local nContP,nContL,nContC
Local xValor
Local oExcel	:= YExcel():new(,"C:\temp\TstYExcel.xlsx")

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