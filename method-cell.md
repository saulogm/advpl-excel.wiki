# Cell
:Cell(nLinha,nColuna,xValor,cFormula,nStyle)
Preenche uma informação na célula

***
### Parâmetros 
* nLinha - Linha da planilha
* nColuna - Coluna da planilha
* xValor - Conteúdo da planilha (texto,número,data,lógico)
* cFormula - formula do excel no padrão inglês. (O conteúdo ainda deve ser preenchido, com resultado da formula)
* nStyle - Id do estilo criado pela método :AddStyles 
***
### Retorno


### Exemplo
```advpl
	Local oExcel 		:= YExcel():new()
	Local nPosCor		:= oExcel:CorPreenc("FF0000FF")	//Cor de Fundo Azul
	Local nPosFont		:= oExcel:AddFont(12,"FFFFFFFF","Calibri","2")
	Local oAlinhamento	:= oExcel:Alinhamento("center","center")
	Local nPosBorda		:= oExcel:Borda("ALL","FFFF0000","thick")
	Local nPosStyle		:= oExcel:AddStyles(/*numFmtId*/,nPosFont/*fontId*/,nPosCor/*fillId*/,nPosBorda/*borderId*/,/*xfId*/,{oAlinhamento})
	oExcel:ADDPlan()
	oExcel:Cell(1,1,"TESTE EXCEL",,nPosStyle)
	oExcel:Cell(1,2,Date())
	oExcel:Cell(1,3,.T.)
	oExcel:Cell(2,1,1)
	oExcel:Cell(3,1,2)
	oExcel:Cell(4,1,3,"SUM(A2:A3)")
	oExcel:Gravar(GetTempPath(),.T.,.T.)
```

### Imagem
![image](https://user-images.githubusercontent.com/5121888/83445190-eb323180-a422-11ea-8cd7-97a590b5d6f5.png)

### Obs
https://www.guiadoexcel.com.br/traducao-das-formulas-excel-ingles-portugues/