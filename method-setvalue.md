# SetValue
:SetValue(xValor,cFormula)<br>
Alteração de valores da célula posicionada

***
### Parâmetros 
<table>
<tr>
<td>Parâmetro</td>
<td>Tipo</td>
<td>Descrição</td>
<td>Obrigatório</td>
<td>Obs</td>
</tr>
<tr>
<td>xValor</td>
<td>indefinido</td>
<td>Valor para gravar na célula</td>
<td>X</td>
<td>Caractere/Numérico/Lógico/<br>Data/Object(CUSTOM.EXCEL.DATETIME - veja <a href="https://github.com/saulogm/advpl-excel/wiki/method-SetDateTime">GetDateTime</a>)&nbsp;</td>
</tr>
<tr>
<td>cFormula</td>
<td>Caractere/Objeto</td>
<td>Fórmula do Excel em inglês, com "," como separador e sem o "=" inicial.<br>Ou o objeto do método <a href="https://github.com/saulogm/advpl-excel/wiki/method-Formula">Formula</a>, para escrever em português e/ou L1C1 (convertido para a célula posicionada)</td>
<td></td>
<td>Sem xValor, o valor da fórmula é calculado pela classe ao salvar</td>
</tr>
</table>

### Exemplo
```advpl
Local oExcel 		:= custom.excel.Xlsx():New()
Local nPosCor		:= oExcel:CorPreenc("FF0000FF")	//Cor de Fundo Azul
Local nPosFont		:= oExcel:AddFont(nTamanho=12,xCorRGB="FFFFFFFF",cNome="Calibri",cfamily="2")
Local oAlinhamento	:= oExcel:Alinhamento(cHorizontal="center",cVertical="center")
Local nPosBorda		:= oExcel:Borda(cTipo="ALL",cCor="FFFF0000",cModelo="thick")
Local oPosStyle		:= oExcel:NewStyle():Setfont(nPosFont):Setfill(nPosCor):Setborder(nPosBorda):SetaValores({oAlinhamento})
Local oPosMoeda		:= oExcel:NewStyle():SetnumFmt(44)
Local oDateTime
oExcel:ADDPlan()
oExcel:AddTamCol(nMin=1,nMax=3,nWidth=20)	//Tamanho 20 para colunas A,B e C
oExcel:Pos(1,1):SetValue("TESTE EXCEL"):SetStyle(oPosStyle)	//Caractere
oExcel:Pos(1,2):SetValue(Date())				//Data
oExcel:Pos(1,3):SetValue(.T.)					//Lógico
oExcel:Pos(2,1):SetValue(10):SetStyle(oPosMoeda)		//Número
oExcel:Pos(3,1):SetValue(20):SetStyle(oPosMoeda)
oExcel:Pos(4,1):SetValue(xValor=30,cFormula="SUM(A2:A3)"):SetStyle(oPosMoeda)	//Fórmula
oExcel:Pos(4,2):SetValue(,oExcel:Formula('SOMA(L2C1:L3C1)'))		//Fórmula em português e L1C1 (SUM($A$2:$A$3))
oExcel:SetStyle(xStyle=oPosMoeda,nLinha=2,nColuna=1,nLinha2=4,nColuna2=1)	//Altera estilos da linha 2 coluna 1 até linha 4 coluna 1

oExcel:Pos(5,1):SetDateTime(dDate=date(),cTime=time())				//DataTime
oExcel:Save()    //Salvar
oExcel:OpenApp() //Abrir Excel
oExcel:Close()   //Fechar e limpar objeto
```

### Imagem
![image](https://user-images.githubusercontent.com/5121888/111917467-eea0b300-8a5e-11eb-95d5-cf14a14f65d3.png)

### Obs
* Para escrever a fórmula em português ou com referência L1C1, veja o método [Formula](https://github.com/saulogm/advpl-excel/wiki/method-Formula).
* https://www.guiadoexcel.com.br/traducao-das-formulas-excel-ingles-portugues/