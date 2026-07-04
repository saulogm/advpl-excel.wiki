# NewStyle
:NewStyle(oStyleClone)<br>
Cria objeto de estilo para aplicar em formatação de célula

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
<td>oStyleClone</td>
<td>Object custom.excel.Style</td>
<td>Se esse parâmetro for passado cria um novo estilo baseado no estilo informado</td>
<td>&nbsp;</td>
<td>Toda formatação não definida no novo estilo será buscada se tem no estilo pai</td>
</tr>
</table>

### Métodos disponível
<table>
<tr>
<td>Nome do método</td>
<td>Descrição</td>
<td>Classe para criação</td>
</tr>
<tr>
<td>SetnumFmt(numFmtId)</td>
<td>Informa o formato da célula no estilo</td>
<td>oExcel:AddFmtNum() e oExcel:AddFmt()</td>
</tr>
<tr>
<td>Setfont(fontId)</td>
<td>Informa a fonte do estilo</td>
<td><a href="https://github.com/saulogm/advpl-excel/wiki/method-AddFont">oExcel:AddFont()</a></td>
</tr>
<td>Setfill(fillId)</td>
<td>Informa o fundo do estilo</td>
<td><a href="https://github.com/saulogm/advpl-excel/wiki/method-CorPreenc">oExcel:CorPreenc()</a> <a href="https://github.com/saulogm/advpl-excel/wiki/method-EfeitoPreenc">oExcel:EfeitoPreenc()</a></td>
<tr>
<td>Setborder(borderId)</td>
<td>Informa as bordas do estilo</td>
<td><a href="https://github.com/saulogm/advpl-excel/wiki/method-Borda">oExcel:Borda()</a></td>
</tr>
<tr>
<td>SetaValores(aValores)</td>
<td>Informa outros valores</td>
<td><a href="https://github.com/saulogm/advpl-excel/wiki/method-Alinhamento">oExcel:Alinhamento()</a> e/ou <a href="https://github.com/saulogm/advpl-excel/wiki/method‐cellprotection">oExcel:Cellprotection()</a></td>
</tr>
<tr>
<td>GetnumFmt()</td>
<td>Retorna id do formato da célula</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>Getfont()</td>
<td>Retorna id da fonte</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>Getfill()</td>
<td>Retorna id do fundo</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>Getborder()</td>
<td>Retorna id da borda</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>GetaValores()</td>
<td>Retorna array com valores de alinhamento</td>
<td>&nbsp;</td>
</tr>
</table>

### Exemplo
```advpl
Local oExcel 		:= custom.excel.Xlsx():New()
Local nPosCor		:= oExcel:CorPreenc("FF0000FF")                //Cor de Fundo Azul
Local nPosCorL		:= oExcel:CorPreenc("FFDCE6F1")                //Cor de Fundo Azul linhas
Local nPosFont		:= oExcel:AddFont(nTamanho=12,xCorRGB="FFFFFFFF",cNome="Calibri",cfamily="2") //Fonte Branca
Local nPosFont2		:= oExcel:AddFont(nTamanho=12,xCorRGB="FF000000",cNome="Calibri",cfamily="2") //Fonte Preto
Local oAlinhamento	:= oExcel:Alinhamento(cHorizontal="center",cVertical="center")       //Alinhamento center
Local nPosBordTB	:= oExcel:Borda(cTipo="TB",cCor="FFFF0000",cModelo="thick")       //Borda top/bottom
Local nPosBordL		:= oExcel:Borda(cTipo="LTB",cCor="FFFF0000",cModelo="thick")      //Borda top/bottom/left
Local nPosBordR		:= oExcel:Borda(cTipo="RTB",cCor="FFFF0000",cModelo="thick")      //Borda top/bottom/right
Local oPosCab,oPosCabL,oPosCabR
Local oPosStyle,oPosMoeda,oPosNum

//Primeiro estilo com Fundo Azul, Fonte Branca, Alinhamento center e Bordas top/bottom
oPosCab  := oExcel:NewStyle():Setfont(nPosFont):Setfill(nPosCor):Setborder(nPosBordTB):SetaValores({oAlinhamento})
//Segundo estilo herda tudo do primeiro e altera a Bordas top/bottom/left
oPosCabL := oExcel:NewStyle(oPosCab):Setborder(nPosBordL)
//Teceiro estilo herda tudo do primeiro e altera a Bordas top/bottom/right
oPosCabR := oExcel:NewStyle(oPosCab):Setborder(nPosBordR)

//Estilo para linhas
oPosStyle := oExcel:NewStyle():Setfont(nPosFont2):Setfill(nPosCorL)
oPosMoeda := oExcel:NewStyle(oPosStyle):SetnumFmt(44)  //Estilo para linha moeda
oPosNum   := oExcel:NewStyle(oPosStyle):SetnumFmt(oExcel:AddFmtNum(nDecimal=2,lMilhar=.T.))  //Estilo para numero com duas casas decimais e separação de milhar

oExcel:ADDPlan()
oExcel:AddTamCol(nMin=1,nMax=5,nWidth=15)	//Tamanho 15 para colunas
oExcel:Pos(1,1):SetValue("Linha"):SetStyle(oPosCabL)
oExcel:Pos(1,2):SetValue("Filial"):SetStyle(oPosCab)
oExcel:Pos(1,3):SetValue("Venda"):SetStyle(oPosCab)
oExcel:Pos(1,4):SetValue("Quantidade"):SetStyle(oPosCab)
oExcel:Pos(1,5):SetValue("Data Venda"):SetStyle(oPosCabR)

oExcel:Pos(2,1):SetValue(1)
oExcel:Pos(2,2):SetValue("Filial 1")
oExcel:Pos(2,3):SetValue(1000)
oExcel:Pos(2,4):SetValue(50)
oExcel:Pos(2,5):SetValue(date())

oExcel:Pos(3,1):SetValue(2)
oExcel:Pos(3,2):SetValue("Filial 2")
oExcel:Pos(3,3):SetValue(3000)
oExcel:Pos(3,4):SetValue(30)
oExcel:Pos(3,5):SetValue(date())

oExcel:SetStyle(xStyle=oPosStyle,nLinha=2,nColuna=1,nLinha2=3,nColuna2=5)	//Altera estilos da linha 2 coluna 1 até linha 3 coluna 5
oExcel:SetStyle(xStyle=oPosMoeda,nLinha=2,nColuna=4,nLinha2=3,nColuna2=4)	//Altera estilos da coluna 4 nas linhas 2 e 3
oExcel:SetStyle(xStyle=oPosNum,nLinha=2,nColuna=3,nLinha2=3,nColuna2=3)	//Altera estilos da coluna 3 nas linhas 2 e 3

oExcel:Save()    //Salvar
oExcel:OpenApp() //Abrir Excel
oExcel:Close()   //Fechar e limpar objeto
```

### Imagem
![image](https://user-images.githubusercontent.com/5121888/111919663-e306b980-8a69-11eb-8f93-39254ab1eec1.png)

