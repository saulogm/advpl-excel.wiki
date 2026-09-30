# AddStyles
:AddStyles(numFmtId,fontId,fillId,nborderId,xfId,aValores,aOutrosAtributos)<br>
Cria estilo para ser usado na célula.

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
<td>numFmtId</td>
<td>numérico</td>
<td>número com formato da célula</td>
<td>&nbsp;</td>
<td>ver em observações</td>
</tr>
<tr>
<td>fontId</td>
<td>numérico</td>
<td>Id da fonte criado pelo metodo :AddFont()</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>fillId</td>
<td>numérico</td>
<td>Id do preenchimento criado pelo metodo :CorPreenc()</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>nborderId</td>
<td>numérico</td>
<td>Id da borda criado pelo metodo :Borda()</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>xfId</td>
<td>numérico</td>
<td>Id dos estilos padrões. não usado(uso futuro)</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>aValores</td>
<td>array</td>
<td>outros valores</td>
<td>&nbsp;</td>
<td>pode ser incluindo alinhamento criado pelo metodo :Alinhamento()</td>
</tr>
<tr>
<td>aOutrosAtributos</td>
<td>array</td>
<td>Outros atributos do estilo</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
</table>

### Exemplo
```advpl
Local oExcel 		:= custom.excel.Xlsx():New()
Local nPosCor		:= oExcel:CorPreenc("FF0000FF")	//Cor de Fundo Azul
Local nPosFont		:= oExcel:AddFont(nTamanho=12,xCorRGB="FFFFFFFF",cNome="Calibri",cfamily="2")	//Fonte Tamanho 12, cor Branco, Estilo Calibri 
Local oAlinhamento	:= oExcel:Alinhamento(cHorizontal="center",cVertical="center")		//Alinhamento centro vertial e horizontal
Local nPosBorda		:= oExcel:Borda(cTipo="ALL",cCor="FFFF0000",cModelo="thick")		//Borda
Local nFmtNum2		:= oExcel:AddFmtNum(nDecimal=2,lMilhar=.T.,cNegINI="(",cNegFim=")",cCorNeg="Red")
Local nPosStyle		:= oExcel:AddStyles(fontId=nPosFont,fillId=nPosCor,nborderId=nPosBorda,aValores={oAlinhamento})
Local nPosNum		:= oExcel:AddStyles(nFmtNum2)
Local nPosMoeda		:= oExcel:AddStyles(44)	//Formato de Moeda
oExcel:ADDPlan()
oExcel:Cell(nLinha=1,nColuna=1,xValor="TESTE EXCEL",xStyle=nPosStyle)	//Texto formatado
oExcel:Cell(nLinha=2,nColuna=1,xValor=10,xStyle=nPosNum)				//Numero
oExcel:Cell(nLinha=3,nColuna=1,xValor=-10.2,xStyle=nPosNum)				//Numero negativo
oExcel:Cell(nLinha=4,nColuna=1,xValor=123456789.5,xStyle=nPosMoeda)		//Moeda
oExcel:Gravar(cLocal=GetTempPath(),lAbrir=.T.,lDelSrv=.T.)
```

### Imagem
![image](https://user-images.githubusercontent.com/5121888/83459356-939fc000-a43a-11ea-9625-530d1f3ef136.png)

### Obs
Formatos padrão:
```
0 General
1 0
2 0.00
3 #,##0
4 #,##0.00
9 0%
10 0.00%
11 0.00E+00
12 # ?/?
13 # ??/??
14 mm-dd-yy
15 d-mmm-yy
16 d-mmm
17 mmm-yy
18 h:mm AM/PM
19 h:mm:ss AM/PM
20 h:mm
21 h:mm:ss
22 m/d/yy h:mm
37 #,##0 ;(#,##0)
38 #,##0 ;[Red](#,##0)
39 #,##0.00;(#,##0.00)
40 #,##0.00;[Red](#,##0.00)
45 mm:ss
46 [h]:mm:ss
47 mmss.0
48 ##0.0E+0
49 @

166 $#,##0.00
44 - Contabil R$  #.##0,00
```
Para criar formato personalizado usar método :AddFmtNum()