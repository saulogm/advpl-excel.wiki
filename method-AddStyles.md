# AddStyles
:AddStyles(numFmtId,fontId,fillId,borderId,xfId,aValores,aOutrosAtributos)<br>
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
<td>borderId</td>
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
Local oExcel 		:= YExcel():new()
Local nPosCor		:= oExcel:CorPreenc("FF0000FF")	//Cor de Fundo Azul
Local nPosFont		:= oExcel:AddFont(12,"FFFFFFFF","Calibri","2")	//Fonte Tamanho 12, cor Branco, Estilo Calibri 
Local oAlinhamento	:= oExcel:Alinhamento("center","center")		//Alinhamento centro vertial e horizontal
Local nPosBorda		:= oExcel:Borda("ALL","FFFF0000","thick")		//Borda
Local nFmtNum2		:= oExcel:AddFmtNum(2/*nDecimal*/,.T./*lMilhar*/,/*cPrefixo*/,/*cSufixo*/,"("/*cNegINI*/,")"/*cNegFim*/,/*cValorZero*/,/*cCor*/,"Red"/*cCorNeg*/,/*nNumFmtId*/)
Local nPosStyle		:= oExcel:AddStyles(/*numFmtId*/,nPosFont/*fontId*/,nPosCor/*fillId*/,nPosBorda/*borderId*/,/*xfId*/,{oAlinhamento})
Local nPosNum		:= oExcel:AddStyles(nFmtNum2/*numFmtId*/,/*fontId*/,/*fillId*/,/*borderId*/,/*xfId*/,)
Local nPosMoeda		:= oExcel:AddStyles(44/*numFmtId*/,/*fontId*/,/*fillId*/,/*borderId*/,/*xfId*/)	//Formato de Moeda
oExcel:ADDPlan()
oExcel:Cell(1,1,"TESTE EXCEL",,nPosStyle)	//Texto formatado
oExcel:Cell(2,1,10,,nPosNum)				//Numero
oExcel:Cell(3,1,-10.2,,nPosNum)				//Numero negativo
oExcel:Cell(4,1,123456789.5,,nPosMoeda)		//Moeda
oExcel:Gravar(GetTempPath(),.T.,.T.)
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