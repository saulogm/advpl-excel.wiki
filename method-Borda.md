# Borda
:Borda(cTipo,cCor,cModelo)<br>
Cria borda para ser usado no estilo das células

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
<td>cTipo</td>
<td>caractere</td>
<td>Tipo de borda</td>
<td>X&nbsp;</td>
<td>Ver Observações</td>
</tr>
<tr>
<td>cCor</td>
<td>caractere</td>
<td>Cor da Borda</td>
<td>&nbsp;</td>
<td>Padrão FF000000</td>
</tr>
<tr>
<td>cModelo</td>
<td>caractere</td>
<td>Modelo da borda</td>
<td>&nbsp;</td>
<td>Ver Observações. Padrão thin</td>
</tr>
</table>

### Retorno
self - id da Borda

### Exemplos
```advpl
Local oExcel 	:= YExcel():new()
Local nBorda1	:= oExcel:Borda("ALL","FFFF0000","thick")
Local nBorda2	:= oExcel:Borda("LR","FF000000","thick")
Local nBorda3	:= oExcel:Borda("ALL","FF000000","mediumDashDot")
Local nBorda4	:= oExcel:Borda("ALL","FF000000","slantDashDot")
Local nBorda5	:= oExcel:Borda("ALL","FF000000","double")
Local nBorda6	:= oExcel:Borda("ALL","FF000000","dashed")
Local nSty1		:= oExcel:AddStyles(/*numFmtId*/,/*fontId*/,/*fillId*/,nBorda1/*borderId*/,/*xfId*/,)
Local nSty2		:= oExcel:AddStyles(/*numFmtId*/,/*fontId*/,/*fillId*/,nBorda2/*borderId*/,/*xfId*/,)
Local nSty3		:= oExcel:AddStyles(/*numFmtId*/,/*fontId*/,/*fillId*/,nBorda3/*borderId*/,/*xfId*/,)
Local nSty4		:= oExcel:AddStyles(/*numFmtId*/,/*fontId*/,/*fillId*/,nBorda4/*borderId*/,/*xfId*/,)
Local nSty5		:= oExcel:AddStyles(/*numFmtId*/,/*fontId*/,/*fillId*/,nBorda5/*borderId*/,/*xfId*/,)
Local nSty6		:= oExcel:AddStyles(/*numFmtId*/,/*fontId*/,/*fillId*/,nBorda6/*borderId*/,/*xfId*/,)
oExcel:ADDPlan()
oExcel:AddTamCol(1,1,30.00)
oExcel:AddTamCol(3,3,30.00)
oExcel:Cell(1,1,"Borda grossa vermelha",,nSty1)
oExcel:Cell(1,3,"Borda esquerda e direita",,nSty2)
oExcel:Cell(3,1,"borda média traço-ponto",,nSty3)
oExcel:Cell(3,3,"borda traço-ponto inclinado",,nSty4)
oExcel:Cell(5,1,"borda de linha dupla",,nSty5)
oExcel:Cell(5,3,"borda tracejado",,nSty6)
oExcel:Gravar(GetTempPath(),.T.,.T.)
```
![image](https://user-images.githubusercontent.com/5121888/83564227-bab9c880-a4f2-11ea-9c12-ccdd6da40e88.png)

### Obs
* Tipo de bordas
<table>
<tr>
<td>Valor</td>
<td>Tipo</td>
</tr>
<tr>
<td>T</td>
<td>Borda no topo</td>
</tr>
<tr>
<td>B</td>
<td>Borda em baixo</td>
</tr>
<tr>
<td>L</td>
<td>Borda na Esquerda</td>
</tr>
<tr>
<td>R</td>
<td>Borda na Direita</td>
</tr>
<tr>
<td>ALL</td>
<td>Todas Bordas</td>
</tr>
</table>
Pode ser mesclado, por exemplo borda esquerda e direta "LR".

* Estilo de linha da borda
<table>
<tr>
<td>Valor</td>
<td>estilo</td>
</tr>
<tr>
<td>dashDot</td>
<td>borda traço-ponto</td>
</tr>
<tr>
<td>dashDotDot</td>
<td>borda traço-ponto-ponto</td>
</tr>
<tr>
<td>dashed</td>
<td>borda tracejado</td>
</tr>
<tr>
<td>dotted</td>
<td>borda pontilhado</td>
</tr>
<tr>
<td>double</td>
<td>borda de linha dupla</td>
</tr>
<tr>
<td>hair</td>
<td>borda linha fina</td>
</tr>
<tr>
<td>medium</td>
<td>borda média</td>
</tr>
<tr>
<td>mediumDashDot</td>
<td>borda média traço-ponto</td>
</tr>
<tr>
<td>mediumDashDotDot</td>
<td>borda média traço-ponto-ponto</td>
</tr>
<tr>
<td>mediumDashed</td>
<td>borda média tracejado</td>
</tr>
<tr>
<td>none</td>
<td>nenhuma borda visível</td>
</tr>
<tr>
<td>slantDashDot</td>
<td>borda traço-ponto inclinado</td>
</tr>
<tr>
<td>thick</td>
<td>borda grossa</td>
</tr>
<tr>
<td>thin</td>
<td>borda fina</td>
</tr>
</table>