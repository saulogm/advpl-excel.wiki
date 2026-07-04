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
Local oExcel 	:= custom.excel.Xlsx():New()
Local nBorda1	:= oExcel:Borda(cTipo="ALL",cCor="FFFF0000",cModelo="thick")
Local nBorda2	:= oExcel:Borda(cTipo="LR",cCor="FF000000",cModelo="thick")
Local nBorda3	:= oExcel:Borda(cTipo="ALL",cCor="FF000000",cModelo="mediumDashDot")
Local nBorda4	:= oExcel:Borda(cTipo="ALL",cCor="FF000000",cModelo="slantDashDot")
Local nBorda5	:= oExcel:Borda(cTipo="ALL",cCor="FF000000",cModelo="double")
Local nBorda6	:= oExcel:Borda(cTipo="ALL",cCor="FF000000",cModelo="dashed")
Local oSty1	:= oExcel:NewStyle():Setborder(nBorda1)
Local oSty2	:= oExcel:NewStyle():Setborder(nBorda2)
Local oSty3	:= oExcel:NewStyle():Setborder(nBorda3)
Local oSty4	:= oExcel:NewStyle():Setborder(nBorda4)
Local oSty5	:= oExcel:NewStyle():Setborder(nBorda5)
Local oSty6	:= oExcel:NewStyle():Setborder(nBorda6)
oExcel:ADDPlan()
oExcel:AddTamCol(nMin=1,nMax=1,nWidth=30.00)
oExcel:AddTamCol(nMin=3,nMax=3,nWidth=30.00)
oExcel:Pos(1,1):SetValue("Borda grossa vermelha"):SetStyle(oSty1)
oExcel:Pos(1,3):SetValue("Borda esquerda e direita"):SetStyle(oSty2)
oExcel:Pos(3,1):SetValue("borda média traço-ponto"):SetStyle(oSty3)
oExcel:Pos(3,3):SetValue("borda traço-ponto inclinado"):SetStyle(oSty4)
oExcel:Pos(5,1):SetValue("borda de linha dupla"):SetStyle(oSty5)
oExcel:Pos(5,3):SetValue("borda tracejado"):SetStyle(oSty6)
oExcel:Save()    //Salvar
oExcel:OpenApp() //Abrir Excel
oExcel:Close()   //Fechar e limpar objeto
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