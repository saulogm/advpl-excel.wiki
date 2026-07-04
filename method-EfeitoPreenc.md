# EfeitoPreenc
:EfeitoPreenc(nAngulo,aCores,cType,nLeft,nRight,nTop,nBottom)<br>
Cria um efeito de preenchimento para uso no estilo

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
<td>nAngulo</td>
<td>numérico</td>
<td>Angulo para efeito de preenchimento</td>
<td>&nbsp;</td>
<td>Padrão de 90°</td>
</tr>
<tr>
<td>aCores</td>
<td>array</td>
<td>Cores de preenchimento</td>
<td>&nbsp;</td>
<td>Array com com RGB e onde inicia a cor de 0 até 1. Preenchimento: {{CorRGB,nPerc},{"FF0000",0.5}}</td>
</tr>
<tr>
<td>cType</td>
<td>caractere</td>
<td>Tipo de efeito (linear ou path)</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>nLeft</td>
<td>numérico</td>
<td>para efeito path posição esquerda de 0 até 1</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>nRight</td>
<td>numérico</td>
<td>para efeito path posição direita de 0 até 1</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>nTop</td>
<td>numérico</td>
<td>para efeito path posição topo de 0 até 1</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>nBottom</td>
<td>numérico</td>
<td>para efeito path posição inferior de 0 até 1</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
</table>

### Retorno
self - Id da cor de preenchimento

### Exemplos
```advpl
Local oExcel 	:= custom.excel.Xlsx():New()
Local nIdL	:= oExcel:EfeitoPreenc(nAngulo=90,aCores={{"FFFFFF",0},{"0072C4",1}}) //Efeito linear
Local nIdC	:= oExcel:EfeitoPreenc(aCores={{"FFFFFF",0},{"0072C4",1}},ctype="path",nleft=0.2,nright=0.8,ntop=0.2,nbottom=0.8) //Efeito do centro
Local oStyL	:= oExcel:NewStyle():Setfill(nIdL)
Local oStyC	:= oExcel:NewStyle():Setfill(nIdC)
oExcel:ADDPlan()
oExcel:AddTamCol(nMin=1,nMax=1,nWidth=15)
oExcel:SetRowH(30)	//Tamanho 15 para colunas
oExcel:Pos(1,1):SetValue("Efeito linear"):SetStyle(oStyL)
oExcel:Pos(2,1):SetValue("Efeito do centro"):SetStyle(oStyC)
oExcel:Save()    //Salvar
oExcel:OpenApp() //Abrir Excel
oExcel:Close()   //Fechar e limpar objeto
```
![image](https://user-images.githubusercontent.com/5121888/83551055-2e050f80-a4de-11ea-8124-f7e64dbf5d62.png)

### Obs
* Pode ser informado com RGB ou Alfa+RGB, onde FF mais opaco e 00 mais transparente.