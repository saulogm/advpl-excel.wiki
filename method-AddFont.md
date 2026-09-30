# AddFont
:AddFont(nTamanho,xCorRGB,cNome,cfamily,cScheme,lNegrito,lItalico,lSublinhado,lTachado)<br>
Cria fonte para uso no estilo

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
<td>nTamanho</td>
<td>numérico</td>
<td>Tamanho da fonte</td>
<td>&nbsp;</td>
<td>Padrão 11</td>
</tr>
<tr>
<td>xCorRGB</td>
<td>caractere/numérico</td>
<td>Cor da fonte em RGB/ARGB ou índice numérico da cor</td>
<td>&nbsp;</td>
<td>Ver Observação 1. Padrão FF000000</td>
</tr>
<tr>
<td>cNome</td>
<td>caractere</td>
<td>Nome da fonte</td>
<td>&nbsp;</td>
<td>Padrão Calibri</td>
</tr>
<tr>
<td>cfamily</td>
<td>caractere</td>
<td>Familia da fonte</td>
<td>&nbsp;</td>
<td>Ver Observação 2.</td>
</tr>
<tr>
<td>cScheme</td>
<td>caractere</td>
<td>Schema</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>lNegrito</td>
<td>lógico</td>
<td>Fonte em Negrito</td>
<td>&nbsp;</td>
<td>Padrão .F.</td>
</tr>
<tr>
<td>lItalico</td>
<td>lógico</td>
<td>Fonte em Itálico</td>
<td>&nbsp;</td>
<td>Padrão .F.</td>
</tr>
<tr>
<td>lSublinhado</td>
<td>lógico</td>
<td>Fonte em Sublinhado</td>
<td>&nbsp;</td>
<td>Padrão .F.</td>
</tr>
<tr>
<td>lTachado</td>
<td>lógico</td>
<td>Fonte em Tachado</td>
<td>&nbsp;</td>
<td>Padrão .F.</td>
</tr>
</table>

### Retorno
self - Id da fonte

### Exemplos
```advpl
Local oExcel 	:= custom.excel.Xlsx():New()
Local nPosFont	:= oExcel:AddFont(nTamanho=20,xCorRGB="00B050",cNome="Arial",cfamily="2",lNegrito=.T.,lItalico=.T.,lSublinhado=.T.,lTachado=.T.)
Local oStyle	:= oExcel:NewStyle():Setfont(nPosFont)
oExcel:ADDPlan()
oExcel:AddTamCol(nMin=1,nMax=1,nWidth=30)
oExcel:Pos(1,1):SetValue("Arial 20,Verde,Negrito,Italico,Sublinhado,Tachado"):SetStyle(oStyle)
oExcel:Save()    //Salvar
oExcel:OpenApp() //Abrir Excel
oExcel:Close()   //Fechar e limpar objeto
```
![image](https://user-images.githubusercontent.com/5121888/83555570-d74f0400-a4e4-11ea-886b-de2e5ba1d92c.png)

### Obs
1. Pode ser informado com RGB ou Alfa+RGB, onde FF mais opaco e 00 mais transparente.
2. Uma família de fontes é um conjunto de fontes com características de largura e serifa comuns. Esta é uma informação de fonte no nível do sistema.
```
0 Not applicable.
1 Roman
2 Swiss
3 Modern
4 Script
5 Decorative
```