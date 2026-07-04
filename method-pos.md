# Pos
:Pos(nLinha,nColuna,nPlanilha)<br>
Posiciona na linha e coluna para utilizar a célula posicionada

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
<td>nLinha</td>
<td>numérico</td>
<td>Linha da planilha</td>
<td>X</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>nColuna</td>
<td>numérico</td>
<td>Coluna da planilha</td>
<td>X</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>nPlanilha</td>
<td>numérico</td>
<td>Planilha para posicionamento</td>
<td>&nbsp;</td>
<td>Default = planilha atual</td>
</tr>
</table>

### Retorno
Objeto - self (permite encadeamento, ex: `oExcel:Pos(1,1):SetValue("..."):SetStyle(oStyle)`)

### Exemplo
```advpl
Local oExcel 		:= custom.excel.Xlsx():New()
Local oPosMoeda		:= oExcel:NewStyle():SetnumFmt(44)
oExcel:ADDPlan()
oExcel:Pos(1,1):SetValue("Olá Mundo") //Posiciona na A1 e já escreve
oExcel:Pos(1,2):SetValue(10) //Posiciona na B1 e já escreve
oExcel:Pos(1,2):SetStyle(oPosMoeda) //Altera estilo para Moeda
oExcel:Save()    //Salvar
oExcel:OpenApp() //Abrir Excel
oExcel:Close()   //Fechar e limpar objeto
```
