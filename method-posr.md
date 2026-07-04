# PosR
:PosR(nLinha,nColuna)<br>
Posiciona na linha e coluna pela referência para utilizar a célula posicionada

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
<td>cRef</td>
<td>caractere</td>
<td>referência da célula</td>
<td>X</td>
<td>&nbsp;</td>
</tr>
</table>

### Exemplo
```advpl
Local oExcel 		:= custom.excel.Xlsx():New()
Local oPosMoeda		:= oExcel:NewStyle():SetnumFmt(44)
oExcel:ADDPlan()
oExcel:PosR("A1"):SetValue("Olá Mundo") //Posiciona na A1 e já escreve
oExcel:PosR("B1"):SetValue(10) //Posiciona na B1 e já escreve
oExcel:PosR("B1"):SetStyle(oPosMoeda) //Altera estilo para Moeda
oExcel:Save()    //Salvar
oExcel:OpenApp() //Abrir Excel
oExcel:Close()   //Fechar e limpar objeto
```
