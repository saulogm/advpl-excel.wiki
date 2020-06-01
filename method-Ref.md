# Ref
:Ref(nLinha,nColuna,lLinha,lColuna)<br>
Auxilia em obter a referência da célula com base na linha e coluna numérica.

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
<td>lLinha</td>
<td>lógico</td>
<td>Se retona a posição da linha fixa</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>lColuna</td>
<td>lógico</td>
<td>Se retona a posição da coluna fixa</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
</table>

### Exemplo
```advpl
	oExcel:Ref(1,2)	//Retorno B1
	oExcel:Ref(3,3)	//Retorno C3
	oExcel:Ref(3,3,.T.,.T.)	//Retorno $C$3
	cFormula := "SUM("+oExcel:Ref(1,1)+":"+oExcel:Ref(1,3)+")"	//Retorno SUM(A1:A3)
```