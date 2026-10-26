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
cFormula := "SUM("+oExcel:Ref(1,1)+":"+oExcel:Ref(1,3)+")"	//Retorno SUM(A1:C1)
```

### Obs
* Para gravar a mesma fórmula em várias linhas sem montar a referência a cada célula, use o método [Formula](https://github.com/saulogm/advpl-excel/wiki/method-Formula) com referência L1C1: `oExcel:Formula('SOMA(LC1:LC3)')` grava `SUM($A1:$C1)` na linha 1, `SUM($A2:$C2)` na linha 2...