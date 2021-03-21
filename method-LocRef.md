# LocRef
:LocRef(cRef)<br>
Auxilia em obter linha e coluna de acordo com informação da referência.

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
<td>Referência da célula</td>
<td>X</td>
<td>&nbsp;</td>
</tr>
</table>

### Exemplo
```advpl
oExcel:LocRef("A1")	//Retorno {1,1}
oExcel:LocRef("C5")	//Retorno {5,3}
```