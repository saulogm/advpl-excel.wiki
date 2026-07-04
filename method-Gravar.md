# Gravar
:Gravar(cLocal,lAbrir,lDelSrv)<br>
Gravar arquivo do Excel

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
<td>cLocal</td>
<td>caractere</td>
<td>Local para gerar o arquivo</td>
<td>X</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>lAbrir</td>
<td>lógico</td>
<td>Abrir a planilha gerada</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>lDelSrv</td>
<td>lógico</td>
<td>Deleta o arquivo após copiar para o client</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
</table>

### Exemplo
```advpl
	oExcel:Gravar(cLocal=GetTempPath(),lAbrir=.T.,lDelSrv=.T.)
```