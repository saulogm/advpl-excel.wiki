# GetValue
:GetValue(nLinha,nColuna,xDefault,lAchou)<br>
Recuperar valores da célula posicionada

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
<td>Numérico</td>
<td>Linha para buscar informação</td>
<td>&nbsp;</td>
<td>Se não enviado, busca na linha posicionada</td>
</tr>
<tr>
<td>nColuna</td>
<td>Numérico</td>
<td>Coluna para buscar informação</td>
<td>&nbsp;</td>
<td>Se não enviado, busca na coluna posicionada</td>
</tr>
<tr>
<td>xDefault</td>
<td>indefinido</td>
<td>Valor para retorno caso não tenha célula gravada</td>
<td></td>
<td></td>
</tr>
<tr>
<td>lAchou</td>
<td>Lógico</td>
<td>Valor para retorno por referência se a célula existe</td>
<td></td>
<td></td>
</tr>
</table>

### Exemplo
```advpl
Local oExcel 		:= custom.excel.Xlsx():New()
Local lAchou
Local cArquivo
//Cria exemplo para posterior leitura
oExcel:ADDPlan()
oExcel:Pos(1,1):SetValue("TESTE EXCEL")	//Caractere
oExcel:Pos(2,1):SetValue(10)		//Número

cArquivo := oExcel:Save()	//Salvar
oExcel:Close()			//Fechar e limpar objeto

//Leitura
oExcel	:= custom.excel.Xlsx():New(cFileOpen=cArquivo)

ConOut(oExcel:Pos(1,1):GetValue())		//Retorna "TESTE EXCEL"
ConOut(oExcel:GetValue(2,1))			//Retorna 10
lAchou := .F.
ConOut(oExcel:Pos(10,1):GetValeu(,,"",@lAchou))	//Retorna "" (conteúdo padrão pois a célula não existe)
ConOut(lAchou)					//Retorna .F. pois a célula não existe
oExcel:Close()			//Fechar e limpar objeto

```
