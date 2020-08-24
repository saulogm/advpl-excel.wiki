# Cell
:Cell(nLinha,nColuna,xValor,cFormula,nStyle)<br>
Preenche uma informação na célula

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
<td>xValor </td>
<td>indefinido</td>
<td>Conteúdo para ser preenchido na célula</td>
<td>X</td>
<td>(texto,número,data,lógico)</td>
</tr>
<tr>
<td>cFormula</td>
<td>caractere</td>
<td>formula do excel no padrão inglês e separador trocar ponto e virgula ";" por virgula ","</td>
<td>&nbsp;</td>
<td>(O conteúdo ainda deve ser preenchido, com resultado da formula)</td>
</tr>
<tr>
<td>nStyle</td>
<td>numérico</td>
<td>Id do estilo criado pela método :AddStyles </td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
</table>

### Exemplo
```advpl
Local oExcel 		:= YExcel():new()
Local nPosCor		:= oExcel:CorPreenc("FF0000FF")	//Cor de Fundo Azul
Local nPosFont		:= oExcel:AddFont(12,"FFFFFFFF","Calibri","2")
Local oAlinhamento	:= oExcel:Alinhamento("center","center")
Local nPosBorda		:= oExcel:Borda("ALL","FFFF0000","thick")
Local nPosStyle		:= oExcel:AddStyles(/*numFmtId*/,nPosFont/*fontId*/,nPosCor/*fillId*/,nPosBorda/*borderId*/,/*xfId*/,{oAlinhamento})
Local oDateTime
oExcel:ADDPlan()
oExcel:Cell(1,1,"TESTE EXCEL",,nPosStyle)
oExcel:Cell(1,2,Date())
oExcel:Cell(1,3,.T.)
oExcel:Cell(2,1,1)
oExcel:Cell(3,1,2)
oExcel:Cell(4,1,3,"SUM(A2:A3)")
oDateTime	:= oExcel:GetDateTime(date(),time())	//Formatando DateTime
oExcel:Cell(5,1,oDateTime)
oExcel:Gravar(GetTempPath(),.T.,.T.)
```

### Imagem
![image](https://user-images.githubusercontent.com/5121888/83460131-0f4e3c80-a43c-11ea-9578-e68b24a1996b.png)

### Obs
* As linhas e colunas devem ser informadas sempre de forma sequencial crescente.
* https://www.guiadoexcel.com.br/traducao-das-formulas-excel-ingles-portugues/