# Cell
:Cell(nLinha,nColuna,xValor,cFormula,xStyle)<br>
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
<td>caractere/objeto</td>
<td>Fórmula do Excel em inglês, com "," como separador e sem o "=" inicial.<br>Ou o objeto do método <a href="https://github.com/saulogm/advpl-excel/wiki/method-Formula">Formula</a> (português e/ou L1C1)</td>
<td>&nbsp;</td>
<td>Sem xValor, o valor da fórmula é calculado pela classe ao salvar</td>
</tr>
<tr>
<td>xStyle</td>
<td>numérico/objeto</td>
<td>Id do estilo criado pelo método :AddStyles ou objeto criado pelo :NewStyle</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
</table>

### Exemplo
```advpl
Local oExcel 		:= custom.excel.Xlsx():New()
Local nPosCor		:= oExcel:CorPreenc("FF0000FF")	//Cor de Fundo Azul
Local nPosFont		:= oExcel:AddFont(nTamanho=12,xCorRGB="FFFFFFFF",cNome="Calibri",cfamily="2")
Local oAlinhamento	:= oExcel:Alinhamento(cHorizontal="center",cVertical="center")
Local nPosBorda		:= oExcel:Borda(cTipo="ALL",cCor="FFFF0000",cModelo="thick")
Local nPosStyle		:= oExcel:AddStyles(fontId=nPosFont,fillId=nPosCor,nborderId=nPosBorda,aValores={oAlinhamento})
Local oDateTime
oExcel:ADDPlan()
oExcel:Cell(nLinha=1,nColuna=1,xValor="TESTE EXCEL",xStyle=nPosStyle)
oExcel:Cell(nLinha=1,nColuna=2,xValor=Date())
oExcel:Cell(nLinha=1,nColuna=3,xValor=.T.)
oExcel:Cell(nLinha=2,nColuna=1,xValor=1)
oExcel:Cell(nLinha=3,nColuna=1,xValor=2)
oExcel:Cell(nLinha=4,nColuna=1,xValor=3,cFormula="SUM(A2:A3)")
oDateTime	:= oExcel:GetDateTime(dData=date(),cTime=time())	//Formatando DateTime
oExcel:Cell(nLinha=5,nColuna=1,xValor=oDateTime)
oExcel:Gravar(cLocal=GetTempPath(),lAbrir=.T.,lDelSrv=.T.)
```

### Imagem
![image](https://user-images.githubusercontent.com/5121888/83460131-0f4e3c80-a43c-11ea-9578-e68b24a1996b.png)

### Obs
* https://www.guiadoexcel.com.br/traducao-das-formulas-excel-ingles-portugues/