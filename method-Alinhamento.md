# Alinhamento
:Alinhamento(cHorizontal,cVertical,lReduzCaber,lQuebraTexto,nTextRotation)<br>
Cria objeto de alinhamento da célula para ser usado na criação de estilo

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
<td>cHorizontal</td>
<td>caractere</td>
<td>Alinhamento Horizontal</td>
<td>&nbsp;</td>
<td>Ver Observações</td>
</tr>
<tr>
<td>cVertical</td>
<td>caractere</td>
<td>Alinhamento Vertical</td>
<td>&nbsp;</td>
<td>Ver Observações</td>
</tr>
<tr>
<td>lReduzCaber</td>
<td>lógico</td>
<td>Reduz texto para caber</td>
<td>&nbsp;</td>
<td>Padrão .F.</td>
</tr>
<tr>
<td>lQuebraTexto</td>
<td>lógico</td>
<td>Quebra texto</td>
<td>&nbsp;</td>
<td>Padrão .F.</td>
</tr>
<tr>
<td>ntextRotation</td>
<td>numérico</td>
<td>Graus para rotação</td>
<td>&nbsp;</td>
<td>Padrão 0</td>
</tr>
</table>

### Retorno
self - Objeto de alinhamento

### Exemplos
```advpl
Local oExcel 	:= YExcel():new()
Local oAli1	:= oExcel:Alinhamento("center"/*cHorizontal*/,"center"/*cVertical*/,/*lReduzCaber*/,/*lQuebraTexto*/,/*ntextRotation*/,)
Local oAli2	:= oExcel:Alinhamento(/*cHorizontal*/,/*cVertical*/,.T./*lReduzCaber*/,/*lQuebraTexto*/,/*ntextRotation*/,)
Local oAli3	:= oExcel:Alinhamento(/*cHorizontal*/,/*cVertical*/,/*lReduzCaber*/,.T./*lQuebraTexto*/,/*ntextRotation*/,)
Local oAli4	:= oExcel:Alinhamento(/*cHorizontal*/,/*cVertical*/,/*lReduzCaber*/,/*lQuebraTexto*/,45/*ntextRotation*/,)
Local oSty1	:= oExcel:NewStyle():SetaValores({oAli1})
Local oSty2	:= oExcel:NewStyle():SetaValores({oAli2})
Local oSty3	:= oExcel:NewStyle():SetaValores({oAli3})
Local oSty4	:= oExcel:NewStyle():SetaValores({oAli4})
oExcel:ADDPlan()
oExcel:SetRowH(30)		//Tamanho das linhas
oExcel:AddTamCol(1,1,30)	//Tamanho 30 para colunas
oExcel:Pos(1,1):SetValue("H centralizado, V Centralizado"):SetStyle(oSty1)
oExcel:Pos(2,1):SetValue("Reduz o tamanho da fonte para caber na célula"):SetStyle(oSty2)
oExcel:Pos(3,1):SetValue("Quebra o texto grande em várias linhas e mantem o tamanho do texto"):SetStyle(oSty3)
oExcel:Pos(4,1):SetValue("Rotação de 45 graus"):SetStyle(oSty4)
oExcel:SetRowH(80,4)			//Tamanho da linha 4
oExcel:Save()    //Salvar
oExcel:OpenApp() //Abrir Excel
oExcel:Close()   //Fechar e limpar objeto
```
![image](https://user-images.githubusercontent.com/5121888/83559961-cc4ba200-a4eb-11ea-83d1-d4feb9b213e5.png)

### Obs
* ALINHAMENTO HORIZONTAL
<table>
<tr>
<td>Valor</td>
<td>Comportamento</td>
</tr>
<tr>
<td>center</td>
<td>Alinhamento Horizontal Centrado</td>
</tr>
<tr>
<td>centerContinuous</td>
<td>Alinhamento Horizontal Contínuo ao Centro</td>
</tr>
<tr>
<td>distributed</td>
<td>Alinhamento Horizontal Distribuído</td>
</tr>
<tr>
<td>fill</td>
<td>preencher</td>
</tr>
<tr>
<td>general</td>
<td>Os dados de texto estão alinhados à esquerda. Números, datas e horas estão alinhados à direita. Tipos booleanos são centralizados.</td>
</tr>				
<tr>
<td>justify</td>
<td>Alinhamento Horizontal justificado</td>
</tr>	
<tr>
<td>left</td>
<td>Alinhamento Horizontal Esquerdo</td>
</tr>
<tr>
<td>right</td>
<td>Alinhamento Horizontal Direito</td>
</tr>	
</table>

* ALINHAMENTO VERTICAL
<table>
<tr>
<td>Valor</td>
<td>Comportamento</td>
</tr>
<tr>
<td>bottom</td>
<td>O alinhamento vertical é alinhado de baixo para baixo</td>
</tr>
<tr>
<td>center</td>
<td>O alinhamento vertical é centralizado na altura da célula</td>
</tr>
<tr>
<td>distributed</td>
<td>Alinhamento vertical distribuído</td>
</tr>
<tr>
<td>justify</td>
<td>Justificado verticalmente</td>
</tr>
<tr>
<td>top</td>
<td>O alinhamento vertical é alinhado ao topo</td>
</tr>
</table>