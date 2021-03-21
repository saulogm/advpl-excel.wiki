# SetValue
:SetValue(xValor,cFormula)<br>
Alteração de valores da célula posicionada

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
<td>xValor</td>
<td>indefinido</td>
<td>Valor para gravar na célula</td>
<td>X</td>
<td>Caractere/Numérico/Lógico/<br>Data/Object(YEXCEL_DATETIME)&nbsp;</td>
</tr>
<tr>
<td>cFormula</td>
<td>Caractere</td>
<td>formula do excel no padrão inglês e separador trocar ponto e virgula ";" por virgula ","</td>
<td></td>
<td>(O conteúdo ainda deve ser preenchido, com resultado da formula)</td>
</tr>
</table>

### Exemplo
```advpl
Local oExcel 		:= YExcel():new()
Local nPosCor		:= oExcel:CorPreenc("FF0000FF")	//Cor de Fundo Azul
Local nPosFont		:= oExcel:AddFont(12,"FFFFFFFF","Calibri","2")
Local oAlinhamento	:= oExcel:Alinhamento("center","center")
Local nPosBorda		:= oExcel:Borda("ALL","FFFF0000","thick")
Local oPosStyle		:= oExcel:NewStyle():Setfont(nPosFont):Setfill(nPosCor):Setborder(nPosBorda):SetaValores({oAlinhamento})
Local oPosMoeda		:= oExcel:NewStyle():SetnumFmt(44)
Local oDateTime
oExcel:ADDPlan()
oExcel:AddTamCol(1,3,20)	//Tamanho 20 para colunas A,B e C
oExcel:Pos(1,1):SetValue("TESTE EXCEL"):SetStyle(oPosStyle)	//Caractere
oExcel:Pos(1,2):SetValue(Date())				//Data
oExcel:Pos(1,3):SetValue(.T.)					//Lógico
oExcel:Pos(2,1):SetValue(10):SetStyle(oPosMoeda)		//Número
oExcel:Pos(3,1):SetValue(20):SetStyle(oPosMoeda)
oExcel:Pos(4,1):SetValue(30,"SUM(A2:A3)"):SetStyle(oPosMoeda)	//Fórmula
oExcel:SetStyle(oPosMoeda,2,1,4,1)	//Altera estilos da linha 2 coluna 1 até linha 4 coluna 1

oDateTime	:= oExcel:GetDateTime(date(),time())	//Formatando DateTime
oExcel:Pos(5,1):SetValue(oDateTime)				//DataTime
oExcel:Save()    //Salvar
oExcel:OpenApp() //Abrir Excel
oExcel:Close()   //Fechar e limpar objeto
```

### Imagem
![image](https://user-images.githubusercontent.com/5121888/111917467-eea0b300-8a5e-11eb-95d5-cf14a14f65d3.png)

### Obs
* https://www.guiadoexcel.com.br/traducao-das-formulas-excel-ingles-portugues/