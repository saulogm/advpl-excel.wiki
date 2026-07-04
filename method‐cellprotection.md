# Cellprotection
:Cellprotection(llocked,lhidden)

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
<td>llocked</td>
<td>logical</td>
<td>Bloquear/Desbloquear célula</td>
<td>&nbsp;</td>
<td>.T. mantém bloqueado, .F. desbloquear</td>
</tr>
<tr>
<td>lhidden</td>
<td>logical</td>
<td>Oculta fórmula da célula</td>
<td>&nbsp;</td>
<td>.F. mantém visível, .T. ocultar </td>
</tr>
</table>

### Retorno
oprotection - Objeto da tag protection

### Exemplo
```advpl
Local oExcel := custom.excel.Xlsx():New()
Local oSemBloq		:= oExcel:Cellprotection(.F.)		//Célula não Bloqueada
Local oOculForm		:= oExcel:Cellprotection(lhidden=.T.)		//Célula Oculta formulas
Local oProtecao1	:= oExcel:NewStyle():SetaValores({oSemBloq})
Local oProtecao2	:= oExcel:NewStyle():SetaValores({oOculForm})

oExcel:ADDPlan() //Cria Planinha
oExcel:Pos(1,1):SetValue("A senha é 123") //Escreve
oExcel:Pos(2,1):SetValue("Aqui pode editar"):SetStyle(oProtecao1)	//Permitir editar essa célula
oExcel:Pos(3,1):SetValue(xValor=30,cFormula="15+15"):SetStyle(oProtecao2)	//Ocultar formula
oExcel:SetsheetProtection("123") //Proteger a Planilha
oExcel:Save()    //Salvar
oExcel:OpenApp() //Abrir Excel
oExcel:Close()   //Fechar e limpar objeto

```

### Imagem
<img width="536" height="181" alt="image" src="https://github.com/user-attachments/assets/ca646ce1-97ab-40e5-b5b7-4ab292b3a195" />

