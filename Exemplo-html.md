# Exemplo - Excel e Html
O mesmo objeto gera o xlsx (`Save`) e o html (`Save2Html`). O exemplo completo está em [exemplo/custom.excel.html.teste.tlpp](https://github.com/saulogm/advpl-excel/blob/master/exemplo/custom.excel.html.teste.tlpp):

| Função | O que demonstra |
|--------|-----------------|
| `u_tstHtml` | Tipo `"M"`: estilos, mesclagem, fórmula, painel congelado, filtro, formatação condicional, comentário, hyperlink, tabela formatada, gráfico por referência, inputs por coluna e blocos de código. `Save` e depois `Save2Html` |
| `u_tstHtmlA` | Tipo `"A"`: agrupamento de linhas e duas planilhas. `Save` e depois `Save2Html` (os dados ficam preservados após o `Save`) |
| `u_tstHtmlB` | Tipo `"B"` com volume (5.000 linhas por padrão). `Save2Html` antes do `Save` |

```advpl
#include "tlpp-core.th"
#include "protheus.ch"

User Function RelHtml()
	Local oExcel As Object
	Local oHtml As Object
	Local oStyCab As Object
	Local oErro As Object
	Local nCont As Numeric

	oExcel	:= custom.excel.Xlsx():New(cNomeFile = "Estoque", cTipo = "M")
	Try
		oStyCab	:= oExcel:NewStyle():Setfont(oExcel:AddFont(nTamanho = 11, xCorRGB = "FFFFFFFF", lNegrito = .T.)):Setfill(oExcel:CorPreenc("FF4F81BD"))
		oExcel:ADDPlan(cNome = "Estoque")
		oExcel:Pos(1,1):SetValue("Produto"):SetStyle(oStyCab)
		oExcel:Pos(1,2):SetValue("Saldo"):SetStyle(oStyCab)
		oExcel:Pos(1,3):SetValue("Contagem"):SetStyle(oStyCab)
		For nCont:=1 to 10
			oExcel:Pos(nCont+1,1):SetValue("Produto "+cValToChar(nCont))
			oExcel:Pos(nCont+1,2):SetValue(nCont*10)
			oExcel:Pos(nCont+1,3):SetValue(0)
		Next
		oExcel:AutoFilter(nLinha = 1, nColuna = 1, nLinha2 = 11, nColuna2 = 3)
		oExcel:AddPane(nySplit = 1)

		oHtml	:= oExcel:NewHtml()
		oHtml:SetTitulo("Inventário")
		oHtml:SetColInput(xColuna = "C", cTipo = "number", nLinIni = 2, cNome = "contagem")
		oHtml:SetAction(cUrl = "https://meuservidor/rest/inventario")

		oExcel:Save(GetTempPath())
		oExcel:Save2Html(GetTempPath(), oHtml)
		oExcel:OpenApp()
	Catch oErro
		ConOut("Erro: "+oErro:Description)
	EndTry
	oExcel:Destroy()
	FreeObj(oExcel)
Return
```

No envio do formulário, cada input vai com o seu nome (`contagem_2`, `contagem_3`...) e o campo `xh_dados` leva todos os inputs em JSON:
```json
{"Estoque":[{"lin":2,"col":3,"ref":"C2","nome":"contagem_2","valor":8}]}
```

Veja também: [Save2Html](https://github.com/saulogm/advpl-excel/wiki/method-Save2Html) e [NewHtml](https://github.com/saulogm/advpl-excel/wiki/method-NewHtml).
