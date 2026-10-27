# Exemplo json e csv
Gera a mesma planilha em xlsx, json e csv. Fonte completo e testes nos modos `"A"`, `"M"` e `"B"`: `exemplo/custom.excel.dados.teste.tlpp` (`U_tstDadosVer` e `U_tstDados`).

```advpl
#include "tlpp-core.th"
#include "protheus.ch"

User Function ExJsonCsv()
	Local oExcel := custom.excel.Xlsx():New(cNomeFile = "Vendas", cTipo = "M")
	Local oStyMoeda
	Local oDados
	Local cJson
	Local aCsv
	oStyMoeda := oExcel:NewStyle():SetnumFmt(oExcel:AddFmt("#,##0.00"))
	oExcel:ADDPlan(cNome = "Vendas")
	oExcel:Pos(1,1):SetValue("Relatório de vendas")
	oExcel:Pos(3,1):SetValue("Produto")
	oExcel:Pos(3,2):SetValue("Qtd")
	oExcel:Pos(3,3):SetValue("Preço")
	oExcel:Pos(3,4):SetValue("Total")
	oExcel:Pos(4,1):SetValue("Teclado")
	oExcel:Pos(4,2):SetValue(10)
	oExcel:Pos(4,3):SetValue(89.9):SetStyle(oStyMoeda)
	oExcel:Pos(4,4):SetValue(, "B4*C4"):SetStyle(oStyMoeda)	//Calculado no Save2*

	oDados := oExcel:NewDados()
	oDados:SetLinhaCab(3)		//Ignora o título da linha 1

	oExcel:Save(GetTempPath())
	cJson := oExcel:Save2Json(GetTempPath(), oDados)	//{"Produto":"Teclado","Qtd":10,"Preço":89.9,"Total":899}
	aCsv  := oExcel:Save2Csv(GetTempPath(), oDados)	//Teclado;10;89,90;899,00
	oExcel:Destroy()
	FreeObj(oExcel)
	FwFreeArray(aCsv)
Return
```

O csv mantém o título da linha 1 e a linha 2 vazia (a linha de cabeçalho só vale para o json "registros").
<br>
