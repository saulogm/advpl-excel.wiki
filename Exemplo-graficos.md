# Exemplo — Gráficos

Exemplo completo com os **5 tipos principais** de gráfico gerados em uma única planilha.  
Fonte: [`exemplo/custom.excel.grafico.teste.tlpp`](https://github.com/saulogm/advpl-excel/blob/master/exemplo/custom.excel.grafico.teste.tlpp)

```advpl
#include "tlpp-core.th"
#include "protheus.ch"
Namespace custom.excel.teste

User Function tstGrafico()
    Local oExcel  As Object
    Local oGraf   As Object
    Local oSerie  As Object
    Local nCont   As Numeric
    Local aMeses    := {"Jan","Fev","Mar","Abr","Mai","Jun"}
    Local aSudeste  := {100,120,90,140,160,150}
    Local aSul      := {80,70,95,85,110,105}
    Local aNordeste := {60,75,70,90,95,120}
    Local aTemp     := {18,20,22,24,26,28,30,32,34,36}
    Local aSorvete  := {12,15,20,26,30,38,45,50,58,65}

    RpcSetEnv("99","01") // Ajustar empresa/filial do ambiente

    oExcel := custom.excel.Xlsx():New(cNomeFile = "TstGrafico", cTipo = "A")
    oExcel:ADDPlan(cNome = "Dados")

    // Linha 1 — cabeçalhos
    oExcel:Pos(1,1):SetValue("Mês")        ; oExcel:Pos(1,2):SetValue("Sudeste")
    oExcel:Pos(1,3):SetValue("Sul")        ; oExcel:Pos(1,4):SetValue("Nordeste")
    oExcel:Pos(1,6):SetValue("Temperatura"); oExcel:Pos(1,7):SetValue("Sorvetes")

    // Linhas 2-11 — dados
    For nCont := 1 to Len(aTemp)
        If nCont <= Len(aMeses)
            oExcel:Pos(nCont+1,1):SetValue(aMeses[nCont])
            oExcel:Pos(nCont+1,2):SetValue(aSudeste[nCont])
            oExcel:Pos(nCont+1,3):SetValue(aSul[nCont])
            oExcel:Pos(nCont+1,4):SetValue(aNordeste[nCont])
        EndIf
        oExcel:Pos(nCont+1,6):SetValue(aTemp[nCont])
        oExcel:Pos(nCont+1,7):SetValue(aSorvete[nCont])
    Next

    // ------------------------------------------------------------------
    // GRÁFICO 1 — Colunas Agrupadas
    // ------------------------------------------------------------------
    oGraf := oExcel:NewChart("col")
    oGraf:SetTitulo("Vendas por Região - Colunas")
    oGraf:AddSerie("Sudeste" , "Dados!$B$2:$B$7", "Dados!$A$2:$A$7", aSudeste , aMeses)
    oGraf:AddSerie("Sul"     , "Dados!$C$2:$C$7", "Dados!$A$2:$A$7", aSul     , aMeses)
    oGraf:AddSerie("Nordeste", "Dados!$D$2:$D$7", "Dados!$A$2:$A$7", aNordeste, aMeses)
    oGraf:Insert(nLinha = 1, nColuna = 9, nLinha2 = 16, nColuna2 = 17)

    // ------------------------------------------------------------------
    // GRÁFICO 2 — Barras Horizontais Empilhadas
    // ------------------------------------------------------------------
    oGraf := oExcel:NewChart("bar")
    oGraf:SetAgrupamento("stacked")
    oGraf:SetTitulo("Vendas por Região - Empilhado")
    oGraf:SetLegenda(lExibir = .T., cPosicao = "b")
    oGraf:AddSerie("Sudeste" , "Dados!$B$2:$B$7", "Dados!$A$2:$A$7", cCor = "FF4F81BD")
    oGraf:AddSerie("Sul"     , "Dados!$C$2:$C$7", "Dados!$A$2:$A$7", cCor = "FFC0504D")
    oGraf:AddSerie("Nordeste", "Dados!$D$2:$D$7", "Dados!$A$2:$A$7", cCor = "FF9BBB59")
    oGraf:Insert(nLinha = 18, nColuna = 9, nLinha2 = 33, nColuna2 = 17)

    // ------------------------------------------------------------------
    // GRÁFICO 3 — Linhas com Marcadores (suavização individual)
    // ------------------------------------------------------------------
    oGraf := oExcel:NewChart("line")
    oGraf:SetTitulo("Evolução Mensal - Linhas")
    oGraf:SetMarcador(.T.)
    oGraf:AddSerie("Sudeste", "Dados!$B$2:$B$7", "Dados!$A$2:$A$7")
    oGraf:AddSerie("Sul",     "Dados!$C$2:$C$7", "Dados!$A$2:$A$7")
    oSerie := oGraf:AddSerie("Nordeste", "Dados!$D$2:$D$7", "Dados!$A$2:$A$7")
    oSerie:SetSuavizar(.T.)  // Apenas Nordeste suavizada
    oGraf:Insert(nLinha = 1, nColuna = 19, nLinha2 = 16, nColuna2 = 27)

    // ------------------------------------------------------------------
    // GRÁFICO 4 — Pizza com Rótulos de Percentual
    // ------------------------------------------------------------------
    oGraf := oExcel:NewChart("pie")
    oGraf:SetTitulo("Participação Mensal - Sudeste")
    oGraf:SetRotulos(lExibir = .T., lPercentual = .T., lCategoria = .F.)
    oGraf:AddSerie("Sudeste", "Dados!$B$2:$B$7", "Dados!$A$2:$A$7", aSudeste, aMeses)
    oGraf:Insert(nLinha = 18, nColuna = 19, nLinha2 = 33, nColuna2 = 27)

    // ------------------------------------------------------------------
    // GRÁFICO 5 — Dispersão XY (instância direta)
    // ------------------------------------------------------------------
    oGraf := custom.excel.chart.ChartScatter():New(oExcel)
    oGraf:SetEstilo("marker")
    oGraf:SetTitulo("Temperatura x Venda de Sorvetes")
    oGraf:SetLegenda(.F.)
    oSerie := oGraf:AddSerie("Sorvetes")
    oSerie:SetXY("Dados!$F$2:$F$11", "Dados!$G$2:$G$11", aTemp, aSorvete)
    oGraf:Insert(nLinha = 35, nColuna = 9, nLinha2 = 50, nColuna2 = 17)

    // Gera, abre e libera
    oExcel:Save(GetTempPath())
    oExcel:OpenApp()
    oExcel:Destroy()
Return
```

***
## Resultado esperado
A planilha **Dados** conterá:
- Tabela com dados de vendas (colunas A–D) e dispersão (colunas F–G)
- **Gráfico 1** (I1:Q16): Colunas agrupadas com 3 séries
- **Gráfico 2** (I18:Q33): Barras horizontais empilhadas coloridas
- **Gráfico 3** (S1:AA16): Linhas com marcadores, 3ª série suavizada
- **Gráfico 4** (S18:AA33): Pizza com percentuais
- **Gráfico 5** (I35:Q50): Dispersão de pontos (temperatura × sorvetes)
