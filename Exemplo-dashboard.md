# Exemplo Dashboard (tema escuro)

A aba **Dashboard** do teste completo `U_tstXlsx` ([exemplo/custom.excel.teste.tlpp](https://github.com/saulogm/advpl-excel/blob/master/exemplo/custom.excel.teste.tlpp), função `tstDashboard`) monta um painel de vendas com visual moderno em tema escuro:

- Cabeçalho com título, subtítulo e data de atualização.
- Quatro cards de KPI (Faturamento, Pedidos, Ticket médio e Atingimento da meta) com barra de destaque colorida, valor principal e variação contra o mês anterior em verde/vermelho (formatação condicional).
- Gráfico de combinação (colunas de faturamento + linha da meta) e rosca de faturamento por região, ambos com as cores do tema via [`SetCores`](https://github.com/saulogm/advpl-excel/wiki/chart-SetCores).
- Tabelas "Evolução mensal" e "Desempenho por região" com linhas zebradas, totais, barra de dados e status calculado por fórmula.

Os KPIs, as colunas calculadas, os totais e as séries dos gráficos usam **fórmulas** sobre as tabelas da própria aba; alterar um valor no Excel atualiza o painel inteiro. O mesmo arquivo gerado em HTML (`Save2Html`) mantém o tema, inclusive nos gráficos.

***
### Paleta usada

| Uso | Cor |
|-----|-----|
| Fundo da aba | `0F172A` |
| Cards e fundo dos gráficos | `1E293B` |
| Linha alternada das tabelas | `172033` |
| Bordas, grade e linha de total | `334155` |
| Texto principal / secundário | `E2E8F0` / `94A3B8` |
| Destaques | `38BDF8` (azul), `22C55E` (verde), `F97316` (laranja), `A855F7` (roxo), `EF4444` (vermelho) |

***
### Técnicas

**Fundo escuro na aba inteira.** Oculte a grade e aplique o estilo de fundo em todas as células da área do painel (inclusive nas colunas estreitas de respiro entre os cards):
```advpl
oExcel:ADDPlan(cNome = "Dashboard", cCor = "38BDF8")
oExcel:showGridLines(.F.)
oFundo := oExcel:NewStyle():SetFill(oExcel:CorPreenc("FF0F172A"))
```

**Gravação sequencial no modo arquivo.** No modo `"A"` as células precisam ser gravadas em ordem de linha e coluna. O exemplo monta o layout antes numa matriz `{valor, fórmula, id do estilo}` (função `DashArea`) e grava tudo linha a linha no final, definindo a altura de cada linha com `SetRowH` antes de gravá-la.

**Card de KPI.** Uma linha fina preenchida com a cor de destaque, o rótulo pequeno em cinza, o valor grande mesclado em três colunas e a variação com formato `+0.0%;-0.0%` e cor por formatação condicional:
```advpl
nFmtDelta := oExcel:AddFmt("+0.0%;-0.0%;0.0%")
nDxfVerde := oExcel:ADDdxf(aFont = oExcel:Font(nTamanho = 10, cCorRGB = "22C55E", cNome = "Segoe UI", cfamily = "2", lNegrito = .T.))
nDxfVerm  := oExcel:ADDdxf(aFont = oExcel:Font(nTamanho = 10, cCorRGB = "EF4444", cNome = "Segoe UI", cfamily = "2", lNegrito = .T.))
oExcel:FormatCond(cRefDe = "B8", cRefAte = "B8", nEstilo = nDxfVerde, cOperator = ">=", xFormula = 0)
oExcel:FormatCond(cRefDe = "B8", cRefAte = "B8", nEstilo = nDxfVerm, cOperator = "<", xFormula = 0)
```

**Gráficos no tema.** Chame `SetCores` no gráfico (na combinação, no gráfico combinado):
```advpl
oCol := custom.excel.chart.ChartBar():New(oExcel)
oCol:AddSerie(cNome = "Faturamento", cRefVal = "Dashboard!$C$32:$C$43", cRefCat = "Dashboard!$B$32:$B$43", cCor = "FF38BDF8")
oLin := custom.excel.chart.ChartLine():New(oExcel)
oLin:SetMarcador(.T.)
oLin:AddSerie(cNome = "Meta", cRefVal = "Dashboard!$D$32:$D$43", cRefCat = "Dashboard!$B$32:$B$43", cCor = "FFF97316")
oCombo := oExcel:NewChart("combo")
oCombo:SetTitulo("Faturamento mensal x Meta")
oCombo:SetLegenda(lExibir = .T., cPosicao = "b")
oCombo:SetCores(cFundo = "1E293B", cTexto = "E2E8F0", cGrade = "334155")
oCombo:AddChart(oCol)
oCombo:AddChart(oLin)
oCombo:Insert(nLinha = 11, nColuna = 2, nLinha2 = 28, nColuna2 = 8)
```
Pinte as células sob o gráfico com a mesma cor do fundo do gráfico, assim o card fica contínuo.

***
### Execução
Rode `custom.excel.teste.u_tstXlsx` pelo SmartClient/WebApp. O arquivo `TstYExcel.xlsx` e o `.html` são abertos ao final; a aba **Dashboard** fica antes das abas de gráficos.
