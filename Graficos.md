# Gráficos (Charts)

A biblioteca suporta criação de gráficos diretamente embutidos nas planilhas Excel, sem dependência de Excel instalado no servidor.  
Os gráficos são gerados no padrão **DrawingML** (ECMA-376 §21.2) e ficam ancorados em células da planilha atual.

O fonte com as classes de gráfico é o [`src/custom.excel.chart.tlpp`](https://github.com/saulogm/advpl-excel/blob/master/src/custom.excel.chart.tlpp).

---

## Tipos de gráfico suportados

| Classe | Atalho `NewChart` | Descrição |
|--------|------------------|-----------|
| `ChartBar` | `"col"` ou `"bar"` | Colunas verticais ou barras horizontais |
| `ChartLine` | `"line"` | Linhas, com ou sem marcadores |
| `ChartPie` | `"pie"` | Pizza, com rótulos e explosão de fatias |
| `ChartScatter` | `"scatter"` | Dispersão XY — vários estilos |
| `ChartArea` | instância direta | Área / área empilhada |
| `ChartStock` | instância direta | Ações (High-Low-Close) |
| `ChartRadar` | instância direta | Radar / aranha |
| `ChartDoughnut` | instância direta | Rosca (herda de ChartPie) |
| `ChartOfPie` | instância direta | Pizza de pizza / barra de pizza |
| `ChartBubble` | instância direta | Bolhas XY com tamanho variável |
| `ChartSurface` | instância direta | Superfície 3D / wireframe |
| `ChartCombo` | instância direta | Combinação de dois tipos de gráfico |

Todos os tipos suportam versão **3D** (exceto Dispersão, Bolhas, Radar, Rosca, Pizza de Pizza e Combinação), via método [`Set3D`](https://github.com/saulogm/advpl-excel/wiki/chart-Set3D).

---

## Fluxo básico

```advpl
// 1. Criar o Excel e uma planilha com dados
Local oExcel := custom.excel.Xlsx():New(cNomeFile = "Relatorio", cTipo = "A")
oExcel:ADDPlan(cNome = "Dados")
// ... preencher células com dados ...

// 2. Criar o gráfico via NewChart (atalho) ou instância direta
Local oGraf := oExcel:NewChart("col")  // Colunas agrupadas

// 3. Configurar título, legenda, séries e opções específicas
oGraf:SetTitulo("Vendas por Região")
oGraf:SetLegenda(.T., "b")             // Legenda no rodapé
oGraf:AddSerie("Sudeste", "Dados!$B$2:$B$7", "Dados!$A$2:$A$7")
oGraf:AddSerie("Sul",     "Dados!$C$2:$C$7", "Dados!$A$2:$A$7")

// 4. Inserir na planilha (âncora linha/coluna inicial → final)
oGraf:Insert(nLinha = 1, nColuna = 9, nLinha2 = 16, nColuna2 = 17)

// 5. Salvar e abrir
oExcel:Save(GetTempPath())
oExcel:OpenApp()
oExcel:Destroy()
```

---

## Métodos comuns (classe base `Chart`)

Todos os tipos de gráfico herdam estes métodos:

| Método | Descrição |
|--------|-----------|
| [`AddSerie`](https://github.com/saulogm/advpl-excel/wiki/chart-AddSerie) | Adiciona uma série de dados |
| [`SetTitulo`](https://github.com/saulogm/advpl-excel/wiki/chart-SetTitulo) | Define o título do gráfico |
| [`SetLegenda`](https://github.com/saulogm/advpl-excel/wiki/chart-SetLegenda) | Exibição e posição da legenda |
| [`SetGrade`](https://github.com/saulogm/advpl-excel/wiki/chart-SetGrade) | Linhas de grade do eixo de valores |
| [`Set3D`](https://github.com/saulogm/advpl-excel/wiki/chart-Set3D) | Ativa visualização 3D |
| [`Insert`](https://github.com/saulogm/advpl-excel/wiki/chart-Insert) | Insere o gráfico ancorado em células |

---

## Criar gráficos avançados (instância direta)

Para tipos não expostos pelo `NewChart`, use a instância direta da classe:

```advpl
// Gráfico de dispersão (instância direta)
Local oGraf := custom.excel.chart.ChartScatter():New(oExcel)
oGraf:SetEstilo("marker")

// Gráfico de rosca
Local oRosca := custom.excel.chart.ChartDoughnut():New(oExcel)
oRosca:SetFuro(60) // furo de 60%

// Gráfico combinado (colunas + linha)
Local oCombo := custom.excel.chart.ChartCombo():New(oExcel)
Local oColunas := custom.excel.chart.ChartBar():New(Nil)
Local oLinha   := custom.excel.chart.ChartLine():New(Nil)
oCombo:AddChart(oColunas, .F.) // eixo principal
oCombo:AddChart(oLinha, .T.)   // eixo secundário (direita)
```

---

## Exemplo completo

Veja o [Exemplo de Gráficos](https://github.com/saulogm/advpl-excel/wiki/Exemplo-graficos) com os 5 tipos principais em uma planilha.
