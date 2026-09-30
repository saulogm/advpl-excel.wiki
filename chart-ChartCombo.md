# ChartCombo — Combinação de Gráficos
Combina dois tipos de gráfico em uma mesma área de plotagem (ex: colunas + linha), com suporte a eixo secundário de valores (direita).  
Elemento ECMA-376: `c:plotArea` com múltiplos filhos de tipos diferentes.

> **Não possui versão 3D.** Chamar `:Set3D()` gera `UserException`.

Via [NewChart](https://github.com/saulogm/advpl-excel/wiki/method-NewChart) ou instância direta:
```advpl
Local oCombo := custom.excel.chart.ChartCombo():New(oExcel)
```

Herda os métodos de configuração (`SetTitulo`, `SetLegenda`, `SetGrade`, `Insert`) da classe base [`Chart`](https://github.com/saulogm/advpl-excel/wiki/Graficos).

***
## Como funciona

O `ChartCombo` contém **gráficos membros** (somente `ChartBar`, `ChartLine` ou `ChartArea`, sem 3D) criados com `New(oExcel)` — o vínculo registra o objeto para limpeza no `Destroy()` do Excel. Outros tipos ou gráficos 3D geram `UserException` no `AddChart`.  
Cada membro é adicionado ao Combo com `AddChart`, informando se deve usar o **eixo secundário** (direita).

As séries são adicionadas **diretamente nos membros** (não no Combo).

***
## Métodos específicos

---

### AddChart
:AddChart(oChart, lEixoSecundario)<br>
Adiciona um gráfico membro ao combo.

| Parâmetro | Tipo | Descrição | Obrigatório | Obs |
|-----------|------|-----------|-------------|-----|
| oChart | objeto | Instância de `ChartBar`, `ChartLine` ou `ChartArea` (sem 3D) criada com `New(oExcel)` | X | |
| lEixoSecundario | lógico | `.T.` usa o eixo de valores secundário (direita) | | Default `.F.` |

**Retorno:** objeto - o próprio gráfico membro informado

***
## Exemplos

**Colunas + Linha com eixo secundário:**
```advpl
Local oColunas := custom.excel.chart.ChartBar():New(oExcel)	// Membros criados com New(oExcel) - liberados no Destroy() do Excel
Local oLinha   := custom.excel.chart.ChartLine():New(oExcel)
Local oCombo   := custom.excel.chart.ChartCombo():New(oExcel)

// Séries adicionadas nos membros
oColunas:AddSerie("Vendas",   "Dados!$B$2:$B$7", "Dados!$A$2:$A$7")
oColunas:AddSerie("Meta",     "Dados!$C$2:$C$7", "Dados!$A$2:$A$7")
oLinha:AddSerie("Crescimento","Dados!$D$2:$D$7", "Dados!$A$2:$A$7")
oLinha:SetMarcador(.T.)

// Configuração do combo
oCombo:SetTitulo("Vendas e Crescimento")
oCombo:AddChart(oColunas, .F.)  // Eixo esquerdo (principal)
oCombo:AddChart(oLinha,   .T.)  // Eixo direito (secundário)
oCombo:Insert(1, 9, 20, 19)
```

**Área + Linha (mesmo eixo):**
```advpl
Local oArea  := custom.excel.chart.ChartArea():New(oExcel)
Local oLinha := custom.excel.chart.ChartLine():New(oExcel)
Local oCombo := custom.excel.chart.ChartCombo():New(oExcel)
oArea:AddSerie("Volume",    "Dados!$B$2:$B$7", "Dados!$A$2:$A$7")
oLinha:AddSerie("Tendência","Dados!$C$2:$C$7", "Dados!$A$2:$A$7")

oCombo:SetTitulo("Volume e Tendência")
oCombo:AddChart(oArea,  .F.)
oCombo:AddChart(oLinha, .F.) // Mesmo eixo
oCombo:Insert(1, 9, 16, 17)
```

### Obs
- Somente `ChartBar`, `ChartLine` e `ChartArea` podem ser membros de um combo; outros tipos (pizza, rosca, dispersão etc.) ou membros com `Set3D(.T.)` geram `UserException` no `AddChart`.
- O eixo secundário só é gerado quando pelo menos um membro tiver `lEixoSecundario = .T.`.
- A legenda é controlada pelo Combo, não pelos membros.
