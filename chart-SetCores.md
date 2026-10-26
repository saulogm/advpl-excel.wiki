# SetCores (Chart)
:SetCores(cFundo, cTexto, cGrade)<br>
Define as cores do gráfico: fundo, textos e linhas de grade. Útil para dashboards em tema escuro, em que o gráfico branco padrão destoa da planilha.

- **Fundo**: preenchimento da área do gráfico (`c:chartSpace/c:spPr`), sem borda; a área de plotagem fica transparente.
- **Texto**: cor padrão de todos os textos (`c:chartSpace/c:txPr`): título, legenda, rótulos dos eixos e rótulos de dados.
- **Grade**: cor das linhas de grade principais do eixo de valores.

Parâmetro vazio mantém o padrão do Excel, então os gráficos que não chamam o método não mudam.
O [`Save2Html`](https://github.com/saulogm/advpl-excel/wiki/method-Save2Html) aplica as mesmas cores no gráfico do HTML.

Método disponível em todos os tipos de gráfico (classe base `Chart`). Na combinação ([`ChartCombo`](https://github.com/saulogm/advpl-excel/wiki/chart-ChartCombo)) chame no gráfico combinado, não nos membros.

***
### Parâmetros
| Parâmetro | Tipo | Descrição | Obrigatório | Obs |
|-----------|------|-----------|-------------|-----|
| cFundo | caractere | Cor de fundo RGB ou ARGB (ex: `"1E293B"` ou `"FF1E293B"`) | | Default `""` (padrão do Excel) |
| cTexto | caractere | Cor dos textos RGB ou ARGB | | Default `""` (padrão do Excel) |
| cGrade | caractere | Cor das linhas de grade RGB ou ARGB | | Default `""` (padrão do Excel) |

No formato ARGB o canal alfa é descartado.

### Retorno
Objeto — self (permite encadeamento)

***
### Exemplo
```advpl
//Gráfico de colunas em tema escuro
oGraf := oExcel:NewChart("col")
oGraf:SetTitulo("Faturamento mensal")
oGraf:SetCores(cFundo = "1E293B", cTexto = "E2E8F0", cGrade = "334155")
oGraf:AddSerie(cNome = "Faturamento", cRefVal = "Dashboard!$C$32:$C$43", cRefCat = "Dashboard!$B$32:$B$43", cCor = "FF38BDF8")
oGraf:Insert(nLinha = 11, nColuna = 2, nLinha2 = 28, nColuna2 = 8)

//Só o fundo e o texto (rosca não tem grade)
oRosca := oExcel:NewChart("doughnut")
oRosca:SetCores(cFundo = "1E293B", cTexto = "E2E8F0")
```

Veja o [Exemplo Dashboard](https://github.com/saulogm/advpl-excel/wiki/Exemplo-dashboard) para um painel completo em tema escuro.
