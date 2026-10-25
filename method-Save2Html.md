# Save2Html
:Save2Html(cLocal, oHtml)<br>
Grava os dados do Excel em um arquivo **html** e retorna o caminho do arquivo gerado. Cada planilha vira uma `<table>` dentro de uma aba, em um único arquivo autocontido (CSS e JavaScript embutidos).

Fonte: `src/custom.excel.tlpp` (método da classe `Xlsx`) e `src/custom.excel.html.tlpp` (classe `custom.excel.Html`).

***
### Parâmetros
| Parâmetro | Tipo | Descrição | Obrigatório | Obs |
|-----------|------|-----------|-------------|-----|
| cLocal | caractere | Pasta no client (ex: `GetTempPath()`) ou pasta no servidor iniciando com `\` | | Padrão: `GetTempPath()`, ou `\` sem interface |
| oHtml | objeto | Configuração criada com [NewHtml](https://github.com/saulogm/advpl-excel/wiki/method-NewHtml) | | Sem informar, usa a configuração padrão |

### Retorno
Caractere - caminho do arquivo `.html` gerado (mesmo nome do xlsx, com extensão `.html`)

### Exemplo
```advpl
Local oExcel := custom.excel.Xlsx():New(cNomeFile = "Vendas", cTipo = "M")
Local oHtml
oExcel:ADDPlan(cNome = "Dados")
oExcel:Pos(1,1):SetValue("Produto")
oExcel:Pos(1,2):SetValue("Qtd")
oExcel:Pos(2,1):SetValue("Teclado")
oExcel:Pos(2,2):SetValue(10)

oHtml := oExcel:NewHtml()
oHtml:SetColInput(xColuna = "B", cTipo = "number", nLinIni = 2)	//Coluna B editável

oExcel:Save(GetTempPath())                 //xlsx
oExcel:Save2Html(GetTempPath(), oHtml)     //html
oExcel:OpenApp()                           //Abre o último arquivo gerado
oExcel:Destroy()
FreeObj(oExcel)
```

### O que é convertido
| Recurso do Excel | No html |
|------------------|---------|
| Valores (texto, número, data, data/hora, lógico) | Texto formatado conforme o formato numérico do estilo (padrão pt-BR). O valor bruto fica em `data-v` |
| Fórmulas | Exibe o valor informado em `xValor` (o html não recalcula) |
| Estilos (fonte, cor, preenchimento, borda, alinhamento, quebra de texto) | Classe CSS `.sN` por estilo. Preenchimento degradê linear e "do centro" (`path`), recuo à esquerda/direita e texto girado (1 a 180 graus e vertical) |
| Texto maior que a célula | Ocupa as células vizinhas vazias, como no Excel (célula mesclada não transborda; alinhado à direita corta à esquerda) |
| Mesclagem | `colspan` / `rowspan` |
| Largura de coluna, coluna oculta, altura de linha, linha oculta | `<colgroup>` com largura fixa da tabela e altura padrão das linhas da planilha |
| Cor da aba (`tabColor`) | Aba do html na mesma cor |
| Linhas de grade (`showGridLines`) | Exibidas/ocultas (pode forçar com `oHtml:SetGrade()`) |
| Congelar painéis (`AddPane`) | Linhas/colunas fixas na rolagem |
| `AutoFilter` e filtro de tabela formatada | Botão no cabeçalho como no Excel: classificar, lista de valores com pesquisa, carga progressiva e "Selecionar Tudo" (árvore ano/mês/dia nas datas) e Filtros de Texto, Número ou Data conforme o tipo da coluna |
| Tabela formatada (`AddTabela`) | Cabeçalho, listras, bordas e linha de total nas cores do estilo (`TableStyleLight/Medium/Dark N`) |
| Agrupamento de linhas e colunas (`NivelLinha`, `SetColLevel`) | Barra lateral/superior com o botão +/- de cada grupo (como no Excel) e botões de nível (1, 2, 3...). Respeita grupos recolhidos e a posição do resumo (`summaryBelow`/`summaryRight`) |
| Formatação condicional | `cellIs` (todos os operadores), duplicados/exclusivos, período (`FormatCondTempo`), barra de dados (degradê) e conjunto de ícones. A prioridade vale entre todas as regras da planilha. Regras do tipo fórmula (`"FORMULA"`) não são avaliadas |
| Comentários | Dica (`title`) e marcador vermelho no canto da célula |
| Hyperlink interno | Link que troca de aba e destaca a célula de destino |
| Imagens (`ADDImg`/`Img`) | `<img>` embutida em base64 na posição da célula, com rotação (em 90/270 graus a área informada é a da imagem já girada, como no Excel) |
| Gráficos (`NewChart`/`Insert`) | Gráfico [Chart.js](https://www.chartjs.org/) na área do gráfico, com aparência próxima do Excel: cores do tema, grade, escala a partir de zero, rótulos de dados, colunas e pizza 3D, ações (candlestick), bolhas, pizza de pizza e combinado com eixo secundário. Usa os arrays da série (`aVal`, `aCat`...) ou lê as células da referência (`cRefVal`, `cRefCat`...). Superfície não é suportada |

### Obs
* Pode ser chamado **antes ou depois** do `Save()`, sempre antes do `Destroy()`/`Close()`.
* No tipo `"A"` (gravação em arquivo), o primeiro `Save`/`Save2Html` encerra a gravação: depois dele não é possível gravar células nem adicionar planilhas.
* O `Save2Html` pode ser chamado **depois** do `Save()` sem preparação: as linhas (tipo `"A"`) e as imagens ficam preservadas após o `Save` até o `Destroy` (propriedade `oExcel:lHtml`, padrão `.T.`). O [NewHtml](https://github.com/saulogm/advpl-excel/wiki/method-NewHtml) serve só para configurar o html.
* Para gerar só o xlsx e não guardar esses dados, defina `oExcel:lHtml := .F.` antes do `Save()`. Nesse caso, um `Save2Html` depois do `Save` não funciona no tipo `"A"` e não exibe as imagens.
* Os temporários ficam em `\tmpxls\` até o `Destroy()`/`Close()`: sempre finalize o objeto.
* `OpenApp()` abre o último arquivo gerado (xlsx ou html).
* O Chart.js é carregado pela URL `https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js` somente quando existe gráfico. Sem internet, use `oHtml:SetChartJs(cUrl)` com um caminho acessível ao navegador.
* O html é gravado em UTF-8. Os textos e blocos de código trabalham em CP-1252, como o restante do AdvPL.
<br>
