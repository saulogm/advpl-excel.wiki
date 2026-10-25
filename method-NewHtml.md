# NewHtml
:NewHtml()<br>
Cria o objeto de configuração do html (`custom.excel.Html`) usado no [Save2Html](https://github.com/saulogm/advpl-excel/wiki/method-Save2Html). Nele se define quais colunas viram input, os blocos de código que alteram o html por planilha, linha, coluna e célula, CSS/JavaScript adicionais e o envio por formulário.

Fonte: `src/custom.excel.html.tlpp` — classe `custom.excel.Html`.

***
### Retorno
Objeto - `custom.excel.Html`. É liberado pelo `Destroy()` do Excel (não chame `FreeObj` nele).

### Métodos do objeto Html
Todos retornam o próprio objeto (permitem encadear).

| Método | Descrição |
|--------|-----------|
| `SetTitulo(cTitulo)` | Título da página (`<title>`). Padrão: nome do arquivo |
| `SetColInput(xColuna, cTipo, nLinIni, nLinFim, nPlanilha, cNome, lSomenteLeitura, aOpcoes)` | Exibe as células da coluna como input (ver abaixo) |
| `SetBlocoPlanilha(bBloco)` | Bloco executado antes de cada planilha |
| `SetBlocoLinha(bBloco)` | Bloco executado em cada linha |
| `SetBlocoColuna(xColuna, bBloco, nPlanilha)` | Bloco executado em cada célula da coluna |
| `SetBlocoCelula(bBloco)` | Bloco executado em cada célula |
| `AddCss(cCss)` | CSS adicional (depois do CSS padrão, pode sobrescrevê-lo) |
| `AddScript(cScript)` | JavaScript adicional (executado depois do script padrão) |
| `AddHead(cHtml)` | HTML adicional dentro do `<head>` |
| `SetAction(cUrl, cMetodo, cTxtBotao)` | Coloca as planilhas em um `<form>` com botão de envio |
| `SetChartJs(cUrl)` | URL do Chart.js (padrão: CDN jsdelivr, versão 4.4.1) |
| `SetAbas(lAbas)` | `.T.` (padrão) uma aba por planilha; `.F.` todas em sequência |
| `SetPlanilhas(aPlanilhas)` | Gera somente as planilhas informadas (número ou nome) |
| `SetGrade(lGrade)` | Força exibir/ocultar as linhas de grade (padrão: conforme a planilha) |
| `SetLarguraAuto(lAuto)` | Colunas com largura pelo conteúdo (a largura do Excel vira largura mínima) |

***
### SetColInput
| Parâmetro | Tipo | Descrição | Obs |
|-----------|------|-----------|-----|
| xColuna | numérico/caractere | Número da coluna, letra (`"B"`) ou nome da coluna/campo de uma tabela formatada | |
| cTipo | caractere | `auto`, `text`, `number`, `date`, `datetime`, `checkbox`, `select`, `textarea` | `auto`: pelo tipo do valor (número→number, data→date, lógico→checkbox, demais→text) |
| nLinIni | numérico | Linha inicial | Padrão 1; em coluna de tabela formatada, a primeira linha de dados |
| nLinFim | numérico | Linha final | Padrão até o fim; em coluna de tabela formatada, a última linha de dados (sem a linha de total) |
| nPlanilha | numérico | Planilha | Padrão: planilha atual do Excel; `0` = todas |
| cNome | caractere | Atributo `name` | Padrão: referência da célula (`B3`). Informado, vira `cNome_linha` (ex: `qtd_3`) |
| lSomenteLeitura | lógico | Input somente leitura | |
| aOpcoes | array | Opções do select: `{"A","B"}` ou `{{"valor","texto"},...}` | |

***
### Blocos de código
Os blocos recebem um **Json** que pode ser alterado. Textos em CP-1252; os campos `antes`, `depois` e `html` são HTML sem escape.

**SetBlocoPlanilha** — `Eval(bBloco, jPlan, nPlanilha, oExcel)`

| Campo | Descrição |
|-------|-----------|
| `titulo` | Título exibido acima da tabela (padrão vazio) |
| `antes` / `depois` | HTML antes/depois da tabela |
| `class` / `attr` | Classe e atributos (Json) do `<section>` da planilha |
| `ignorar` | `.T.` não gera a planilha |

**SetBlocoLinha** — `Eval(bBloco, jLin, nLinha, nPlanilha, oExcel)`

| Campo | Descrição |
|-------|-----------|
| `class` / `style` / `attr` | Classe, estilo e atributos (Json) do `<tr>` |
| `antes` / `depois` | HTML antes/depois do `<tr>` (ex: linhas extras) |
| `ignorar` | `.T.` não gera a linha |

**SetBlocoCelula** e **SetBlocoColuna** — `Eval(bBloco, jCel, nLinha, nColuna, nPlanilha, oExcel)` (o bloco da coluna executa depois do bloco da célula)

| Campo | Descrição |
|-------|-----------|
| `valor` | Valor da célula (caractere, numérico, lógico, data). Data e hora vêm como número serial do Excel |
| `tipo` | `C`, `N`, `L`, `D` (data), `T` (data e hora/hora), `U` (vazia) |
| `texto` | Texto formatado que será exibido |
| `html` | Se informado, substitui todo o conteúdo da célula |
| `formula` / `estilo` / `ref` | Fórmula, id do estilo e referência (`B3`) |
| `tag` | Tag da célula (padrão `td`) |
| `class` / `style` / `attr` | Classe, estilo e atributos (Json) da célula. `attr` já contém `data-v`, `colspan`, `rowspan`, `title` quando existirem |
| `input` | Json do input (`tipo`, `nome`, `somenteLeitura`, `opcoes`) quando a coluna é input. Pode ser criado ou removido (`jCel["input"] := nil`) no bloco |
| `antes` / `depois` | HTML antes/depois do conteúdo, dentro da célula |
| `ignorar` | `.T.` gera a célula vazia |

***
### JavaScript disponível no html (`window.xlsxHtml`)
| Função | Descrição |
|--------|-----------|
| `getDados()` | Valores dos inputs: `{"Planilha":[{lin,col,ref,nome,valor},...]}` |
| `valor(td)` | Valor de uma célula (input, `data-v` ou texto) |
| `valores("Plan!A1:B5")` / `celulas("A1:B5", secao)` | Valores / elementos de um intervalo |
| `mostra(nome ou número)` | Exibe a aba da planilha |
| `colNum("AB")` / `colLetra(28)` | Conversão de coluna |

O evento `xlsxhtml:pronto` é disparado no `document` ao final da inicialização (`e.detail` = `xlsxHtml`). Com `SetAction`, o campo oculto `xh_dados` é preenchido com `JSON.stringify(getDados())` no envio do formulário, além dos campos de cada input.

### Exemplo
```advpl
oHtml := oExcel:NewHtml()
oHtml:SetTitulo("Pedido de compra")
oHtml:SetColInput(xColuna = "Quantidade", cTipo = "number")	//Coluna da tabela formatada
oHtml:SetColInput(xColuna = 6, cTipo = "select", nLinIni = 2, aOpcoes = {{"A","Aprovado"},{"R","Reprovado"}})
oHtml:SetBlocoLinha({|jLin,nLinha,nPlanilha,oExcel| If(nLinha%2==0, jLin["class"] := "par", nil) })
oHtml:SetBlocoColuna(xColuna = "D", bBloco = {|jCel| If(jCel["tipo"]=="N" .and. jCel["valor"]<0, jCel["style"] += ";color:red", nil) })
oHtml:SetBlocoCelula({|jCel,nLinha,nColuna| If(nColuna==1 .and. nLinha>1, jCel["html"] := '<b>'+jCel["texto"]+'</b>', nil) })
oHtml:AddCss("tr.par td{background:#f7f7f7}")
oHtml:SetAction(cUrl = "https://meuservidor/rest/pedido")
oExcel:Save2Html(GetTempPath(), oHtml)
```
<br>
