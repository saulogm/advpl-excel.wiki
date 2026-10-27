# Save2Json
:Save2Json(cLocal, oDados)<br>
Grava os dados das planilhas em um arquivo **json** (UTF-8) e retorna o caminho do arquivo gerado. Funciona nos tipos `"A"`, `"M"` e `"B"`.

Fonte: `src/custom.excel.tlpp` (método da classe `Xlsx`) e `src/custom.excel.dados.tlpp` (classe `custom.excel.Dados`).

***
### Parâmetros
| Parâmetro | Tipo | Descrição | Obrigatório | Obs |
|-----------|------|-----------|-------------|-----|
| cLocal | caractere | Pasta no client (ex: `GetTempPath()`) ou pasta no servidor iniciando com `\` | | Padrão: `GetTempPath()`, ou `\` sem interface |
| oDados | objeto | Configuração criada com [NewDados](https://github.com/saulogm/advpl-excel/wiki/method-NewDados) | | Sem informar, usa a configuração padrão (modo registros, valor bruto) |

### Retorno
Caractere - caminho do arquivo `.json` gerado (mesmo nome do xlsx, com extensão `.json`)

### Estrutura - modo "registros" (padrão)
Um objeto por linha, com as chaves da linha de cabeçalho (primeira linha com valor, ou a informada em `SetLinhaCab`):
```json
{"arquivo":"Vendas","planilhas":[
{"nome":"Dados","indice":1,"linhaCab":1,"colunas":["Produto","Qtd","Data"],"dados":[
{"Produto":"Teclado","Qtd":10,"Data":"2026-10-27"},
{"Produto":"Mouse","Qtd":null,"Data":"2026-10-26"}
]}
]}
```
* Todos os registros têm todas as chaves; célula sem valor vira `null`. Linhas sem valor são ignoradas.
* Cabeçalho vazio vira a letra da coluna (`"C"`); cabeçalho repetido recebe sufixo (`"Chave_2"`).
* Valores: texto, número, `true`/`false`, data `"yyyy-mm-dd"`, data e hora `"yyyy-mm-ddThh:mm"`, hora `"hh:mm"`. Fórmulas gravam o valor calculado. Com `oDados:SetFormatado(.T.)` os valores viram o texto exibido no Excel (`"1.234,56"`, `"27/10/2026"`).

### Estrutura - modo "celulas"
`oDados:SetModoJson("celulas")` grava a lista de células com valor ou fórmula:
```json
{"arquivo":"Vendas","planilhas":[
{"nome":"Dados","indice":1,"celulas":[
{"ref":"A1","lin":1,"col":1,"valor":"Produto","tipo":"C","texto":"Produto"},
{"ref":"D2","lin":2,"col":4,"valor":899,"tipo":"N","texto":"899,00","formula":"B2*C2"}
]}
]}
```
`tipo`: `C` texto, `N` número, `D` data, `T` data e hora/hora, `L` lógico, `U` sem valor.

### Exemplo
```advpl
Local oExcel := custom.excel.Xlsx():New(cNomeFile = "Vendas", cTipo = "M")
oExcel:ADDPlan(cNome = "Dados")
oExcel:Pos(1,1):SetValue("Produto")
oExcel:Pos(1,2):SetValue("Qtd")
oExcel:Pos(2,1):SetValue("Teclado")
oExcel:Pos(2,2):SetValue(10)
oExcel:Save2Json("\temp\")      //\temp\Vendas.json no servidor
oExcel:Destroy()
FreeObj(oExcel)
```

### Obs
* Pode ser chamado **antes ou depois** do `Save()` e do `Save2Html()`, sempre antes do `Destroy()`/`Close()`. As regras do tipo `"A"` são as mesmas do [Save2Html](https://github.com/saulogm/advpl-excel/wiki/method-Save2Html) (`oExcel:lHtml` preserva os dados após o `Save`).
* O arquivo é gravado em streaming (não monta o json inteiro em memória).
* Exemplo completo em [Exemplo json e csv](https://github.com/saulogm/advpl-excel/wiki/Exemplo-json-csv).
<br>
