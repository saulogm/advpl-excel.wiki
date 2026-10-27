# Save2Csv
:Save2Csv(cLocal, oDados)<br>
Grava os dados em **csv**, um arquivo por planilha, e retorna os caminhos dos arquivos gerados. Funciona nos tipos `"A"`, `"M"` e `"B"`.

Fonte: `src/custom.excel.tlpp` (método da classe `Xlsx`) e `src/custom.excel.dados.tlpp` (classe `custom.excel.Dados`).

***
### Parâmetros
| Parâmetro | Tipo | Descrição | Obrigatório | Obs |
|-----------|------|-----------|-------------|-----|
| cLocal | caractere | Pasta no client (ex: `GetTempPath()`) ou pasta no servidor iniciando com `\` | | Padrão: `GetTempPath()`, ou `\` sem interface |
| oDados | objeto | Configuração criada com [NewDados](https://github.com/saulogm/advpl-excel/wiki/method-NewDados) | | Sem informar: separador `;`, UTF-8 com BOM e texto formatado |

### Retorno
Array - caminhos dos arquivos gerados. Com uma planilha o arquivo é `<nome>.csv`; com várias, `<nome>_<planilha>.csv` (caracteres inválidos no nome da planilha viram `_`).

### Conteúdo
* Da primeira linha com valor até a última; colunas de `A` até a última coluna usada. Linhas vazias intermediárias são mantidas.
* Campo com separador, aspas ou quebra de linha fica entre aspas, com as aspas duplicadas (RFC 4180). Fim de linha CRLF.
* **Texto formatado** (padrão): o valor como exibido no Excel, conforme o formato do estilo (`89,90`, `27/10/2026`, `VERDADEIRO`). Fórmulas gravam o valor calculado.
* **Valor bruto** (`oDados:SetFormatado(.F.)`): número com ponto (`89.9`), data `yyyy-mm-dd`, data e hora `yyyy-mm-ddThh:mm`, lógico `TRUE`/`FALSE`.
* Encoding padrão UTF-8 com BOM (abre com acentos no Excel). Outros: `oDados:SetEncoding("utf8")` ou `SetEncoding("cp1252")`.

### Exemplo
```advpl
Local oExcel := custom.excel.Xlsx():New(cNomeFile = "Vendas", cTipo = "M")
Local oDados
Local aCsv
oExcel:ADDPlan(cNome = "Dados")
oExcel:Pos(1,1):SetValue("Produto")
oExcel:Pos(1,2):SetValue("Preço")
oExcel:Pos(2,1):SetValue("Teclado")
oExcel:Pos(2,2):SetValue(89.9)

aCsv := oExcel:Save2Csv(GetTempPath())          //Vendas.csv: Produto;Preço / Teclado;89,9

oDados := oExcel:NewDados()
oDados:SetFormatado(.F.):SetSeparador(","):SetEncoding("utf8")
aCsv := oExcel:Save2Csv("\temp\", oDados)       //\temp\Vendas.csv: Produto,Preço / Teclado,89.9
oExcel:Destroy()
FreeObj(oExcel)
```

### Obs
* Pode ser chamado **antes ou depois** do `Save()`, `Save2Html()` e `Save2Json()`, sempre antes do `Destroy()`/`Close()`.
* Para gerar só algumas planilhas use `oDados:SetPlanilhas({1,"Resumo"})`.
* No WebApp cada arquivo é enviado ao navegador como um download.
<br>
