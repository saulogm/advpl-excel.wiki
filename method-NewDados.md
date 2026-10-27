# NewDados
:NewDados()<br>
Cria a configuração (`custom.excel.Dados`) usada no [Save2Json](https://github.com/saulogm/advpl-excel/wiki/method-Save2Json) e no [Save2Csv](https://github.com/saulogm/advpl-excel/wiki/method-Save2Csv). Os métodos de configuração retornam o próprio objeto e podem ser encadeados.

Fonte: `src/custom.excel.dados.tlpp`.

***
### Retorno
Objeto - `custom.excel.Dados`. Não chame `FreeObj` nele: o `Destroy()` do Excel libera.

### Métodos
| Método | Descrição | Padrão |
|--------|-----------|--------|
| SetPlanilhas(aPlanilhas) | Planilhas a gerar, por número ou nome | Todas |
| SetLinhaCab(nLinha) | Linha de cabeçalho do json "registros"; as linhas anteriores são ignoradas | 0 = primeira linha com valor |
| SetModoJson(cModo) | `"registros"` (um objeto por linha) ou `"celulas"` (lista de células) | `"registros"` |
| SetFormatado(lFormatado) | `.T.` texto formatado como no Excel; `.F.` valor bruto | csv formatado, json valor bruto |
| SetSeparador(cSeparador) | Separador do csv (`";"`, `","`, `Chr(9)`...) | `";"` |
| SetEncoding(cEncoding) | Encoding do csv: `"utf8bom"`, `"utf8"` ou `"cp1252"`. O json é sempre UTF-8 | `"utf8bom"` |

### Exemplo
```advpl
oDados := oExcel:NewDados()
oDados:SetPlanilhas({"Vendas"}):SetLinhaCab(3)
oExcel:Save2Json("\temp\", oDados)
oDados:SetFormatado(.F.):SetSeparador(",")
oExcel:Save2Csv("\temp\", oDados)
```
<br>
