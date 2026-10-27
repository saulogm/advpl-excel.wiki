Welcome to the advpl-excel wiki!

Biblioteca para geração e leitura de arquivos Excel (xlsx) no Protheus, sem depender do Excel instalado no servidor.

## Fontes (TLPP)
O fonte principal é o [src/custom.excel.tlpp](https://github.com/saulogm/advpl-excel/blob/master/src/custom.excel.tlpp), escrito em **TLPP** com o namespace `custom.excel`. A classe principal é a `Xlsx`:

Os **gráficos** são implementados no fonte [src/custom.excel.chart.tlpp](https://github.com/saulogm/advpl-excel/blob/master/src/custom.excel.chart.tlpp), com namespace `custom.excel.chart`.

A gravação em **html** ([Save2Html](https://github.com/saulogm/advpl-excel/wiki/method-Save2Html)) fica no fonte [src/custom.excel.html.tlpp](https://github.com/saulogm/advpl-excel/blob/master/src/custom.excel.html.tlpp), classe `custom.excel.Html`.

A gravação dos dados em **json** e **csv** ([Save2Json](https://github.com/saulogm/advpl-excel/wiki/method-Save2Json) e [Save2Csv](https://github.com/saulogm/advpl-excel/wiki/method-Save2Csv)) fica no fonte [src/custom.excel.dados.tlpp](https://github.com/saulogm/advpl-excel/blob/master/src/custom.excel.dados.tlpp), classe `custom.excel.Dados`.

```advpl
Local oExcel := custom.excel.Xlsx():New()
```

Com `using namespace custom.excel` no início do fonte, a instância pode ser criada como `Xlsx():New()`.

### Compatibilidade com a versão AdvPL (YExcel)
A classe legada `YExcel` continua funcionando: o fonte [src/YEXCEL.prw](https://github.com/saulogm/advpl-excel/blob/master/src/YEXCEL.prw) é um wrapper de compatibilidade que herda de `custom.excel.Xlsx` (assim como `YExcel_Style`, `YExcel_StyleRules` e `YExcel_Table`). Código existente com `YExcel():new()` não precisa ser alterado, mas recomenda-se usar a forma TLPP com namespace nos fontes novos.

## Primeiros passos
* [Olá Mundo](https://github.com/saulogm/advpl-excel/wiki/Ol%C3%A1-Mundo)
* [Exemplo Completo](https://github.com/saulogm/advpl-excel/blob/master/exemplo/tstyexcel.prw) (função tstyexcel)
* [Exemplo Ler xlsx](https://github.com/saulogm/advpl-excel/wiki/Exemplo-ler-planilha)
* [Exemplo Preenchimento com Query/Alias](https://github.com/saulogm/advpl-excel/wiki/Exemplo-query-alias)
* [Exemplo Preenchimento em massa (bulk)](https://github.com/saulogm/advpl-excel/wiki/Exemplo-bulk)
* [Exemplo Gráficos](https://github.com/saulogm/advpl-excel/wiki/Exemplo-graficos)
* [Exemplo Dashboard (tema escuro)](https://github.com/saulogm/advpl-excel/wiki/Exemplo-dashboard)
* [Exemplo Excel e Html](https://github.com/saulogm/advpl-excel/wiki/Exemplo-html)
* [Exemplo json e csv](https://github.com/saulogm/advpl-excel/wiki/Exemplo-json-csv)

A lista completa de métodos está na barra lateral.
