# SetValueBulk
:SetValueBulk(xValor,cFormula)<br>
Adiciona o valor da próxima coluna na linha em preenchimento em massa (bulk). Os valores são atribuídos na ordem das colunas definidas no [DefBulkLine](https://github.com/saulogm/advpl-excel/wiki/method-DefBulkLine).

***
### Parâmetros
| Parâmetro | Tipo | Descrição | Obrigatório | Obs |
|-----------|------|-----------|-------------|-----|
| xValor | caractere, numérico, lógico ou data | Valor da célula, conforme o tipo definido no [BulkNewField](https://github.com/saulogm/advpl-excel/wiki/method-BulkNewField) | X | |
| cFormula | caractere | Fórmula da célula (a coluna deve ter sido definida com lFormula=.T.) | | |

### Retorno
Nulo

### Exemplo
```advpl
oExcel:SetValueBulk("Linha 1")   //Coluna 1 - caractere
oExcel:SetValueBulk(100)         //Coluna 2 - numérico
oExcel:SetValueBulk(.T.)         //Coluna 3 - lógico
oExcel:SetValueBulk(Date())      //Coluna 4 - data
oExcel:SetBulkLine()             //Fecha a linha
```

### Obs
Veja o [Exemplo Preenchimento em massa (bulk)](https://github.com/saulogm/advpl-excel/wiki/Exemplo-bulk) com o fluxo completo.
