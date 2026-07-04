# DefBulkLine
:DefBulkLine(aCampos,xRegraStyle,lMontarLin)<br>
Cria a definição da linha para o preenchimento em massa (bulk) a partir das colunas definidas pelo [BulkNewField](https://github.com/saulogm/advpl-excel/wiki/method-BulkNewField)

***
### Parâmetros
| Parâmetro | Tipo | Descrição | Obrigatório | Obs |
|-----------|------|-----------|-------------|-----|
| aCampos | array | Array com as definições de colunas criadas pelo BulkNewField | X | |
| xRegraStyle | array | Regra para formatação dinâmica de linhas - `oExcel:NewRuleLine(...):GetArray()` | | |
| lMontarLin | lógico | Se vai avaliar a montagem linha a linha | | |

### Retorno
Nulo

### Exemplo
```advpl
Local aCampos := {}
Local oExcel  := custom.excel.Xlsx():New("Pasta1")
Local oBordas := oExcel:NewStyle():Setborder(oExcel:Borda("ALL"))
oExcel:ADDPlan()
AADD(aCampos,oExcel:BulkNewField(nColuna=1,cTipo="C",oStyle=oBordas))
AADD(aCampos,oExcel:BulkNewField(nColuna=2,cTipo="N",oStyle=oBordas))
oExcel:DefBulkLine(aCampos)
//A partir daqui usar SetValueBulk/SetBulkLine/FlushBulk
```

### Obs
Após o DefBulkLine, preencha com [SetValueBulk](https://github.com/saulogm/advpl-excel/wiki/method-SetValueBulk), feche cada linha com [SetBulkLine](https://github.com/saulogm/advpl-excel/wiki/method-SetBulkLine) e grave com [FlushBulk](https://github.com/saulogm/advpl-excel/wiki/method-FlushBulk).
