# AddFmt
:AddFmt(cformatCode,nNumFmtId)<br>
Cria um formato de número personalizado ou altera um existente. O id retornado é usado no `SetnumFmt` do [NewStyle](https://github.com/saulogm/advpl-excel/wiki/method-newstyle).

***
### Parâmetros
| Parâmetro | Tipo | Descrição | Obrigatório | Obs |
|-----------|------|-----------|-------------|-----|
| cformatCode | caractere | Código do formato personalizado (sintaxe de formato do Excel) | X | |
| nNumFmtId | numérico | numFmtId de um formato existente para alteração | | Se omitido, cria um novo |

### Retorno
Numérico - numFmtId do formato criado/alterado

### Exemplo
```advpl
Local oExcel := custom.excel.Xlsx():New(cNomeFile="TstYExcel",cTipo="A")
oExcel:ADDPlan()
//Data no formato mês-ano
oExcel:Pos(1,1):SetValue(date()):SetStyle(oExcel:NewStyle():SetnumFmt(oExcel:AddFmt("[$-pt-BR]mmm-aaa;@")))
//Hora no formato hh:mm:ss
oExcel:Pos(1,2):SetDateTime(dDate=CTOD(""),cTime="10:30:00"):SetStyle(oExcel:NewStyle():SetnumFmt(oExcel:AddFmt("hh:mm:ss;@")))
oExcel:Save(GetTempPath())
oExcel:OpenApp()
oExcel:Close()
```

### Obs
Para formatos numéricos comuns (decimais, milhar, prefixo, cores) utilize o gerador [AddFmtNum](https://github.com/saulogm/advpl-excel/wiki/method-AddFmtNum), que monta o formatCode automaticamente.<br>
Formatos padrão do Excel também podem ser usados diretamente pelo id (ex: 44 = moeda contábil) sem precisar do AddFmt.
