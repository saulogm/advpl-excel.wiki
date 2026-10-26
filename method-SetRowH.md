# SetRowH
:SetRowH(nHeight,nLinha,nLinha2)<br>
Define a altura de uma linha ou intervalo de linhas. Se linha inicial/final não forem informadas, a altura vale para as próximas linhas criadas.

***
### Parâmetros
| Parâmetro | Tipo | Descrição | Obrigatório | Obs |
|-----------|------|-----------|-------------|-----|
| nHeight | numérico | Altura da linha | X | |
| nLinha | numérico | Linha inicial a ser alterada | | Se omitido, aplica às próximas linhas criadas |
| nLinha2 | numérico | Linha final a ser alterada | | |

> No modo arquivo (`cTipo="A"`, gravação sequencial), chame `SetRowH` com linha informada **antes** de gravar as linhas do intervalo; informar uma linha já gravada gera erro. Linhas do intervalo que não receberem células são gravadas vazias, com a altura definida.

### Retorno
Nulo

### Exemplo
```advpl
Local oExcel := custom.excel.Xlsx():New(cNomeFile="TstYExcel",cTipo="A")
oExcel:ADDPlan()
oExcel:SetdefaultRowHeight(12.75)  //Altura padrão das linhas não informadas
oExcel:SetRowH(nHeight=30.75,nLinha=3)   //Define a altura da linha 3
oExcel:SetRowH(nHeight=20,nLinha=13,nLinha2=18)  //Define a altura das linhas 13 a 18
oExcel:Pos(3,1):SetValue("Texto grande para quebra em linhas")
oExcel:Save(GetTempPath())
oExcel:OpenApp()
oExcel:Close()
```

***
## SetdefaultRowHeight
:SetdefaultRowHeight(nHeight)<br>
Define a altura padrão de todas as linhas da planilha atual que não tiveram altura definida individualmente.

### Parâmetros
| Parâmetro | Tipo | Descrição | Obrigatório | Obs |
|-----------|------|-----------|-------------|-----|
| nHeight | numérico | Altura padrão da linha | | Default 15 |
