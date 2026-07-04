# showGridLines
:showGridLines(lView)<br>
Exibe ou oculta as linhas de grade da planilha atual

***
### Parâmetros
| Parâmetro | Tipo | Descrição | Obrigatório | Obs |
|-----------|------|-----------|-------------|-----|
| lView | lógico | .T. exibe / .F. oculta as linhas de grade | X | |

### Retorno
Nulo

### Exemplo
```advpl
Local oExcel := custom.excel.Xlsx():New(cNomeFile="TstYExcel",cTipo="A")
oExcel:ADDPlan(cNome="Tabela",cCor="0000FF")
oExcel:showGridLines(.F.) //Oculta as linhas de grade
oExcel:Pos(1,1):SetValue("Planilha sem linhas de grade")
oExcel:Save(GetTempPath())
oExcel:OpenApp()
oExcel:Close()
```
