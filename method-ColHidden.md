# ColHidden
:ColHidden(nColuna,lHidden)<br>
Oculta ou reexibe uma coluna da planilha atual

***
### Parâmetros
| Parâmetro | Tipo | Descrição | Obrigatório | Obs |
|-----------|------|-----------|-------------|-----|
| nColuna | numérico | Número da coluna | X | |
| lHidden | lógico | .T. oculta / .F. reexibe a coluna | | Default .T. |

### Retorno
Nulo

### Exemplo
```advpl
Local oExcel := custom.excel.Xlsx():New("TstYExcel",,"A")
oExcel:ADDPlan()
oExcel:Pos(1,6):SetValue("Coluna oculta")
oExcel:ColHidden(6)  //Oculta a coluna F
oExcel:Save(GetTempPath())
oExcel:OpenApp()
oExcel:Close()
```
