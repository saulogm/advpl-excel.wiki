# GetPlanAt
:GetPlanAt(cRet)<br>
Retorna qual planilha (aba) está em edição no momento

***
### Parâmetros
| Parâmetro | Tipo | Descrição | Obrigatório | Obs |
|-----------|------|-----------|-------------|-----|
| cRet | caractere | "1"=Retorna o índice da planilha<br>"2"=Retorna o nome da planilha | | Default "1" |

### Retorno
Numérico (índice da planilha atual) quando cRet="1" ou caractere (nome da planilha atual) quando cRet="2"

### Exemplo
```advpl
Local oExcel := custom.excel.Xlsx():New(cNomeFile="TstYExcel",cTipo="A")
oExcel:ADDPlan("Vendas")
ConOut( oExcel:GetPlanAt() )    //Retorna 1
ConOut( oExcel:GetPlanAt("2") ) //Retorna "Vendas"
oExcel:Close()
```

### Obs
Veja também [SetPlanAt](https://github.com/saulogm/advpl-excel/wiki/method-SetPlanAt) e [LenPlanAt](https://github.com/saulogm/advpl-excel/wiki/method-LenPlanAt).
