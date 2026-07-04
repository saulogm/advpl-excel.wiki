# SetPagOrientation
:SetPagOrientation(cOrientation)<br>
Define a orientação do papel na impressão da planilha atual

***
### Parâmetros
| Parâmetro | Tipo | Descrição | Obrigatório | Obs |
|-----------|------|-----------|-------------|-----|
| cOrientation | caractere | Orientação: "default", "landscape" (paisagem) ou "portrait" (retrato) | | Default "default" |

### Retorno
Caractere - orientação aplicada

### Exemplo
```advpl
Local oExcel := custom.excel.Xlsx():New(cNomeFile="TstYExcel",cTipo="A")
oExcel:ADDPlan("Teste")
oExcel:SetPagOrientation("portrait") //Retrato
oExcel:Pos(1,1):SetValue("Olá Mundo")
oExcel:Save(GetTempPath())
oExcel:OpenApp()
oExcel:Close()
```

### Obs
As próximas planilhas criadas seguem a mesma orientação definida.
