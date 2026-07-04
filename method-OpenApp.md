# OpenApp
:OpenApp()<br>
Abre o arquivo gerado no aplicativo padrão (Excel/LibreOffice). Deve ser chamado após o [Save](https://github.com/saulogm/advpl-excel/wiki/method-Save).

***
### Parâmetros
Não possui parâmetros

### Retorno
Nulo

***
## Close
:Close()<br>
Fecha o arquivo, libera os objetos internos e remove os arquivos temporários criados no servidor. **Deve sempre ser chamado ao final do processamento**, mesmo quando não há Save (ex: leitura).

### Parâmetros
Não possui parâmetros

### Exemplo
```advpl
Local oExcel := custom.excel.Xlsx():New(cNomeFile="TstYExcel",cTipo="A")
oExcel:ADDPlan()
oExcel:Pos(1,1):SetValue("Olá Mundo")
oExcel:Save(GetTempPath()) //Salvar
oExcel:OpenApp()           //Abrir no Excel
oExcel:Close()             //Fechar e limpar objeto
```

### Obs
Quando a instância foi criada com tipo "B" (banco de dados), o Close também elimina as tabelas temporárias.
