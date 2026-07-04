## Olá Mundo
```advpl
Local oExcel := custom.excel.Xlsx():New()
oExcel:ADDPlan() //Cria Planilha
oExcel:Pos(1,1):SetValue("Olá Mundo") //Escreve
oExcel:Save()    //Salvar
oExcel:OpenApp() //Abrir Excel
oExcel:Close()   //Fechar e limpar objeto
```
