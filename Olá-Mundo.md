## Olá Mundo
```advpl
Local oExcel := YExcel():new()
oExcel:ADDPlan() 
oExcel:Cell(1,1,"Olá Mundo")
oExcel:Gravar(GetTempPath(),.T.,.T.)
```
