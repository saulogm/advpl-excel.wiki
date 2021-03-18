# New
:New(NomeArquivo,cFileOpen)

***
### Parâmetros 
* NomeArquivo - Nome do arquivo sem extensão para geração. Opcional
* cFileOpen - Caminho completo do arquivo para editar ou ler. Opcional

***
### Retorno
self - Objeto instanciado 

### Exemplos
Criar novo arquivo
```advpl
Local oExcel := YExcel():new("NovoArquivo")
oExcel:ADDPlan() //Cria Planinha
oExcel:Pos(1,1):SetValue("Olá Mundo") //Escreve
oExcel:Save()    //Salvar
oExcel:OpenApp() //Abrir Excel
oExcel:Close()   //Fechar e limpar objeto
```

Abrir arquivo
```advpl
Local oExcel := YExcel():new(,"C:\temp\modelo.xlsx")
oExcel:ADDPlan() //Cria Planinha
oExcel:Pos(1,1):SetValue("Olá Mundo") //Altera conteúdo
oExcel:Save()    //Salvar
oExcel:OpenApp() //Abrir Excel
oExcel:Close()   //Fechar e limpar objeto
```