# New
:New(cNomeFile,cFileOpen,cTipo)<br>
Construtor da classe `custom.excel.Xlsx` (fonte `src/custom.excel.tlpp`)

***
### Parâmetros
| Parâmetro | Tipo | Descrição | Obrigatório | Obs |
|-----------|------|-----------|-------------|-----|
| cNomeFile | caractere | Nome do arquivo sem extensão para geração | | Se omitido, gera um nome automático |
| cFileOpen | caractere | Caminho completo de um arquivo existente para editar ou ler | | Tenta abrir o arquivo automaticamente (chama o método [`Open`](https://github.com/saulogm/advpl-excel/wiki/method-Open)) |
| cTipo | caractere | Tipo de processamento (tabela abaixo) | | Default "A" |

### Tipos de processamento (cTipo)
| Tipo | Descrição |
|------|-----------|
| "A" | Arquivo - grava os dados diretamente em disco no servidor (padrão). Mais leve em memória, porém não permite consultar dados já gravados ([GetValue](https://github.com/saulogm/advpl-excel/wiki/method-getvalue), [LinTam](https://github.com/saulogm/advpl-excel/wiki/method-LinTam), [ColTam](https://github.com/saulogm/advpl-excel/wiki/method-ColTam)) |
| "M" | Memória - mantém os dados em memória, permitindo leitura e alteração das células |
| "B" | Banco de dados - usa tabelas temporárias, indicado para volumes muito grandes (uso com [bulk](https://github.com/saulogm/advpl-excel/wiki/Exemplo-bulk)) |

### Retorno
Objeto - self (instância da classe)

***
### Exemplos
Criar novo arquivo
```advpl
Local oExcel := custom.excel.Xlsx():New("NovoArquivo")
oExcel:ADDPlan() //Cria Planilha
oExcel:Pos(1,1):SetValue("Olá Mundo") //Escreve
oExcel:Save()    //Salvar
oExcel:OpenApp() //Abrir Excel
oExcel:Close()   //Fechar e limpar objeto
```

Abrir arquivo existente (não protegido por senha)
```advpl
Local oExcel := custom.excel.Xlsx():New(cFileOpen="C:\temp\modelo.xlsx")
oExcel:SetPlanAt(1) //Posiciona na primeira planilha
oExcel:Pos(1,1):SetValue("Olá Mundo") //Altera conteúdo
oExcel:Save()    //Salvar
oExcel:OpenApp() //Abrir Excel
oExcel:Close()   //Fechar e limpar objeto
```

Criar em banco de dados temporário (grandes volumes)
```advpl
Local oExcel := custom.excel.Xlsx():New(cNomeFile="Relatorio",cTipo="B")
```

***
### Obs
- Com `using namespace custom.excel` no início do fonte, a instância pode ser criada como `Xlsx():New(...)`.
- A classe legada `YExcel` (fonte `src/YEXCEL.prw`) continua funcionando como herança de `custom.excel.Xlsx`.
- **Arquivos Protegidos por Senha:** Se o arquivo existente fornecido em `cFileOpen` exigir senha para abertura, o construtor disparará uma exceção orientando a instanciar a classe vazia e utilizar explicitamente o método [`Open(cArquivo, cSenha)`](https://github.com/saulogm/advpl-excel/wiki/method-Open).
