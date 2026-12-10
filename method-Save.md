# Save
:Save(cLocal)<br>
Grava o arquivo xlsx processado e retorna o caminho do arquivo gerado

***
### Parâmetros
| Parâmetro | Tipo | Descrição | Obrigatório | Obs |
|-----------|------|-----------|-------------|-----|
| cLocal | caractere | Local para gerar o arquivo no client (ex: `GetTempPath()`) | | Se omitido, gera no diretório padrão |

### Retorno
Caractere - local do arquivo gerado

### Exemplo
```advpl
Local oExcel := custom.excel.Xlsx():New(cNomeFile="TstYExcel",cTipo="A")
oExcel:ADDPlan()
oExcel:Pos(1,1):SetValue("Olá Mundo")
oExcel:Save(GetTempPath()) //Salva no temp do client
oExcel:OpenApp()           //Abre no Excel
oExcel:Close()             //Fecha e limpa o objeto
```

### Obs
Após o Save, chame [OpenApp](https://github.com/saulogm/advpl-excel/wiki/method-OpenApp) para abrir o arquivo e sempre finalize com Close para limpar os temporários.<br>
O método [Gravar](https://github.com/saulogm/advpl-excel/wiki/method-Gravar) (versão 1) equivale a Save + OpenApp + Close em uma única chamada.

### Limitação
A compactação do xlsx usa a função nativa `FZip`. Em servidor **Windows**, o `FZip` grava os caminhos internos do zip com `\` e o LibreOffice/OpenOffice não abre o arquivo gerado (o Excel abre). Em servidor Linux não há essa limitação. A chave `[GENERAL] LOCAL7ZIP` (7-Zip) não é mais usada.
