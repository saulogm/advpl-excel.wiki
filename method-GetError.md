# GetError
:GetError()<br>
Retorna a descrição detalhada do último erro ocorrido durante a execução do método [`Open`](https://github.com/saulogm/advpl-excel/wiki/method-Open).

Método da classe `Xlsx`.

***
### Retorno
Caractere — Mensagem com a descrição do erro capturado na tentativa de abertura e descompactação do arquivo. Se a abertura foi realizada com sucesso, retorna uma string vazia `""`.

***
### Exemplos

```advpl
Local oExcel := custom.excel.Xlsx():New()
If !oExcel:Open("C:\temp\relatorio.xlsx", "senha_incorreta")
    Alert("Erro na abertura: " + oExcel:GetError())
EndIf
oExcel:Close()
```

***
### Obs
Este método é útil para diagnosticar problemas comuns como arquivo não encontrado, falha de descompactação no servidor ou senha incorreta/não fornecida para arquivos criptografados.
