# LinTam
:LinTam(nColuna,nColuna2)<br>
Retorna a linha mínima e a linha máxima com valores na planilha atual

***
### Parâmetros
| Parâmetro | Tipo | Descrição | Obrigatório | Obs |
|-----------|------|-----------|-------------|-----|
| nColuna | numérico | Coluna inicial - considera apenas linhas com conteúdo no intervalo de colunas informado | | Somente no modo banco de dados |
| nColuna2 | numérico | Coluna final do intervalo | | Default = nColuna |

### Retorno
Array - {LinhaIni,LinhaFim}

### Exemplo
```advpl
Local aLin
Local nLinha
Local oExcel := custom.excel.Xlsx():New(cFileOpen="C:\temp\dados.xlsx") //Abre arquivo existente
aLin := oExcel:LinTam() //Menor e maior linha com valores
For nLinha := aLin[1] to aLin[2]
	ConOut( oExcel:Pos(nLinha,1):GetString() )
Next
oExcel:Close()
```

### Obs
Não disponível quando o arquivo foi criado com o tipo "A" (arquivo, gravação direta em disco) - nesse modo os dados não ficam disponíveis para consulta.<br>
Veja também [ColTam](https://github.com/saulogm/advpl-excel/wiki/method-ColTam).
