# ColTam
:ColTam(nLinha,nLinha2)<br>
Retorna a coluna mínima e a coluna máxima com valores em um intervalo de linhas da planilha atual

***
### Parâmetros
| Parâmetro | Tipo | Descrição | Obrigatório | Obs |
|-----------|------|-----------|-------------|-----|
| nLinha | numérico | Linha inicial | X | |
| nLinha2 | numérico | Linha final | | Default = nLinha |

### Retorno
Array - {ColunaIni,ColunaFim}

### Exemplo
```advpl
Local aCol
Local nColuna
Local oExcel := custom.excel.Xlsx():New(cFileOpen="C:\temp\dados.xlsx") //Abre arquivo existente
aCol := oExcel:ColTam(1) //Menor e maior coluna com valores na linha 1
For nColuna := aCol[1] to aCol[2]
	ConOut( oExcel:Pos(1,nColuna):GetString() )
Next
oExcel:Close()
```

### Obs
Não disponível quando o arquivo foi criado com o tipo "A" (arquivo, gravação direta em disco) - nesse modo os dados não ficam disponíveis para consulta.<br>
Veja também [LinTam](https://github.com/saulogm/advpl-excel/wiki/method-LinTam).
