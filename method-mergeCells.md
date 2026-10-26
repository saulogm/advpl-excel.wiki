# mergeCells
:mergeCells(nLinha,nColuna,nLinha2,nColuna2)<br>
Mescla um intervalo de células da planilha atual

***
### Parâmetros
| Parâmetro | Tipo | Descrição | Obrigatório | Obs |
|-----------|------|-----------|-------------|-----|
| nLinha | numérico | Linha inicial | X | |
| nColuna | numérico | Coluna inicial | X | |
| nLinha2 | numérico | Linha final | X | |
| nColuna2 | numérico | Coluna final | X | |

### Retorno
Nulo

### Exemplo
```advpl
Local oExcel     := custom.excel.Xlsx():New(cNomeFile="TstYExcel",cTipo="A")
Local nPosCor    := oExcel:CorPreenc("FF0000FF")
Local nPosFont1  := oExcel:AddFont(nTamanho=20,xCorRGB="FFFFFFFF",cNome="Arial",cfamily="2")
Local oAlinhamento := oExcel:Alinhamento(cHorizontal="center",cVertical="center")
Local oPosStyle  := oExcel:NewStyle():Setfont(nPosFont1):Setfill(nPosCor):SetaValores({oAlinhamento})
oExcel:ADDPlan()
oExcel:Pos(1,1):SetValue("TESTE EXCEL"):SetStyle(oPosStyle)
oExcel:mergeCells(nLinha=1,nColuna=1,nLinha2=2,nColuna2=6) //Mescla as células A1:F2
oExcel:Save(GetTempPath())
oExcel:OpenApp()
oExcel:Close()
```

### Obs
O valor e o estilo devem ser definidos na primeira célula do intervalo (canto superior esquerdo). As demais células do intervalo recebem automaticamente o mesmo estilo, para que bordas e preenchimento apareçam em toda a área mesclada:

- **Modo `"A"` (arquivo):** as células do intervalo são gravadas vazias, com o estilo da primeira, à medida que o posicionamento passa por elas. Assim é possível continuar gravando as colunas à direita e as linhas seguintes depois do `mergeCells`. Chame o `mergeCells` antes de chegar na primeira célula ou enquanto ela está posicionada; o estilo pode ser aplicado antes ou depois do `mergeCells`. Células do intervalo já gravadas antes do `mergeCells` não são alteradas, e as linhas gravadas em massa (`SetValueBulk`/`Alias2Tab`) não recebem o preenchimento.
- **Modos `"M"` (memória) e `"B"` (banco):** o estilo da primeira célula é copiado no `mergeCells`; aplique o estilo antes. No modo `"M"`, se as células criadas ficarem fora de ordem (já havia células à direita ou linhas abaixo), o `Save` reorganiza o xml da planilha, o que é mais lento em planilhas grandes: prefira mesclar logo depois de gravar a primeira célula.

As mesclagens são gravadas de uma vez no `Save`, com custo constante por mesclagem (no modo `"A"`, 10 mil mesclagens levam cerca de 0,5 s).
