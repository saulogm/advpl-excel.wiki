# AddComment
:AddComment(cText,cAutor,nleft,ntop,nWidth,nHeight)<br>
Adiciona um comentário na célula posicionada

***
### Parâmetros
| Parâmetro | Tipo | Descrição | Obrigatório | Obs |
|-----------|------|-----------|-------------|-----|
| cText | caractere | Texto do comentário | | Se vazio, remove o comentário da célula |
| cAutor | caractere | Autor do comentário | | |
| nleft | numérico | Posição esquerda da caixa do comentário | | |
| ntop | numérico | Posição superior da caixa do comentário | | |
| nWidth | numérico | Largura da caixa do comentário | | |
| nHeight | numérico | Altura da caixa do comentário | | |

### Retorno
Objeto - self (permite encadeamento de métodos)

### Exemplo
```advpl
Local oExcel := custom.excel.Xlsx():New(cNomeFile="TstYExcel",cTipo="A")
oExcel:ADDPlan()
oExcel:PosR("B21"):AddComment(cText="se não tem nada de bom a dizer não diga nada",cAutor="Desconhecido")
oExcel:PosR("B21"):AddComment() //Deleta o comentário
oExcel:PosR("B22"):AddComment(cText="Que a Força esteja com você!",cAutor="Mestre Jedi")
oExcel:Save(GetTempPath())
oExcel:OpenApp()
oExcel:Close()
```
