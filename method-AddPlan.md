# AddPlan
:ADDPlan(cNome,cCor)

***
### Parâmetros 
<table>
<tr>
<td>Parâmetro</td>
<td>Tipo</td>
<td>Descrição</td>
<td>Obrigatório</td>
<td>Obs</td>
</tr>
<tr>
<td>cNome</td>
<td>caractere</td>
<td>Nome da planilha</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>cCor</td>
<td>caractere</td>
<td>Cor da guia no formato RGB</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
</table>

### Retorno
nId - Id da planilha

### Exemplo
```advpl
oExcel:ADDPlan(cNome="Planilha1",cCor="002060")
oExcel:ADDPlan(cNome="Planilha2",cCor="70AD47")
oExcel:ADDPlan("Planilha3")
```

### Imagem
![image](https://user-images.githubusercontent.com/5121888/83442465-9987a800-a41e-11ea-9526-d8ef5eb5d9ae.png)