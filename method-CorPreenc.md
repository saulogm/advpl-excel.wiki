# CorPreenc
:CorPreenc(cFgCor,cBgCor,cType)<br>
Cria um cor para preenchimento de célula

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
<td>cFgCor</td>
<td>caractere</td>
<td>Cor do Plano de Fundo em RGB</td>
<td>&nbsp;</td>
<td>Padrão Automático</td>
</tr>
<tr>
<td>cBgCor</td>
<td>caractere</td>
<td>Cor do Padrão em RGB</td>
<td>&nbsp;</td>
<td>Padrão Automático</td>
</tr>
<tr>
<td>cType</td>
<td>caractere</td>
<td>Tipo de preenchimento(padrão solid)</td>
<td>&nbsp;</td>
<td>Ver observações</td>
</tr>
</table>

### Retorno
self - Id da cor de preenchimento

### Obs
* Pode ser informado com RGB ou Alfa+RGB, onde FF mais opaco e 00 mais transparente.
* Tipo de preenchimento:
```
none - sem fundo
solid - fundo Sólido
mediumGray - Cinza 50%
darkGray - Cinza 75%
lightGray - Cinza 25%
darkHorizontal - Horizontal listrado
darkVertical - Vertical listrado
darkDown - Diagonal inverso listrado
darkUp - Diagonal listrado
darkGrid - Diagonal cruzado
darkTrellis - Diagonal cruzado espessa
lightHorizontal - Horizontal listrado fino
lightVertical - Vertical listrado fino
lightDown - Diagonal inverso listrado fino
lightUp - Diagonal listrado fino
lightGrid - Horizontal cruzado fino
lightTrellis - Diagonal cruzado fino
gray125 - Cinza 12,5%
gray0625 - Cinza 6,25%
```