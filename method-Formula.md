# Formula
:Formula(cFormula,lPtBr,lL1C1)<br>
Prepara uma fórmula escrita como no Excel em português (PT-BR) e/ou com referências em notação L1C1, para ser gravada com [SetValue](https://github.com/saulogm/advpl-excel/wiki/method-setvalue) ou [Cell](https://github.com/saulogm/advpl-excel/wiki/method-cell).

A fórmula é analisada uma única vez. A conversão para inglês e referência A1 acontece no `SetValue`, relativa à célula posicionada, então o **mesmo objeto pode ser gravado em várias células** (por exemplo, dentro de um laço) sem montar a referência com [Ref](https://github.com/saulogm/advpl-excel/wiki/method-Ref) a cada linha.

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
<td>cFormula</td>
<td>Caractere</td>
<td>Fórmula sem o "=" inicial</td>
<td>X</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>lPtBr</td>
<td>Lógico</td>
<td>.T. a fórmula está em português: nomes das funções, VERDADEIRO/FALSO, erros e separadores do Excel em português.<br>.F. a fórmula está em inglês (separador "," e decimal ".")</td>
<td>&nbsp;</td>
<td>Padrão .T.</td>
</tr>
<tr>
<td>lL1C1</td>
<td>Lógico</td>
<td>.T. as referências estão em L1C1 (L = linha, C = coluna).<br>.F. as referências estão em A1 e não são alteradas</td>
<td>&nbsp;</td>
<td>Padrão .T.</td>
</tr>
</table>

### Retorno
Objeto `custom.excel.Formula`, aceito no parâmetro `cFormula` de `SetValue` e `Cell`. Libere com `FreeObj()` após o último uso.

### Exemplo
```advpl
Local oExcel	:= custom.excel.Xlsx():New()
Local oFml
Local nLinha
oExcel:ADDPlan()
oExcel:Pos(1,1):SetValue("Qtd")
oExcel:Pos(1,2):SetValue("Preço")
oExcel:Pos(1,3):SetValue("Total")
oFml	:= oExcel:Formula('ARRED(LC[-2]*LC[-1];2)')	//PT-BR + L1C1: preparada uma vez
For nLinha := 2 To 100
	oExcel:Pos(nLinha,1):SetValue(nLinha)
	oExcel:Pos(nLinha,2):SetValue(nLinha*1.5)
	oExcel:Pos(nLinha,3):SetValue(,oFml)		//ROUND(A2*B2,2), ROUND(A3*B3,2)...
Next
FreeObj(oFml)
oExcel:Pos(101,3):SetValue(,oExcel:Formula('SOMA(L2C:L[-1]C)'))			//SUM(C$2:C100)
oExcel:Pos(102,3):SetValue(,oExcel:Formula('SUM(R2C:R[-1]C)',.F.))		//Só L1C1, nomes em inglês
oExcel:Pos(103,3):SetValue(,oExcel:Formula('SE(C101>1000;"alto";"baixo")',,.F.))	//Só PT-BR, referência A1
oExcel:Cell(104,3,,oExcel:Formula('MÉDIA(L2C:L100C)'))					//Também no Cell
oExcel:Save()
oExcel:Close()
```

### Fórmula em português (lPtBr)
* Nomes das funções do Excel em português para todas as funções do cálculo de fórmulas: `SOMA`→`SUM`, `SE`→`IF`, `PROCV`→`VLOOKUP`, `CONT.SE`→`COUNTIF`, `SOMASES`→`SUMIFS`, `ÍNDICE`→`INDEX`, `CORRESP`→`MATCH`, `ARRED`→`ROUND`, `HOJE`→`TODAY`, `EXT.TEXTO`→`MID`, `SEERRO`→`IFERROR`...
* Acentos são opcionais (`MÉDIA` ou `MEDIA`) e maiúsculas/minúsculas são indiferentes.
* Nome sem tradução (já em inglês, função registrada com `AddFuncFormula`, nome definido com [AddNome](https://github.com/saulogm/advpl-excel/wiki/method-AddNome)) é mantido como está.
* `VERDADEIRO`/`FALSO` → `TRUE`/`FALSE`.
* Erros: `#N/D`→`#N/A`, `#VALOR!`→`#VALUE!`, `#NOME?`→`#NAME?`, `#NÚM!`→`#NUM!`, `#NULO!`→`#NULL!`, `#DESPEJAR!`→`#SPILL!` (`#REF!` e `#DIV/0!` são iguais).
* Separadores: `;` entre argumentos vira `,` e a `,` decimal vira `.`. Na matriz constante, `\` separa colunas e `;` separa linhas: `{1\2;3\4}` → `{1,2;3,4}`.
* Textos entre aspas, nomes de planilha entre apóstrofos e referências estruturadas de tabela (`Tab[Coluna]`) são copiados sem alteração. Dentro dos colchetes use a sintaxe em inglês (`Tab[[#Totals],[Valor]]`).

### Referências L1C1 (lL1C1)
Exemplos para uma fórmula gravada na célula **E5**:

| L1C1 | Significado | Em A1 |
|---|---|---|
| `L2C3` | Linha 2, coluna 3 (absoluta) | `$C$2` |
| `L[-1]C[2]` | 1 linha acima, 2 colunas à direita | `G4` |
| `LC[-1]` | Mesma linha, coluna anterior | `D5` |
| `LC` | A própria célula | `E5` |
| `L2C` | Linha 2 absoluta, mesma coluna | `E$2` |
| `L2:L4` | Linhas 2 a 4 inteiras | `$2:$4` |
| `L` | Linha atual inteira | `5:5` |
| `C3` / `C[1]` | Coluna inteira | `$C:$C` / `F:F` |
| `C1:C3` | Colunas 1 a 3 inteiras | `$A:$C` |

* Número sem colchete é absoluto; entre colchetes é o deslocamento a partir da célula; omitido é a linha/coluna atual.
* `R` é aceito no lugar de `L` (`R1C1`, notação do Excel em inglês).
* Outra planilha: `Plan2!L1C1`, `'Plan 1'!LC[-1]`.
* Uma referência que resulte fora da planilha (linha ou coluna menor que 1) gera exceção no `SetValue`, informando a fórmula e a célula.

### Obs
* Crie o objeto uma vez e reutilize: criar um `Formula()` para cada célula custa cerca de 35% a mais no tempo de gravação do que reaproveitar o mesmo objeto.
* Com `lPtBr` e `lL1C1` iguais a `.F.`, a fórmula é gravada exatamente como foi escrita.
* A fórmula convertida é a mesma que seria passada em texto para o `SetValue`, então vale para todos os modos de gravação, para o cálculo automático das fórmulas e para o [Save2Html](https://github.com/saulogm/advpl-excel/wiki/method-Save2Html).
* Fonte: [src/custom.excel.formula.tlpp](https://github.com/saulogm/advpl-excel/blob/master/src/custom.excel.formula.tlpp)
