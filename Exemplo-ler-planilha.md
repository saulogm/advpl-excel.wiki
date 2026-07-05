# Ler xlsx
Exemplo de leitura de um arquivo Excel existente.

Priorize a utilização do método [`Open`](https://github.com/saulogm/advpl-excel/wiki/method-Open) para abrir os arquivos de forma segura, o que também permite informar senhas de proteção se necessário.

### Exemplo de Leitura Simples (com Open e tratamento de erro)
```advpl
Local aTamLin, aTamCol
Local nContP, nContL, nContC
Local xValor
Local oExcel := custom.excel.Xlsx():New()

// Tenta abrir o arquivo xlsx
If oExcel:Open("C:\temp\TstYExcel.xlsx")

    For nContP := 1 to oExcel:LenPlanAt()  // Percorre as Planilhas
        oExcel:SetPlanAt(nContP)           // Informa qual a planilha atual
        ConOut("Planilha:" + oExcel:GetPlanAt("2")) // Retorna o nome da Planilha
        
        aTamLin := oExcel:LinTam()         // Obtém a primeira e última linha preenchidas
        For nContL := aTamLin[1] to aTamLin[2]
            aTamCol := oExcel:ColTam(nContL) // Obtém a primeira e última coluna preenchidas na linha
            
            If aTamCol[1] > 0 // Se a linha possui algum valor preenchido
                For nContC := aTamCol[1] to aTamCol[2]
                    xValor := oExcel:GetValue(nContL, nContC) // Conteúdo da célula
                    If ValType(xValor) == "O"
                        ConOut(oExcel:Ref(nContL, nContC) + "[" + cValToChar(xValor:GetDate()) + "][" + cValToChar(xValor:GetTime()) + "]")
                    Else
                        ConOut(oExcel:Ref(nContL, nContC) + "[" + cValToChar(xValor) + "]")
                    EndIf
                Next
            EndIf
        Next
    Next

Else
    ConOut("Erro ao abrir arquivo: " + oExcel:GetError())
EndIf

oExcel:Close()
```

### Exemplo de Leitura de Arquivo Protegido por Senha
Se o arquivo estiver protegido por senha Agile do Office (criptografado), basta passá-la no segundo parâmetro do método [`Open`](https://github.com/saulogm/advpl-excel/wiki/method-Open):

```advpl
Local oExcel := custom.excel.Xlsx():New()

If oExcel:Open("C:\temp\faturamento_confidencial.xlsx", "SenhaExtremamenteSegura123")
    oExcel:SetPlanAt(1)
    ConOut("Valor de A1: " + cValToChar(oExcel:GetValue(1, 1)))
Else
    ConOut("Falha na abertura: " + oExcel:GetError())
EndIf

oExcel:Close()
```

### Métodos utilizados
[Open](https://github.com/saulogm/advpl-excel/wiki/method-Open) - [GetError](https://github.com/saulogm/advpl-excel/wiki/method-GetError) - [LenPlanAt](https://github.com/saulogm/advpl-excel/wiki/method-LenPlanAt) - [SetPlanAt](https://github.com/saulogm/advpl-excel/wiki/method-SetPlanAt) - [GetPlanAt](https://github.com/saulogm/advpl-excel/wiki/method-GetPlanAt) - [LinTam](https://github.com/saulogm/advpl-excel/wiki/method-LinTam) - [ColTam](https://github.com/saulogm/advpl-excel/wiki/method-ColTam) - [GetValue](https://github.com/saulogm/advpl-excel/wiki/method-getvalue) - [Ref](https://github.com/saulogm/advpl-excel/wiki/method-Ref)
