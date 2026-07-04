# SetsheetProtection
:SetsheetProtection(cSenha,lsheet,lselectLockedCells,lselectUnlockedCells,lformatCells,lformatColumns,lformatRows,linsertColumns,linsertRows,linsertHyperlinks,ldeleteColumns,ldeleteRows,lsort,lautoFilter,lpivotTables,lobjects,lscenarios)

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
<td>cSenha</td>
<td>caractere</td>
<td>Senha para desproteger a planilha</td>
<td>&nbsp;</td>
<td>Max 255&nbsp;</td>
</tr>
<td>lsheet</td>
<td>logical</td>
<td>Proteger a planilha e o conteúdo de células bloqueadas</td>
<td>&nbsp;</td>
<td>Padrão é .T., proteger a planilha</td>
</tr>
<tr>
<td>lselectLockedCells</td>
<td>logical</td>
<td>Permitir Selecionar células bloqueadas</td>
<td>&nbsp;</td>
<td>Padrão é .T., Permitir Selecionar células bloqueadas</td>
</tr>
<tr>
<td>lselectUnlockedCells</td>
<td>logical</td>
<td>Permitir Selecionar células desbloqueadas</td>
<td>&nbsp;</td>
<td>Padrão é .T., Permitir Selecionar células desbloqueadas</td>
</tr>
<tr>
<td>lformatCells</td>
<td>logical</td>
<td>Permitir Formatar células</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>lformatColumns</td>
<td>logical</td>
<td>Permitir Formatar colunas</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>lformatRows</td>
<td>logical</td>
<td>Permitir Formatar linhas</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>linsertColumns</td>
<td>logical</td>
<td>Permitir Inserir colunas</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>linsertRows</td>
<td>logical</td>
<td>Permitir Inserir linhas</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>linsertHyperlinks</td>
<td>logical</td>
<td>Permitir Inserir hiperlinks</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>ldeleteColumns</td>
<td>logical</td>
<td>Permitir Excluir colunas</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>ldeleteRows</td>
<td>logical</td>
<td>Permitir Excluir linhas</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>lsort</td>
<td>logical</td>
<td>Permitir Classificar</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>lautoFilter</td>
<td>logical</td>
<td>Permitir Usar Filtro automático</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>lpivotTables</td>
<td>logical</td>
<td>Permitir Utilizar Tabela Dinâmica e Gráfico Dinâmico</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>lobjects</td>
<td>logical</td>
<td>Permitir Editar Objetos</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
<tr>
<td>lscenarios</td>
<td>logical</td>
<td>Permitir Editar cenários</td>
<td>&nbsp;</td>
<td>&nbsp;</td>
</tr>
</table>

### Retorno
self - objeto excel

### Exemplo
```advpl
Local oExcel := custom.excel.Xlsx():New()
oExcel:ADDPlan() //Cria Planinha
oExcel:Pos(1,1):SetValue("A senha é 123") //Escreve
oExcel:SetsheetProtection("123") //Proteger a Planilha
oExcel:Save()    //Salvar
oExcel:OpenApp() //Abrir Excel
oExcel:Close()   //Fechar e limpar objeto

```

### Imagem
<img width="324" height="418" alt="image" src="https://github.com/user-attachments/assets/a7cb9c0f-00bc-4481-8ad0-5f403f76a9df" />
