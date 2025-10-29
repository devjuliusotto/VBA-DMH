Private Sub botao_compras_Click()

' Atualiza a caixa de listagem
Call atualiza_caixa_listagem_transacoes

End Sub

Private Sub botao_todas_Click()

' Atualiza a caixa de listagem
Call atualiza_caixa_listagem_transacoes

End Sub

Private Sub botao_vendas_Click()

' Atualiza a caixa de listagem
Call atualiza_caixa_listagem_transacoes

End Sub

Private Sub caixa_listagem_transacoes_DblClick(ByVal Cancel As MSForms.ReturnBoolean)

' Toda vez que una transação for clicada duas vezes, todas as caixas ficarão preenchidas com as informações dela
caixa_produto.Value = caixa_listagem_transacoes.List(caixa_listagem_transacoes.ListIndex, 1)
caixa_quantidade.Value = caixa_listagem_transacoes.List(caixa_listagem_transacoes.ListIndex, 2)
caixa_tipo.Value = caixa_listagem_transacoes.List(caixa_listagem_transacoes.ListIndex, 3)
caixa_valor.Value = Format(caixa_listagem_transacoes.List(caixa_listagem_transacoes.ListIndex, 4), "R$ #,##0.00")
caixa_data.Value = CDate(caixa_listagem_transacoes.List(caixa_listagem_transacoes.ListIndex, 5))

caixa_id.Value = caixa_listagem_transacoes.List(caixa_listagem_transacoes.ListIndex, 0)

End Sub

Private Sub caixa_produto_Change()

' Verifica se a caixa de Produto ou Tipo está vazia
If caixa_produto.Value = "" Or caixa_tipo.Value = "" Then
    caixa_valor.Value = ""
    Exit Sub
End If

' Busca na aba de Controle de Produtos o Preço ou o Custo do Produto
If caixa_tipo.Value = "Compra" Then
    caixa_valor.Value = Format(Sheets("Controle_de_Produtos").Range("B:B").Find(caixa_produto.Value).Offset(0, 1).Value + 0, "R$ #,##0.00")
Else
    caixa_valor.Value = Format(Sheets("Controle_de_Produtos").Range("B:B").Find(caixa_produto.Value).Offset(0, 2).Value + 0, "R$ #,##0.00")
End If

' Zera o valor da caixa de ID
caixa_id.Value = ""

End Sub

Private Sub caixa_tipo_Change()

' Verifica se a caixa de Produto ou Tipo está vazia
If caixa_produto.Value = "" Or caixa_tipo.Value = "" Then
    caixa_valor.Value = ""
    Exit Sub
End If

' Busca na aba de Controle de Produtos o Preço ou o Custo do Produto
If caixa_tipo.Value = "Compra" Then
    caixa_valor.Value = Format(Sheets("Controle_de_Produtos").Range("B:B").Find(caixa_produto.Value).Offset(0, 1).Value + 0, "R$ #,##0.00")
Else
    caixa_valor.Value = Format(Sheets("Controle_de_Produtos").Range("B:B").Find(caixa_produto.Value).Offset(0, 2).Value + 0, "R$ #,##0.00")
End If

' Zera o valor da caixa de ID
caixa_id.Value = ""

End Sub

Private Sub CommandButton2_Click()

' Exibe o formulário de Controle de Produtos
FormControleProdutos.Show

End Sub

Private Sub CommandButton3_Click()

' Salva a planilha
ThisWorkbook.Save

MsgBox ("Planilha salva com sucesso")

End Sub


Private Sub CommandButton4_Click()

' Atualiza a caixa de listagem de estoque
Call atualiza_caixa_listagem_estoque

End Sub

Private Sub CommandButton5_Click()

' Validação para apenas excluir um produto que foi clicado duas vezes
If caixa_id.Value = "" Then
    MsgBox ("Dê duplo clique na Transação a ser excluída")
    Exit Sub
End If

' Descobre a linha da Transação a ser excluída e remove a linha em questão
linha = Sheets("Compras_e_Vendas").Range("A:A").Find(caixa_id.Value).Row
Sheets("Compras_e_Vendas").Range(linha & ":" & linha).Delete Shift:=xlUp

' Zera o conteúdo de todas as caixas do formulário
caixa_id.Value = ""
caixa_produto.Value = ""
caixa_tipo.Value = ""
caixa_quantidade.Value = ""
caixa_valor.Value = ""

' Atualiza as duas caixas de listagem
Call atualiza_caixa_listagem_transacoes
Call atualiza_caixa_listagem_estoque

MsgBox ("Transação removida com sucesso")

End Sub

Private Sub CommandButton6_Click()

' Criar validações para o preenchimento de todas as caixas
If caixa_produto.Value = "" Then
    MsgBox ("Preencha o nome do Produto")
    Exit Sub
End If

If IsNumeric(caixa_quantidade.Value) = False Then
    MsgBox ("Insira uma Quantidade válida")
    Exit Sub
End If

If caixa_tipo.Value = "" Then
    MsgBox ("Preencha o Tipo da transação")
    Exit Sub
End If

If caixa_data.Value = "" Then
    MsgBox ("Preencha a Data da Transação")
    Exit Sub
End If

' Descobre a primeira linha vazia da aba Compras e vendas
linha = Sheets("Compras_e_Vendas").Range("A1000000").End(xlUp).Row + 1

' Preenche as informações do formulário na primeira linha vazia da aba Compras e Vendas

If linha = 2 Then
    Sheets("Compras_e_Vendas").Cells(linha, 1).Value = 1
Else
    Sheets("Compras_e_Vendas").Cells(linha, 1).Value = WorksheetFunction.Max(Sheets("Compras_e_Vendas").Range("A:A")) + 1
End If
Sheets("Compras_e_Vendas").Cells(linha, 2).Value = caixa_produto.Value
Sheets("Compras_e_Vendas").Cells(linha, 3).Value = caixa_quantidade.Value + 0
Sheets("Compras_e_Vendas").Cells(linha, 4).Value = caixa_tipo.Value
Sheets("Compras_e_Vendas").Cells(linha, 5).Value = Replace(caixa_valor.Value, "R$ ", "") + 0
Sheets("Compras_e_Vendas").Cells(linha, 6).Value = CDate(caixa_data.Value)

' Zerar as caixas do formulário
caixa_produto.Value = ""
caixa_quantidade.Value = ""
caixa_tipo.Value = ""

' Atualiza as duas caixas de listagem
Call atualiza_caixa_listagem_transacoes
Call atualiza_caixa_listagem_estoque

MsgBox ("Transação cadastrada com sucesso")

End Sub

Private Sub UserForm_Initialize()

' Inicializa a caixa de data com a data de hoje
caixa_data.Value = Format(Date, "dd/mm/yyyy")

' Carrega as informações para a caixa de Tipos
caixa_tipo.AddItem "Compra"
caixa_tipo.AddItem "Venda"

' Carrega as informações na caixa de Produto
Call carrega_caixa_produto

' Atualiza as duas caixas de listagem
Call atualiza_caixa_listagem_transacoes
Call atualiza_caixa_listagem_estoque

End Sub

Sub carrega_caixa_produto()

' Descobre a última linha da aba de Controle de Produtos e carrega as informações para a caixa de Produtos
linha = Sheets("Controle_de_Produtos").Range("A1000000").End(xlUp) + 1
caixa_produto.RowSource = "Controle_de_Produtos!B2:B" & linha

End Sub

Sub atualiza_caixa_listagem_transacoes()

' Filtra as informações da aba Compras_e_Vendas com o status selecionado no formulário
Sheets("Compras_e_Vendas").AutoFilterMode = False
If botao_compras = True Then
    Sheets("Compras_e_Vendas").UsedRange.AutoFilter 4, "Compra"
ElseIf botao_vendas = True Then
    Sheets("Compras_e_Vendas").UsedRange.AutoFilter 4, "Venda"
End If

' Limpa as informações da aba Caixa_Compras_e_Vendas e cola as informações filtradas
Sheets("Caixa_Compras_e_Vendas").UsedRange.Clear
Sheets("Compras_e_Vendas").UsedRange.Copy

Sheets("Caixa_Compras_e_Vendas").Range("A1").PasteSpecial xlPasteValuesAndNumberFormats
Application.CutCopyMode = xlCopy

' Tira o filtro da aba principal
Sheets("Compras_e_Vendas").AutoFilterMode = False

' Mostrar as informações da aba criada na caixa de listagem

' Descobre a última linha preenchida da aba de Controle de Produtos
linha = Sheets("Caixa_Compras_e_Vendas").Range("A1000000").End(xlUp).Row

' Acertar a informação da linha se não tiver nenhuma informação preenchida na tabela
If linha = 1 Then linha = 2

' Carrega a caixa de listagem com 6 colunas e todas as informações da aba Caixa_Comrpas_e_Vendas
With caixa_listagem_transacoes
    .ColumnCount = 6
    .ColumnHeads = True
    .ColumnWidths = "0;75;85;50;70;70"
    .RowSource = "Caixa_Compras_e_Vendas!A2:F" & linha
End With

End Sub

Sub atualiza_caixa_listagem_estoque()

' Limpa a aba de estoque e adiciona os produtos presentes na aba Controle_de_Produtos
Sheets("Estoque").Cells.Clear
Sheets("Controle_de_Produtos").Range("B:B").Copy Sheets("Estoque").Range("A1")

' Preenche os cabeçalhos da aba de Estoque
Sheets("Estoque").Range("B1").Value = "Compras"
Sheets("Estoque").Range("C1").Value = "Vendas"
Sheets("Estoque").Range("D1").Value = "Estoque"

' Descobre quantas linhas existem na aba de Estoque
linha = Sheets("Estoque").Range("A1000000").End(xlUp).Row

' Preenche as fórmulas de Compras, Vendas e Estoque para a primeira linha
If linha > 1 Then
    Sheets("Estoque").Range("B2").FormulaLocal = "=SOMASES(Compras_e_Vendas!C:C;Compras_e_Vendas!B:B;Estoque!A2;Compras_e_Vendas!D:D;""Compra"")"
    Sheets("Estoque").Range("C2").FormulaLocal = "=SOMASES(Compras_e_Vendas!C:C;Compras_e_Vendas!B:B;Estoque!A2;Compras_e_Vendas!D:D;""Venda"")"
    Sheets("Estoque").Range("D2").FormulaLocal = "=B2-C2"
    
    If linha > 2 Then
        Sheets("Estoque").Range("B2:D" & linha).FillDown
    End If
    
    Sheets("Estoque").Calculate
End If

' Copia as fórmulas e cola como valores
Sheets("Estoque").UsedRange.Copy
Sheets("Estoque").UsedRange.PasteSpecial xlPasteValues
Application.CutCopyMode = False

' Atualiza a aba Caixa_Estoque

' Limpa as informações da aba Caixa_Estoque e tira qualquer filtro da aba Estoque
Sheets("Caixa_Estoque").Cells.Clear
Sheets("Estoque").AutoFilterMode = False

' Filtra as informações da aba Estoque e cola na aba Caixa_Estoque
If caixa_procurar.Value <> "" Then
    Sheets("Estoque").UsedRange.AutoFilter 1, "*" & caixa_procurar.Value & "*"
End If

Sheets("Estoque").UsedRange.Copy Sheets("Caixa_Estoque").Range("A1")
Sheets("Estoque").AutoFilterMode = False

' Mostrar as informações da aba criada na caixa de listagem

' Descobre a última linha preenchida da aba de Controle de Produtos
linha = Sheets("Caixa_Estoque").Range("A1000000").End(xlUp).Row

' Acertar a informação da linha se não tiver nenhuma informação preenchida na tabela
If linha = 1 Then linha = 2

' Carrega a caixa de listagem com 6 colunas e todas as informações da aba Caixa_Comrpas_e_Vendas
With caixa_listagem_estoque
    .ColumnCount = 4
    .ColumnHeads = True
    .ColumnWidths = "120;0;0;95"
    .RowSource = "Caixa_Estoque!A2:D" & linha
End With

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

' Ativa as linhas de grade, exibe a barra de fórmulas, as abas, os títulos e tira o Excel da tela cheia
ActiveWindow.DisplayGridlines = True
ActiveWindow.DisplayHeadings = True
ActiveWindow.DisplayWorkbookTabs = True
Application.DisplayFullScreen = False
Application.DisplayFormulaBar = True

' Ativa a atualização de tela
Application.ScreenUpdating = True

End Sub
