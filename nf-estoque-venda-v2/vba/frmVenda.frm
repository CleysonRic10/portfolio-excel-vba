VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmVenda 
   Caption         =   "Venda"
   ClientHeight    =   4020
   ClientLeft      =   120
   ClientTop       =   460
   ClientWidth     =   11200
   OleObjectBlob   =   "frmVenda.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmVenda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Venda: cliente pelo CNPJ/CPF, itens, orcamento e confirmacao.
' Os controles sao criados em tempo de execucao: o UserForm fica vazio no editor.

Public VendaConfirmada As Long
Public DocCopiado As String
Public NFParaImprimir As String   ' reimpressao pedida em uma venda consultada

Private Const MAX_ITENS As Long = 50

Private WithEvents txtDoc As MSForms.TextBox
Private WithEvents txtNum As MSForms.TextBox
Private WithEvents txtQtd As MSForms.TextBox
Private WithEvents cboProd As MSForms.ComboBox
Private WithEvents btnAdd As MSForms.CommandButton
Private WithEvents btnDel As MSForms.CommandButton
Private WithEvents btnSalvar As MSForms.CommandButton
Private WithEvents btnConfirmar As MSForms.CommandButton
Private WithEvents btnFechar As MSForms.CommandButton
Private WithEvents btnPDF As MSForms.CommandButton
Private WithEvents optNovo As MSForms.OptionButton
Private WithEvents optOrc As MSForms.OptionButton
Private WithEvents optCompra As MSForms.OptionButton
Private WithEvents cboHist As MSForms.ComboBox
Private lst As MSForms.ListBox
Private lblNome As MSForms.Label, lblFone As MSForms.Label, lblCidade As MSForms.Label
Private lblSit As MSForms.Label, lblInfo As MSForms.Label, lblTotal As MSForms.Label, lblAviso As MSForms.Label

Private prod() As Variant, qtdProd As Long
Private cods(1 To MAX_ITENS) As String
Private qtds(1 To MAX_ITENS) As Double
Private precos(1 To MAX_ITENS) As Double
Private nItens As Long
Private numPedido As Long       ' 0 = ainda nao salvo
Private cliDocAtual As String   ' vazio = nenhum cliente escolhido
Private alterado As Boolean     ' mudou depois de salvar
Private fechado As Boolean      ' pedido que ja virou venda (so leitura)
Private histNums() As Long, qtdHist As Long
Private montando As Boolean     ' o codigo esta mexendo no historico
Private qtdOrc As Long, qtdCompra As Long
Private peloHistorico As Boolean

Private Sub UserForm_Initialize()
    Dim c As Long, i As Long, titulos As Variant, larguras As Variant, x As Single
    Dim velho As Object

    ' o .frx base traz controles de outro formulario: esconde todos
    For Each velho In Me.Controls
        velho.Visible = False
    Next velho

    Me.Caption = "Venda"
    Me.Width = 872
    Me.Height = 550

    Rotulo "CNPJ/CPF:", 12, 14, 100, True
    Set txtDoc = Caixa("txtDoc", 115, 10, 160)
    Rotulo "digite e tecle TAB", 285, 14, 140
    Rotulo U("Or\e7amento n\ba:"), 540, 14, 115, True
    Set txtNum = Caixa("txtNum", 660, 10, 60)
    Rotulo "abrir: TAB", 730, 14, 110

    Rotulo "Nome:", 12, 44, 100, True
    Set lblNome = Rotulo("", 115, 44, 400)
    Rotulo "Telefone:", 540, 44, 110, True
    Set lblFone = Rotulo("", 660, 44, 180)
    Rotulo "Cidade/UF:", 12, 66, 100, True
    Set lblCidade = Rotulo("", 115, 66, 400)
    Rotulo U("Situa\e7\e3o:"), 540, 66, 110, True
    Set lblSit = Rotulo("", 660, 66, 180, True)

    Rotulo U("Hist\f3rico:"), 12, 96, 100, True
    Set optNovo = Opcao("optNovo", "Novo", 115, 92, 75)
    Set optOrc = Opcao("optOrc", U("Or\e7amento"), 200, 92, 135)
    Set optCompra = Opcao("optCompra", "Compra", 345, 92, 115)
    Set cboHist = Me.Controls.Add("Forms.ComboBox.1", "cboHist")
    cboHist.Left = 470: cboHist.Top = 92: cboHist.Width = 382: cboHist.Height = 22
    cboHist.Style = 2

    Rotulo "Produto:", 12, 130, 100, True
    Set cboProd = Me.Controls.Add("Forms.ComboBox.1", "cboProd")
    cboProd.Left = 115: cboProd.Top = 126: cboProd.Width = 460: cboProd.Height = 22
    Rotulo "Qtd:", 590, 130, 35, True
    Set txtQtd = Caixa("txtQtd", 630, 126, 70)
    Set btnAdd = Botao("btnAdd", "Adicionar item", 715, 124, 137, 26)
    Set lblInfo = Rotulo("", 115, 152, 460)

    titulos = Array(U("C\f3digo"), U("Descri\e7\e3o"), "Un.", "Qtd", "V. unit.", "Total")
    larguras = Array(90, 390, 40, 80, 100, 110)
    x = 16
    For c = 0 To 5
        Rotulo CStr(titulos(c)), x, 176, CSng(larguras(c)), True
        x = x + larguras(c)
    Next c

    Set lst = Me.Controls.Add("Forms.ListBox.1", "lstItens")
    lst.Left = 12: lst.Top = 196: lst.Width = 840: lst.Height = 218
    lst.ColumnCount = 6
    lst.ColumnWidths = "90;390;40;80;100;110"

    Set btnDel = Botao("btnDel", "Remover item", 12, 422, 130, 28)
    Set lblTotal = Rotulo("", 560, 426, 290, True)
    Set lblAviso = Rotulo("", 12, 476, 360)

    Set btnSalvar = Botao("btnSalvar", U("Salvar or\e7amento"), 390, 468, 160, 34)
    Set btnConfirmar = Botao("btnConfirmar", "Confirmar venda", 560, 468, 150, 34)
    btnConfirmar.ForeColor = RGB(0, 128, 0)
    Set btnPDF = Botao("btnPDF", "Gerar PDF da nota", 560, 468, 150, 34)
    Set btnFechar = Botao("btnFechar", "Fechar", 722, 468, 130, 34)
    btnFechar.ForeColor = RGB(192, 0, 0)

    For Each velho In Me.Controls
        If velho.Visible Then velho.Font.Size = 12
    Next velho

    qtdProd = ProdutosEstoque(prod)
    For i = 1 To qtdProd
        cboProd.AddItem prod(i, 1) & " - " & prod(i, 2)
    Next i

    NovoPedido
    AtualizarHistorico
    lblAviso.Caption = "Informe o CNPJ/CPF do cliente e tecle TAB."
End Sub

Private Sub UserForm_Activate()
    txtDoc.SetFocus
End Sub

Private Sub NovoPedido()
    nItens = 0
    numPedido = 0
    alterado = False
    fechado = False
    txtNum.Text = CStr(ProximoOrcamento())
    MostrarItens
End Sub

' ---------------- cliente ----------------

Private Sub txtDoc_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ' No Mac o formulario ignora a tecla Command: Command+V chega como um "v".
    ' Como CNPJ/CPF nao tem letras, a tecla V passa a significar "colar".
    If KeyCode = 86 Then
        KeyCode = 0
        ColarDoc
    ElseIf KeyCode = 9 Or KeyCode = 13 Then
        KeyCode = 0
        BuscarPeloDoc
    End If
End Sub

Private Sub ColarDoc()
    Dim antes As String, colado As String, limpo As String, i As Long
    antes = txtDoc.Text
    ' DocCopiado: celula copiada na planilha antes de abrir o formulario.
    colado = DocCopiado
    If colado = "" Then
        txtDoc.Text = ""
        On Error Resume Next
        txtDoc.Paste
        On Error GoTo 0
        colado = txtDoc.Text
    End If
    For i = 1 To Len(colado)
        If InStr("0123456789./-", Mid(colado, i, 1)) > 0 Then limpo = limpo & Mid(colado, i, 1)
    Next i
    If limpo = "" Then
        txtDoc.Text = antes
        lblAviso.Caption = "Nada para colar. Copie o CNPJ/CPF e tente de novo."
    Else
        txtDoc.Text = limpo
        BuscarPeloDoc
    End If
End Sub

Private Sub BuscarPeloDoc()
    Dim anterior As String
    anterior = cliDocAtual
    If PreencherCliente(txtDoc.Text) Then
        ' outro cliente: o orcamento salvo continua sendo do cliente anterior
        If numPedido > 0 And cliDocAtual <> anterior Then
            NovoPedido
            AtualizarHistorico
        End If
        AtualizarBotoes
        lblAviso.Caption = "Escolha o produto, a quantidade e adicione."
        If qtdOrc + qtdCompra > 0 Then lblAviso.Caption = U("Cliente com hist\f3rico. Veja acima ou adicione itens.")
        cboProd.SetFocus
    Else
        lblAviso.Caption = U("Cliente n\e3o encontrado na aba CLIENTE.")
    End If
End Sub

Private Function PreencherCliente(ByVal doc As String) As Boolean
    Dim nome As String, docFmt As String, fone As String, cidade As String
    If fechado Then NovoPedido
    PreencherCliente = BuscarCliente(doc, nome, docFmt, fone, cidade)
    cliDocAtual = docFmt
    lblNome.Caption = nome
    lblFone.Caption = fone
    lblCidade.Caption = cidade
    If PreencherCliente Then txtDoc.Text = docFmt
    AtualizarHistorico
    AtualizarBotoes
End Function

' ---------------- itens ----------------

Private Sub cboProd_Change()
    Dim i As Long
    i = cboProd.ListIndex + 1
    If i < 1 Then
        lblInfo.Caption = ""
    Else
        lblInfo.Caption = U("Dispon\edvel: ") & Format(prod(i, 4), "#,##0.00") & " " & prod(i, 3) & _
                          U("     Pre\e7o: R$ ") & Format(prod(i, 5), "#,##0.00")
    End If
End Sub

Private Sub txtQtd_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 13 Then
        KeyCode = 0
        Adicionar
    End If
End Sub

Private Sub btnAdd_Click()
    Adicionar
End Sub

Private Sub Adicionar()
    Dim p As Long, i As Long, s As String, q As Double, ja As Double

    If fechado Then Exit Sub
    p = cboProd.ListIndex + 1
    If p < 1 Then
        lblAviso.Caption = "Escolha um produto na lista."
        Exit Sub
    End If
    s = Trim$(txtQtd.Text)
    For i = 1 To Len(s)
        If InStr("0123456789,", Mid$(s, i, 1)) = 0 Then s = ""
    Next i
    q = Val(Replace(s, ",", "."))
    If q <= 0 Then
        lblAviso.Caption = "Informe uma quantidade maior que zero."
        Exit Sub
    End If
    If prod(p, 5) <= 0 Then
        lblAviso.Caption = U("Produto sem pre\e7o de venda (confira a aba Config).")
        Exit Sub
    End If
    For i = 1 To nItens
        If cods(i) = prod(p, 1) Then ja = ja + qtds(i)
    Next i
    If ja + q > prod(p, 4) + 0.000001 Then
        lblAviso.Caption = U("Estoque insuficiente. Dispon\edvel: ") & Format(prod(p, 4), "#,##0.00")
        Exit Sub
    End If
    If nItens >= MAX_ITENS Then Exit Sub

    nItens = nItens + 1
    cods(nItens) = prod(p, 1)
    qtds(nItens) = q
    precos(nItens) = prod(p, 5)
    alterado = True
    txtQtd.Text = ""
    MostrarItens
    lblAviso.Caption = "Item adicionado."
End Sub

Private Sub btnDel_Click()
    Dim p As Long, i As Long
    If fechado Then Exit Sub
    p = lst.ListIndex + 1
    If p < 1 Then
        lblAviso.Caption = "Clique no item da lista que deseja remover."
        Exit Sub
    End If
    For i = p To nItens - 1
        cods(i) = cods(i + 1)
        qtds(i) = qtds(i + 1)
        precos(i) = precos(i + 1)
    Next i
    nItens = nItens - 1
    alterado = True
    MostrarItens
    lblAviso.Caption = "Item removido."
End Sub

Private Sub MostrarItens()
    Dim i As Long, k As Long, total As Double, v As Double
    lst.Clear
    For i = 1 To nItens
        v = Application.WorksheetFunction.Round(qtds(i) * precos(i), 2)
        total = total + v
        lst.AddItem cods(i)
        For k = 1 To qtdProd
            If prod(k, 1) = cods(i) Then
                lst.List(i - 1, 1) = prod(k, 2)
                lst.List(i - 1, 2) = prod(k, 3)
            End If
        Next k
        lst.List(i - 1, 3) = Format(qtds(i), "#,##0.00")
        lst.List(i - 1, 4) = Format(precos(i), "#,##0.00")
        lst.List(i - 1, 5) = Format(v, "#,##0.00")
    Next i
    lblTotal.Caption = "Total do pedido: R$ " & Format(total, "#,##0.00")
    AtualizarBotoes
End Sub

' Confirmar so aparece para um orcamento salvo e sem alteracoes pendentes.
Private Sub AtualizarBotoes()
    btnAdd.Visible = Not fechado
    btnDel.Visible = Not fechado
    btnSalvar.Visible = Not fechado And nItens > 0 And Len(cliDocAtual) > 0 And (alterado Or numPedido = 0)
    btnConfirmar.Visible = Not fechado And numPedido > 0 And Not alterado
    btnPDF.Visible = fechado
    If fechado Then
        lblSit.Caption = "VENDA"
    ElseIf numPedido = 0 Then
        lblSit.Caption = "Novo"
    ElseIf alterado Then
        lblSit.Caption = U("Alterado (salve)")
    Else
        lblSit.Caption = U("OR\c7ADO")
    End If
End Sub

' ---------------- orcamento e venda ----------------

Private Sub btnSalvar_Click()
    If nItens = 0 Or Len(cliDocAtual) = 0 Then Exit Sub
    numPedido = SalvarOrcamento(numPedido, cliDocAtual, lblNome.Caption, nItens, cods, qtds, precos)
    alterado = False
    txtNum.Text = CStr(numPedido)
    AtualizarHistorico
    AtualizarBotoes
    lblAviso.Caption = U("Or\e7amento ") & numPedido & " salvo em Movimentos."
End Sub

Private Sub btnConfirmar_Click()
    If numPedido = 0 Or alterado Or fechado Then Exit Sub
    If ConfirmarOrcamento(numPedido) Then
        VendaConfirmada = numPedido
        Me.Hide
    End If
End Sub

Private Sub txtNum_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 9 Or KeyCode = 13 Then
        KeyCode = 0
        AbrirPedido CLng(Val(txtNum.Text))
    End If
End Sub

Private Sub txtNum_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    txtNum.SelStart = 0
    txtNum.SelLength = Len(txtNum.Text)
End Sub

Private Sub AbrirPedido(ByVal num As Long)
    Dim tipo As String, doc As String, cliente As String, n As Long

    ' Numero do pedido novo (ou vazio): nao ha o que buscar. O que ja foi
    ' digitado no pedido novo fica; um pedido consultado e limpo da tela.
    If num <= 0 Or num = ProximoOrcamento() Then
        If numPedido = 0 And Not fechado Then
            txtNum.Text = CStr(ProximoOrcamento())
            txtDoc.SetFocus
            Exit Sub
        End If
        num = 0
    End If

    NovoPedido
    lblInfo.Caption = ""
    cliDocAtual = ""
    txtDoc.Text = ""
    lblNome.Caption = ""
    lblFone.Caption = ""
    lblCidade.Caption = ""
    If num = 0 Then
        AtualizarHistorico
        AtualizarBotoes
        lblAviso.Caption = "Informe o CNPJ/CPF do cliente e tecle TAB."
        txtDoc.SetFocus
        Exit Sub
    End If

    tipo = CarregarPedido(num, doc, cliente, n, cods, qtds, precos)
    If Len(tipo) = 0 Then
        AtualizarHistorico
        AtualizarBotoes
        lblAviso.Caption = U("Or\e7amento ") & num & U(" n\e3o encontrado.")
        Exit Sub
    End If

    If PreencherCliente(doc) = False Then
        txtDoc.Text = doc
        lblNome.Caption = cliente
        cliDocAtual = doc
    End If
    nItens = n
    numPedido = num
    txtNum.Text = CStr(num)
    fechado = (tipo <> U("Or\e7ado"))
    MostrarItens
    AtualizarHistorico
    If fechado Then
        Dim chave As String
        lblAviso.Caption = "Venda " & NFDoOrcamento(num, chave) & " (somente consulta)."
        If Len(chave) > 0 Then lblInfo.Caption = "Chave: " & chave
    Else
        lblAviso.Caption = U("Or\e7amento aberto. Confirme para virar venda.")
    End If
End Sub

Private Sub btnPDF_Click()
    Dim chave As String
    If Not fechado Then Exit Sub
    NFParaImprimir = NFDoOrcamento(numPedido, chave)
    Me.Hide      ' o PDF e gerado depois que o formulario fecha
End Sub

' ---------------- historico do cliente ----------------

' Mostra quantos orcamentos e compras o cliente tem e marca a opcao
' correspondente ao pedido que esta na tela.
Private Sub AtualizarHistorico()
    Dim textos() As String
    If peloHistorico Then Exit Sub
    montando = True
    qtdOrc = 0
    qtdCompra = 0
    If Len(cliDocAtual) > 0 Then
        qtdOrc = HistoricoCliente(cliDocAtual, U("Or\e7ado"), textos, histNums)
        qtdCompra = HistoricoCliente(cliDocAtual, "Venda", textos, histNums)
    End If
    optOrc.Caption = U("Or\e7amento (") & qtdOrc & ")"
    optCompra.Caption = "Compra (" & qtdCompra & ")"
    If numPedido = 0 Then
        optNovo.Value = True
    ElseIf fechado Then
        optCompra.Value = True
    Else
        optOrc.Value = True
    End If
    ListarHistorico
    montando = False
End Sub

Private Sub ListarHistorico()
    Dim textos() As String, tipo As String, i As Long
    cboHist.Clear
    qtdHist = 0
    If optOrc.Value Then tipo = U("Or\e7ado")
    If optCompra.Value Then tipo = "Venda"
    If Len(tipo) > 0 And Len(cliDocAtual) > 0 Then
        qtdHist = HistoricoCliente(cliDocAtual, tipo, textos, histNums)
        For i = 1 To qtdHist
            cboHist.AddItem textos(i)
        Next i
        For i = 1 To qtdHist
            If histNums(i) = numPedido Then cboHist.ListIndex = i - 1
        Next i
    End If
    cboHist.Visible = (qtdHist > 0)
End Sub

Private Sub optNovo_Click()
    If montando Then Exit Sub
    If numPedido > 0 Or fechado Then
        NovoPedido
        lblInfo.Caption = ""
    End If
    montando = True
    ListarHistorico
    montando = False
    AtualizarBotoes
    lblAviso.Caption = "Escolha o produto, a quantidade e adicione."
End Sub

Private Sub optOrc_Click()
    EscolherHistorico U("Nenhum or\e7amento em aberto para este cliente.")
End Sub

Private Sub optCompra_Click()
    EscolherHistorico U("Este cliente ainda n\e3o tem compras.")
End Sub

Private Sub EscolherHistorico(ByVal vazio As String)
    If montando Then Exit Sub
    ' documento de outro tipo aberto na tela: limpa como um pedido novo.
    ' Itens de um pedido novo, ainda nao salvo, continuam.
    If numPedido > 0 Or fechado Then
        NovoPedido
        lblInfo.Caption = ""
    End If
    montando = True
    ListarHistorico
    montando = False
    If Len(cliDocAtual) = 0 Then
        lblAviso.Caption = "Informe primeiro o CNPJ/CPF do cliente."
    ElseIf qtdHist = 0 Then
        lblAviso.Caption = vazio
    Else
        lblAviso.Caption = "Escolha o documento na lista ao lado."
    End If
End Sub

Private Sub cboHist_Change()
    If montando Or cboHist.ListIndex < 0 Then Exit Sub
    peloHistorico = True     ' nao recria a lista enquanto ela esta em uso
    AbrirPedido histNums(cboHist.ListIndex + 1)
    peloHistorico = False
End Sub

Private Sub btnFechar_Click()
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then
        Cancel = True
        Me.Hide
    End If
End Sub

' ---------------- criacao dos controles ----------------

Private Function Rotulo(ByVal texto As String, ByVal x As Single, ByVal y As Single, ByVal w As Single, _
                        Optional ByVal negrito As Boolean = False) As MSForms.Label
    Dim r As MSForms.Label
    Set r = Me.Controls.Add("Forms.Label.1")
    r.Caption = texto
    r.Left = x: r.Top = y: r.Width = w: r.Height = 18
    r.Font.Bold = negrito
    Set Rotulo = r
End Function

Private Function Opcao(ByVal nome As String, ByVal texto As String, ByVal x As Single, ByVal y As Single, _
                       ByVal w As Single) As MSForms.OptionButton
    Dim o As MSForms.OptionButton
    Set o = Me.Controls.Add("Forms.OptionButton.1", nome)
    o.Caption = texto
    o.Left = x: o.Top = y: o.Width = w: o.Height = 22
    Set Opcao = o
End Function

Private Function Caixa(ByVal nome As String, ByVal x As Single, ByVal y As Single, ByVal w As Single) As MSForms.TextBox
    Dim t As MSForms.TextBox
    Set t = Me.Controls.Add("Forms.TextBox.1", nome)
    t.Left = x: t.Top = y: t.Width = w: t.Height = 22
    Set Caixa = t
End Function

Private Function Botao(ByVal nome As String, ByVal texto As String, ByVal x As Single, ByVal y As Single, _
                       ByVal w As Single, ByVal h As Single) As MSForms.CommandButton
    Dim b As MSForms.CommandButton
    Set b = Me.Controls.Add("Forms.CommandButton.1", nome)
    b.Caption = texto
    b.Left = x: b.Top = y: b.Width = w: b.Height = h
    Set Botao = b
End Function
