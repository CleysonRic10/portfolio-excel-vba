VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmCompra 
   Caption         =   "Conferir NF de compra"
   ClientHeight    =   4020
   ClientLeft      =   120
   ClientTop       =   460
   ClientWidth     =   11200
   OleObjectBlob   =   "frmCompra.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmCompra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Formulario da NF de compra: conferencia da importacao e consulta pelo numero.
' Os controles sao criados em tempo de execucao: o UserForm fica vazio no editor.

Public Confirmado As Boolean

Private WithEvents btnConfirmar As MSForms.CommandButton
Private WithEvents btnCancelar As MSForms.CommandButton
Private WithEvents txtBusca As MSForms.TextBox
Private txtEntrada As MSForms.TextBox
Private lst As MSForms.ListBox
Private lblForn As MSForms.Label, lblCNPJ As MSForms.Label, lblNum As MSForms.Label
Private lblSerie As MSForms.Label, lblEmis As MSForms.Label, lblChave As MSForms.Label
Private lblTotal As MSForms.Label, lblAviso As MSForms.Label

Private emConsulta As Boolean       ' mostrando uma nota ja lancada
Private dataDigitada As String
Private lancadaEm As String         ' XML de nota que ja esta no estoque
Private ultimaBusca As String, posBusca As Long

Private Sub UserForm_Initialize()
    Dim c As Long, titulos As Variant, larguras As Variant, x As Single
    Dim velho As Object

    ' o .frx base traz controles de outro formulario: esconde todos
    For Each velho In Me.Controls
        velho.Visible = False
    Next velho

    Me.Width = 872
    Me.Height = 496

    Rotulo "Fornecedor:", 12, 12, 115, True
    Set lblForn = Rotulo("", 135, 12, 420)
    Rotulo "CNPJ:", 600, 12, 70, True
    Set lblCNPJ = Rotulo("", 680, 12, 170)
    Rotulo U("N\famero NF:"), 12, 36, 115, True
    Set lblNum = Rotulo("", 135, 36, 110)
    Rotulo U("S\e9rie:"), 260, 36, 45, True
    Set lblSerie = Rotulo("", 310, 36, 50)
    Rotulo U("Emiss\e3o:"), 600, 36, 70, True
    Set lblEmis = Rotulo("", 680, 36, 120)
    Rotulo "Chave:", 12, 60, 115, True
    Set lblChave = Rotulo("", 135, 60, 520)

    Rotulo "Data de entrada:", 12, 90, 118, True
    Set txtEntrada = Me.Controls.Add("Forms.TextBox.1", "txtEntrada")
    txtEntrada.Left = 135: txtEntrada.Top = 86: txtEntrada.Width = 100: txtEntrada.Height = 22

    Rotulo U("Consultar NF n\ba:"), 455, 90, 125, True
    Set txtBusca = Me.Controls.Add("Forms.TextBox.1", "txtBusca")
    txtBusca.Left = 585: txtBusca.Top = 86: txtBusca.Width = 90: txtBusca.Height = 22
    Rotulo "digite e tecle TAB", 685, 90, 160

    titulos = Array(U("C\f3digo"), U("Descri\e7\e3o"), "Un.", "Qtd", "V. unit.", "V. produtos", "Frete", "IPI", "ICMS")
    larguras = Array(80, 310, 34, 55, 70, 85, 60, 60, 65)
    x = 16
    For c = 0 To 8
        Rotulo CStr(titulos(c)), x, 122, CSng(larguras(c)), True
        x = x + larguras(c)
    Next c

    Set lst = Me.Controls.Add("Forms.ListBox.1", "lstItens")
    lst.Left = 12: lst.Top = 142: lst.Width = 840: lst.Height = 240
    lst.ColumnCount = 9
    lst.ColumnWidths = "80;310;34;55;70;85;60;60;65"

    Set lblTotal = Rotulo("", 12, 394, 560, True)
    Set lblAviso = Rotulo("", 12, 430, 580)

    Set btnConfirmar = Me.Controls.Add("Forms.CommandButton.1", "btnConfirmar")
    btnConfirmar.Caption = "Confirmar"
    btnConfirmar.Left = 612: btnConfirmar.Top = 420: btnConfirmar.Width = 114: btnConfirmar.Height = 34
    btnConfirmar.ForeColor = RGB(0, 128, 0)

    Set btnCancelar = Me.Controls.Add("Forms.CommandButton.1", "btnCancelar")
    btnCancelar.Left = 738: btnCancelar.Top = 420: btnCancelar.Width = 114: btnCancelar.Height = 34
    btnCancelar.ForeColor = RGB(192, 0, 0)

    ' fonte 12 em todos os controles do formulario
    For Each velho In Me.Controls
        If velho.Visible Then velho.Font.Size = 12
    Next velho
End Sub

' Mostra a nota lida do XML, pronta para confirmar.
Public Sub IniciarImportacao()
    dataDigitada = Format(nfDataEntrada, "dd/mm/yyyy")
    MostrarImportacao
End Sub

' XML de uma nota que ja esta no estoque: mostra, mas nao deixa confirmar.
Public Sub IniciarJaLancada(ByVal quando As String)
    lancadaEm = quando
    dataDigitada = quando
    MostrarImportacao
End Sub

Private Sub MostrarImportacao()
    Dim i As Long, c As Long

    ModoConsulta False
    Limpar
    lblForn.Caption = nfFornecedor
    lblCNPJ.Caption = nfCNPJ
    lblNum.Caption = nfNumero
    lblSerie.Caption = nfSerie
    lblEmis.Caption = Format(nfEmissao, "dd/mm/yyyy")
    lblChave.Caption = nfChave
    txtEntrada.Text = dataDigitada

    For i = 1 To nfQtdItens
        lst.AddItem nfItens(i, 1)
        lst.List(i - 1, 1) = nfItens(i, 2)
        lst.List(i - 1, 2) = nfItens(i, 4)
        For c = 3 To 8
            ' colunas 3..8 da lista = campos 5..10 do item
            lst.List(i - 1, c) = Format(nfItens(i, c + 2), "#,##0.00")
        Next c
    Next i

    MostrarTotal nfQtdItens, nfTotal
    If Len(lancadaEm) > 0 Then
        ModoConsulta True
        lblAviso.Caption = U("Esta NF j\e1 foi lan\e7ada no estoque em ") & lancadaEm & "."
    Else
        lblAviso.Caption = U("Confirmar d\e1 entrada dos itens no Estoque.")
    End If
End Sub

' Mostra uma nota ja lancada, buscada em Movimentos.
Private Sub Pesquisar()
    Dim cab() As String, itens() As String, n As Long, valor As Double
    Dim notas As Long, i As Long, c As Long, busca As String

    busca = Trim$(txtBusca.Text)
    If Len(busca) = 0 Then
        ultimaBusca = ""
        If emConsulta Then MostrarImportacao
        Exit Sub
    End If

    ' mesmo numero de novo: passa para a proxima nota com esse numero
    If busca = ultimaBusca Then
        posBusca = posBusca + 1
    Else
        posBusca = 1
    End If
    ultimaBusca = busca

    If Not emConsulta Then dataDigitada = txtEntrada.Text
    ModoConsulta True
    Limpar

    notas = ConsultarNF(busca, posBusca, cab, itens, n, valor)
    If notas = 0 Then
        lblAviso.Caption = "NF " & busca & U(" n\e3o encontrada em Movimentos.")
        Exit Sub
    End If
    If posBusca > notas Then posBusca = 1

    lblForn.Caption = cab(1)
    lblCNPJ.Caption = cab(2)
    lblNum.Caption = cab(3)
    lblSerie.Caption = cab(4)
    lblEmis.Caption = cab(5)
    lblChave.Caption = cab(6)
    txtEntrada.Text = cab(7)
    For i = 1 To n
        lst.AddItem itens(i, 1)
        For c = 2 To 9
            lst.List(i - 1, c - 1) = itens(i, c)
        Next c
    Next i
    MostrarTotal n, valor

    If notas > 1 Then
        lblAviso.Caption = "Nota " & posBusca & " de " & notas & U(" com este n\famero. TAB de novo mostra a pr\f3xima.")
    Else
        lblAviso.Caption = U("Consulta: nota j\e1 lan\e7ada no estoque.")
    End If
End Sub

Private Sub ModoConsulta(ByVal ligado As Boolean)
    emConsulta = ligado
    btnConfirmar.Visible = Not ligado
    txtEntrada.Locked = ligado
    If ligado Then
        Me.Caption = "Consultar NF de compra"
        btnCancelar.Caption = "Fechar"
    Else
        Me.Caption = "Conferir NF de compra"
        btnCancelar.Caption = "Cancelar"
    End If
End Sub

Private Sub Limpar()
    lblForn.Caption = ""
    lblCNPJ.Caption = ""
    lblNum.Caption = ""
    lblSerie.Caption = ""
    lblEmis.Caption = ""
    lblChave.Caption = ""
    txtEntrada.Text = ""
    lblTotal.Caption = ""
    lst.Clear
End Sub

Private Sub MostrarTotal(ByVal n As Long, ByVal valor As Double)
    lblTotal.Caption = CStr(n) & " itens   -   Total da nota: R$ " & Format(valor, "#,##0.00")
End Sub

Private Function Rotulo(ByVal texto As String, ByVal x As Single, ByVal y As Single, ByVal w As Single, _
                        Optional ByVal negrito As Boolean = False) As MSForms.Label
    Dim r As MSForms.Label
    Set r = Me.Controls.Add("Forms.Label.1")
    r.Caption = texto
    r.Left = x: r.Top = y: r.Width = w: r.Height = 18
    r.Font.Bold = negrito
    Set Rotulo = r
End Function

' TAB (ou Enter) no campo de consulta dispara a pesquisa.
Private Sub txtBusca_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 9 Or KeyCode = 13 Then
        KeyCode = 0
        Pesquisar
    End If
End Sub

Private Sub btnConfirmar_Click()
    Dim s As String, d As Date, valida As Boolean
    If emConsulta Then Exit Sub   ' consulta nunca grava
    s = Trim$(txtEntrada.Text)
    If s Like "##/##/####" Then
        d = DateSerial(CInt(Right$(s, 4)), CInt(Mid$(s, 4, 2)), CInt(Left$(s, 2)))
        valida = (Day(d) = CInt(Left$(s, 2)) And Month(d) = CInt(Mid$(s, 4, 2)))
    End If
    If Not valida Then
        MsgBox U("Informe a data de entrada no formato dd/mm/aaaa."), vbExclamation, Me.Caption
        Exit Sub
    End If
    nfDataEntrada = d
    Confirmado = True
    Me.Hide
End Sub

Private Sub btnCancelar_Click()
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then   ' botao de fechar da janela = cancelar
        Cancel = True
        Me.Hide
    End If
End Sub
