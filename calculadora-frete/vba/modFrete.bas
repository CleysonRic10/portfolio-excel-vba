Attribute VB_Name = "modFrete"
'==============================================================
' Calculadora de Frete v5 - modulo VBA
' Abas: MENU, Orcamento (base do formulario e do PDF), Fracionada (motor
' de calculo), Custos, Rotas. A aba Historico e criada na primeira gravacao.
'
' Requer: um UserForm base (frmOrcamento ou frmCliente) + classe clsCampo.
'
' Macros:
'   AbrirOrcamento   - abre o formulario ORCAMENTO DE FRETE
'   CriarBotoes      - cria a aba MENU e os botoes (rodar 1 vez)
'   SalvarOrcamento  - grava o orcamento no Historico
'   NovoFrete        - limpa o orcamento e passa para o proximo numero
'   GerarPDF         - salva o orcamento em PDF na pasta da planilha
'   AdicionarRota    - cadastra uma rota nova por perguntas
'   CriarConfig      - cria a aba Config com os valores padrao (rodar 1 vez)
'==============================================================
Option Explicit

Private Const ABA_ORC As String = "Orcamento"
Private Const ABA_HIST As String = "Historico"
Private Const MAX_LINHAS As Long = 50   ' linhas do cadastro de rotas (5 a 54)

' formulario de orcamento
Private mForm As Object
Private mCampos As Collection
Private mCarregando As Boolean
Private Const NLIN As Long = 10          ' linhas de volumes no formulario
Private Const NLIN_PLAN As Long = 15     ' linhas de volumes na aba Orcamento

'--------------------------------------------------------------
' Funcoes para usar direto nas celulas
'--------------------------------------------------------------
Public Function CUSTO_DIESEL(km As Double, consumoKmL As Double, _
                             precoDiesel As Double) As Variant
    If consumoKmL <= 0 Then
        CUSTO_DIESEL = CVErr(xlErrDiv0)
    Else
        CUSTO_DIESEL = km / consumoKmL * precoDiesel
    End If
End Function

Public Function PRECO_FRETE(custoTotal As Double, impostos As Double, _
                            margem As Double) As Variant
    If impostos + margem >= 1 Then
        PRECO_FRETE = CVErr(xlErrValue)
    Else
        PRECO_FRETE = custoTotal / (1 - impostos - margem)
    End If
End Function

Public Function PESO_CUBADO(compr As Double, larg As Double, alt As Double, _
                            Optional fator As Double = 300) As Double
    PESO_CUBADO = compr * larg * alt * fator
End Function

'--------------------------------------------------------------
' Utilitarios
'--------------------------------------------------------------
Private Function Nome(n As String) As Range
    Set Nome = ThisWorkbook.Names(n).RefersToRange
End Function

Private Function Valor(n As String) As Variant
    Valor = Nome(n).Cells(1, 1).Value
End Function

' Devolve a aba Historico; cria com cabecalho se nao existir.
' Se existir uma aba Historico com outro formato, renomeia para Historico_antigo.
Private Function AbaHistorico() As Worksheet
    Dim ws As Worksheet, cab As Variant, i As Long

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(ABA_HIST)
    On Error GoTo 0

    If Not ws Is Nothing Then
        If CStr(ws.Cells(1, 1).Value) = "N. orcamento" Then
            Set AbaHistorico = ws
            Exit Function
        End If
        ws.Name = ABA_HIST & "_antigo"
        Set ws = Nothing
    End If

    Set ws = ThisWorkbook.Worksheets.Add( _
        After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = ABA_HIST

    cab = Array("N. orcamento", "Data", "Situacao", "Cliente", "CNPJ", "Telefone", _
                "Descricao", "Rota", "Distancia ida (km)", "Volta vazia", "Veiculo", _
                "Valor NF (R$)", "Qtd volumes", "Volume (m3)", "Peso real (kg)", _
                "Peso cubado (kg)", "Peso taxado (kg)", "Frete-peso (R$)", "Seguro (R$)", _
                "GRIS (R$)", "Valor do frete (R$)", "Pedagio (R$)", "Total do orcamento (R$)")
    For i = 0 To UBound(cab)
        With ws.Cells(1, i + 1)
            .Value = cab(i)
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(31, 78, 120)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .WrapText = True
        End With
    Next i
    ws.Rows(1).RowHeight = 32
    ws.Columns("A:W").ColumnWidth = 14
    ws.Columns("D").ColumnWidth = 30
    ws.Columns("G").ColumnWidth = 26
    ws.Columns("H").ColumnWidth = 20
    ws.Columns("K").ColumnWidth = 20

    Set AbaHistorico = ws
    ThisWorkbook.Worksheets(ABA_ORC).Activate
End Function

' Proximo numero livre (maior numero do Historico + 1)
Private Function ProximoNumero() As Long
    Dim ws As Worksheet, maior As Double
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(ABA_HIST)
    On Error GoTo 0
    If ws Is Nothing Then
        ProximoNumero = 1
    Else
        maior = Application.WorksheetFunction.Max(ws.Columns(1))
        ProximoNumero = CLng(maior) + 1
    End If
End Function

'--------------------------------------------------------------
' Macro: grava o orcamento no Historico
'--------------------------------------------------------------
Public Sub SalvarOrcamento()
    Dim hist As Worksheet, linha As Long, achou As Variant
    Dim numero As Long, faltando As String

    Application.Calculate

    ' campos obrigatorios
    If Len(Trim(CStr(Valor("Orc_Cliente")))) = 0 Then faltando = faltando & vbLf & "- Nome do cliente"
    If Len(Trim(CStr(Valor("Orc_Rota")))) = 0 Then faltando = faltando & vbLf & "- Rota"
    If Len(Trim(CStr(Valor("Orc_Veiculo")))) = 0 Then faltando = faltando & vbLf & "- Veiculo"
    If Valor("Orc_QtdVolumes") <= 0 Then faltando = faltando & vbLf & "- Pelo menos um volume (Qtd, medidas e peso)"
    If Len(faltando) > 0 Then
        MsgBox "Preencha antes de salvar:" & faltando, vbExclamation, "Orcamento incompleto"
        Exit Sub
    End If

    If Valor("Frac_Total") <= 0 Then
        MsgBox "O valor do frete esta zerado. Confira rota, veiculo e a aba Custos.", vbExclamation
        Exit Sub
    End If

    If Left(CStr(Valor("Frac_Aviso")), 2) <> "OK" Then
        If MsgBox("A carga NAO CABE no veiculo escolhido. Salvar mesmo assim?", _
                  vbYesNo + vbExclamation) = vbNo Then Exit Sub
    End If

    numero = CLng(Valor("Orc_Numero"))
    If numero <= 0 Then
        numero = ProximoNumero()
        Nome("Orc_Numero").Value = numero
    End If

    Set hist = AbaHistorico()

    ' mesmo numero ja salvo? pergunta se substitui
    achou = Application.Match(numero, hist.Columns(1), 0)
    If Not IsError(achou) Then
        If MsgBox("O orcamento " & Format(numero, "0000") & " ja esta no Historico." & vbLf & _
                  "Substituir pelos dados atuais?", vbYesNo + vbQuestion) = vbNo Then Exit Sub
        linha = CLng(achou)
    Else
        linha = hist.Cells(hist.Rows.Count, 1).End(xlUp).Row + 1
    End If

    With hist
        .Cells(linha, 1).Value = numero
        .Cells(linha, 2).Value = Date
        .Cells(linha, 3).Value = Valor("Orc_Situacao")
        .Cells(linha, 4).Value = Valor("Orc_Cliente")
        .Cells(linha, 5).NumberFormat = "@"
        .Cells(linha, 5).Value = CStr(Valor("Orc_CNPJ"))
        .Cells(linha, 6).NumberFormat = "@"
        .Cells(linha, 6).Value = CStr(Valor("Orc_Telefone"))
        .Cells(linha, 7).Value = Valor("Orc_Descricao")
        .Cells(linha, 8).Value = Valor("Orc_Rota")
        .Cells(linha, 9).Value = Valor("Frac_Distancia")
        .Cells(linha, 10).Value = Valor("Orc_VoltaVazia")
        .Cells(linha, 11).Value = Valor("Orc_Veiculo")
        .Cells(linha, 12).Value = Valor("Orc_ValorNF")
        .Cells(linha, 13).Value = Valor("Orc_QtdVolumes")
        .Cells(linha, 14).Value = Valor("Orc_VolumeM3")
        .Cells(linha, 15).Value = Valor("Frac_PesoReal")
        .Cells(linha, 16).Value = Valor("Frac_PesoCubado")
        .Cells(linha, 17).Value = Valor("Frac_PesoTaxado")
        .Cells(linha, 18).Value = Valor("Frac_FretePeso")
        .Cells(linha, 19).Value = Valor("Frac_AdValorem")
        .Cells(linha, 20).Value = Valor("Frac_GRIS")
        .Cells(linha, 21).Value = Valor("Frac_Preco")
        .Cells(linha, 22).Value = Valor("Frac_Pedagio")
        .Cells(linha, 23).Value = Valor("Frac_Total")
        .Cells(linha, 1).NumberFormat = "0000"
        .Cells(linha, 2).NumberFormat = "dd/mm/yyyy"
        .Range(.Cells(linha, 13), .Cells(linha, 13)).NumberFormat = "0"
        .Range(.Cells(linha, 14), .Cells(linha, 14)).NumberFormat = "0.000"
        .Range(.Cells(linha, 15), .Cells(linha, 17)).NumberFormat = "#,##0.0"
        .Cells(linha, 12).NumberFormat = "R$ #,##0.00"
        .Range(.Cells(linha, 18), .Cells(linha, 23)).NumberFormat = "R$ #,##0.00"
    End With

    ThisWorkbook.Worksheets(ABA_ORC).Activate
    MsgBox "Orcamento " & Format(numero, "0000") & " salvo no Historico." & vbLf & _
           "Total: " & Format(Valor("Frac_Total"), "R$ #,##0.00"), vbInformation
End Sub

'--------------------------------------------------------------
' Macro: limpa a tela para um novo frete
'--------------------------------------------------------------
Public Sub NovoFrete()
    If MsgBox("Limpar o orcamento atual e comecar um novo?" & vbLf & _
              "(Salve antes, se ainda nao salvou.)", vbYesNo + vbQuestion) = vbNo Then Exit Sub
    LimparOrcamento
    ThisWorkbook.Worksheets(ABA_ORC).Activate
    Nome("Orc_Cliente").Select
End Sub

Private Sub LimparOrcamento()
    Nome("Orc_Cliente").MergeArea.ClearContents
    Nome("Orc_CNPJ").MergeArea.ClearContents
    Nome("Orc_Telefone").MergeArea.ClearContents
    Nome("Orc_Descricao").MergeArea.ClearContents
    Nome("Orc_ValorNF").MergeArea.ClearContents
    Nome("Orc_Itens").ClearContents
    Nome("Orc_VoltaVazia").Value = "Sim"
    Nome("Orc_Situacao").Value = "EM ABERTO"
    Nome("Orc_Numero").Value = ProximoNumero()
    AplicarPadroes False
End Sub

'--------------------------------------------------------------
' Macro: salva o orcamento em PDF na mesma pasta da planilha
'--------------------------------------------------------------
Public Sub GerarPDF()
    Dim ws As Worksheet, nomeArq As String, cliente As String
    Dim pasta As String, arquivo As String, areaAntiga As String
    Dim ok As Boolean, i As Long, ch As String, limpo As String

    Set ws = ThisWorkbook.Worksheets(ABA_ORC)
    cliente = Trim(CStr(Valor("Orc_Cliente")))
    ' so letras, numeros, espaco e hifen no nome do arquivo
    For i = 1 To Len(cliente)
        ch = Mid(cliente, i, 1)
        If ch Like "[A-Za-z0-9 -]" Then limpo = limpo & ch
    Next i
    nomeArq = "Orcamento-" & Format(Valor("Orc_Numero"), "0000")
    If Len(Trim(limpo)) > 0 Then nomeArq = nomeArq & "-" & Left(Trim(limpo), 40)
    nomeArq = nomeArq & ".pdf"

    Application.Calculate
    areaAntiga = ws.PageSetup.PrintArea
    ws.PageSetup.PrintArea = Nome("Orc_Impressao").Address

    ' 1a tentativa: pasta da planilha (no Mac pede permissao uma vez)
    pasta = ThisWorkbook.Path
    arquivo = pasta & Application.PathSeparator & nomeArq
#If Mac Then
    On Error Resume Next
    ok = GrantAccessToMultipleFiles(Array(pasta, arquivo))
    On Error GoTo 0
#End If
    ok = ExportarPDF(ws, arquivo)

#If Mac Then
    ' 2a tentativa: pasta do Office, sempre liberada no Mac
    If Not ok Then
        pasta = Environ("HOME") & "/Library/Group Containers/UBF8T346G9.Office/Orcamentos PDF"
        On Error Resume Next
        If Len(Dir(pasta, vbDirectory)) = 0 Then MkDir pasta
        On Error GoTo 0
        arquivo = pasta & "/" & nomeArq
        ok = ExportarPDF(ws, arquivo)
    End If
#End If

    ws.PageSetup.PrintArea = areaAntiga
    If ok Then
        MsgBox "PDF salvo em:" & vbLf & arquivo, vbInformation
    Else
        MsgBox "Nao foi possivel salvar o PDF." & vbLf & _
               "Feche o formulario e use Arquivo > Exportar > PDF na aba Orcamento.", vbExclamation
    End If
End Sub

Private Function ExportarPDF(ws As Worksheet, arquivo As String) As Boolean
    On Error GoTo Falhou
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=arquivo, _
        Quality:=xlQualityStandard, IncludeDocProperties:=False, _
        IgnorePrintAreas:=False, OpenAfterPublish:=False
    ExportarPDF = (Len(Dir(arquivo)) > 0)
    Exit Function
Falhou:
    ExportarPDF = False
End Function

'--------------------------------------------------------------
' Macro: cria a aba MENU (com o botao ORCAMENTO) e os botoes da
' aba Orcamento. Pode rodar de novo: recria tudo sem duplicar.
'--------------------------------------------------------------
Public Sub CriarBotoes()
    Dim ws As Worksheet, alvo As Range, i As Long
    Dim nomes As Variant, textos As Variant, macros As Variant
    Dim larg As Double, alt As Double, x As Double, y As Double, gap As Double

    CriarMenu

    Set ws = ThisWorkbook.Worksheets(ABA_ORC)
    Set alvo = Nome("Orc_Botoes")
    For i = ws.Shapes.Count To 1 Step -1
        If Left(ws.Shapes(i).Name, 4) = "btn_" Then ws.Shapes(i).Delete
    Next i
    alvo.Cells(1, 1).ClearContents

    nomes = Array("btn_form", "btn_novo", "btn_pdf", "btn_salvar")
    textos = Array(A("Abrir formul{a'}rio"), "Novo frete (limpar)", "Gerar PDF para o cliente", A("Salvar or{c,}amento"))
    macros = Array("AbrirOrcamento", "NovoFrete", "GerarPDF", "SalvarOrcamento")

    alt = 30: gap = 10
    larg = (alvo.Width - 3 * gap) / 4
    y = alvo.Top + 4
    For i = 0 To 3
        x = alvo.Left + i * (larg + gap)
        BotaoForma ws, CStr(nomes(i)), CStr(textos(i)), CStr(macros(i)), x, y, larg, alt, _
                   (i = 0 Or i = 3), 11
    Next i
    ws.Rows(alvo.Row).RowHeight = alt + 10

    ThisWorkbook.Worksheets("MENU").Activate
    MsgBox "Aba MENU e botoes criados.", vbInformation
End Sub

' Cria (ou recria) a aba MENU como primeira aba, com o botao ORCAMENTO
Private Sub CriarMenu()
    Dim ws As Worksheet, i As Long

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("MENU")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
        ws.Name = "MENU"
    End If
    For i = ws.Shapes.Count To 1 Step -1
        ws.Shapes(i).Delete
    Next i
    ws.Cells.Clear

    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ws.Columns("A").ColumnWidth = 3
    ws.Columns("B:H").ColumnWidth = 14
    ws.Rows(2).RowHeight = 40

    With ws.Range("B2:H2")
        .Merge
        .Value = "CALCULADORA DE FRETE"
        .Font.Name = "Arial"
        .Font.Size = 22
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 120)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With
    With ws.Range("B3")
        .Value = A("Escolha uma op{c,}{a~}o")
        .Font.Name = "Arial"
        .Font.Size = 11
        .Font.Color = RGB(107, 119, 133)
    End With

    BotaoForma ws, "btn_orcamento", A("OR{C,}AMENTO"), "AbrirOrcamento", _
               ws.Range("B5").Left, ws.Range("B5").Top, 260, 64, True, 20

    With ws.Range("B11")
        .Value = A("Abre o formul{a'}rio OR{C,}AMENTO DE FRETE. Os or{c,}amentos salvos ficam na aba Historico.")
        .Font.Name = "Arial"
        .Font.Size = 10
        .Font.Color = RGB(107, 119, 133)
    End With
    ws.Range("A1").Select
End Sub

' Desenha um botao (forma arredondada) ligado a uma macro
Private Sub BotaoForma(ws As Worksheet, nomeBtn As String, texto As String, macro As String, _
                       x As Double, y As Double, larg As Double, alt As Double, _
                       destaque As Boolean, tamFonte As Single)
    Dim shp As Shape
    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, x, y, larg, alt)
    shp.Name = nomeBtn
    shp.OnAction = macro
    shp.Line.ForeColor.RGB = RGB(31, 78, 120)
    shp.Line.Weight = 1.25
    If destaque Then
        shp.Fill.ForeColor.RGB = RGB(31, 78, 120)
    Else
        shp.Fill.ForeColor.RGB = RGB(255, 255, 255)
    End If
    With shp.TextFrame2.TextRange
        .Text = texto
        .Font.Bold = msoTrue
        .Font.Size = tamFonte
        .Font.Name = "Arial"
        If destaque Then
            .Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        Else
            .Font.Fill.ForeColor.RGB = RGB(31, 78, 120)
        End If
        .ParagraphFormat.Alignment = msoAlignCenter
    End With
    shp.TextFrame2.VerticalAnchor = msoAnchorMiddle
End Sub

'--------------------------------------------------------------
' Macro: cadastra uma rota nova na aba Rotas, por perguntas
'--------------------------------------------------------------
Public Sub AdicionarRota()
    Dim ws As Worksheet, linha As Long
    Dim nomeRota As String, origem As String, destino As String
    Dim km As Variant, pedIda As Variant, pedVolta As Variant

    Set ws = ThisWorkbook.Worksheets("Rotas")

    For linha = 5 To 4 + MAX_LINHAS
        If Len(Trim(CStr(ws.Cells(linha, 1).Value))) = 0 Then Exit For
    Next linha
    If linha > 4 + MAX_LINHAS Then
        MsgBox "O cadastro de rotas esta cheio (" & MAX_LINHAS & " rotas).", vbExclamation
        Exit Sub
    End If

    origem = InputBox("Cidade de origem:", "Nova rota", "Vila Velha")
    If Len(Trim(origem)) = 0 Then Exit Sub
    destino = InputBox("Cidade de destino:", "Nova rota")
    If Len(Trim(destino)) = 0 Then Exit Sub
    nomeRota = InputBox("Nome curto da rota (aparece na lista):", "Nova rota", "VV > " & destino)
    If Len(Trim(nomeRota)) = 0 Then Exit Sub

    If Not IsError(Application.Match(nomeRota, ws.Range("A5:A54"), 0)) Then
        MsgBox "Ja existe uma rota com esse nome.", vbExclamation
        Exit Sub
    End If

    km = PedirNumero("Distancia de ida (km):")
    If IsEmpty(km) Then Exit Sub
    pedIda = PedirNumero("Pedagio POR EIXO na ida (soma das pracas, R$):")
    If IsEmpty(pedIda) Then Exit Sub
    pedVolta = PedirNumero("Pedagio POR EIXO na volta (R$):", CStr(pedIda))
    If IsEmpty(pedVolta) Then Exit Sub

    ws.Cells(linha, 1).Value = nomeRota
    ws.Cells(linha, 2).Value = origem
    ws.Cells(linha, 3).Value = destino
    ws.Cells(linha, 4).Value = km
    ws.Cells(linha, 5).Value = pedIda
    ws.Cells(linha, 6).Value = pedVolta
    ws.Cells(linha, 7).Value = "cadastrada em " & Format(Date, "dd/mm/yyyy")

    MsgBox "Rota '" & nomeRota & "' cadastrada.", vbInformation
End Sub

Private Function PedirNumero(pergunta As String, Optional padrao As String = "") As Variant
    Dim resp As String
    Do
        resp = InputBox(pergunta, "Nova rota", padrao)
        If Len(Trim(resp)) = 0 Then
            PedirNumero = Empty
            Exit Function
        End If
        If IsNumeric(resp) Then
            PedirNumero = CDbl(resp)
            Exit Function
        End If
        MsgBox "Digite so numeros (use virgula para centavos).", vbExclamation
    Loop
End Function

'==============================================================
' FORMULARIO ORCAMENTO DE FRETE
' Os campos sao criados aqui, dentro do UserForm vazio frmOrcamento.
' A cada alteracao, os dados vao para a aba Orcamento, a planilha
' recalcula e o formulario mostra os valores atualizados.
'==============================================================

' Troca codigos ASCII por acentos (o modulo fica so com ASCII)
Private Function A(ByVal s As String) As String
    s = Replace(s, "{C,}", ChrW(199)): s = Replace(s, "{c,}", ChrW(231))
    s = Replace(s, "{A~}", ChrW(195)): s = Replace(s, "{a~}", ChrW(227))
    s = Replace(s, "{a'}", ChrW(225)): s = Replace(s, "{e'}", ChrW(233))
    s = Replace(s, "{i'}", ChrW(237)): s = Replace(s, "{o'}", ChrW(243))
    s = Replace(s, "{u'}", ChrW(250)): s = Replace(s, "{e^}", ChrW(234))
    s = Replace(s, "{o~}", ChrW(245)): s = Replace(s, "{3}", ChrW(179))
    s = Replace(s, "{o.}", ChrW(186)): s = Replace(s, "{.}", ChrW(183))
    s = Replace(s, "{a^}", ChrW(226)): s = Replace(s, "{a`}", ChrW(224))
    s = Replace(s, "{A'}", ChrW(193)): s = Replace(s, "{O~}", ChrW(213))
    s = Replace(s, "{ok}", ChrW(10004)): s = Replace(s, "{x}", ChrW(10006))
    A = s
End Function

'--------------------------------------------------------------
' Macro: abre o formulario ORCAMENTO DE FRETE
'--------------------------------------------------------------
Public Sub AbrirOrcamento()
    ' usa o formulario base (frmOrcamento ou, se nao existir, frmCliente)
    On Error Resume Next
    Set mForm = VBA.UserForms.Add("frmOrcamento")
    If mForm Is Nothing Then Set mForm = VBA.UserForms.Add("frmCliente")
    On Error GoTo 0
    If mForm Is Nothing Then GoTo SemForm

    Set mCampos = New Collection
    mCarregando = True
    AplicarPadroes True
    MontarForm
    CarregarDaPlanilha
    mCarregando = False
    FormAtualizar
    mForm.Show

    Set mCampos = Nothing
    Set mForm = Nothing
    Exit Sub
SemForm:
    MsgBox "Nao encontrei o formulario base (frmOrcamento ou frmCliente)." & vbLf & _
           "Importe um UserForm vazio no Editor do VBA.", vbExclamation
End Sub

' ---------- criacao dos controles ----------
Private Function Ctl(tipo As String, nomeCtl As String, l As Single, t As Single, _
                     w As Single, h As Single) As Object
    Dim ctrl As Object
    Set ctrl = mForm.Controls.Add(tipo, nomeCtl, True)
    ctrl.Left = l: ctrl.Top = t: ctrl.Width = w: ctrl.Height = h
    Set Ctl = ctrl
End Function

Private Function C(nomeCtl As String) As Object
    Set C = mForm.Controls(nomeCtl)
End Function

Private Function Rot(nomeCtl As String, txt As String, l As Single, t As Single, w As Single, _
                     h As Single, Optional negrito As Boolean = False, Optional tam As Single = 10, _
                     Optional fundo As Long = -1, Optional cor As Long = -1, _
                     Optional alinhar As Long = 1) As Object
    Dim lb As Object
    Set lb = Ctl("Forms.Label.1", nomeCtl, l, t, w, h)
    lb.Caption = A(txt)
    lb.Font.Name = "Arial"
    lb.Font.Size = tam
    lb.Font.Bold = negrito
    lb.TextAlign = alinhar
    lb.WordWrap = False
    If fundo >= 0 Then
        lb.BackStyle = 1
        lb.BackColor = fundo
    Else
        lb.BackStyle = 0
    End If
    If cor >= 0 Then lb.ForeColor = cor
    Set Rot = lb
End Function

Private Function Caixa(nomeCtl As String, l As Single, t As Single, w As Single, h As Single, _
                       Optional alinhar As Long = 1) As Object
    Dim tb As Object, ev As clsCampo
    Set tb = Ctl("Forms.TextBox.1", nomeCtl, l, t, w, h)
    tb.Font.Name = "Arial"
    tb.Font.Size = 10
    tb.BackColor = RGB(255, 245, 154)
    tb.ForeColor = RGB(0, 0, 200)
    tb.TextAlign = alinhar
    Set ev = New clsCampo
    Set ev.Txt = tb
    mCampos.Add ev
    Set Caixa = tb
End Function

Private Function Lista(nomeCtl As String, l As Single, t As Single, w As Single, h As Single, _
                       itens As Range) As Object
    Dim cb As Object, ev As clsCampo, cel As Range
    Set cb = Ctl("Forms.ComboBox.1", nomeCtl, l, t, w, h)
    cb.Font.Name = "Arial"
    cb.Font.Size = 10
    cb.BackColor = RGB(255, 245, 154)
    cb.ForeColor = RGB(0, 0, 200)
    cb.Style = 2   ' so escolher da lista
    If Not itens Is Nothing Then
        For Each cel In itens.Cells
            If Len(Trim(CStr(cel.Value))) > 0 Then cb.AddItem CStr(cel.Value)
        Next cel
    End If
    Set ev = New clsCampo
    Set ev.Cmb = cb
    mCampos.Add ev
    Set Lista = cb
End Function

Private Function Botao(nomeCtl As String, txt As String, acao As String, l As Single, t As Single, _
                       w As Single, h As Single, Optional destaque As Boolean = False) As Object
    Dim bt As Object, ev As clsCampo
    Set bt = Ctl("Forms.CommandButton.1", nomeCtl, l, t, w, h)
    bt.Caption = A(txt)
    bt.Font.Name = "Arial"
    bt.Font.Size = 11
    bt.Font.Bold = True
    ' no Mac a cor de fundo do botao e ignorada: destaque so pela cor do texto
    If destaque Then
        bt.ForeColor = RGB(31, 107, 20)
    Else
        bt.ForeColor = RGB(31, 78, 120)
    End If
    Set ev = New clsCampo
    Set ev.Btn = bt
    ev.Acao = acao
    mCampos.Add ev
    Set Botao = bt
End Function

Private Sub Secao(nomeCtl As String, txt As String, l As Single, t As Single, w As Single)
    Rot nomeCtl, "  " & txt, l, t, w, 18, True, 11, RGB(217, 226, 236)
End Sub

Private Sub MontarForm()
    Dim AZUL As Long, BRANCO As Long, VERDECL As Long, AUTOC As Long, CINZA_TX As Long
    Dim i As Long, j As Long, y As Single
    Dim xs As Variant, ws As Variant, cab As Variant

    AZUL = RGB(31, 78, 120): BRANCO = RGB(255, 255, 255)
    VERDECL = RGB(226, 239, 218): AUTOC = RGB(238, 241, 244): CINZA_TX = RGB(74, 88, 102)

    mForm.Caption = A("Or{c,}amento de Frete")
    mForm.Width = 762
    mForm.Height = 752
    mForm.BackColor = BRANCO
    On Error Resume Next
    mForm.Picture = Nothing
    On Error GoTo 0

    ' esconde os controles que ja vieram no formulario base
    For i = mForm.Controls.Count - 1 To 0 Step -1
        mForm.Controls(i).Visible = False
    Next i

    ' cabecalho
    Rot "lblTitulo", "  OR{C,}AMENTO DE FRETE", 0, 0, 762, 36, True, 18, AZUL, BRANCO
    Rot "lblInfo", "", 380, 10, 372, 18, True, 10, AZUL, BRANCO, 3

    ' 1. cliente / 2. transporte
    Secao "secCli", "1. CLIENTE", 12, 46, 356
    Secao "secTra", "2. TRANSPORTE", 384, 46, 366
    Rot "l1", "Nome do cliente", 12, 70, 104, 16
    Caixa "txtCliente", 120, 68, 248, 18
    Rot "l2", "CNPJ", 12, 92, 104, 16
    Caixa "txtCNPJ", 120, 90, 248, 18
    Rot "l3", "Telefone / WhatsApp", 12, 114, 104, 16
    Caixa "txtTelefone", 120, 112, 248, 18

    Rot "l4", "Rota", 384, 70, 92, 16
    Lista "cmbRota", 480, 68, 270, 18, Nome("Lista_Rotas")
    Rot "l5", "Dist{a^}ncia", 384, 92, 92, 16
    Rot "lblDist", "", 480, 90, 270, 18, False, 10, AUTOC, RGB(29, 107, 42)
    Rot "l6", "Volta vazia?", 384, 114, 92, 16
    Lista "cmbVolta", 480, 112, 270, 18, Nothing
    C("cmbVolta").AddItem "Sim"
    C("cmbVolta").AddItem A("N{a~}o")
    Rot "l7", "Ve{i'}culo", 384, 136, 92, 16
    Lista "cmbVeiculo", 480, 134, 270, 18, Nome("Lista_Veiculos")

    ' 3. mercadoria
    Secao "secMer", "3. MERCADORIA", 12, 164, 738
    Rot "l8", "Descri{c,}{a~}o", 12, 188, 104, 16
    Caixa "txtDescricao", 120, 186, 300, 18
    Rot "l9", "Valor da NF (R$)", 432, 188, 124, 16, False, 10, -1, -1, 3
    Caixa "txtNF", 560, 186, 190, 18, 3

    xs = Array(12, 220, 272, 336, 400, 464, 552, 650)
    ws = Array(206, 50, 62, 62, 62, 86, 96, 100)
    cab = Array("Volume", "Qtd", "Comp. (m)", "Larg. (m)", "Alt. (m)", "Peso/vol (kg)", _
                "Volume (m{3})", "Peso real (kg)")
    For j = 0 To 7
        Rot "h" & j, CStr(cab(j)), CSng(xs(j)), 212, CSng(ws(j)) - 2, 18, True, 9, AZUL, BRANCO, 2
    Next j
    For i = 1 To NLIN
        y = 212 + i * 20
        For j = 0 To 5
            Caixa "txtI" & i & "_" & (j + 1), CSng(xs(j)), y, CSng(ws(j)) - 2, 18, CLng(IIf(j = 0, 1, 3))
        Next j
        Rot "lblI" & i & "_7", "", CSng(xs(6)), y, CSng(ws(6)) - 2, 18, False, 10, AUTOC, RGB(29, 107, 42), 3
        Rot "lblI" & i & "_8", "", CSng(xs(7)), y, CSng(ws(7)) - 2, 18, False, 10, AUTOC, RGB(29, 107, 42), 3
    Next i
    y = 212 + (NLIN + 1) * 20
    Rot "lblTotTit", "TOTAL", 12, y, 204, 18, True, 10, VERDECL
    Rot "lblTotQtd", "", 220, y, 48, 18, True, 10, VERDECL, -1, 3
    Rot "lblTotMeio", "", 272, y, 278, 18, False, 10, VERDECL
    Rot "lblTotM3", "", 552, y, 94, 18, True, 10, VERDECL, -1, 3
    Rot "lblTotKg", "", 650, y, 98, 18, True, 10, VERDECL, -1, 3

    ' capacidade do veiculo com barras (peso e cubagem)
    y = y + 26
    With Rot("lblBarFundo", "", 12, y, 738, 36, False, 8, RGB(243, 249, 240))
        .BorderStyle = 1
        .BorderColor = RGB(143, 197, 122)
    End With
    Rot "lblBarTit", "CAPACIDADE DO VE{i'}CULO", 22, y + 6, 200, 14, True, 10
    Rot "lblBarVeic", "", 22, y + 20, 200, 12, False, 8, -1, CINZA_TX
    Rot "lblBarPesoTxt", "", 240, y + 3, 240, 13, False, 9
    Rot "lblBarPesoTrilho", "", 240, y + 17, 240, 7, False, 8, RGB(221, 227, 234)
    Rot "lblBarPeso", "", 240, y + 17, 1, 7, False, 8, RGB(31, 107, 20)
    Rot "lblBarPesoPct", "", 240, y + 25, 240, 11, False, 8, -1, CINZA_TX
    Rot "lblBarCubTxt", "", 500, y + 3, 240, 13, False, 9
    Rot "lblBarCubTrilho", "", 500, y + 17, 240, 7, False, 8, RGB(221, 227, 234)
    Rot "lblBarCub", "", 500, y + 17, 1, 7, False, 8, RGB(31, 107, 20)
    Rot "lblBarCubPct", "", 500, y + 25, 240, 11, False, 8, -1, CINZA_TX

    ' capacidade do veiculo
    y = y + 42
    Rot "lblCap0", "CAPACIDADE DO VE{i'}CULO", 12, y, 600, 14, True, 9, RGB(243, 249, 240)
    Rot "lblCap1", "", 12, y + 14, 600, 16, False, 10, RGB(243, 249, 240)
    Rot "lblCap2", "", 12, y + 30, 600, 16, False, 10, RGB(243, 249, 240)
    Rot "lblCabe", "", 620, y, 130, 46, True, 14, RGB(31, 107, 20), BRANCO, 2

    ' 4. valor do frete
    y = y + 56
    Secao "secVal", "4. VALOR DO FRETE", 12, y, 360
    Rot "l10", "Frete-peso", 12, y + 24, 250, 16
    Rot "lblFretePeso", "", 262, y + 24, 110, 16, False, 10, -1, -1, 3
    Rot "l11", "Seguro - ad valorem", 12, y + 44, 250, 16
    Rot "lblSeguro", "", 262, y + 44, 110, 16, False, 10, -1, -1, 3
    Rot "l12", "GRIS", 12, y + 64, 250, 16
    Rot "lblGris", "", 262, y + 64, 110, 16, False, 10, -1, -1, 3
    Rot "l13", "  VALOR DO FRETE", 12, y + 88, 250, 20, True, 11, VERDECL
    Rot "lblValorFrete", "", 262, y + 88, 110, 20, True, 11, VERDECL, -1, 3
    Rot "l14", "  PED{A'}GIO PROPORCIONAL (cobrado {a`} parte)", 12, y + 112, 250, 20, True, 10, VERDECL
    Rot "lblPedagio", "", 262, y + 112, 110, 20, True, 11, VERDECL, -1, 3

    Rot "l15", "  TOTAL DO OR{C,}AMENTO", 384, y + 30, 186, 46, True, 12, VERDECL
    Rot "lblTotal", "", 570, y + 30, 180, 46, True, 18, VERDECL, -1, 3
    Rot "l16", "Impostos e margem (aba Custos) j{a'} inclu{i'}dos no valor do frete.", _
        384, y + 82, 366, 14, False, 8, -1, RGB(107, 119, 133)
    Rot "l17", "Ped{a'}gio cobrado {a`} parte (vale-ped{a'}gio). Seguro e GRIS sobre o valor da NF.", _
        384, y + 96, 366, 14, False, 8, -1, RGB(107, 119, 133)

    ' botoes
    y = y + 146
    Botao "btnNovo", "Novo frete (limpar)", "novo", 12, y, 150, 28
    Botao "btnPDF", "Gerar PDF para o cliente", "pdf", 170, y, 190, 28
    Botao "btnSalvar", "Salvar or{c,}amento", "salvar", 450, y, 160, 28, True
    Botao "btnFechar", "Fechar", "fechar", 618, y, 132, 28
    mForm.Height = y + 28 + 40
End Sub

' ---------- planilha -> formulario ----------
Private Sub Escolher(cb As Object, texto As String)
    Dim i As Long
    cb.ListIndex = -1
    For i = 0 To cb.ListCount - 1
        If cb.List(i) = texto Then cb.ListIndex = i: Exit For
    Next i
End Sub

Private Function TextoNum(v As Variant, fmt As String) As String
    If IsEmpty(v) Then
        TextoNum = ""
    ElseIf Not IsNumeric(v) Then
        TextoNum = CStr(v)
    ElseIf CStr(v) = "" Then
        TextoNum = ""
    Else
        TextoNum = Format(v, fmt)
    End If
End Function

Private Sub CarregarDaPlanilha()
    Dim it As Range, i As Long, j As Long, v As Variant, fmts As Variant
    fmts = Array("", "", "0", "0.00", "0.00", "0.00", "0.0")

    C("txtCliente").Text = CStr(Valor("Orc_Cliente"))
    C("txtCNPJ").Text = CStr(Valor("Orc_CNPJ"))
    C("txtTelefone").Text = CStr(Valor("Orc_Telefone"))
    C("txtDescricao").Text = CStr(Valor("Orc_Descricao"))
    C("txtNF").Text = TextoNum(Valor("Orc_ValorNF"), "0.00")
    Escolher C("cmbRota"), CStr(Valor("Orc_Rota"))
    Escolher C("cmbVeiculo"), CStr(Valor("Orc_Veiculo"))
    If Left(CStr(Valor("Orc_VoltaVazia")), 1) = "N" Then
        C("cmbVolta").ListIndex = 1
    Else
        C("cmbVolta").ListIndex = 0
    End If

    Set it = Nome("Orc_Itens")
    For i = 1 To NLIN
        For j = 1 To 6
            v = it.Cells(i, j).Value
            If j = 1 Then
                C("txtI" & i & "_" & j).Text = CStr(v)
            Else
                C("txtI" & i & "_" & j).Text = TextoNum(v, CStr(fmts(j)))
            End If
        Next j
    Next i
End Sub

' ---------- formulario -> planilha ----------
Private Function Num(ByVal s As String) As Variant
    s = Trim(Replace(s, "R$", ""))
    If Len(s) = 0 Then
        Num = Empty
    ElseIf IsNumeric(s) Then
        Num = CDbl(s)
    Else
        Num = Empty
    End If
End Function

Private Sub PorNumero(cel As Range, s As String)
    Dim v As Variant
    v = Num(s)
    If IsEmpty(v) Then
        cel.MergeArea.ClearContents
    Else
        cel.Value = v
    End If
End Sub

Private Sub PorTexto(cel As Range, s As String)
    If Len(s) = 0 Then
        cel.MergeArea.ClearContents
    Else
        cel.Value = s
    End If
End Sub

Private Sub GravarNaPlanilha()
    Dim it As Range, i As Long, j As Long
    PorTexto Nome("Orc_Cliente"), C("txtCliente").Text
    PorTexto Nome("Orc_CNPJ"), C("txtCNPJ").Text
    PorTexto Nome("Orc_Telefone"), C("txtTelefone").Text
    PorTexto Nome("Orc_Descricao"), C("txtDescricao").Text
    PorNumero Nome("Orc_ValorNF"), C("txtNF").Text
    PorTexto Nome("Orc_Rota"), C("cmbRota").Text
    PorTexto Nome("Orc_Veiculo"), C("cmbVeiculo").Text
    If C("cmbVolta").ListIndex = 1 Then
        Nome("Orc_VoltaVazia").Value = A("N{a~}o")
    Else
        Nome("Orc_VoltaVazia").Value = "Sim"
    End If

    Set it = Nome("Orc_Itens")
    For i = 1 To NLIN
        PorTexto it.Cells(i, 1), C("txtI" & i & "_1").Text
        For j = 2 To 6
            PorNumero it.Cells(i, j), C("txtI" & i & "_" & j).Text
        Next j
    Next i
    For i = NLIN + 1 To NLIN_PLAN
        it.Rows(i).ClearContents
    Next i
End Sub

' ---------- recalcula e mostra ----------
Private Function Reais(v As Variant) As String
    If IsNumeric(v) Then Reais = "R$ " & Format(v, "#,##0.00") Else Reais = "-"
End Function

Public Sub FormAtualizar()
    Dim it As Range, i As Long, verde As Long, vermelho As Long
    If mCarregando Then Exit Sub
    If mForm Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    GravarNaPlanilha
    Application.Calculate

    Set it = Nome("Orc_Itens")
    For i = 1 To NLIN
        C("lblI" & i & "_7").Caption = TextoNumZ(it.Cells(i, 7).Value, "0.000")
        C("lblI" & i & "_8").Caption = TextoNumZ(it.Cells(i, 8).Value, "#,##0.0")
    Next i
    C("lblTotQtd").Caption = Format(Valor("Orc_QtdVolumes"), "0")
    C("lblTotM3").Caption = Format(Valor("Orc_VolumeM3"), "0.000")
    C("lblTotKg").Caption = Format(Valor("Frac_PesoReal"), "#,##0.0")

    C("lblInfo").Caption = A("N{o.} ") & Format(Valor("Orc_Numero"), "0000") & A("   {.}   ") & _
        Format(Date, "dd/mm/yyyy") & A("   {.}   Validade ") & CStr(ThisWorkbook.Worksheets(ABA_ORC).Range("H3").Value) & _
        A("   {.}   ") & CStr(Valor("Orc_Situacao")) & "  "
    C("lblDist").Caption = Format(Valor("Frac_Distancia"), "#,##0") & A(" km de ida   {.}   ") & _
        Format(Valor("Frac_KmTotal"), "#,##0") & " km ida e volta"

    C("lblBarVeic").Caption = CStr(Valor("Frac_Veiculo"))
    C("lblBarPesoTxt").Caption = "Peso: " & Format(Valor("Frac_PesoReal"), "#,##0") & " kg de " & _
        Format(Valor("Frac_CapKg"), "#,##0") & " kg"
    C("lblBarPesoPct").Caption = OcupLivre(Valor("Frac_UsoPeso"))
    Barra C("lblBarPeso"), Valor("Frac_UsoPeso")
    C("lblBarCubTxt").Caption = "Cubagem: " & Format(Valor("Orc_VolumeM3"), "0.000") & A(" m{3} de ") & _
        Format(Valor("Frac_CapM3"), "#,##0.0") & A(" m{3}")
    C("lblBarCubPct").Caption = OcupLivre(Valor("Frac_UsoVolume"))
    Barra C("lblBarCub"), Valor("Frac_UsoVolume")

    C("lblCap1").Caption = A("Peso: ") & Format(Valor("Frac_PesoReal"), "#,##0") & " de " & _
        Format(Valor("Frac_CapKg"), "#,##0") & " kg  (" & Format(Valor("Frac_UsoPeso"), "0%") & " usado)"
    C("lblCap2").Caption = A("Cubagem: ") & Format(Valor("Orc_VolumeM3"), "0.000") & " de " & _
        Format(Valor("Frac_CapM3"), "0.0") & A(" m{3}  (") & Format(Valor("Frac_UsoVolume"), "0%") & " usado)"
    verde = RGB(31, 107, 20): vermelho = RGB(192, 0, 0)
    If Left(CStr(Valor("Frac_Aviso")), 2) = "OK" Then
        C("lblCabe").Caption = A(vbLf & "{ok} CABE")
        C("lblCabe").BackColor = verde
    Else
        C("lblCabe").Caption = A(vbLf & "{x} N{A~}O CABE")
        C("lblCabe").BackColor = vermelho
    End If

    C("lblFretePeso").Caption = Reais(Valor("Frac_FretePeso"))
    C("lblSeguro").Caption = Reais(Valor("Frac_AdValorem"))
    C("lblGris").Caption = Reais(Valor("Frac_GRIS"))
    C("lblValorFrete").Caption = Reais(Valor("Frac_Preco"))
    C("lblPedagio").Caption = Reais(Valor("Frac_Pedagio"))
    C("lblTotal").Caption = Reais(Valor("Frac_Total")) & " "
    Application.ScreenUpdating = True
End Sub

' Texto "45% ocupado  .  55% livre" (ou quanto passou da capacidade)
Private Function OcupLivre(uso As Variant) As String
    Dim u As Double
    If IsNumeric(uso) Then u = CDbl(uso) Else u = 0
    If u > 1 Then
        OcupLivre = Format(u, "0%") & A(" ocupado   {.}   passou ") & Format(u - 1, "0%") & " da capacidade"
    Else
        OcupLivre = Format(u, "0%") & A(" ocupado   {.}   ") & Format(1 - u, "0%") & " livre"
    End If
End Function

' Ajusta a largura da barra verde (0 a 100% de 240 pontos); vermelha se passar de 100%
Private Sub Barra(bar As Object, uso As Variant)
    Dim u As Double
    If IsNumeric(uso) Then u = CDbl(uso) Else u = 0
    If u <= 0 Then
        bar.Visible = False
        Exit Sub
    End If
    bar.Visible = True
    If u > 1 Then
        bar.Width = 240
        bar.BackColor = RGB(192, 0, 0)
    Else
        bar.Width = 240 * u
        bar.BackColor = RGB(31, 107, 20)
    End If
End Sub

Private Function TextoNumZ(v As Variant, fmt As String) As String
    If IsNumeric(v) And CStr(v) <> "" Then
        If v <> 0 Then TextoNumZ = Format(v, fmt) Else TextoNumZ = ""
    Else
        TextoNumZ = ""
    End If
End Function

' ---------- botoes do formulario ----------
Public Sub FormBotao(acao As String)
    Select Case acao
        Case "fechar"
            Unload mForm
        Case "salvar"
            FormAtualizar
            SalvarOrcamento
            FormAtualizar
        Case "pdf"
            FormAtualizar
            mForm.Hide
            GerarPDF
            mForm.Show
        Case "novo"
            If MsgBox("Limpar o formul" & ChrW(225) & "rio e come" & ChrW(231) & "ar um novo or" & _
                      ChrW(231) & "amento?" & vbLf & "(Salve antes, se ainda n" & ChrW(227) & "o salvou.)", _
                      vbYesNo + vbQuestion) = vbYes Then
                LimparOrcamento
                mCarregando = True
                CarregarDaPlanilha
                mCarregando = False
                FormAtualizar
                C("txtCliente").SetFocus
            End If
    End Select
End Sub

'==============================================================
' ABA CONFIG - valores padrao do formulario de orcamento
'==============================================================
Public Sub CriarConfig()
    Dim ws As Worksheet, itens As Variant, it As Variant
    Dim linha As Long, cel As Range, lista As String

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Config")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = "Config"
    End If

    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ws.Columns("A").ColumnWidth = 3
    ws.Columns("B").ColumnWidth = 34
    ws.Columns("C").ColumnWidth = 24
    ws.Columns("D").ColumnWidth = 70

    With ws.Range("B2:D2")
        .Merge
        .Value = A("CONFIGURA{C,}{O~}ES DO OR{C,}AMENTO")
        .Font.Name = "Arial": .Font.Size = 16: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 120)
        .IndentLevel = 1
        .VerticalAlignment = xlCenter
    End With
    ws.Rows(2).RowHeight = 30
    ws.Range("B3").Value = A("Valores padr{a~}o do formul{a'}rio. Altere s{o'} as c{e'}lulas amarelas.")
    ws.Range("B3").Font.Name = "Arial": ws.Range("B3").Font.Size = 10
    ws.Range("B3").Font.Color = RGB(107, 119, 133)

    ws.Range("B4").Value = A("Par{a^}metro"): ws.Range("C4").Value = "Valor"
    ws.Range("D4").Value = A("Para que serve")
    With ws.Range("B4:D4")
        .Font.Name = "Arial": .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 120)
    End With

    ' nome definido, rotulo, valor inicial, validacao, formato, explicacao
    itens = Array( _
        Array("Def_Rota", "Rota padr{a~}o", "VV > Linhares", "=Lista_Rotas", "@", _
              "J{a'} vem escolhida no Novo frete e ao abrir o formul{a'}rio com a rota vazia."), _
        Array("Def_Veiculo", "Ve{i'}culo padr{a~}o", "Iveco Daily 55-180", "=Lista_Veiculos", "@", _
              "J{a'} vem escolhido no Novo frete e ao abrir o formul{a'}rio com o ve{i'}culo vazio."), _
        Array("Def_VoltaVazia", "Volta vazia (Sim/N{a~}o)", "Sim", "Sim,N{a~}o", "@", _
              "Sim = o cliente paga tamb{e'}m a volta vazia."), _
        Array("Def_Descricao", "Descri{c,}{a~}o padr{a~}o", "", "", "@", _
              "Opcional. Texto que j{a'} vem na descri{c,}{a~}o da mercadoria."), _
        Array("Def_Validade", "Validade do or{c,}amento (dias)", 7, "", "0", _
              "Aparece no topo do or{c,}amento e no PDF."), _
        Array("Def_Situacao", "Situa{c,}{a~}o inicial", "EM ABERTO", "", "@", _
              "Situa{c,}{a~}o de todo or{c,}amento novo."), _
        Array("Def_FreteMinimo", "Frete m{i'}nimo por cliente (R$)", 80, "", "R$ #,##0.00", _
              "Valor m{i'}nimo cobrado, mesmo para cargas pequenas."), _
        Array("Def_Diarias", "Di{a'}rias / alimenta{c,}{a~}o por viagem (R$)", 60, "", "R$ #,##0.00", _
              "Custo de alimenta{c,}{a~}o e outros por viagem, rateado entre os clientes."), _
        Array("Def_Ocupacao", "Ocupa{c,}{a~}o m{e'}dia do ve{i'}culo (%)", 0.8, "", "0%", _
              "Quanto da capacidade voc{e^} costuma vender por viagem."))

    linha = 5
    For Each it In itens
        ws.Cells(linha, 2).Value = A(CStr(it(1)))
        ws.Cells(linha, 2).Font.Name = "Arial"
        Set cel = ws.Cells(linha, 3)
        If Len(CStr(cel.Formula)) = 0 Then cel.Value = it(2)   ' nao sobrescreve o que ja foi ajustado
        cel.NumberFormat = CStr(it(4))
        cel.Font.Name = "Arial"
        cel.Font.Color = RGB(0, 0, 200)
        cel.Interior.Color = RGB(255, 245, 154)
        cel.Borders.Color = RGB(201, 184, 0)
        cel.HorizontalAlignment = xlLeft
        cel.Validation.Delete
        If Len(CStr(it(3))) > 0 Then
            lista = A(CStr(it(3)))
            cel.Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=lista
        End If
        ws.Cells(linha, 4).Value = A(CStr(it(5)))
        ws.Cells(linha, 4).Font.Name = "Arial"
        ws.Cells(linha, 4).Font.Size = 9
        ws.Cells(linha, 4).Font.Color = RGB(107, 119, 133)
        ThisWorkbook.Names.Add Name:=CStr(it(0)), RefersTo:="='Config'!$C$" & linha
        linha = linha + 1
    Next it

    ' a aba Fracionada passa a usar a Config
    Nome("Frac_FreteMinimo").Formula = "=Def_FreteMinimo"
    Nome("Frac_Diarias").Formula = "=Def_Diarias"
    Nome("Frac_Ocupacao").Formula = "=Def_Ocupacao"
    Nome("Frac_FreteMinimo").Font.Color = RGB(0, 128, 0)
    Nome("Frac_Diarias").Font.Color = RGB(0, 128, 0)
    Nome("Frac_Ocupacao").Font.Color = RGB(0, 128, 0)
    ' validade no topo do orcamento
    ThisWorkbook.Worksheets(ABA_ORC).Range("H3").Formula = "=Def_Validade&"" dias"""

    ws.Range("A1").Select
    MsgBox "Aba Config criada.", vbInformation
End Sub

' Preenche o orcamento com os valores padrao da aba Config.
' soVazios = True: so completa campos vazios (ao abrir o formulario).
Private Sub AplicarPadroes(soVazios As Boolean)
    If Not ExisteNome("Def_Rota") Then Exit Sub
    PadraoEm Nome("Orc_Rota"), Valor("Def_Rota"), soVazios
    PadraoEm Nome("Orc_Veiculo"), Valor("Def_Veiculo"), soVazios
    PadraoEm Nome("Orc_VoltaVazia"), Valor("Def_VoltaVazia"), soVazios
    PadraoEm Nome("Orc_Descricao"), Valor("Def_Descricao"), soVazios
    If Not soVazios Then
        If Len(CStr(Valor("Def_Situacao"))) > 0 Then Nome("Orc_Situacao").Value = Valor("Def_Situacao")
    End If
End Sub

Private Sub PadraoEm(cel As Range, v As Variant, soVazios As Boolean)
    If soVazios And Len(CStr(cel.Cells(1, 1).Value)) > 0 Then Exit Sub
    If Len(CStr(v)) = 0 Then Exit Sub
    cel.Cells(1, 1).Value = v
End Sub

Private Function ExisteNome(n As String) As Boolean
    Dim x As Name
    On Error Resume Next
    Set x = ThisWorkbook.Names(n)
    On Error GoTo 0
    ExisteNome = Not (x Is Nothing)
End Function
