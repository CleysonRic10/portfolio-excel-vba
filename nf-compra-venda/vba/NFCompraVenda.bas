Attribute VB_Name = "NFCompraVenda"
'==============================================================================
' NF de Compra -> Formacao de Preco -> Espelho de NF de Venda
' Autor : Cleyson Ricardo  (github.com/CleysonRic10)
' Versao: 1.0
'
' O que faz:
'   1. Le o XML de uma NF-e de compra (layout 4.00) e importa os itens.
'   2. Calcula o custo de aquisicao e o preco de venda pelo metodo do
'      markup divisor, usando os percentuais da aba Config.
'   3. Gera o espelho (pre-nota) da NF de venda, sem valor fiscal.
'
' Compativel com Excel para Windows e Mac: nao usa MSXML nem ADODB.
' Macro de entrada: Configurar  (cria as abas e os botoes)
'==============================================================================
Option Explicit

Private Const ABA_CONFIG As String = "Config"
Private Const ABA_COMPRA As String = "Compra"
Private Const ABA_VENDA As String = "Venda"
Private Const LIN_CAB As Long = 9        ' linha do cabecalho dos itens (aba Compra)
Private Const LIN_ITEM As Long = 10      ' primeira linha de itens (aba Compra)
Private Const NUM_COLS As Long = 14      ' colunas A ate N da aba Compra
Private Const LIN_VENDA As Long = 13     ' primeira linha de itens (aba Venda)

'==============================================================================
' 0. CONFIGURACAO INICIAL
'==============================================================================

' Cria (ou recria) as abas Config, Compra e Venda, com os botoes.
Public Sub Configurar()
    Application.ScreenUpdating = False
    MontarConfig
    MontarCompra
    MontarVenda
    Application.ScreenUpdating = True
    ThisWorkbook.Worksheets(ABA_CONFIG).Activate
    MsgBox U("Planilha pronta!") & vbCrLf & vbCrLf & _
           U("1. Revise os percentuais na aba Config.") & vbCrLf & _
           U("2. Na aba Compra, clique em 'Importar NF de compra'.") & vbCrLf & _
           U("3. Depois clique em 'Gerar espelho da NF de venda'."), _
           vbInformation, "NF Compra > Venda"
End Sub

Private Sub MontarConfig()
    Dim ws As Worksheet
    Set ws = ObterAba(ABA_CONFIG)
    ws.Cells.Clear

    ws.Range("A1").Value = U("Configura\e7\e3o da forma\e7\e3o de pre\e7o")
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14

    ws.Range("A3").Value = U("Percentuais sobre o pre\e7o de venda")
    ws.Range("A3").Font.Bold = True
    LinhaParam ws, 4, U("ICMS na venda"), 0.17, "pICMSVenda"
    LinhaParam ws, 5, "PIS", 0.0165, "pPIS"
    LinhaParam ws, 6, "COFINS", 0.076, "pCOFINS"
    LinhaParam ws, 7, U("Despesas operacionais"), 0.1, "pDespesas"
    LinhaParam ws, 8, "Margem de lucro", 0.15, "pMargem"

    ws.Range("A9").Value = "Total (precisa ser menor que 100%)"
    ws.Range("B9").Formula = "=SUM(B4:B8)"
    ws.Range("B9").NumberFormat = "0.00%"
    ws.Range("A9:B9").Font.Bold = True
    DefinirNome "pTotal", ws.Range("B9")

    ws.Range("A11").Value = U("Creditar o ICMS da compra? (Sim/N\e3o)")
    ws.Range("B11").Value = "Sim"
    ws.Range("B11").Interior.Color = RGB(255, 242, 204)
    With ws.Range("B11").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="Sim," & U("N\e3o")
    End With
    DefinirNome "creditarICMS", ws.Range("B11")

    ws.Range("A13").Value = "Dados do espelho de venda"
    ws.Range("A13").Font.Bold = True
    LinhaTexto ws, 14, "Sua empresa (emitente)", "Sua Empresa Exemplo Ltda", "emitNome"
    LinhaTexto ws, 15, "CNPJ do emitente", "12.345.678/0001-95", "emitCNPJ"
    LinhaTexto ws, 16, "Cliente", U("Cliente Exemplo Ind\fastria Ltda"), "cliNome"
    LinhaTexto ws, 17, "CNPJ/CPF do cliente", "98.765.432/0001-10", "cliDoc"
    LinhaTexto ws, 18, "Cidade/UF do cliente", U("Vit\f3ria/ES"), "cliCidade"

    ws.Range("A20").Value = U("Valores de exemplo. Confirme as al\edquotas reais com o seu contador.")
    ws.Range("A20").Font.Italic = True
    ws.Range("A21").Value = U("C\e9lulas amarelas podem ser alteradas.")
    ws.Range("A21").Font.Italic = True

    ws.Columns("A").ColumnWidth = 42
    ws.Columns("B").ColumnWidth = 32
End Sub

Private Sub MontarCompra()
    Dim ws As Worksheet, cab As Variant, i As Long
    Set ws = ObterAba(ABA_COMPRA)
    If ws.Buttons.Count > 0 Then ws.Buttons.Delete
    ws.Cells.Clear

    ws.Range("A1").Value = U("NF de compra e forma\e7\e3o do pre\e7o de venda")
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14

    ws.Range("A3").Value = "Fornecedor:"
    ws.Range("A4").Value = "CNPJ:"
    ws.Range("A5").Value = U("NF n\ba / s\e9rie:")
    ws.Range("A6").Value = U("Emiss\e3o:")
    ws.Range("A7").Value = "Chave de acesso:"
    ws.Range("A3:A7").Font.Bold = True

    cab = Array(U("C\f3digo"), U("Descri\e7\e3o"), "NCM", "Un.", "Qtd", U("V. unit. compra"), _
                "V. produtos", "Frete", "IPI", U("ICMS (cr\e9dito)"), "Custo total", _
                "Custo unit.", U("Pre\e7o venda unit."), "Lucro unit.")
    For i = 0 To UBound(cab)
        ws.Cells(LIN_CAB, i + 1).Value = cab(i)
    Next i
    FormatarCabecalho ws.Range(ws.Cells(LIN_CAB, 1), ws.Cells(LIN_CAB, NUM_COLS))

    ws.Columns("A").ColumnWidth = 16
    ws.Columns("B").ColumnWidth = 44
    ws.Columns("C:D").ColumnWidth = 10
    ws.Columns("E:N").ColumnWidth = 14

    CriarBotao ws, ws.Range("H2"), 240, U("1. Importar NF de compra (XML)"), "ImportarNFCompra"
    CriarBotao ws, ws.Range("H5"), 240, U("2. Gerar espelho da NF de venda"), "GerarEspelhoVenda"
End Sub

Private Sub MontarVenda()
    Dim ws As Worksheet
    Set ws = ObterAba(ABA_VENDA)
    ws.Cells.Clear
    ws.Range("A1").Value = U("O espelho da NF de venda aparece aqui depois do bot\e3o 2 na aba Compra.")
End Sub

'==============================================================================
' 1. IMPORTAR A NF DE COMPRA (XML)
'==============================================================================

Public Sub ImportarNFCompra()
    Dim arq As Variant, xml As String, ws As Worksheet
    Dim emit As String, ide As String
    Dim pos As Long, ini As Long, fim As Long, lin As Long, c As Long
    Dim det As String, prod As String, icms As String, ipi As String

    arq = EscolherArquivo()
    If VarType(arq) = vbBoolean Then Exit Sub   ' usuario cancelou

    xml = LerArquivoUTF8(CStr(arq))
    If InStr(1, xml, "<infNFe", vbBinaryCompare) = 0 Then
        MsgBox U("O arquivo escolhido n\e3o parece ser o XML de uma NF-e."), vbExclamation
        Exit Sub
    End If

    Set ws = ThisWorkbook.Worksheets(ABA_COMPRA)
    Application.ScreenUpdating = False
    ws.Range(ws.Cells(LIN_ITEM, 1), ws.Cells(ws.Rows.Count, NUM_COLS)).Clear
    ws.Range("B3:B7").ClearContents

    ' --- Cabecalho da nota ---
    emit = Trecho(xml, "emit")
    ide = Trecho(xml, "ide")
    ws.Range("B3").Value = Trecho(emit, "xNome")
    ws.Range("B4").NumberFormat = "@"
    ws.Range("B4").Value = FormatarCNPJ(Trecho(emit, "CNPJ"))
    ws.Range("B5").NumberFormat = "@"
    ws.Range("B5").Value = Trecho(ide, "nNF") & " / " & Trecho(ide, "serie")
    ws.Range("B6").NumberFormat = "dd/mm/yyyy"
    ws.Range("B6").Value = DataNFe(Trecho(ide, "dhEmi"))
    ws.Range("B6").HorizontalAlignment = xlLeft
    ws.Range("B7").NumberFormat = "@"
    ws.Range("B7").Value = ChaveDeAcesso(xml)

    ' --- Itens (cada bloco <det> e um produto) ---
    lin = LIN_ITEM
    pos = 1
    Do
        ini = InStr(pos, xml, "<det ", vbBinaryCompare)
        If ini = 0 Then Exit Do
        fim = InStr(ini, xml, "</det>", vbBinaryCompare)
        If fim = 0 Then Exit Do
        det = Mid$(xml, ini, fim - ini + 6)
        prod = Trecho(det, "prod")
        icms = Trecho(det, "ICMS")
        ipi = Trecho(det, "IPI")

        ws.Cells(lin, 1).NumberFormat = "@"
        ws.Cells(lin, 1).Value = Trecho(prod, "cProd")
        ws.Cells(lin, 2).Value = Trecho(prod, "xProd")
        ws.Cells(lin, 3).NumberFormat = "@"
        ws.Cells(lin, 3).Value = Trecho(prod, "NCM")
        ws.Cells(lin, 4).Value = Trecho(prod, "uCom")
        ws.Cells(lin, 5).Value = Num(Trecho(prod, "qCom"))
        ws.Cells(lin, 6).Value = Num(Trecho(prod, "vUnCom"))
        ws.Cells(lin, 7).Value = Num(Trecho(prod, "vProd"))
        ws.Cells(lin, 8).Value = Num(Trecho(prod, "vFrete"))
        ws.Cells(lin, 9).Value = Num(Trecho(ipi, "vIPI"))
        ws.Cells(lin, 10).Value = Num(Trecho(icms, "vICMS"))

        ' Custo total = produtos + frete + IPI - credito de ICMS (se aplicavel)
        ws.Cells(lin, 11).Formula = "=G" & lin & "+H" & lin & "+I" & lin & _
                                    "-IF(creditarICMS=""Sim"",J" & lin & ",0)"
        ' Custo unitario
        ws.Cells(lin, 12).Formula = "=IF(E" & lin & ">0,K" & lin & "/E" & lin & ",0)"
        ' Preco de venda = custo unitario / (1 - soma dos percentuais)  [markup divisor]
        ws.Cells(lin, 13).Formula = "=IF(pTotal<1,ROUND(L" & lin & "/(1-pTotal),2),NA())"
        ' Lucro unitario = preco x margem
        ws.Cells(lin, 14).Formula = "=IFERROR(ROUND(M" & lin & "*pMargem,2),0)"

        lin = lin + 1
        pos = fim + 6
    Loop

    If lin = LIN_ITEM Then
        Application.ScreenUpdating = True
        MsgBox U("Nenhum item encontrado no XML."), vbExclamation
        Exit Sub
    End If

    ' --- Totais ---
    ws.Cells(lin, 2).Value = "TOTAL"
    For c = 7 To 11
        ws.Cells(lin, c).Formula = "=SUM(" & ws.Cells(LIN_ITEM, c).Address(False, False) & ":" & _
                                   ws.Cells(lin - 1, c).Address(False, False) & ")"
    Next c
    ws.Range(ws.Cells(lin, 1), ws.Cells(lin, NUM_COLS)).Font.Bold = True
    ws.Range(ws.Cells(lin, 1), ws.Cells(lin, NUM_COLS)).Borders(xlEdgeTop).LineStyle = xlContinuous

    ws.Cells(lin + 2, 2).Value = "Lucro total previsto (vendendo tudo):"
    ws.Cells(lin + 2, 7).Formula = "=SUMPRODUCT(E" & LIN_ITEM & ":E" & (lin - 1) & _
                                   ",N" & LIN_ITEM & ":N" & (lin - 1) & ")"
    ws.Range(ws.Cells(lin + 2, 2), ws.Cells(lin + 2, 7)).Font.Bold = True

    ws.Range(ws.Cells(LIN_ITEM, 5), ws.Cells(lin + 2, NUM_COLS)).NumberFormat = "#,##0.00"
    ws.Range(ws.Cells(LIN_ITEM, 13), ws.Cells(lin - 1, 13)).Interior.Color = RGB(226, 239, 218)
    ws.Range(ws.Cells(LIN_ITEM, 13), ws.Cells(lin - 1, 13)).Font.Bold = True

    Application.ScreenUpdating = True
    ws.Activate
    MsgBox CStr(lin - LIN_ITEM) & U(" itens importados da NF ") & ws.Range("B5").Value & ".", _
           vbInformation, "NF Compra > Venda"
End Sub

'==============================================================================
' 2. GERAR O ESPELHO DA NF DE VENDA
'==============================================================================

Public Sub GerarEspelhoVenda()
    Dim wc As Worksheet, wv As Worksheet
    Dim lin As Long, lv As Long, n As Long
    Dim aliqICMS As Double, totProd As Double, totICMS As Double
    Dim qtd As Double, preco As Double, vTot As Double, vICMS As Double

    Set wc = ThisWorkbook.Worksheets(ABA_COMPRA)
    If Len(Trim$(CStr(wc.Cells(LIN_ITEM, 1).Value))) = 0 Then
        MsgBox U("Importe primeiro uma NF de compra (bot\e3o 1)."), vbExclamation
        Exit Sub
    End If
    wc.Calculate
    If IsError(wc.Cells(LIN_ITEM, 13).Value) Then
        MsgBox U("A soma dos percentuais na aba Config precisa ser menor que 100%."), vbExclamation
        Exit Sub
    End If

    aliqICMS = CDbl(ValorNome("pICMSVenda"))

    Set wv = ThisWorkbook.Worksheets(ABA_VENDA)
    Application.ScreenUpdating = False
    wv.Cells.Clear

    ' --- Cabecalho ---
    wv.Range("A1").Value = "ESPELHO DE NOTA FISCAL DE VENDA"
    wv.Range("A1").Font.Bold = True
    wv.Range("A1").Font.Size = 14
    wv.Range("A2").Value = U("Pr\e9-nota para confer\eancia - sem valor fiscal")
    wv.Range("A2").Font.Italic = True

    wv.Range("A4").Value = "Emitente:"
    wv.Range("B4").Value = ValorNome("emitNome")
    wv.Range("A5").Value = "CNPJ:"
    wv.Range("B5").Value = ValorNome("emitCNPJ")
    wv.Range("A6").Value = "Cliente:"
    wv.Range("B6").Value = ValorNome("cliNome")
    wv.Range("A7").Value = "CNPJ/CPF:"
    wv.Range("B7").Value = ValorNome("cliDoc")
    wv.Range("A8").Value = "Cidade/UF:"
    wv.Range("B8").Value = ValorNome("cliCidade")
    wv.Range("A9").Value = U("Data de emiss\e3o:")
    wv.Range("B9").NumberFormat = "dd/mm/yyyy"
    wv.Range("B9").Value = Date
    wv.Range("B9").HorizontalAlignment = xlLeft
    wv.Range("A10").Value = "Ref. NF de compra:"
    wv.Range("B10").Value = wc.Range("B5").Value & " - " & wc.Range("B3").Value
    wv.Range("A4:A10").Font.Bold = True

    wv.Range("A12:I12").Value = Array(U("C\f3digo"), U("Descri\e7\e3o"), "NCM", "Un.", "Qtd", _
                                      "V. unit.", "V. total", "ICMS %", "ICMS R$")
    FormatarCabecalho wv.Range("A12:I12")

    ' --- Itens: vende a mesma quantidade comprada, pelo preco calculado ---
    lin = LIN_ITEM
    lv = LIN_VENDA
    Do While Len(Trim$(CStr(wc.Cells(lin, 1).Value))) > 0
        qtd = CDbl(wc.Cells(lin, 5).Value)
        preco = CDbl(wc.Cells(lin, 13).Value)
        vTot = R2(qtd * preco)
        vICMS = R2(vTot * aliqICMS)

        wv.Cells(lv, 1).NumberFormat = "@"
        wv.Cells(lv, 1).Value = wc.Cells(lin, 1).Value
        wv.Cells(lv, 2).Value = wc.Cells(lin, 2).Value
        wv.Cells(lv, 3).NumberFormat = "@"
        wv.Cells(lv, 3).Value = wc.Cells(lin, 3).Value
        wv.Cells(lv, 4).Value = wc.Cells(lin, 4).Value
        wv.Cells(lv, 5).Value = qtd
        wv.Cells(lv, 6).Value = preco
        wv.Cells(lv, 7).Value = vTot
        wv.Cells(lv, 8).Value = aliqICMS
        wv.Cells(lv, 9).Value = vICMS

        totProd = totProd + vTot
        totICMS = totICMS + vICMS
        lin = lin + 1
        lv = lv + 1
        n = n + 1
    Loop

    wv.Range(wv.Cells(LIN_VENDA, 5), wv.Cells(lv - 1, 7)).NumberFormat = "#,##0.00"
    wv.Range(wv.Cells(LIN_VENDA, 8), wv.Cells(lv - 1, 8)).NumberFormat = "0.00%"
    wv.Range(wv.Cells(LIN_VENDA, 9), wv.Cells(lv - 1, 9)).NumberFormat = "#,##0.00"

    ' --- Totais da nota ---
    lv = lv + 1
    LinhaTotal wv, lv, "Valor total dos produtos", totProd
    LinhaTotal wv, lv + 1, U("Base de c\e1lculo do ICMS"), totProd
    LinhaTotal wv, lv + 2, "Valor do ICMS", totICMS
    LinhaTotal wv, lv + 3, "PIS (informativo)", R2(totProd * CDbl(ValorNome("pPIS")))
    LinhaTotal wv, lv + 4, "COFINS (informativo)", R2(totProd * CDbl(ValorNome("pCOFINS")))
    LinhaTotal wv, lv + 5, "VALOR TOTAL DA NOTA", totProd
    wv.Range(wv.Cells(lv + 5, 6), wv.Cells(lv + 5, 7)).Font.Bold = True
    wv.Range(wv.Cells(lv + 5, 6), wv.Cells(lv + 5, 7)).Borders(xlEdgeTop).LineStyle = xlContinuous

    wv.Columns("A").ColumnWidth = 18
    wv.Columns("B").ColumnWidth = 44
    wv.Columns("C:D").ColumnWidth = 10
    wv.Columns("E:I").ColumnWidth = 13

    On Error Resume Next   ' ajustes de impressao (ignora se a impressora nao responder)
    With wv.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
    End With
    On Error GoTo 0

    Application.ScreenUpdating = True
    wv.Activate
    MsgBox U("Espelho gerado com ") & n & " itens." & vbCrLf & _
           "Valor total: R$ " & Format(totProd, "#,##0.00"), vbInformation, "NF Compra > Venda"
End Sub

'==============================================================================
' FUNCOES AUXILIARES
'==============================================================================

' Textos com acento: o modulo fica 100% ASCII e importa igual no Windows e no Mac.
' Ex.: U("Descri\e7\e3o") -> "Descricao" com cedilha e til.
Private Function U(ByVal s As String) As String
    Dim i As Long, saida As String, ch As String
    i = 1
    Do While i <= Len(s)
        ch = Mid$(s, i, 1)
        If ch = "\" And i + 2 <= Len(s) Then
            saida = saida & ChrW(CLng("&H" & Mid$(s, i + 1, 2)))
            i = i + 3
        Else
            saida = saida & ch
            i = i + 1
        End If
    Loop
    U = saida
End Function

' Retorna a aba pelo nome; cria se nao existir.
Private Function ObterAba(ByVal nome As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nome)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = nome
    End If
    Set ObterAba = ws
End Function

Private Sub LinhaParam(ws As Worksheet, ByVal lin As Long, ByVal rotulo As String, _
                       ByVal valor As Double, ByVal nome As String)
    ws.Cells(lin, 1).Value = rotulo
    ws.Cells(lin, 2).Value = valor
    ws.Cells(lin, 2).NumberFormat = "0.00%"
    ws.Cells(lin, 2).Interior.Color = RGB(255, 242, 204)
    DefinirNome nome, ws.Cells(lin, 2)
End Sub

Private Sub LinhaTexto(ws As Worksheet, ByVal lin As Long, ByVal rotulo As String, _
                       ByVal valor As String, ByVal nome As String)
    ws.Cells(lin, 1).Value = rotulo
    ws.Cells(lin, 2).NumberFormat = "@"
    ws.Cells(lin, 2).Value = valor
    ws.Cells(lin, 2).Interior.Color = RGB(255, 242, 204)
    DefinirNome nome, ws.Cells(lin, 2)
End Sub

Private Sub LinhaTotal(ws As Worksheet, ByVal lin As Long, ByVal rotulo As String, ByVal valor As Double)
    ws.Cells(lin, 6).Value = rotulo
    ws.Cells(lin, 6).HorizontalAlignment = xlRight
    ws.Cells(lin, 7).Value = valor
    ws.Cells(lin, 7).NumberFormat = "#,##0.00"
End Sub

' Cria (ou redefine) um nome de intervalo usado nas formulas.
Private Sub DefinirNome(ByVal nome As String, alvo As Range)
    On Error Resume Next
    ThisWorkbook.Names(nome).Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add Name:=nome, RefersTo:="='" & alvo.Worksheet.Name & "'!" & alvo.Address
End Sub

Private Function ValorNome(ByVal nome As String) As Variant
    ValorNome = ThisWorkbook.Names(nome).RefersToRange.Value
End Function

Private Sub FormatarCabecalho(r As Range)
    With r
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(11, 58, 91)
        .WrapText = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .RowHeight = 30
    End With
End Sub

Private Sub CriarBotao(ws As Worksheet, ancora As Range, ByVal largura As Double, _
                       ByVal texto As String, ByVal macro As String)
    Dim b As Object
    Set b = ws.Buttons.Add(ancora.Left, ancora.Top, largura, 28)
    b.Caption = texto
    b.OnAction = macro
End Sub

' Abre a janela para escolher o XML.
Private Function EscolherArquivo() As Variant
    #If Mac Then
        EscolherArquivo = Application.GetOpenFilename()
    #Else
        EscolherArquivo = Application.GetOpenFilename("XML da NF-e (*.xml),*.xml", , _
                                                      "Selecione o XML da NF de compra")
    #End If
End Function

' Le o arquivo inteiro e converte de UTF-8 (padrao da NF-e) para texto.
Private Function LerArquivoUTF8(ByVal caminho As String) As String
    Dim f As Integer, tam As Long, bytes() As Byte
    f = FreeFile
    Open caminho For Binary Access Read As #f
    tam = LOF(f)
    If tam = 0 Then
        Close #f
        Exit Function
    End If
    ReDim bytes(0 To tam - 1)
    Get #f, , bytes
    Close #f
    LerArquivoUTF8 = Utf8ParaTexto(bytes)
End Function

Private Function Utf8ParaTexto(bytes() As Byte) As String
    Dim i As Long, n As Long, c As Long, buf As String, p As Long
    n = UBound(bytes) + 1
    buf = Space$(n)
    If n >= 3 Then
        If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then i = 3   ' pula o BOM
    End If
    Do While i < n
        c = bytes(i)
        If c < &H80 Then
            i = i + 1
        ElseIf (c And &HE0) = &HC0 And i + 1 < n Then
            c = ((c And &H1F) * &H40) Or (bytes(i + 1) And &H3F)
            i = i + 2
        ElseIf (c And &HF0) = &HE0 And i + 2 < n Then
            c = ((c And &HF) * &H1000&) Or ((bytes(i + 1) And &H3F) * &H40) Or (bytes(i + 2) And &H3F)
            i = i + 3
        Else
            c = 63   ' caractere desconhecido vira "?"
            i = i + 1
        End If
        p = p + 1
        Mid$(buf, p, 1) = ChrW(c)
    Loop
    Utf8ParaTexto = Left$(buf, p)
End Function

' Conteudo entre <tag> e </tag> (primeira ocorrencia). Aceita tags com atributos.
Private Function Trecho(ByVal texto As String, ByVal tag As String) As String
    Dim ini As Long, fimAbre As Long, fim As Long
    ini = InStr(1, texto, "<" & tag & ">", vbBinaryCompare)
    If ini = 0 Then ini = InStr(1, texto, "<" & tag & " ", vbBinaryCompare)
    If ini = 0 Then Exit Function
    fimAbre = InStr(ini, texto, ">", vbBinaryCompare)
    fim = InStr(fimAbre, texto, "</" & tag & ">", vbBinaryCompare)
    If fim = 0 Then Exit Function
    Trecho = Mid$(texto, fimAbre + 1, fim - fimAbre - 1)
End Function

' Numeros no XML usam ponto decimal; Val() le ponto em qualquer idioma do Excel.
Private Function Num(ByVal s As String) As Double
    Num = Val(Trim$(s))
End Function

' Arredondamento comercial (o Round do VBA arredonda 0,5 para o par).
Private Function R2(ByVal v As Double) As Double
    R2 = Application.WorksheetFunction.Round(v, 2)
End Function

Private Function DataNFe(ByVal s As String) As Variant
    If Len(s) >= 10 Then
        DataNFe = DateSerial(CInt(Left$(s, 4)), CInt(Mid$(s, 6, 2)), CInt(Mid$(s, 9, 2)))
    Else
        DataNFe = s
    End If
End Function

Private Function ChaveDeAcesso(ByVal xml As String) As String
    Dim p As Long
    p = InStr(1, xml, "Id=""NFe", vbBinaryCompare)
    If p > 0 Then ChaveDeAcesso = Mid$(xml, p + 7, 44)
End Function

Private Function FormatarCNPJ(ByVal s As String) As String
    If Len(s) = 14 Then
        FormatarCNPJ = Left$(s, 2) & "." & Mid$(s, 3, 3) & "." & Mid$(s, 6, 3) & "/" & _
                       Mid$(s, 9, 4) & "-" & Right$(s, 2)
    Else
        FormatarCNPJ = s
    End If
End Function
