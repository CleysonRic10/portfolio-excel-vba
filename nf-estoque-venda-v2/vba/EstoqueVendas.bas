Attribute VB_Name = "EstoqueVendas"
'==============================================================================
' Controle de Compras, Estoque e Vendas a partir da NF-e
' Autor : Cleyson Ricardo  (github.com/CleysonRic10)
' Versao: 2.2  (venda pelo formulario, historico e PDF simulado)
'
' O que faz:
'   1. Le o XML de uma NF-e de compra (layout 4.00), calcula o custo de cada
'      item e da ENTRADA no estoque (com custo medio ponderado).
'   2. Calcula o preco de venda pelo metodo do markup divisor (aba Config).
'   3. No formulario frmVenda, busca o cliente, salva orcamentos e confirma
'      a venda (baixa o estoque), mostrando o historico do cliente.
'   4. Registra compras, orcamentos e vendas na aba Movimentos e gera o PDF
'      da nota de venda (SIMULACAO, sem valor fiscal).
'
' Compativel com Excel para Windows e Mac: nao usa MSXML, ADODB nem Dictionary.
' Macro de entrada: Configurar  (cria as abas e os botoes)
'==============================================================================
Option Explicit

Private Const APP_TITULO As String = "NF Compra > Estoque > Venda"

Private Const ABA_CONFIG As String = "Config"
Private Const ABA_MENU As String = "MENU"
Private Const ABA_ESTOQUE As String = "Estoque"
Private Const ABA_MOV As String = "Movimentos"
Private Const ABA_CLIENTE As String = "CLIENTE"

' Aba CLIENTE
Private Const CLI_CAB As Long = 11
Private Const CLI_INI As Long = 12
Private Const MOV_ORC As Long = 21    ' coluna U de Movimentos: orcamento da venda
Private Const ABA_NOTA As String = "NotaTemp"    ' aba provisoria para o PDF
Private ultimaNF As String                       ' NF da ultima venda confirmada

' Aba Estoque
Private Const EST_CAB As Long = 11
Private Const EST_INI As Long = 12
Private Const EST_FIM As Long = 2000

' Aba Movimentos
Private Const MOV_CAB As Long = 11
Private Const MOV_INI As Long = 12


' Dados da NF lida do XML (preenchem o formulario frmCompra)
Public nfFornecedor As String, nfCNPJ As String, nfNumero As String, nfSerie As String
Public nfChave As String, nfEmissao As Variant, nfDataEntrada As Date
Public nfItens() As Variant, nfQtdItens As Long, nfTotal As Double
Public nfEmpresa As String, nfEmpresaCNPJ As String
Public nfCliente As String, nfClienteDoc As String, nfClienteCidade As String

'==============================================================================
' 0. CONFIGURACAO INICIAL
'==============================================================================

' Cria (ou recria) todas as abas, com os botoes.
Public Sub Configurar()
    Dim ws As Worksheet
    Set ws = AbaSeExistir(ABA_ESTOQUE)
    If Not ws Is Nothing Then
        If Len(CStr(ws.Cells(EST_INI, 1).Value)) > 0 Then
            If MsgBox(U("J\e1 existem produtos no estoque.") & vbCrLf & vbCrLf & _
                      U("Configurar de novo APAGA o estoque, as vendas e o hist\f3rico. Continuar?"), _
                      vbYesNo + vbExclamation, APP_TITULO) = vbNo Then Exit Sub
        End If
    End If

    Application.ScreenUpdating = False
    MontarConfig
    MontarMenu
    MontarEstoque
    MontarMovimentos
    MontarClientes
    Application.ScreenUpdating = True
    ThisWorkbook.Worksheets(ABA_CONFIG).Activate

    MsgBox U("Planilha pronta!") & vbCrLf & vbCrLf & _
           U("1. Revise os percentuais na aba Config.") & vbCrLf & _
           U("2. Na aba MENU, importe o XML, confira os dados e clique em Confirmar.") & vbCrLf & _
           U("3. No bot\e3o VENDA, salve o or\e7amento e confirme a venda."), _
           vbInformation, APP_TITULO
End Sub

Private Sub MontarConfig()
    Dim ws As Worksheet
    Set ws = ObterAba(ABA_CONFIG)
    ws.Cells.Clear
    Titulo ws, U("Configura\e7\e3o")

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

    ws.Range("A13").Value = U("Valores de exemplo. Confirme as al\edquotas reais com o seu contador.")
    ws.Range("A13").Font.Italic = True
    ws.Range("A14").Value = U("C\e9lulas amarelas podem ser alteradas.")
    ws.Range("A14").Font.Italic = True

    ws.Columns("A").ColumnWidth = 42
    ws.Columns("B").ColumnWidth = 32
    CamposEmpresa ws, "", "", 1
End Sub

' Dados da empresa e numero do proximo orcamento (antes ficavam na aba Venda)
Private Sub CamposEmpresa(ws As Worksheet, ByVal nome As String, ByVal cnpj As String, ByVal prox As Long)
    ws.Range("A16").Value = "Empresa (preenchido pela NF de compra)"
    ws.Range("A16").Font.Bold = True
    ws.Range("A17").Value = "Emitente"
    ws.Range("A18").Value = "CNPJ do emitente"
    ws.Range("A19").Value = U("Pr\f3ximo or\e7amento")
    ws.Range("B17:B18").NumberFormat = "@"
    ws.Range("B17").Value = nome
    ws.Range("B18").Value = cnpj
    ws.Range("B19").Value = prox
    ws.Range("B19").HorizontalAlignment = xlLeft
    DefinirNome "emitNome", ws.Range("B17")
    DefinirNome "emitCNPJ", ws.Range("B18")
    DefinirNome "proxVenda", ws.Range("B19")
End Sub

' Leva os dados da aba Venda para a Config e exclui as abas Venda e Espelho
Private Sub RemoverAbasAntigas()
    Dim nome As String, cnpj As String, prox As Long, n As Variant
    If Not AbaSeExistir("Venda") Is Nothing Then
        nome = CStr(ValorNome("emitNome"))
        cnpj = CStr(ValorNome("emitCNPJ"))
        prox = CLng(Val(CStr(ValorNome("proxVenda"))))
        If prox < 1 Then prox = 1
        CamposEmpresa ThisWorkbook.Worksheets(ABA_CONFIG), nome, cnpj, prox
    End If
    On Error Resume Next
    For Each n In Array("cliNome", "cliDoc", "cliCidade", "ListaProdutos")
        ThisWorkbook.Names(n).Delete
    Next n
    Application.DisplayAlerts = False
    ThisWorkbook.Worksheets("Venda").Delete
    ThisWorkbook.Worksheets("Espelho").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
End Sub

' Aba MENU: reaproveita a Planilha1, se existir. Nao mexe no que ja foi
' arrumado a mao; so cria o titulo e os botoes que estiverem faltando.
Public Sub MontarMenu()
    Dim ws As Worksheet, topo As Double, esq As Double, larg As Double, b As Object
    Set ws = AbaSeExistir(ABA_MENU)
    If ws Is Nothing Then
        Set ws = AbaSeExistir("Planilha1")
        If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
        ws.Name = ABA_MENU
    End If
    If Application.WorksheetFunction.CountA(ws.Cells) = 0 Then Titulo ws, "MENU"

    Set b = BotaoDaMacro(ws, "ImportarNFCompra")
    If b Is Nothing Then
        CriarBotao ws, ws.Range("B3"), 260, U("Importar NF de compra (XML)"), "ImportarNFCompra"
        Set b = BotaoDaMacro(ws, "ImportarNFCompra")
    End If
    esq = b.Left
    topo = b.Top + b.Height + 16
    larg = b.Width

    If BotaoDaMacro(ws, "NovaVenda") Is Nothing Then
        Set b = ws.Buttons.Add(esq, topo, larg, 28)
        b.Caption = "VENDA"
        b.OnAction = "NovaVenda"
    End If
End Sub

Private Function BotaoDaMacro(ws As Worksheet, ByVal macro As String) As Object
    Dim b As Object
    For Each b In ws.Buttons
        If InStr(1, b.OnAction, macro, vbTextCompare) > 0 Then
            Set BotaoDaMacro = b
            Exit Function
        End If
    Next b
End Function

' Atualiza uma planilha ja em uso, sem apagar dados.
Public Sub AtualizarPlanilha()
    Dim wm As Worksheet, r As Long, num As Long, anterior As Long, nf As String
    Application.ScreenUpdating = False
    If AbaSeExistir(ABA_CLIENTE) Is Nothing Then MontarClientes
    Set wm = ThisWorkbook.Worksheets(ABA_MOV)
    wm.Cells(MOV_CAB, 18).Value = "CNPJ/CPF"
    wm.Cells(MOV_CAB, 20).Value = "Total documento"
    ' registros antigos: Entrada vira Compra, Saida vira Venda (NF 0001/aa)
    ' e o orcamento fica ORC n
    CabecalhoOrcamento wm
    For r = MOV_INI To wm.Cells(wm.Rows.Count, 1).End(xlUp).Row
        If wm.Cells(r, 2).Value = "Entrada" Then wm.Cells(r, 2).Value = "Compra"
        If wm.Cells(r, 2).Value = U("Sa\edda") Then wm.Cells(r, 2).Value = "Venda"
        If wm.Cells(r, 2).Value = U("Or\e7ado") Then
            num = NumeroDoc(CStr(wm.Cells(r, 3).Value))
            If num > 0 Then wm.Cells(r, 3).Value = "ORC " & num
        ElseIf wm.Cells(r, 2).Value = "Venda" And Not (CStr(wm.Cells(r, 3).Value) Like "NF ####/##") Then
            num = NumeroDoc(CStr(wm.Cells(r, 3).Value))
            If num <> anterior Then nf = ProximaNF()
            anterior = num
            wm.Cells(r, MOV_ORC).Value = "ORC " & num
            wm.Cells(r, 3).NumberFormat = "@"
            wm.Cells(r, 3).Value = nf
        End If
    Next r
    ' entradas antigas sem preco de venda recebem o preco atual do estoque
    For r = MOV_INI To wm.Cells(wm.Rows.Count, 1).End(xlUp).Row
        If wm.Cells(r, 2).Value = "Compra" And IsEmpty(wm.Cells(r, 9).Value) Then
            num = LinhaEstoque(CStr(wm.Cells(r, 5).Value))
            If num > 0 Then
                wm.Cells(r, 9).Value = ThisWorkbook.Worksheets(ABA_ESTOQUE).Cells(num, 7).Value
                wm.Cells(r, 9).NumberFormat = "#,##0.00"
            End If
        End If
    Next r
    MontarMenu
    RemoverAbasAntigas
    Application.ScreenUpdating = True
    ThisWorkbook.Worksheets(ABA_MENU).Activate
    MsgBox "Planilha atualizada.", vbInformation, APP_TITULO
End Sub

' Aba CLIENTE com 10 clientes ficticios. Se ja existir, nao altera.
Private Sub MontarClientes()
    Dim ws As Worksheet, dados As Variant, i As Long, c As Long, campos As Variant
    If Not AbaSeExistir(ABA_CLIENTE) Is Nothing Then Exit Sub
    Set ws = ObterAba(ABA_CLIENTE)
    Titulo ws, "Clientes"
    ws.Range("A2").Value = U("Dados fict\edcios. A venda busca o cliente pelo CNPJ/CPF.")
    ws.Range("A2").Font.Italic = True
    Cabecalho ws, CLI_CAB, Array("Nome", "CNPJ/CPF", "Telefone", "Cidade/UF")

    dados = Array( _
        "JOAO FULANO DE TAL|121.232.343-55|(27) 99999-0001|VIT\d3RIA/ES", _
        "MARIA EXEMPLO DA SILVA|222.333.444-05|(27) 99999-0002|VILA VELHA/ES", _
        "PEDRO TESTE SOUZA|333.444.555-16|(27) 99999-0003|SERRA/ES", _
        "ANA MODELO PEREIRA|444.555.666-27|(27) 99999-0004|CARIACICA/ES", _
        "CARLOS AMOSTRA LIMA|555.666.777-38|(27) 99999-0005|GUARAPARI/ES", _
        "CONSTRUTORA EXEMPLO LTDA|10.200.300/0001-40|(27) 3000-0006|VIT\d3RIA/ES", _
        "INSTALADORA MODELO ME|20.300.400/0001-51|(27) 3000-0007|VILA VELHA/ES", _
        "CONDOMINIO RESIDENCIAL TESTE|30.400.500/0001-62|(27) 3000-0008|SERRA/ES", _
        "METALURGICA AMOSTRA S/A|40.500.600/0001-73|(27) 3000-0009|ARACRUZ/ES", _
        "COMERCIAL FICTICIA EIRELI|50.600.700/0001-84|(27) 3000-0010|LINHARES/ES")

    For i = 0 To UBound(dados)
        campos = Split(U(CStr(dados(i))), "|")
        For c = 0 To 3
            ws.Cells(CLI_INI + i, c + 1).NumberFormat = "@"
            ws.Cells(CLI_INI + i, c + 1).Value = campos(c)
        Next c
    Next i

    ws.Columns("A").ColumnWidth = 36
    ws.Columns("B").ColumnWidth = 22
    ws.Columns("C").ColumnWidth = 18
    ws.Columns("D").ColumnWidth = 20
End Sub

Private Sub MontarEstoque()
    Dim ws As Worksheet
    Set ws = ObterAba(ABA_ESTOQUE)
    ws.Cells.Clear
    Titulo ws, "Estoque"
    ws.Range("A2").Value = U("Atualizado automaticamente: compras d\e3o entrada, vendas d\e3o baixa.")
    ws.Range("A2").Font.Italic = True

    ws.Range("G2").Value = "Valor total em estoque:"
    ws.Range("G2").HorizontalAlignment = xlRight
    ws.Range("H2").Formula = "=SUM(H" & EST_INI & ":H" & EST_FIM & ")"
    ws.Range("H2").NumberFormat = "#,##0.00"
    ws.Range("G2:H2").Font.Bold = True

    Cabecalho ws, EST_CAB, Array(U("C\f3digo"), U("Descri\e7\e3o"), "NCM", "Un.", "Qtd em estoque", _
              U("Custo m\e9dio unit."), U("Pre\e7o venda unit."), "Valor em estoque (custo)")

    ws.Columns("A").ColumnWidth = 16
    ws.Columns("B").ColumnWidth = 44
    ws.Columns("C:D").ColumnWidth = 10
    ws.Columns("E:H").ColumnWidth = 16
End Sub

Private Sub MontarMovimentos()
    Dim ws As Worksheet
    Set ws = ObterAba(ABA_MOV)
    ws.Cells.Clear
    Titulo ws, U("Movimenta\e7\f5es de estoque")
    ws.Range("A2").Value = U("Hist\f3rico autom\e1tico de entradas (compras) e sa\eddas (vendas).")
    ws.Range("A2").Font.Italic = True

    Cabecalho ws, MOV_CAB, Array("Data", "Tipo", "Documento", "Fornecedor / Cliente", U("C\f3digo"), _
              U("Descri\e7\e3o"), "Qtd", "Custo unit.", U("Pre\e7o unit. venda"), U("Saldo ap\f3s"), _
              "Chave NF-e", "Un.", U("V. unit. compra"), "V. produtos", "Frete", "IPI", "ICMS", _
              "CNPJ/CPF", U("Emiss\e3o"), "Total documento")

    ws.Columns("A").ColumnWidth = 16
    ws.Columns("B").ColumnWidth = 9
    ws.Columns("C").ColumnWidth = 16
    ws.Columns("D").ColumnWidth = 32
    ws.Columns("E").ColumnWidth = 14
    ws.Columns("F").ColumnWidth = 40
    ws.Columns("G:J").ColumnWidth = 13
    ws.Columns("K").ColumnWidth = 48
    ws.Columns("L").ColumnWidth = 6
    ws.Columns("M:Q").ColumnWidth = 14
    ws.Columns("R").ColumnWidth = 20
    ws.Columns("S:T").ColumnWidth = 13
    CabecalhoOrcamento ws
End Sub

'==============================================================================
' 1. IMPORTAR A NF DE COMPRA (XML) E DAR ENTRADA NO ESTOQUE
'==============================================================================

Public Sub ImportarNFCompra()
    Dim arq As Variant, xml As String, f As frmCompra, confirmou As Boolean

    arq = EscolherArquivo()
    If VarType(arq) = vbBoolean Then Exit Sub   ' usuario cancelou

    xml = LerArquivoUTF8(CStr(arq))
    If InStr(1, xml, "<infNFe", vbBinaryCompare) = 0 Then
        MsgBox U("O arquivo escolhido n\e3o parece ser o XML de uma NF-e."), vbExclamation, APP_TITULO
        Exit Sub
    End If

    LerNF xml

    ' Nota ja lancada: o formulario abre so para ver, sem o botao Confirmar
    Dim lancadaEm As String
    If Len(nfChave) > 0 Then lancadaEm = DataLancamento(nfChave)

    If nfQtdItens = 0 Then
        MsgBox U("Nenhum item encontrado no XML."), vbExclamation, APP_TITULO
        Exit Sub
    End If

    Set f = New frmCompra
    If Len(lancadaEm) > 0 Then
        f.IniciarJaLancada lancadaEm
    Else
        f.IniciarImportacao
    End If
    f.Show
    confirmou = f.Confirmado
    Unload f
    If Not confirmou Then Exit Sub

    GravarCompra
End Sub

' Le o XML para as variaveis nf..., sem alterar a planilha.
Private Sub LerNF(ByVal xml As String)
    Dim emit As String, dest As String, ide As String
    Dim det As String, prod As String, icms As String, ipi As String
    Dim pos As Long, ini As Long, fim As Long, i As Long

    emit = Trecho(xml, "emit")
    dest = Trecho(xml, "dest")
    ide = Trecho(xml, "ide")
    nfChave = ChaveDeAcesso(xml)
    nfFornecedor = Trecho(emit, "xNome")
    nfCNPJ = FormatarCNPJ(Trecho(emit, "CNPJ"))
    nfNumero = Trecho(ide, "nNF")
    nfSerie = Trecho(ide, "serie")
    nfEmissao = DataNFe(Trecho(ide, "dhEmi"))
    nfDataEntrada = Date
    nfTotal = Num(Trecho(Trecho(xml, "ICMSTot"), "vNF"))
    nfEmpresa = Trecho(dest, "xNome")
    nfEmpresaCNPJ = FormatarCNPJ(Trecho(dest, "CNPJ"))
    nfCliente = CampoLivre(xml, "CLIENTE")
    nfClienteDoc = CampoLivre(xml, "CLIENTE_DOC")
    nfClienteCidade = CampoLivre(xml, "CLIENTE_CIDADE")

    ' conta os blocos <det> (um por produto)
    nfQtdItens = 0
    pos = 1
    Do
        ini = InStr(pos, xml, "<det ", vbBinaryCompare)
        If ini = 0 Then Exit Do
        fim = InStr(ini, xml, "</det>", vbBinaryCompare)
        If fim = 0 Then Exit Do
        nfQtdItens = nfQtdItens + 1
        pos = fim + 6
    Loop
    If nfQtdItens = 0 Then Exit Sub

    ReDim nfItens(1 To nfQtdItens, 1 To 10)
    pos = 1
    For i = 1 To nfQtdItens
        ini = InStr(pos, xml, "<det ", vbBinaryCompare)
        fim = InStr(ini, xml, "</det>", vbBinaryCompare)
        det = Mid$(xml, ini, fim - ini + 6)
        prod = Trecho(det, "prod")
        icms = Trecho(det, "ICMS")
        ipi = Trecho(det, "IPI")
        nfItens(i, 1) = Trecho(prod, "cProd")
        nfItens(i, 2) = Trecho(prod, "xProd")
        nfItens(i, 3) = Trecho(prod, "NCM")
        nfItens(i, 4) = Trecho(prod, "uCom")
        nfItens(i, 5) = Num(Trecho(prod, "qCom"))
        nfItens(i, 6) = Num(Trecho(prod, "vUnCom"))
        nfItens(i, 7) = Num(Trecho(prod, "vProd"))
        nfItens(i, 8) = Num(Trecho(prod, "vFrete"))
        nfItens(i, 9) = Num(Trecho(ipi, "vIPI"))
        nfItens(i, 10) = Num(Trecho(icms, "vICMS"))
        pos = fim + 6
    Next i
End Sub

' Campo livre da NF-e: <obsCont xCampo="..."><xTexto>valor</xTexto></obsCont>
Private Function CampoLivre(ByVal xml As String, ByVal campo As String) As String
    Dim p As Long
    p = InStr(1, xml, "xCampo=""" & campo & """", vbBinaryCompare)
    If p > 0 Then CampoLivre = Trecho(Mid$(xml, p), "xTexto")
End Function

' Da entrada no estoque, item por item, da nota confirmada no formulario.
Private Sub GravarCompra()
    Dim i As Long, docNF As String, qtd As Double, custoTotal As Double, custoUnit As Double
    Dim creditar As Boolean

    Application.ScreenUpdating = False
    docNF = "NF " & nfNumero & "/" & nfSerie

    ThisWorkbook.Names("emitNome").RefersToRange.Value = nfEmpresa
    ThisWorkbook.Names("emitCNPJ").RefersToRange.Value = nfEmpresaCNPJ

    creditar = (StrComp(CStr(ThisWorkbook.Names("creditarICMS").RefersToRange.Value), "Sim", vbTextCompare) = 0)

    For i = 1 To nfQtdItens
        qtd = CDbl(nfItens(i, 5))
        ' Custo total = produtos + frete + IPI - credito de ICMS (se aplicavel)
        custoTotal = nfItens(i, 7) + nfItens(i, 8) + nfItens(i, 9)
        If creditar Then custoTotal = custoTotal - nfItens(i, 10)
        custoUnit = 0
        If qtd > 0 Then custoUnit = custoTotal / qtd

        EntradaEstoque CStr(nfItens(i, 1)), CStr(nfItens(i, 2)), CStr(nfItens(i, 3)), _
                       CStr(nfItens(i, 4)), qtd, custoUnit, docNF, nfFornecedor, nfChave
        CompletarMov i
    Next i

    Application.ScreenUpdating = True
    MsgBox CStr(nfQtdItens) & U(" itens da ") & docNF & U(" lan\e7ados no Estoque."), vbInformation, APP_TITULO
End Sub

' Completa a linha de entrada recem-criada em Movimentos com os dados do item i.
Private Sub CompletarMov(ByVal i As Long)
    Dim wm As Worksheet, r As Long
    Set wm = ThisWorkbook.Worksheets(ABA_MOV)
    r = wm.Cells(wm.Rows.Count, 1).End(xlUp).Row

    wm.Cells(r, 1).Value = nfDataEntrada + Time   ' data de entrada informada no formulario
    wm.Cells(r, 12).Value = nfItens(i, 4)
    wm.Cells(r, 13).Value = nfItens(i, 6)
    wm.Cells(r, 14).Value = nfItens(i, 7)
    wm.Cells(r, 15).Value = nfItens(i, 8)
    wm.Cells(r, 16).Value = nfItens(i, 9)
    wm.Cells(r, 17).Value = nfItens(i, 10)
    wm.Range(wm.Cells(r, 13), wm.Cells(r, 17)).NumberFormat = "#,##0.00"
    wm.Cells(r, 18).NumberFormat = "@"
    wm.Cells(r, 18).Value = nfCNPJ
    wm.Cells(r, 19).NumberFormat = "dd/mm/yyyy"
    wm.Cells(r, 19).Value = nfEmissao
    wm.Cells(r, 20).NumberFormat = "#,##0.00"
    wm.Cells(r, 20).Value = nfTotal
End Sub

' Procura uma NF de compra em Movimentos pelo numero (aceita numero/serie).
' Devolve quantas notas existem com esse numero e carrega a de posicao "indice"
' (1 = a mais recente). Nao altera a planilha.
Public Function ConsultarNF(ByVal busca As String, ByVal indice As Long, cab() As String, _
                            itens() As String, qtdItens As Long, total As Double) As Long
    Dim wm As Worksheet, r As Long, ultima As Long, c As Long, p As Long
    Dim num As String, serie As String, docNum As String, docSerie As String
    Dim chaves() As String, qtdNotas As Long, k As Long, achou As Boolean, alvo As String

    qtdItens = 0
    total = 0
    ReDim cab(1 To 7)

    busca = Trim$(busca)
    p = InStr(1, busca, "/", vbBinaryCompare)
    If p > 0 Then
        num = Left$(busca, p - 1)
        serie = Trim$(Mid$(busca, p + 1))
    Else
        num = busca
    End If
    If Len(num) = 0 Or Not IsNumeric(num) Then Exit Function

    Set wm = ThisWorkbook.Worksheets(ABA_MOV)
    ultima = wm.Cells(wm.Rows.Count, 1).End(xlUp).Row
    If ultima < MOV_INI Then Exit Function

    ' 1) notas diferentes com esse numero, da mais recente para a mais antiga
    ReDim chaves(1 To ultima)
    For r = ultima To MOV_INI Step -1
        If wm.Cells(r, 2).Value = "Compra" Then
            SepararDoc CStr(wm.Cells(r, 3).Value), docNum, docSerie
            If Val(docNum) = Val(num) And (Len(serie) = 0 Or docSerie = serie) Then
                alvo = CStr(wm.Cells(r, 11).Value) & "|" & CStr(wm.Cells(r, 4).Value) & "|" & docSerie
                achou = False
                For k = 1 To qtdNotas
                    If chaves(k) = alvo Then achou = True
                Next k
                If Not achou Then
                    qtdNotas = qtdNotas + 1
                    chaves(qtdNotas) = alvo
                End If
            End If
        End If
    Next r
    ConsultarNF = qtdNotas
    If qtdNotas = 0 Then Exit Function
    If indice < 1 Or indice > qtdNotas Then indice = 1

    ' 2) itens da nota escolhida, na ordem em que entraram
    ReDim itens(1 To ultima, 1 To 9)
    For r = MOV_INI To ultima
        If wm.Cells(r, 2).Value = "Compra" Then
            SepararDoc CStr(wm.Cells(r, 3).Value), docNum, docSerie
            alvo = CStr(wm.Cells(r, 11).Value) & "|" & CStr(wm.Cells(r, 4).Value) & "|" & docSerie
            If Val(docNum) = Val(num) And alvo = chaves(indice) Then
                qtdItens = qtdItens + 1
                itens(qtdItens, 1) = CStr(wm.Cells(r, 5).Value)
                itens(qtdItens, 2) = CStr(wm.Cells(r, 6).Value)
                itens(qtdItens, 3) = CStr(wm.Cells(r, 12).Value)
                itens(qtdItens, 4) = Format(wm.Cells(r, 7).Value, "#,##0.00")
                For c = 5 To 9
                    itens(qtdItens, c) = Format(wm.Cells(r, c + 8).Value, "#,##0.00")
                Next c
                cab(1) = CStr(wm.Cells(r, 4).Value)
                cab(2) = CStr(wm.Cells(r, 18).Value)
                cab(3) = docNum
                cab(4) = docSerie
                cab(5) = Format(wm.Cells(r, 19).Value, "dd/mm/yyyy")
                cab(6) = CStr(wm.Cells(r, 11).Value)
                cab(7) = Format(wm.Cells(r, 1).Value, "dd/mm/yyyy")
                total = CDbl(wm.Cells(r, 20).Value)
            End If
        End If
    Next r
End Function

' "NF 1234/1" -> numero "1234" e serie "1"
Private Sub SepararDoc(ByVal doc As String, num As String, serie As String)
    Dim p As Long
    doc = Trim$(Replace(doc, "NF ", ""))
    p = InStr(1, doc, "/", vbBinaryCompare)
    If p > 0 Then
        num = Left$(doc, p - 1)
        serie = Mid$(doc, p + 1)
    Else
        num = doc
        serie = ""
    End If
End Sub

' Soma a quantidade ao estoque e recalcula o custo medio ponderado.
Private Sub EntradaEstoque(ByVal cod As String, ByVal desc As String, ByVal ncm As String, _
                           ByVal un As String, ByVal qtd As Double, ByVal custo As Double, _
                           ByVal doc As String, ByVal parte As String, ByVal chave As String)
    Dim we As Worksheet, r As Long, qAnt As Double, cAnt As Double, saldo As Double
    Set we = ThisWorkbook.Worksheets(ABA_ESTOQUE)

    r = LinhaEstoque(cod)
    If r = 0 Then
        r = ProximaLinha(we, EST_INI)
        we.Cells(r, 1).NumberFormat = "@"
        we.Cells(r, 1).Value = cod
        we.Cells(r, 2).Value = desc
        we.Cells(r, 3).NumberFormat = "@"
        we.Cells(r, 3).Value = ncm
        we.Cells(r, 4).Value = un
        we.Cells(r, 5).Value = 0
        we.Cells(r, 6).Value = 0
        we.Cells(r, 7).Formula = "=IF(AND(F" & r & ">0,pTotal<1),ROUND(F" & r & "/(1-pTotal),2),0)"
        we.Cells(r, 8).Formula = "=ROUND(E" & r & "*F" & r & ",2)"
        we.Range(we.Cells(r, 5), we.Cells(r, 8)).NumberFormat = "#,##0.00"
    End If

    qAnt = CDbl(we.Cells(r, 5).Value)
    cAnt = CDbl(we.Cells(r, 6).Value)
    saldo = qAnt + qtd
    If saldo > 0 Then
        we.Cells(r, 6).Value = Application.WorksheetFunction.Round((qAnt * cAnt + qtd * custo) / saldo, 4)
    End If
    we.Cells(r, 5).Value = saldo

    we.Cells(r, 7).Calculate    ' preco de venda ja com o novo custo medio
    RegistrarMov "Compra", doc, parte, cod, desc, qtd, custo, CDbl(we.Cells(r, 7).Value), saldo, chave
End Sub

'==============================================================================
' 2. VENDA: VALIDA O ESTOQUE, GERA O ESPELHO E DA BAIXA
'==============================================================================

'==============================================================================
' 3. VENDA PELO FORMULARIO: ORCAMENTO > VENDA
'==============================================================================

' Texto da celula copiada (marcada com a borda tracejada). Cola numa area
' vazia e fora da vista, le o valor, limpa e volta a tela como estava.
Private Function TextoDaCopia() As String
    Dim ws As Worksheet, c As Range, antes As Range, lin As Long, col As Long
    If Application.CutCopyMode <> xlCopy Then Exit Function
    On Error GoTo fim
    Set ws = ActiveSheet
    If Application.WorksheetFunction.CountA(ws.Range("AZ:BZ")) > 0 Then Exit Function
    Set c = ws.Range("AZ1")
    Set antes = ActiveCell
    lin = ActiveWindow.ScrollRow
    col = ActiveWindow.ScrollColumn
    Application.ScreenUpdating = False
    c.PasteSpecial xlPasteValues
    TextoDaCopia = CStr(c.Value)
    ' so limpa se a selecao for mesmo a area que acabou de ser colada
    If Selection.Cells(1, 1).Address = c.Address Then Selection.Clear
fim:
    On Error Resume Next
    If Not antes Is Nothing Then
        antes.Select
        ActiveWindow.ScrollRow = lin
        ActiveWindow.ScrollColumn = col
    End If
    Application.ScreenUpdating = True
End Function

Public Sub NovaVenda()
    Dim f As frmVenda, vendeu As Long, copiado As String, imprimir As String
    copiado = TextoDaCopia()    ' antes de abrir: o formulario descarta a copia
    Set f = New frmVenda
    f.DocCopiado = copiado
    f.Show
    vendeu = f.VendaConfirmada
    imprimir = f.NFParaImprimir
    Unload f
    If vendeu > 0 Then imprimir = ultimaNF
    If Len(imprimir) > 0 Then GerarPDFNota imprimir
End Sub

Public Function SoDigitos(ByVal s As String) As String
    Dim i As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then SoDigitos = SoDigitos & ch
    Next i
End Function

' Procura o cliente pelo CNPJ/CPF (com ou sem pontuacao).
Public Function BuscarCliente(ByVal doc As String, nome As String, docFmt As String, _
                              fone As String, cidade As String) As Boolean
    Dim wc As Worksheet, r As Long, ultima As Long, alvo As String
    alvo = SoDigitos(doc)
    If Len(alvo) = 0 Then Exit Function
    Set wc = AbaSeExistir(ABA_CLIENTE)
    If wc Is Nothing Then Exit Function
    ultima = wc.Cells(wc.Rows.Count, 1).End(xlUp).Row
    For r = CLI_INI To ultima
        If SoDigitos(CStr(wc.Cells(r, 2).Value)) = alvo Then
            nome = CStr(wc.Cells(r, 1).Value)
            docFmt = CStr(wc.Cells(r, 2).Value)
            fone = CStr(wc.Cells(r, 3).Value)
            cidade = CStr(wc.Cells(r, 4).Value)
            BuscarCliente = True
            Exit Function
        End If
    Next r
End Function

' Produtos do estoque: (i,1)=codigo (2)=descricao (3)=un (4)=disponivel (5)=preco
Public Function ProdutosEstoque(prod() As Variant) As Long
    Dim we As Worksheet, r As Long, ultima As Long, n As Long
    Set we = ThisWorkbook.Worksheets(ABA_ESTOQUE)
    we.Calculate
    ultima = we.Cells(we.Rows.Count, 1).End(xlUp).Row
    If ultima < EST_INI Then Exit Function
    ReDim prod(1 To ultima - EST_INI + 1, 1 To 5)
    For r = EST_INI To ultima
        n = n + 1
        prod(n, 1) = CStr(we.Cells(r, 1).Value)
        prod(n, 2) = CStr(we.Cells(r, 2).Value)
        prod(n, 3) = CStr(we.Cells(r, 4).Value)
        prod(n, 4) = CDbl(we.Cells(r, 5).Value)
        prod(n, 5) = CDbl(we.Cells(r, 7).Value)
    Next r
    ProdutosEstoque = n
End Function

' "ORC 3" -> 3 (le os digitos do fim; aceita o formato antigo)
Private Function NumeroDoc(ByVal doc As String) As Long
    Dim p As Long
    p = Len(doc)
    Do While p > 0
        If InStr("0123456789", Mid$(doc, p, 1)) = 0 Then Exit Do
        p = p - 1
    Loop
    NumeroDoc = CLng(Val(Mid$(doc, p + 1)))
End Function

' Numero do orcamento da linha. Na venda, a coluna Documento tem a NF e o
' orcamento de origem fica na coluna "Orcamento".
Private Function NumOrcamento(wm As Worksheet, ByVal r As Long) As Long
    If wm.Cells(r, 2).Value = "Venda" Then
        NumOrcamento = NumeroDoc(CStr(wm.Cells(r, MOV_ORC).Value))
    Else
        NumOrcamento = NumeroDoc(CStr(wm.Cells(r, 3).Value))
    End If
End Function

' Numeracao propria das vendas, reiniciada a cada ano: "NF 0001/26"
Private Function ProximaNF() As String
    Dim wm As Worksheet, r As Long, maior As Long, doc As String, ano As String
    ano = Format(Date, "yy")
    Set wm = ThisWorkbook.Worksheets(ABA_MOV)
    For r = MOV_INI To wm.Cells(wm.Rows.Count, 1).End(xlUp).Row
        doc = CStr(wm.Cells(r, 3).Value)
        If wm.Cells(r, 2).Value = "Venda" And doc Like "NF ####/" & ano Then
            If CLng(Val(Mid$(doc, 4))) > maior Then maior = CLng(Val(Mid$(doc, 4)))
        End If
    Next r
    ProximaNF = "NF " & Format(maior + 1, "0000") & "/" & ano
End Function

Private Sub CabecalhoOrcamento(wm As Worksheet)
    wm.Cells(MOV_CAB, 20).Copy wm.Cells(MOV_CAB, MOV_ORC)
    wm.Cells(MOV_CAB, MOV_ORC).Value = U("Or\e7amento")
    wm.Columns(MOV_ORC).ColumnWidth = 14
End Sub

Private Function EhDocVenda(ByVal tipo As String) As Boolean
    EhDocVenda = (tipo <> "Compra" And tipo <> "Entrada" And Len(tipo) > 0)
End Function

Public Function ProximoOrcamento() As Long
    Dim wm As Worksheet, r As Long, ultima As Long, n As Long
    On Error Resume Next
    n = CLng(ValorNome("proxVenda"))
    On Error GoTo 0
    If n < 1 Then n = 1
    Set wm = ThisWorkbook.Worksheets(ABA_MOV)
    ultima = wm.Cells(wm.Rows.Count, 1).End(xlUp).Row
    For r = MOV_INI To ultima
        If EhDocVenda(CStr(wm.Cells(r, 2).Value)) Then
            If NumOrcamento(wm, r) >= n Then n = NumOrcamento(wm, r) + 1
        End If
    Next r
    ProximoOrcamento = n
End Function

' Grava (ou regrava) o orcamento em Movimentos. Nao mexe no estoque.
' num = 0 cria um novo; devolve o numero usado.
Public Function SalvarOrcamento(ByVal num As Long, ByVal doc As String, ByVal cliente As String, _
                                ByVal n As Long, cods() As String, qtds() As Double, _
                                precos() As Double) As Long
    Dim wm As Worksheet, we As Worksheet, r As Long, i As Long, k As Long, total As Double
    Set wm = ThisWorkbook.Worksheets(ABA_MOV)
    Set we = ThisWorkbook.Worksheets(ABA_ESTOQUE)

    If num = 0 Then
        num = ProximoOrcamento()
        On Error Resume Next
        ThisWorkbook.Names("proxVenda").RefersToRange.Value = num + 1
        On Error GoTo 0
    Else
        For r = wm.Cells(wm.Rows.Count, 1).End(xlUp).Row To MOV_INI Step -1
            If wm.Cells(r, 2).Value = U("Or\e7ado") And NumeroDoc(CStr(wm.Cells(r, 3).Value)) = num Then
                wm.Rows(r).Delete
            End If
        Next r
    End If

    For i = 1 To n
        total = total + R2(qtds(i) * precos(i))
    Next i

    For i = 1 To n
        k = LinhaEstoque(cods(i))
        r = ProximaLinha(wm, MOV_INI)
        wm.Cells(r, 1).NumberFormat = "dd/mm/yyyy hh:mm"
        wm.Cells(r, 1).Value = Now
        wm.Cells(r, 1).HorizontalAlignment = xlLeft
        wm.Cells(r, 2).Value = U("Or\e7ado")
        wm.Cells(r, 2).Font.Color = RGB(0, 70, 180)
        wm.Cells(r, 3).NumberFormat = "@"
        wm.Cells(r, 3).Value = "ORC " & num
        wm.Cells(r, 4).Value = cliente
        wm.Cells(r, 5).NumberFormat = "@"
        wm.Cells(r, 5).Value = cods(i)
        wm.Cells(r, 6).Value = we.Cells(k, 2).Value
        wm.Cells(r, 7).Value = qtds(i)
        wm.Cells(r, 8).Value = we.Cells(k, 6).Value
        wm.Cells(r, 9).Value = precos(i)
        wm.Range(wm.Cells(r, 7), wm.Cells(r, 10)).NumberFormat = "#,##0.00"
        wm.Cells(r, 12).Value = we.Cells(k, 4).Value
        wm.Cells(r, 18).NumberFormat = "@"
        wm.Cells(r, 18).Value = doc
        wm.Cells(r, 20).NumberFormat = "#,##0.00"
        wm.Cells(r, 20).Value = total
    Next i
    SalvarOrcamento = num
End Function

' Le um orcamento/venda pelo numero. Devolve "Orcado", "Saida" ou "" (nao achou).
Public Function CarregarPedido(ByVal num As Long, doc As String, cliente As String, n As Long, _
                               cods() As String, qtds() As Double, precos() As Double) As String
    Dim wm As Worksheet, r As Long, ultima As Long, tipo As String
    n = 0
    Set wm = ThisWorkbook.Worksheets(ABA_MOV)
    ultima = wm.Cells(wm.Rows.Count, 1).End(xlUp).Row
    For r = MOV_INI To ultima
        tipo = CStr(wm.Cells(r, 2).Value)
        If EhDocVenda(tipo) And NumOrcamento(wm, r) = num And n < UBound(cods) Then
            n = n + 1
            cods(n) = CStr(wm.Cells(r, 5).Value)
            qtds(n) = CDbl(wm.Cells(r, 7).Value)
            precos(n) = CDbl(wm.Cells(r, 9).Value)
            cliente = CStr(wm.Cells(r, 4).Value)
            doc = CStr(wm.Cells(r, 18).Value)
            CarregarPedido = tipo
        End If
    Next r
End Function

' Orcamento vira venda: baixa o estoque, atualiza o historico e gera o espelho.
Public Function ConfirmarOrcamento(ByVal num As Long) As Boolean
    Dim wm As Worksheet, we As Worksheet, r As Long, ultima As Long, n As Long, i As Long, k As Long
    Dim cods() As String, qtds() As Double, precos() As Double, linhasEst() As Long, linhasMov() As Long
    Dim soma As Double, total As Double, saldo As Double, erros As String
    Dim doc As String, nome As String, docFmt As String, fone As String, cidade As String
    Dim numNF As String, chave As String

    Set wm = ThisWorkbook.Worksheets(ABA_MOV)
    Set we = ThisWorkbook.Worksheets(ABA_ESTOQUE)
    ultima = wm.Cells(wm.Rows.Count, 1).End(xlUp).Row
    If ultima < MOV_INI Then Exit Function
    ReDim cods(1 To ultima): ReDim qtds(1 To ultima): ReDim precos(1 To ultima)
    ReDim linhasEst(1 To ultima): ReDim linhasMov(1 To ultima)

    For r = MOV_INI To ultima
        If wm.Cells(r, 2).Value = U("Or\e7ado") And NumeroDoc(CStr(wm.Cells(r, 3).Value)) = num Then
            n = n + 1
            cods(n) = CStr(wm.Cells(r, 5).Value)
            qtds(n) = CDbl(wm.Cells(r, 7).Value)
            precos(n) = CDbl(wm.Cells(r, 9).Value)
            linhasMov(n) = r
            linhasEst(n) = LinhaEstoque(cods(n))
            nome = CStr(wm.Cells(r, 4).Value)
            doc = CStr(wm.Cells(r, 18).Value)
        End If
    Next r
    If n = 0 Then Exit Function

    For i = 1 To n
        soma = 0
        For k = 1 To n
            If cods(k) = cods(i) Then soma = soma + qtds(k)
        Next k
        If linhasEst(i) = 0 Then
            erros = erros & cods(i) & U(": n\e3o existe no estoque.") & vbCrLf
        ElseIf soma > CDbl(we.Cells(linhasEst(i), 5).Value) + 0.000001 Then
            erros = erros & cods(i) & U(": estoque insuficiente.") & vbCrLf
        End If
        total = total + R2(qtds(i) * precos(i))
    Next i
    If Len(erros) > 0 Then
        MsgBox U("A venda N\c3O foi confirmada:") & vbCrLf & vbCrLf & erros, vbExclamation, APP_TITULO
        Exit Function
    End If

    If MsgBox(U("Transformar o or\e7amento ") & num & U(" em venda?") & vbCrLf & vbCrLf & _
              nome & vbCrLf & "Total R$ " & Format(total, "#,##0.00") & vbCrLf & _
              U("O estoque ser\e1 baixado."), vbYesNo + vbQuestion, APP_TITULO) = vbNo Then Exit Function

    Application.ScreenUpdating = False
    numNF = ProximaNF()
    chave = ChaveNFe(numNF)

    For i = 1 To n
        saldo = CDbl(we.Cells(linhasEst(i), 5).Value) - qtds(i)
        r = linhasMov(i)
        wm.Cells(r, 1).Value = Now
        wm.Cells(r, 2).Value = "Venda"
        wm.Cells(r, 2).Font.Color = RGB(192, 0, 0)
        wm.Cells(r, 3).NumberFormat = "@"
        wm.Cells(r, 3).Value = numNF
        wm.Cells(r, MOV_ORC).Value = "ORC " & num
        wm.Cells(r, 11).NumberFormat = "@"
        wm.Cells(r, 11).Value = chave
        wm.Cells(r, 8).Value = we.Cells(linhasEst(i), 6).Value
        wm.Cells(r, 10).Value = saldo
        we.Cells(linhasEst(i), 5).Value = saldo
    Next i
    Application.ScreenUpdating = True

    MsgBox "Venda " & numNF & " confirmada! Total R$ " & Format(total, "#,##0.00") & vbCrLf & _
           U("O estoque foi atualizado."), vbInformation, APP_TITULO
    ultimaNF = numNF
    ConfirmarOrcamento = True
End Function

'==============================================================================
' ESTOQUE E HISTORICO
'==============================================================================

' Linha do produto na aba Estoque (0 se nao existir).
Private Function LinhaEstoque(ByVal cod As String) As Long
    Dim we As Worksheet, r As Long, ultima As Long
    Set we = ThisWorkbook.Worksheets(ABA_ESTOQUE)
    ultima = we.Cells(we.Rows.Count, 1).End(xlUp).Row
    For r = EST_INI To ultima
        If StrComp(CStr(we.Cells(r, 1).Value), cod, vbTextCompare) = 0 Then
            LinhaEstoque = r
            Exit Function
        End If
    Next r
End Function

Private Sub RegistrarMov(ByVal tipo As String, ByVal doc As String, ByVal parte As String, _
                         ByVal cod As String, ByVal desc As String, ByVal qtd As Double, _
                         ByVal custo As Double, ByVal preco As Double, ByVal saldo As Double, _
                         ByVal chave As String)
    Dim wm As Worksheet, r As Long
    Set wm = ThisWorkbook.Worksheets(ABA_MOV)
    r = ProximaLinha(wm, MOV_INI)
    wm.Cells(r, 1).NumberFormat = "dd/mm/yyyy hh:mm"
    wm.Cells(r, 1).Value = Now
    wm.Cells(r, 1).HorizontalAlignment = xlLeft
    wm.Cells(r, 2).Value = tipo
    wm.Cells(r, 3).NumberFormat = "@"
    wm.Cells(r, 3).Value = doc
    wm.Cells(r, 4).Value = parte
    wm.Cells(r, 5).NumberFormat = "@"
    wm.Cells(r, 5).Value = cod
    wm.Cells(r, 6).Value = desc
    wm.Cells(r, 7).Value = qtd
    wm.Cells(r, 8).Value = custo
    If preco > 0 Then wm.Cells(r, 9).Value = preco
    wm.Cells(r, 10).Value = saldo
    wm.Cells(r, 11).NumberFormat = "@"
    wm.Cells(r, 11).Value = chave
    wm.Range(wm.Cells(r, 7), wm.Cells(r, 10)).NumberFormat = "#,##0.00"
    If tipo = "Compra" Then
        wm.Cells(r, 2).Font.Color = RGB(0, 128, 0)
    Else
        wm.Cells(r, 2).Font.Color = RGB(192, 0, 0)
    End If
End Sub

Private Function DataLancamento(ByVal chave As String) As String
    Dim wm As Worksheet, r As Long, ultima As Long
    Set wm = AbaSeExistir(ABA_MOV)
    If wm Is Nothing Then Exit Function
    ultima = wm.Cells(wm.Rows.Count, 1).End(xlUp).Row
    For r = MOV_INI To ultima
        If CStr(wm.Cells(r, 11).Value) = chave Then
            DataLancamento = Format(wm.Cells(r, 1).Value, "dd/mm/yyyy")
            Exit Function
        End If
    Next r
End Function

' Primeira linha vazia (pela coluna A), a partir de "inicio".
Private Function ProximaLinha(ws As Worksheet, ByVal inicio As Long) As Long
    Dim r As Long
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    If r < inicio Then r = inicio
    ProximaLinha = r
End Function

' Trecho de formula: INDEX(Estoque!col, MATCH(codigo da linha, Estoque!A, 0))
Private Function Busca(ByVal coluna As String, ByVal r As Long) As String
    Dim est As String
    est = "'" & ABA_ESTOQUE & "'!"
    Busca = "INDEX(" & est & "$" & coluna & "$" & EST_INI & ":$" & coluna & "$" & EST_FIM & _
            ",MATCH($A" & r & "," & est & "$A$" & EST_INI & ":$A$" & EST_FIM & ",0))"
End Function

'==============================================================================
' FUNCOES AUXILIARES
'==============================================================================

' Textos com acento: o modulo fica 100% ASCII e importa igual no Windows e no Mac.
' Ex.: U("Descri\e7\e3o") -> "Descricao" com cedilha e til.
Public Function U(ByVal s As String) As String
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
    Set ws = AbaSeExistir(nome)
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = nome
    End If
    Set ObterAba = ws
End Function

Private Function AbaSeExistir(ByVal nome As String) As Worksheet
    On Error Resume Next
    Set AbaSeExistir = ThisWorkbook.Worksheets(nome)
    On Error GoTo 0
End Function

Private Sub Titulo(ws As Worksheet, ByVal texto As String)
    ws.Range("A1").Value = texto
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
End Sub

Private Sub Cabecalho(ws As Worksheet, ByVal lin As Long, ByVal titulos As Variant)
    Dim i As Long
    For i = 0 To UBound(titulos)
        ws.Cells(lin, i + 1).Value = titulos(i)
    Next i
    With ws.Range(ws.Cells(lin, 1), ws.Cells(lin, UBound(titulos) + 1))
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(11, 58, 91)
        .WrapText = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .RowHeight = 30
    End With
End Sub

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
    DefinirNomeFormula nome, "='" & alvo.Worksheet.Name & "'!" & alvo.Address
End Sub

Private Sub DefinirNomeFormula(ByVal nome As String, ByVal formula As String)
    On Error Resume Next
    ThisWorkbook.Names(nome).Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add Name:=nome, RefersTo:=formula
End Sub

Private Function ValorNome(ByVal nome As String) As Variant
    ValorNome = ThisWorkbook.Names(nome).RefersToRange.Value
End Function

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

'==============================================================================
' 4. HISTORICO DO CLIENTE, CHAVE DE ACESSO E PDF DA NOTA (SIMULACAO)
'==============================================================================

' Documentos do cliente: tipo "Orcado" (orcamentos em aberto) ou "Venda"
' (compras ja faturadas). Devolve o texto da lista e o numero do orcamento.
Public Function HistoricoCliente(ByVal doc As String, ByVal tipo As String, _
                                 textos() As String, nums() As Long) As Long
    Dim wm As Worksheet, r As Long, ultima As Long, n As Long, num As Long, i As Long, achou As Boolean
    Set wm = ThisWorkbook.Worksheets(ABA_MOV)
    ultima = wm.Cells(wm.Rows.Count, 1).End(xlUp).Row
    If ultima < MOV_INI Or Len(SoDigitos(doc)) = 0 Then Exit Function
    ReDim textos(1 To ultima)
    ReDim nums(1 To ultima)
    For r = MOV_INI To ultima
        If wm.Cells(r, 2).Value = tipo And SoDigitos(CStr(wm.Cells(r, 18).Value)) = SoDigitos(doc) Then
            num = NumOrcamento(wm, r)
            achou = False
            For i = 1 To n
                If nums(i) = num Then achou = True
            Next i
            If num > 0 And Not achou Then
                n = n + 1
                nums(n) = num
                textos(n) = CStr(wm.Cells(r, 3).Value) & "  -  " & Format(wm.Cells(r, 1).Value, "dd/mm/yyyy") & _
                            "  -  R$ " & Format(CDbl(wm.Cells(r, 20).Value), "#,##0.00")
            End If
        End If
    Next r
    HistoricoCliente = n
End Function

' NF gerada a partir de um orcamento ("" se ainda nao virou venda)
Public Function NFDoOrcamento(ByVal num As Long, chave As String) As String
    Dim wm As Worksheet, r As Long
    Set wm = ThisWorkbook.Worksheets(ABA_MOV)
    For r = MOV_INI To wm.Cells(wm.Rows.Count, 1).End(xlUp).Row
        If wm.Cells(r, 2).Value = "Venda" Then
            If NumOrcamento(wm, r) = num Then
                NFDoOrcamento = CStr(wm.Cells(r, 3).Value)
                chave = CStr(wm.Cells(r, 11).Value)
            End If
        End If
    Next r
End Function

' Chave de acesso SIMULADA, no formato de 44 digitos:
' UF, AAMM, CNPJ, modelo 55, serie, numero, tipo de emissao, codigo e digito
Private Function ChaveNFe(ByVal numNF As String) As String
    Dim cnpj As String, base As String, i As Long, peso As Long, soma As Long, resto As Long
    cnpj = Right$("00000000000000" & SoDigitos(CStr(ValorNome("emitCNPJ"))), 14)
    Randomize
    base = "32" & Format(Date, "yymm") & cnpj & "55" & "001" & _
           Format(CLng(Val(Mid$(numNF, 4))), "000000000") & "1" & _
           Format(Int(Rnd() * 99999999), "00000000")
    peso = 2
    For i = Len(base) To 1 Step -1
        soma = soma + CLng(Mid$(base, i, 1)) * peso
        peso = peso + 1
        If peso > 9 Then peso = 2
    Next i
    resto = soma Mod 11
    If resto < 2 Then
        ChaveNFe = base & "0"
    Else
        ChaveNFe = base & CStr(11 - resto)
    End If
End Function

' Monta a nota numa aba provisoria, salva em PDF na pasta "notas" e apaga a aba
Public Sub GerarPDFNota(ByVal numNF As String)
    Dim wm As Worksheet, we As Worksheet, wp As Worksheet, volta As Worksheet
    Dim r As Long, lv As Long, k As Long, i As Long, ini As Long
    Dim cliente As String, doc As String, chave As String, grupos As String
    Dim nome As String, docFmt As String, fone As String, cidade As String
    Dim qtd As Double, preco As Double, total As Double, emissao As Date
    Dim arquivo As String

    Set wm = ThisWorkbook.Worksheets(ABA_MOV)
    Set we = ThisWorkbook.Worksheets(ABA_ESTOQUE)
    For r = MOV_INI To wm.Cells(wm.Rows.Count, 1).End(xlUp).Row
        If wm.Cells(r, 2).Value = "Venda" And CStr(wm.Cells(r, 3).Value) = numNF Then
            If ini = 0 Then ini = r
        End If
    Next r
    If ini = 0 Then Exit Sub

    cliente = CStr(wm.Cells(ini, 4).Value)
    doc = CStr(wm.Cells(ini, 18).Value)
    emissao = wm.Cells(ini, 1).Value
    chave = CStr(wm.Cells(ini, 11).Value)
    If Len(chave) <> 44 Then      ' venda antiga, sem chave: grava para reimprimir igual
        chave = ChaveNFe(numNF)
        For r = ini To wm.Cells(wm.Rows.Count, 1).End(xlUp).Row
            If wm.Cells(r, 2).Value = "Venda" And CStr(wm.Cells(r, 3).Value) = numNF Then
                wm.Cells(r, 11).NumberFormat = "@"
                wm.Cells(r, 11).Value = chave
            End If
        Next r
    End If
    For i = 1 To 41 Step 4
        grupos = grupos & Mid$(chave, i, 4) & " "
    Next i
    BuscarCliente doc, nome, docFmt, fone, cidade

    Set volta = ActiveSheet
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets(ABA_NOTA).Delete
    On Error GoTo 0
    Application.DisplayAlerts = True
    Set wp = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    wp.Name = ABA_NOTA

    wp.Columns("A").ColumnWidth = 14
    wp.Columns("B").ColumnWidth = 46
    wp.Columns("C").ColumnWidth = 11
    wp.Columns("D").ColumnWidth = 5
    wp.Columns("E").ColumnWidth = 9
    wp.Columns("F:G").ColumnWidth = 13

    wp.Range("A1").Value = U("SIMULA\c7\c3O - SEM VALOR FISCAL")
    wp.Range("A1").Font.Size = 18
    wp.Range("A1").Font.Bold = True
    wp.Range("A1").Font.Color = RGB(192, 0, 0)
    wp.Range("A2").Value = U("Documento de exemplo para estudo. N\e3o \e9 nota fiscal.")
    wp.Range("A2").Font.Italic = True

    wp.Range("A4").Value = "Nota de venda:"
    wp.Range("B4").Value = numNF
    wp.Range("A5").Value = U("Emiss\e3o:")
    wp.Range("B5").Value = "'" & Format(emissao, "dd/mm/yyyy hh:mm")
    wp.Range("A6").Value = "Emitente:"
    wp.Range("B6").Value = CStr(ValorNome("emitNome")) & "  -  CNPJ " & CStr(ValorNome("emitCNPJ"))
    wp.Range("A7").Value = "Chave simulada:"
    wp.Range("B7").Value = "'" & Trim$(grupos)

    wp.Range("A9").Value = "Cliente:"
    wp.Range("B9").Value = cliente
    wp.Range("A10").Value = "CNPJ/CPF:"
    wp.Range("B10").Value = "'" & doc
    wp.Range("A11").Value = "Telefone:"
    wp.Range("B11").Value = "'" & fone
    wp.Range("A12").Value = "Cidade/UF:"
    wp.Range("B12").Value = cidade
    wp.Range("A4:A12").Font.Bold = True

    Cabecalho wp, 14, Array(U("C\f3digo"), U("Descri\e7\e3o"), "NCM", "Un.", "Qtd", "V. unit.", "V. total")
    lv = 15
    For r = ini To wm.Cells(wm.Rows.Count, 1).End(xlUp).Row
        If wm.Cells(r, 2).Value = "Venda" And CStr(wm.Cells(r, 3).Value) = numNF Then
            qtd = CDbl(wm.Cells(r, 7).Value)
            preco = CDbl(wm.Cells(r, 9).Value)
            k = LinhaEstoque(CStr(wm.Cells(r, 5).Value))
            wp.Cells(lv, 1).Value = "'" & CStr(wm.Cells(r, 5).Value)
            wp.Cells(lv, 2).Value = wm.Cells(r, 6).Value
            If k > 0 Then wp.Cells(lv, 3).Value = "'" & CStr(we.Cells(k, 3).Value)
            wp.Cells(lv, 4).Value = wm.Cells(r, 12).Value
            wp.Cells(lv, 5).Value = qtd
            wp.Cells(lv, 6).Value = preco
            wp.Cells(lv, 7).Value = R2(qtd * preco)
            wp.Range(wp.Cells(lv, 5), wp.Cells(lv, 7)).NumberFormat = "#,##0.00"
            total = total + R2(qtd * preco)
            lv = lv + 1
        End If
    Next r

    lv = lv + 1
    LinhaTotal wp, lv, "Valor dos produtos", total
    LinhaTotal wp, lv + 1, "ICMS", R2(total * CDbl(ValorNome("pICMSVenda")))
    LinhaTotal wp, lv + 2, "PIS (informativo)", R2(total * CDbl(ValorNome("pPIS")))
    LinhaTotal wp, lv + 3, "COFINS (informativo)", R2(total * CDbl(ValorNome("pCOFINS")))
    LinhaTotal wp, lv + 4, "TOTAL DA NOTA", total
    wp.Range(wp.Cells(lv + 4, 6), wp.Cells(lv + 4, 7)).Font.Bold = True
    wp.Cells(lv + 6, 1).Value = U("SIMULA\c7\c3O - SEM VALOR FISCAL")
    wp.Cells(lv + 6, 1).Font.Bold = True
    wp.Cells(lv + 6, 1).Font.Color = RGB(192, 0, 0)

    On Error Resume Next   ' ajustes de pagina (ignora se a impressora nao responder)
    With wp.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
    End With
    On Error GoTo 0

    arquivo = SalvarPDF(wp, "NF_" & Replace(Mid$(numNF, 4), "/", "-") & ".pdf")

    Application.DisplayAlerts = False
    wp.Delete
    Application.DisplayAlerts = True
    volta.Activate

    If Len(arquivo) > 0 Then
        If Not AbrirArquivo(arquivo) Then
            MsgBox "PDF da nota salvo em:" & vbCrLf & vbCrLf & arquivo, vbInformation, APP_TITULO
        End If
    Else
        MsgBox U("N\e3o foi poss\edvel salvar o PDF da nota ") & numNF & ".", vbExclamation, APP_TITULO
    End If
End Sub

' Salva na pasta "notas" ao lado da planilha. No Mac o Excel pede permissao;
' se for negada, usa a pasta do Office, que e sempre liberada.
Private Function SalvarPDF(wp As Worksheet, ByVal nomeArq As String) As String
    Dim pasta As String, arquivo As String
    pasta = ThisWorkbook.Path & Application.PathSeparator & "notas"
    arquivo = pasta & Application.PathSeparator & nomeArq
#If Mac Then
    Dim ok As Boolean
    On Error Resume Next
    ok = GrantAccessToMultipleFiles(Array(pasta))   ' so a pasta: pede uma unica vez
    On Error GoTo 0
#End If
    On Error Resume Next
    If Len(Dir(pasta, vbDirectory)) = 0 Then MkDir pasta
    On Error GoTo 0
    If ExportarPDF(wp, arquivo) Then
        SalvarPDF = arquivo
        Exit Function
    End If
#If Mac Then
    pasta = Environ("HOME") & "/Library/Group Containers/UBF8T346G9.Office/Notas PDF"
    On Error Resume Next
    If Len(Dir(pasta, vbDirectory)) = 0 Then MkDir pasta
    On Error GoTo 0
    arquivo = pasta & "/" & nomeArq
    If ExportarPDF(wp, arquivo) Then SalvarPDF = arquivo
#End If
End Function

' Mostra o PDF na tela, no leitor padrao (Pre-Visualizacao no Mac)
Private Function AbrirArquivo(ByVal arquivo As String) As Boolean
    On Error GoTo Falhou
#If Mac Then
    ThisWorkbook.FollowHyperlink "file://" & Replace(arquivo, " ", "%20")
#Else
    ThisWorkbook.FollowHyperlink arquivo
#End If
    AbrirArquivo = True
    Exit Function
Falhou:
    AbrirArquivo = False
End Function

Private Function ExportarPDF(wp As Worksheet, ByVal arquivo As String) As Boolean
    On Error GoTo Falhou
    wp.ExportAsFixedFormat Type:=xlTypePDF, Filename:=arquivo
    ExportarPDF = (Len(Dir(arquivo)) > 0)
    Exit Function
Falhou:
    ExportarPDF = False
End Function
