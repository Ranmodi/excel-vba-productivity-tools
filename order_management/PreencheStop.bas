' Public-safe sanitized VBA module. Original business identifiers, e-mails and local paths were replaced with placeholders.
Attribute VB_Name = "PreencheStop1"

Option Explicit

' ========= HELPERS DE COLUNA =========

Private Function GetColIndex(ByVal lo As ListObject, ByVal colName As String, _
                             Optional ByVal obrigatoria As Boolean = True) As Long
    On Error Resume Next
    GetColIndex = lo.ListColumns(colName).Index
    On Error GoTo 0
    
    If GetColIndex = 0 And obrigatoria Then
        MsgBox "A coluna """ & colName & """ não foi encontrada na tabela """ & lo.Name & """." & vbCrLf & _
               "Verifique o nome exato do cabeçalho.", vbCritical
        Err.Raise 9999, , "Coluna não encontrada: " & colName
    End If
End Function

' ========= PEGA NOME DO CLIENTE PELA CONTA =========

Private Function GetClientePorConta(ByVal conta As String) As String
    Dim wsCli As Worksheet
    Dim loCli As ListObject
    Dim rngConta As Range
    Dim cel As Range
    Dim idxLinha As Long
    Dim idxNome As Long
    
    On Error GoTo FIM
    
    Set wsCli = ThisWorkbook.Worksheets("Clientes Mesa")
    Set loCli = wsCli.ListObjects("clientesmesa")
    Set rngConta = loCli.ListColumns("Conta").DataBodyRange
    
    Set cel = rngConta.Find(What:=conta, LookIn:=xlValues, LookAt:=xlWhole)
    If cel Is Nothing Then GoTo FIM
    
    ' índice da linha dentro do DataBodyRange
    idxLinha = cel.Row - loCli.DataBodyRange.Row + 1
    
    ' tenta várias opções de nome
    idxNome = GetColIndex(loCli, "Cliente", False)
    If idxNome = 0 Then idxNome = GetColIndex(loCli, "Nome", False)
    If idxNome = 0 Then idxNome = GetColIndex(loCli, "Nome Cliente", False)
    
    If idxNome > 0 Then
        GetClientePorConta = loCli.DataBodyRange.Cells(idxLinha, idxNome).Value
    End If
    
FIM:
End Function

' ========= MACRO PRINCIPAL =========

Public Sub MontarStopsAPartirRegistro()
    Dim wsReg As Worksheet
    Dim loReg As ListObject
    Dim wsPush As Worksheet
    Dim loStop As ListObject
    
    Dim contaBusca As String
    Dim nomeCliente As String
    Dim hoje As Date
    Dim idxConta As Long, idxData As Long
    Dim idxAtivo As Long, idxCV As Long
    Dim idxQtd As Long, idxValidade As Long
    
    Dim r As Long, n As Long
    Dim arrRowIndex() As Long
    Dim arrDescr() As String
    Dim prompt As String
    Dim respSelecao As String
    Dim selecionados() As Long
    Dim i As Long
    
    Dim pctGain As Double, pctLoss As Double
    Dim qtLinhas As Long
    
    Dim resumo As String
    Dim descrSel() As String
    Dim ativosSel() As String
    Dim precosSel() As Double
    
    On Error GoTo TrataErro
    
    Set wsReg = ThisWorkbook.Worksheets("Registro")
    Set loReg = wsReg.ListObjects("registro")
    
    Set wsPush = ThisWorkbook.Worksheets("Push")
    Set loStop = wsPush.ListObjects("stop")
    
    hoje = Date
    
    ' ===== 1. Conta =====
    contaBusca = InputBox("Informe o número da conta para montar os STOPs (apenas registros de HOJE):", _
                          "Montar STOP")
    If contaBusca = vbNullString Then Exit Sub
    
    nomeCliente = GetClientePorConta(contaBusca)
    
    ' Índices
    idxConta = GetColIndex(loReg, "Conta")
    idxData = GetColIndex(loReg, "Data")
    idxAtivo = GetColIndex(loReg, "Ativo")
    idxCV = GetColIndex(loReg, "C/V")
    idxQtd = GetColIndex(loReg, "Quantidade")
    idxValidade = GetColIndex(loReg, "Validade")
    
    ' ===== 2. Ordens da conta hoje =====
    n = 0
    For r = 1 To loReg.ListRows.Count
        If Not IsError(loReg.DataBodyRange.Cells(r, idxData).Value) Then
            If Int(loReg.DataBodyRange.Cells(r, idxData).Value) = hoje _
               And CStr(loReg.DataBodyRange.Cells(r, idxConta).Value) = contaBusca Then
               
                n = n + 1
                ReDim Preserve arrRowIndex(1 To n)
                ReDim Preserve arrDescr(1 To n)
                
                arrRowIndex(n) = r
                arrDescr(n) = _
                    Format(loReg.DataBodyRange.Cells(r, idxData).Value, "HH:nn") & "  |  " & _
                    loReg.DataBodyRange.Cells(r, idxAtivo).text & "  |  " & _
                    loReg.DataBodyRange.Cells(r, idxCV).text & "  |  " & _
                    "Qtd " & loReg.DataBodyRange.Cells(r, idxQtd).text & "  |  " & _
                    "Val " & loReg.DataBodyRange.Cells(r, idxValidade).text
            End If
        End If
    Next r
    
    If n = 0 Then
        MsgBox "Não foram encontradas ordens para a conta " & contaBusca & " na data de hoje.", vbInformation
        Exit Sub
    End If
    
    ' ===== 3. Escolha das ordens =====
    prompt = "Conta: " & contaBusca
    If nomeCliente <> "" Then
        prompt = prompt & "  - Cliente: " & nomeCliente
    End If
    prompt = prompt & vbCrLf & "Data: " & Format(hoje, "dd/mm/yyyy") & vbCrLf & vbCrLf & _
             "Ordens enviadas hoje para esta conta:" & vbCrLf & _
             "(Digite os números separados por vírgula, ex: 1,3,4)" & vbCrLf & vbCrLf
    
    For i = 1 To n
        prompt = prompt & Format(i, "00") & " - " & arrDescr(i) & vbCrLf
    Next i
    
    respSelecao = InputBox(prompt, "Selecionar ordens para STOP")
    If respSelecao = vbNullString Then Exit Sub
    
    selecionados = ParseSelecao(respSelecao, n)
    If UBound(selecionados) = 0 Then
        MsgBox "Nenhuma seleção válida foi informada.", vbExclamation
        Exit Sub
    End If
    
    qtLinhas = UBound(selecionados)
    
    ' monta arrays só com as ordens selecionadas
    ReDim descrSel(1 To qtLinhas)
    ReDim ativosSel(1 To qtLinhas)
    For i = 1 To qtLinhas
        descrSel(i) = arrDescr(selecionados(i))
        r = arrRowIndex(selecionados(i))
        ativosSel(i) = loReg.DataBodyRange.Cells(r, idxAtivo).Value
    Next i
    
    ' ===== 4. % Gain / % Loss =====
    pctGain = ObterPercentual("Conta " & contaBusca & IIf(nomeCliente <> "", " - " & nomeCliente, "") & vbCrLf & _
                              "Informe o percentual de STOP GAIN (ex: 5 para 5%):")
    If pctGain <= 0 Then Exit Sub
    
    pctLoss = ObterPercentual("Conta " & contaBusca & IIf(nomeCliente <> "", " - " & nomeCliente, "") & vbCrLf & _
                              "Informe o percentual de STOP LOSS (ex: 5 para 5%):")
    If pctLoss <= 0 Then Exit Sub
    
    pctGain = pctGain / 100#
    pctLoss = pctLoss / 100#
    
    ' ===== 4b. Form de preços executados =====
    Load frmPrecosStop
    frmPrecosStop.Setup contaBusca, nomeCliente, hoje, descrSel, ativosSel
    frmPrecosStop.Show
    
    If frmPrecosStop.Cancelado Then
        Unload frmPrecosStop          ' destrói o form, limpa tudo
        GoTo Saida
    End If
    
    Dim precosVar As Variant
    precosVar = frmPrecosStop.Precos  ' pega os preços digitados
    Unload frmPrecosStop              ' destrói o form para a próxima execução

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    
    ' Limpa tabela STOP
    If Not loStop.DataBodyRange Is Nothing Then
        loStop.DataBodyRange.ClearContents
    End If
    
    ' Garante linhas suficientes
    Do While loStop.ListRows.Count < qtLinhas
        loStop.ListRows.Add
    Loop
    
    ' ===== 5. Preenche STOP =====
    For i = 1 To qtLinhas
        Dim ativo As String
        Dim cvOrig As String
        Dim qtd As Variant
        Dim validade As Variant
        Dim precoExec As Double
        
        r = arrRowIndex(selecionados(i))
        
        ativo = loReg.DataBodyRange.Cells(r, idxAtivo).Value
        cvOrig = loReg.DataBodyRange.Cells(r, idxCV).Value
        qtd = loReg.DataBodyRange.Cells(r, idxQtd).Value
        validade = loReg.DataBodyRange.Cells(r, idxValidade).Value
        precoExec = precosVar(i)
        
        If precoExec <= 0 Then GoTo ProximaIteracao
        
        PreencherLinhaStop loStop, i, cvOrig, ativo, contaBusca, qtd, validade, _
                           precoExec, pctGain, pctLoss
        
        resumo = resumo & "- " & ativo & "  " & cvOrig & "  Qtd " & qtd & "  Preço " & _
                  Format(precoExec, "0.00") & vbCrLf
ProximaIteracao:
    Next i

Saida:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    
    If resumo <> "" Then
        MsgBox "STOPs gerados para a conta " & contaBusca & _
               IIf(nomeCliente <> "", " (" & nomeCliente & ")", "") & ":" & vbCrLf & vbCrLf & _
               resumo, vbInformation, "Resumo de STOPs"
    End If
    
    Exit Sub

TrataErro:
    MsgBox "Erro ao montar a tabela de STOP: " & Err.Description, vbCritical
    Resume Saida
End Sub


' ========= PARSE SELEÇÃO =========

Private Function ParseSelecao(ByVal texto As String, ByVal maxOpcao As Long) As Long()
    Dim partes() As String
    Dim temp() As Long
    Dim i As Long, v As Long, n As Long
    
    partes = Split(texto, ",")
    n = 0
    
    For i = LBound(partes) To UBound(partes)
        On Error Resume Next
        v = CLng(Trim(partes(i)))
        On Error GoTo 0
        
        If v >= 1 And v <= maxOpcao Then
            n = n + 1
            ReDim Preserve temp(1 To n)
            temp(n) = v
        End If
    Next i
    
    If n = 0 Then
        ReDim temp(0)
    End If
    
    ParseSelecao = temp
End Function

' ========= OBTÉM PERCENTUAL =========

Private Function ObterPercentual(ByVal mensagem As String) As Double
    Dim txt As String
    Dim v As Double
    
    Do
        txt = InputBox(mensagem, "Percentual")
        If txt = vbNullString Then
            ObterPercentual = 0
            Exit Function
        End If
        
        On Error Resume Next
        v = CDbl(txt)
        On Error GoTo 0
        
        If v > 0 Then
            ObterPercentual = v
            Exit Function
        Else
            MsgBox "Valor inválido. Informe um número maior que zero.", vbExclamation
        End If
    Loop
End Function

' ========= OBTÉM PREÇO EXECUTADO =========

Private Function ObterPrecoExec(ByVal ativo As String, ByVal conta As String, ByVal nomeCliente As String) As Double
    Dim txt As String
    Dim v As Double
    Dim msg As String
    
    msg = "Conta: " & conta
    If nomeCliente <> "" Then msg = msg & " - " & nomeCliente
    msg = msg & vbCrLf & "Ativo: " & ativo & vbCrLf & vbCrLf & _
          "Informe o PREÇO EXECUTADO desta ordem:"
    
    Do
        txt = InputBox(msg, "Preço executado")
        If txt = vbNullString Then
            ObterPrecoExec = 0
            Exit Function
        End If
        
        On Error Resume Next
        v = CDbl(txt)
        On Error GoTo 0
        
        If v > 0 Then
            ObterPrecoExec = v
            Exit Function
        Else
            MsgBox "Valor inválido. Informe um preço maior que zero.", vbExclamation
        End If
    Loop
End Function

' ========= PREENCHE UMA LINHA DA TABELA STOP =========

Private Sub PreencherLinhaStop(ByVal loStop As ListObject, ByVal linha As Long, _
                               ByVal cvOriginal As String, _
                               ByVal ativo As String, _
                               ByVal conta As String, ByVal qtd As Variant, _
                               ByVal validade As Variant, _
                               ByVal Preco As Double, _
                               ByVal pctGain As Double, ByVal pctLoss As Double)
    Dim idxAtivo As Long, idxEntrada As Long, idxGain As Long, idxLoss As Long
    Dim idxCV As Long, idxLimCima As Long, idxDispCima As Long
    Dim idxLimBaixo As Long, idxDispBaixo As Long
    Dim idxConta As Long, idxQtd As Long, idxValidade As Long
    
    Dim precoGain As Double, precoLoss As Double
    Dim rowRange As Range
    Dim cvStop As String
    
    ' C/V do STOP é o inverso da ordem original
    If UCase(cvOriginal) = "C" Then
        cvStop = "V"
    ElseIf UCase(cvOriginal) = "V" Then
        cvStop = "C"
    Else
        cvStop = cvOriginal
    End If
    
    ' Índices das colunas em STOP (com validação)
    idxAtivo = GetColIndex(loStop, "Ativo")
    idxEntrada = GetColIndex(loStop, "Entrada")
    idxGain = GetColIndex(loStop, "% Gain")
    idxLoss = GetColIndex(loStop, "% Loss")
    idxCV = GetColIndex(loStop, "C/V")
    idxLimCima = GetColIndex(loStop, "Limite Cima")
    idxDispCima = GetColIndex(loStop, "Disparo Cima")
    idxLimBaixo = GetColIndex(loStop, "Limite Baixo")
    idxDispBaixo = GetColIndex(loStop, "Disparo Baixo")
    idxConta = GetColIndex(loStop, "Conta")
    idxQtd = GetColIndex(loStop, "Quantidade")
    idxValidade = GetColIndex(loStop, "Validade")
    
    ' Faixa da linha sendo preenchida
    Set rowRange = loStop.ListRows(linha).Range
    
    ' Cálculo dos preços de gain/loss usando a direção ORIGINAL (C ou V)
    If UCase(cvOriginal) = "C" Then
        precoGain = Preco * (1 + pctGain)
        precoLoss = Preco * (1 - pctLoss)
    ElseIf UCase(cvOriginal) = "V" Then
        precoGain = Preco * (1 + pctGain)
        precoLoss = Preco * (1 - pctLoss)
    Else
        precoGain = Preco
        precoLoss = Preco
    End If
    
    ' Preenchimento
    rowRange.Columns(idxAtivo).Value = ativo
    rowRange.Columns(idxEntrada).Value = Preco
    rowRange.Columns(idxGain).Value = pctGain
    rowRange.Columns(idxLoss).Value = pctLoss
    rowRange.Columns(idxCV).Value = cvStop            ' <- STOP invertido
    rowRange.Columns(idxLimCima).Value = precoGain
    rowRange.Columns(idxDispCima).Value = precoGain
    rowRange.Columns(idxLimBaixo).Value = precoLoss
    rowRange.Columns(idxDispBaixo).Value = precoLoss
    rowRange.Columns(idxConta).Value = conta
    rowRange.Columns(idxQtd).Value = qtd
    rowRange.Columns(idxValidade).Value = "VAC"
End Sub



