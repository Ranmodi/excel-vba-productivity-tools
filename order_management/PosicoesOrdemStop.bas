' Public-safe sanitized VBA module. Original business identifiers, e-mails and local paths were replaced with placeholders.
Attribute VB_Name = "PosicoesOrdemStop1"
Option Explicit

'===========================================
' SUB PRINCIPAL - USE ESTE NO BOTÃO
'===========================================
Public Sub PreencherAPartirPosicoes()
    Dim escolha As String
    
    escolha = UCase(Trim(InputBox( _
        "O que deseja preencher a partir das posições?" & vbCrLf & vbCrLf & _
        "O = ORDEM" & vbCrLf & _
        "S = STOP", _
        "Preencher ORDEM ou STOP", "O")))
    
    If escolha = "" Then Exit Sub
    
    If Left(escolha, 1) = "O" Then
        PreencherOrdem_UsandoForm
    ElseIf Left(escolha, 1) = "S" Then
        PreencherStop_UsandoForm
    Else
        MsgBox "Opção inválida. Use O para ORDEM ou S para STOP.", vbExclamation
    End If
End Sub

'===========================================
' ORDEM  usa frmOrdemPosicoes
'===========================================
Private Sub PreencherOrdem_UsandoForm()
    Dim wsPos As Worksheet
    Dim loPos As ListObject
    Dim wsPush As Worksheet
    Dim loOrdem As ListObject
    
    Dim conta As String
    Dim n As Long, i As Long, r As Long
    
    Dim arrAtivo() As String
    Dim arrQtd() As Variant
    Dim arrRes() As String
    Dim arrRow() As Long
    
    Dim idxConta As Long, idxAtivo As Long, idxQtd As Long, idxRes As Long
    
    Dim idxOAtivo As Long, idxOCV As Long, idxOQtd As Long
    Dim idxOConta As Long, idxOPreco As Long, idxOValidade As Long
    
    Dim frm As frmOrdemPosicoes
    Dim rowRng As Range
    
    On Error GoTo TrataErro
    
    Set wsPos = ThisWorkbook.Worksheets("Posições")
    Set loPos = wsPos.ListObjects("posições")
    Set wsPush = ThisWorkbook.Worksheets("Push")
    Set loOrdem = wsPush.ListObjects("ordem")
    
    conta = InputBox("Informe a CONTA para montar a ORDEM a partir das posições:", _
                     "Ordem a partir de posições")
    If Trim(conta) = "" Then Exit Sub
    
    idxConta = GetColIndex(loPos, "Conta")
    idxAtivo = GetColIndex(loPos, "Ativo")
    If idxAtivo = 0 Then idxAtivo = GetColIndex(loPos, "Produto")
    idxQtd = GetColIndex(loPos, "Quantidade")
    idxRes = GetColIndex(loPos, "Resultado")
    
    If idxConta = 0 Or idxAtivo = 0 Or idxQtd = 0 Then
        MsgBox "Não encontrei as colunas obrigatórias na tabela 'posições' (Conta / Ativo ou Produto / Quantidade).", vbExclamation
        Exit Sub
    End If
    
    ' Coleta posições da conta
    For r = 1 To loPos.ListRows.Count
        If CStr(loPos.DataBodyRange.Cells(r, idxConta).Value) = conta Then
            n = n + 1
            ReDim Preserve arrAtivo(1 To n)
            ReDim Preserve arrQtd(1 To n)
            ReDim Preserve arrRes(1 To n)
            ReDim Preserve arrRow(1 To n)
            
            arrRow(n) = r
            arrAtivo(n) = loPos.DataBodyRange.Cells(r, idxAtivo).text
            arrQtd(n) = loPos.DataBodyRange.Cells(r, idxQtd).Value
            If idxRes > 0 Then
                arrRes(n) = loPos.DataBodyRange.Cells(r, idxRes).text
            Else
                arrRes(n) = ""
            End If
        End If
    Next r
    
    If n = 0 Then
        MsgBox "Não foram encontradas posições para a conta " & conta & " na tabela 'posições'.", vbInformation
        Exit Sub
    End If
    
    ' Mostra UserForm ORDEM
    Set frm = New frmOrdemPosicoes
    frm.Setup conta, arrAtivo, arrQtd, arrRes, n
    frm.Show
    
    If Not frm.Confirmado Then
        Unload frm
        Exit Sub
    End If
    
    ' Índices da tabela ordem
    idxOAtivo = GetColIndex(loOrdem, "Ativo")
    idxOCV = GetColIndex(loOrdem, "C/V")
    idxOQtd = GetColIndex(loOrdem, "Quantidade")
    idxOConta = GetColIndex(loOrdem, "Conta")
    idxOPreco = GetColIndex(loOrdem, "Preço")
    idxOValidade = GetColIndex(loOrdem, "Validade")
    
    If idxOAtivo * idxOCV * idxOQtd * idxOConta = 0 Then
        MsgBox "A tabela 'ordem' precisa ter as colunas: Ativo, C/V, Quantidade e Conta.", vbExclamation
        Unload frm
        Exit Sub
    End If
    
    Application.ScreenUpdating = False
    
    ' Limpa conteúdo mantendo validade
    If Not loOrdem.DataBodyRange Is Nothing Then
        Dim j As Long
        For j = 1 To loOrdem.ListColumns.Count
            If j <> idxOValidade And idxOValidade > 0 Then
                loOrdem.ListColumns(j).DataBodyRange.ClearContents
            End If
        Next j
    End If
    
    ' Garante linhas suficientes
    Dim linhasUsadas As Long
    linhasUsadas = 0
    For i = 1 To frm.NumItens
        If frm.Usar(i) Then linhasUsadas = linhasUsadas + 1
    Next i
    
    Do While loOrdem.ListRows.Count < linhasUsadas
        loOrdem.ListRows.Add
    Loop
    
    ' Preenche
    Dim linhaDestino As Long
    linhaDestino = 0
    For i = 1 To frm.NumItens
        If frm.Usar(i) Then
            linhaDestino = linhaDestino + 1
            Set rowRng = loOrdem.ListRows(linhaDestino).Range
            
            rowRng.Columns(idxOAtivo).Value = arrAtivo(i)
            rowRng.Columns(idxOCV).Value = frm.CV(i)
            rowRng.Columns(idxOQtd).Value = arrQtd(i)
            rowRng.Columns(idxOConta).Value = conta
            If idxOPreco > 0 Then
                rowRng.Columns(idxOPreco).Value = frm.Preco(i)
            End If
        End If
    Next i
    
SaidaOrdem:
    Application.ScreenUpdating = True
    Unload frm
    Exit Sub
    
TrataErro:
    Application.ScreenUpdating = True
    On Error Resume Next
    Unload frm
    MsgBox "Erro ao montar ORDEM a partir das posições: " & Err.Description, vbCritical
End Sub

'===========================================
' STOP  usa frmStopPosicoes
'===========================================
Private Sub PreencherStop_UsandoForm()
    Dim wsPos As Worksheet
    Dim loPos As ListObject
    Dim wsPush As Worksheet
    Dim loStop As ListObject
    
    Dim conta As String
    Dim n As Long, i As Long, r As Long
    
    Dim arrAtivo() As String
    Dim arrQtd() As Variant
    Dim arrPM() As Double
    Dim arrRes() As String
    Dim arrRow() As Long
    
    Dim idxConta As Long, idxAtivo As Long, idxQtd As Long, idxPM As Long, idxRes As Long
    
    Dim idxSAtivo As Long, idxSEntrada As Long, idxSGain As Long, idxSLoss As Long
    Dim idxSCV As Long, idxSLimCima As Long, idxSDispCima As Long
    Dim idxSLimBaixo As Long, idxSDispBaixo As Long
    Dim idxSConta As Long, idxSQuant As Long, idxSValidade As Long
    
    Dim frm As frmStopPosicoes
    Dim pctGain As Double, pctLoss As Double
    Dim rowRng As Range
    Dim precoMedio As Double, upPrice As Double, downPrice As Double
    Dim qtd2 As Double, isShort As Boolean, cvStop As String
    Dim resumo As String
    
    On Error GoTo TrataErroStop
    
    Set wsPos = ThisWorkbook.Worksheets("Posições")
    Set loPos = wsPos.ListObjects("posições")
    Set wsPush = ThisWorkbook.Worksheets("Push")
    Set loStop = wsPush.ListObjects("stop")
    
    conta = InputBox("Informe a CONTA para montar os STOPs a partir das posições:", _
                     "STOP a partir de posições")
    If Trim(conta) = "" Then Exit Sub
    
    idxConta = GetColIndex(loPos, "Conta")
    idxAtivo = GetColIndex(loPos, "Ativo")
    If idxAtivo = 0 Then idxAtivo = GetColIndex(loPos, "Produto")
    idxQtd = GetColIndex(loPos, "Quantidade")
    idxPM = GetColIndex(loPos, "Preço Médio")
    If idxPM = 0 Then idxPM = GetColIndex(loPos, "Preco Medio")
    idxRes = GetColIndex(loPos, "Resultado")
    
    If idxConta = 0 Or idxAtivo = 0 Or idxQtd = 0 Or idxPM = 0 Then
        MsgBox "Não encontrei as colunas obrigatórias na tabela 'posições' (Conta / Ativo ou Produto / Quantidade / Preço Médio).", vbExclamation
        Exit Sub
    End If
    
    ' Coleta posições da conta
    For r = 1 To loPos.ListRows.Count
        If CStr(loPos.DataBodyRange.Cells(r, idxConta).Value) = conta Then
            n = n + 1
            ReDim Preserve arrAtivo(1 To n)
            ReDim Preserve arrQtd(1 To n)
            ReDim Preserve arrPM(1 To n)
            ReDim Preserve arrRes(1 To n)
            ReDim Preserve arrRow(1 To n)
            
            arrRow(n) = r
            arrAtivo(n) = loPos.DataBodyRange.Cells(r, idxAtivo).text
            arrQtd(n) = loPos.DataBodyRange.Cells(r, idxQtd).Value
            arrPM(n) = Val(loPos.DataBodyRange.Cells(r, idxPM).Value)
            If idxRes > 0 Then
                arrRes(n) = loPos.DataBodyRange.Cells(r, idxRes).text
            Else
                arrRes(n) = ""
            End If
        End If
    Next r
    
    If n = 0 Then
        MsgBox "Não foram encontradas posições para a conta " & conta & " na tabela 'posições'.", vbInformation
        Exit Sub
    End If
    
    ' Mostra UserForm STOP
    Set frm = New frmStopPosicoes
    frm.Setup conta, arrAtivo, arrQtd, arrPM, arrRes, n
    frm.Show
    
    If Not frm.Confirmado Then
        Unload frm
        Exit Sub
    End If
    
    pctGain = frm.pctGain / 100#
    pctLoss = frm.pctLoss / 100#
    If pctGain <= 0 Or pctLoss <= 0 Then
        Unload frm
        Exit Sub
    End If
    
    ' Índices da tabela STOP
    idxSAtivo = GetColIndex(loStop, "Ativo")
    idxSEntrada = GetColIndex(loStop, "Entrada")
    idxSGain = GetColIndex(loStop, "% Gain")
    idxSLoss = GetColIndex(loStop, "% Loss")
    idxSCV = GetColIndex(loStop, "C/V")
    idxSLimCima = GetColIndex(loStop, "Limite Cima")
    idxSDispCima = GetColIndex(loStop, "Disparo Cima")
    idxSLimBaixo = GetColIndex(loStop, "Limite Baixo")
    idxSDispBaixo = GetColIndex(loStop, "Disparo Baixo")
    idxSConta = GetColIndex(loStop, "Conta")
    idxSQuant = GetColIndex(loStop, "Quantidade")
    idxSValidade = GetColIndex(loStop, "Validade")
    
    If idxSAtivo * idxSEntrada * idxSCV * idxSLimCima * idxSDispCima * _
       idxSLimBaixo * idxSDispBaixo * idxSConta * idxSQuant * idxSValidade = 0 Then
        MsgBox "A tabela 'stop' não possui todas as colunas necessárias.", vbExclamation
        Unload frm
        Exit Sub
    End If
    
    Application.ScreenUpdating = False
    
    If Not loStop.DataBodyRange Is Nothing Then
        loStop.DataBodyRange.ClearContents
    End If
    
    ' Conta quantas linhas serão usadas
    Dim linhasUsadas As Long
    For i = 1 To frm.NumItens
        If frm.Usar(i) Then linhasUsadas = linhasUsadas + 1
    Next i
    
    Do While loStop.ListRows.Count < linhasUsadas
        loStop.ListRows.Add
    Loop
    
    Dim validade As String
    validade = "VAC"
    
    Dim linhaDestino As Long
    linhaDestino = 0
    
    For i = 1 To frm.NumItens
        If frm.Usar(i) Then
            linhaDestino = linhaDestino + 1
            precoMedio = arrPM(i)
            If precoMedio <= 0 Then GoTo Proxima
            
            ' trata quantidade / short
            qtd2 = CDbl(arrQtd(i))
            isShort = (qtd2 < 0)
            qtd2 = Abs(qtd2)
            
            If isShort Then
                cvStop = "C"
            Else
                cvStop = "V"
            End If
            
            upPrice = precoMedio * (1 + pctGain)
            downPrice = precoMedio * (1 - pctLoss)
            
            Set rowRng = loStop.ListRows(linhaDestino).Range
            
            rowRng.Columns(idxSAtivo).Value = arrAtivo(i)
            rowRng.Columns(idxSEntrada).Value = precoMedio
            rowRng.Columns(idxSGain).Value = pctGain   ' célula formatada como %
            rowRng.Columns(idxSLoss).Value = pctLoss
            rowRng.Columns(idxSCV).Value = cvStop
            rowRng.Columns(idxSLimCima).Value = upPrice
            rowRng.Columns(idxSDispCima).Value = upPrice
            rowRng.Columns(idxSLimBaixo).Value = downPrice
            rowRng.Columns(idxSDispBaixo).Value = downPrice
            rowRng.Columns(idxSConta).Value = conta
            rowRng.Columns(idxSQuant).Value = qtd2
            rowRng.Columns(idxSValidade).Value = validade
            
            resumo = resumo & "- " & arrAtivo(i) & " | Qtd " & qtd2 & _
                     " | PM " & Format(precoMedio, "0.00") & vbCrLf
        End If
Proxima:
    Next i
    
SaidaStop:
    Application.ScreenUpdating = True
    If resumo <> "" Then
        MsgBox "STOPs gerados para a conta " & conta & ":" & vbCrLf & vbCrLf & resumo, _
               vbInformation, "Resumo STOP"
    End If
    Unload frm
    Exit Sub
    
TrataErroStop:
    Application.ScreenUpdating = True
    On Error Resume Next
    Unload frm
    MsgBox "Erro ao montar STOP a partir das posições: " & Err.Description, vbCritical
End Sub

'===========================================
' HELPERS
'===========================================
Public Function GetColIndex(lo As ListObject, ByVal colName As String) As Long
    Dim i As Long
    For i = 1 To lo.ListColumns.Count
        If StrComp(lo.ListColumns(i).Name, colName, vbTextCompare) = 0 Then
            GetColIndex = i
            Exit Function
        End If
    Next i
End Function

Public Function ParseSelecaoLista(ByVal txt As String, ByVal maxIndex As Long) As Long()
    ' (não usamos mais aqui, mas deixei se você quiser aproveitar depois)
End Function


