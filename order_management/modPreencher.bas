' Public-safe sanitized VBA module. Original business identifiers, e-mails and local paths were replaced with placeholders.
Attribute VB_Name = "modPreencher1"
Option Explicit

' =========================
' CONFIG (nomes das tabelas e colunas)
' =========================
Private Const TB_POS As String = "posições"
Private Const TB_ORD As String = "ordem"

Private Const COL_POS_CONTA As String = "Conta"
Private Const COL_POS_NOME  As String = "Nome"
Private Const COL_POS_ATIVO As String = "Produto"
Private Const COL_POS_QTD   As String = "Quantidade"

Private Const COL_ORD_ATIVO As String = "Ativo"
Private Const COL_ORD_QTD   As String = "Quantidade"
Private Const COL_ORD_CONTA As String = "Conta"
Private Const COL_ORD_PRECO As String = "Preço" 'tentará também "Preco"

' =========================
' MAIN
' =========================
Public Sub PuxarPosicoes_ParaOrdem()
    On Error GoTo EH

    Dim loPos As ListObject, loOrd As ListObject
    Set loPos = GetTableByName(TB_POS)
    Set loOrd = GetTableByName(TB_ORD)

    If loPos Is Nothing Then Err.Raise vbObjectError + 1, , "Tabela '" & TB_POS & "' não encontrada."
    If loOrd Is Nothing Then Err.Raise vbObjectError + 2, , "Tabela '" & TB_ORD & "' não encontrada."

    ' valida colunas necessárias
    Dim iConta As Long, iNome As Long, iAtivo As Long, iQtd As Long
    iConta = GetColIndex(loPos, COL_POS_CONTA)
    iNome = GetColIndex(loPos, COL_POS_NOME)
    iAtivo = GetColIndex(loPos, COL_POS_ATIVO)
    iQtd = GetColIndex(loPos, COL_POS_QTD)

    If iConta = 0 Or iNome = 0 Or iAtivo = 0 Or iQtd = 0 Then
        Err.Raise vbObjectError + 3, , "Faltam colunas na tabela '" & TB_POS & "'. (Conta, Nome, Ativo, Quantidade)"
    End If

    Dim oAtivo As Long, oQtd As Long, oConta As Long, oPreco As Long
    oAtivo = GetColIndex(loOrd, COL_ORD_ATIVO)
    oQtd = GetColIndex(loOrd, COL_ORD_QTD)
    oConta = GetColIndex(loOrd, COL_ORD_CONTA)
    oPreco = GetColIndex(loOrd, COL_ORD_PRECO)
    If oPreco = 0 Then oPreco = GetColIndex(loOrd, "Preco") 'fallback sem acento

    If oAtivo = 0 Or oQtd = 0 Or oConta = 0 Or oPreco = 0 Then
        Err.Raise vbObjectError + 4, , "Faltam colunas na tabela '" & TB_ORD & "'. (Ativo, Quantidade, Conta, Preço/Preco)"
    End If

    ' pede conta
    Dim conta As String
    conta = Trim$(InputBox("Digite a CONTA que deseja puxar (ex.: 123456):", "Puxar posições"))
    If conta = vbNullString Then Exit Sub

    If loPos.DataBodyRange Is Nothing Then
        MsgBox "A tabela '" & TB_POS & "' está vazia.", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    ' agrega por ativo para a conta escolhida
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1 'TextCompare

    Dim nomeCliente As String: nomeCliente = vbNullString

    Dim r As Long, nRows As Long
    nRows = loPos.DataBodyRange.rows.Count

    Dim vConta, vNome, vAtivo, vQtd
    For r = 1 To nRows
        vConta = loPos.DataBodyRange.Cells(r, iConta).Value
        If Trim$(CStr(vConta)) = conta Then
            If nomeCliente = vbNullString Then
                nomeCliente = Trim$(CStr(loPos.DataBodyRange.Cells(r, iNome).Value))
            End If

            vAtivo = Trim$(CStr(loPos.DataBodyRange.Cells(r, iAtivo).Value))
            vQtd = loPos.DataBodyRange.Cells(r, iQtd).Value

            If vAtivo <> vbNullString Then
                If Not IsNumeric(vQtd) Then vQtd = 0
                If dict.Exists(vAtivo) Then
                    dict(vAtivo) = CDbl(dict(vAtivo)) + CDbl(vQtd)
                Else
                    dict.Add vAtivo, CDbl(vQtd)
                End If
            End If
        End If
    Next r

    If dict.Count = 0 Then
        MsgBox "Não encontrei posições para a conta " & conta & ".", vbInformation
        GoTo SafeExit
    End If

    ' monta lista numerada
    Dim keys As Variant, i As Long
    keys = dict.keys

    Dim msg As String
    msg = "Conta: " & conta & IIf(nomeCliente <> vbNullString, " | Cliente: " & nomeCliente, "") & vbCrLf & vbCrLf
    msg = msg & "Escolha as posições digitando os NÚMEROS (ex.: 1,2,7,9):" & vbCrLf & vbCrLf
    msg = msg & "Nº | Ativo    |    Quantidade" & vbCrLf
    msg = msg & String(35, "-") & vbCrLf

    For i = LBound(keys) To UBound(keys)
        msg = msg & Format$(i + 1, "00") & " | " & CStr(keys(i)) & "    |    " & FormatNumber(dict(keys(i)), 0, vbTrue, vbFalse, vbFalse) & vbCrLf
    Next i

    Dim pick As String
    pick = Trim$(InputBox(msg, "Selecionar posições (Conta " & conta & ")"))
    If pick = vbNullString Then GoTo SafeExit

    ' parse seleção (1,2,7,9)
    Dim sel As Object: Set sel = CreateObject("Scripting.Dictionary")
    sel.CompareMode = 1

    Dim parts() As String, p As Variant, idx As Long
    parts = Split(Replace(Replace(pick, ";", ","), " ", ""), ",")

    For Each p In parts
        If Len(p) > 0 Then
            If IsNumeric(p) Then
                idx = CLng(p)
                If idx >= 1 And idx <= dict.Count Then
                    sel(CStr(idx)) = True
                End If
            End If
        End If
    Next p

    If sel.Count = 0 Then
        MsgBox "Nenhuma seleção válida. Digite algo como: 1,2,7,9", vbExclamation
        GoTo SafeExit
    End If

    ' escreve na tabela ordem (append)
    Dim k As Variant, ativo As String, qtd As Double
    For Each k In sel.keys
        idx = CLng(k) - 1
        ativo = CStr(keys(idx))
        qtd = CDbl(dict(ativo))

        AppendToOrdem loOrd, oAtivo, oQtd, oConta, oPreco, ativo, qtd, conta
    Next k

    MsgBox "Ok! Inseridas " & sel.Count & " posição(ões) na tabela '" & TB_ORD & "'.", vbInformation

SafeExit:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

EH:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Erro: " & Err.Description, vbCritical
End Sub

' =========================
' HELPERS
' =========================
' === NOVO: preenche a 1ª linha vazia (sem adicionar linha) ===
Private Sub AppendToOrdem(ByVal lo As ListObject, ByVal cAtivo As Long, ByVal cQtd As Long, ByVal cConta As Long, ByVal cPreco As Long, _
                          ByVal ativo As String, ByVal qtd As Double, ByVal conta As String)

    Dim rw As Range
    Set rw = GetFirstEmptyRowRange(lo, cAtivo) 'critério: Ativo vazio

    If rw Is Nothing Then
        MsgBox "A tabela '" & lo.Name & "' não tem linhas vazias para preencher (está cheia).", vbExclamation
        Exit Sub
    End If

    With rw
        .Cells(1, cAtivo).Value = ativo
        .Cells(1, cQtd).Value = qtd
        .Cells(1, cConta).Value = conta
        .Cells(1, cPreco).Value = "M"
    End With
End Sub

' === NOVO: acha a 1ª linha vazia da DataBodyRange (sem criar linha) ===
Private Function GetFirstEmptyRowRange(ByVal lo As ListObject, ByVal colIdx As Long) As Range
    Dim i As Long
    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.rows.Count
        If Trim$(CStr(lo.DataBodyRange.Cells(i, colIdx).Value)) = vbNullString Then
            Set GetFirstEmptyRowRange = lo.DataBodyRange.rows(i)
            Exit Function
        End If
    Next i
End Function


Private Function GetTableByName(ByVal tableName As String) As ListObject
    Dim ws As Worksheet, lo As ListObject
    For Each ws In ThisWorkbook.Worksheets
        For Each lo In ws.ListObjects
            If StrComp(lo.Name, tableName, vbTextCompare) = 0 Then
                Set GetTableByName = lo
                Exit Function
            End If
        Next lo
    Next ws
End Function

Private Function GetColIndex(ByVal lo As ListObject, ByVal colName As String) As Long
    Dim lc As ListColumn
    For Each lc In lo.ListColumns
        If StrComp(Trim$(lc.Name), Trim$(colName), vbTextCompare) = 0 Then
            GetColIndex = lc.Index
            Exit Function
        End If
    Next lc
    GetColIndex = 0
End Function


