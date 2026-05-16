' Public-safe sanitized VBA module. Original business identifiers, e-mails and local paths were replaced with placeholders.
Attribute VB_Name = "modExercicio1"
Option Explicit

'========================
' CONFIG: nomes das tabelas
'========================
Private Const TBL_POSICOES As String = "posições"
Private Const TBL_EXERCICIO As String = "tabexercicio"

'========================
' MACRO PRINCIPAL
'========================
Public Sub Preencher_TabExercicio_ITM()
    Dim dtVenc As Date
    dtVenc = PedirDataVencimento()
    If dtVenc = 0 Then Exit Sub
    
    Dim loPos As ListObject, loEx As ListObject
    Set loPos = FindTableByName(TBL_POSICOES)
    Set loEx = FindTableByName(TBL_EXERCICIO)
    
    If loPos Is Nothing Then
        MsgBox "Não encontrei a tabela '" & TBL_POSICOES & "'.", vbExclamation
        Exit Sub
    End If
    If loEx Is Nothing Then
        MsgBox "Não encontrei a tabela '" & TBL_EXERCICIO & "'.", vbExclamation
        Exit Sub
    End If
    
    ' Mapear colunas obrigatórias na POSIÇÕES
    Dim cQtd As Long, cTipo As Long, cSpot As Long, cStrike As Long, cDt As Long
    cQtd = GetColIndex(loPos, "Quantidade")
    cTipo = GetColIndex(loPos, "Tipo Opção")
    
    ' spot vem do ativo base (Px Objeto)
    cSpot = GetColIndex(loPos, "Px Objeto")
    
    cStrike = GetColIndex(loPos, "Preço Exercício")
    cDt = GetColIndex(loPos, "Data Exercício")
    
    If cQtd = 0 Or cTipo = 0 Or cSpot = 0 Or cStrike = 0 Or cDt = 0 Then
        MsgBox "Na tabela '" & TBL_POSICOES & "' faltam colunas obrigatórias." & vbCrLf & _
               "Precisa ter: Quantidade, Tipo Opção, Px Objeto, Preço Exercício, Data Exercício.", vbCritical
        Exit Sub
    End If
    
    If loPos.DataBodyRange Is Nothing Then
        LimparTabela loEx
        MsgBox "A tabela '" & TBL_POSICOES & "' está vazia.", vbInformation
        Exit Sub
    End If
    
    Dim dataPos As Variant
    dataPos = loPos.DataBodyRange.Value2  ' (1 to nRows, 1 to nCols)
    
    ' Mapear colunas da TABEXERCICIO -> POSIÇÕES (por header)
    Dim exCols As Long, i As Long
    exCols = loEx.ListColumns.Count
    
    Dim mapCol() As Long
    ReDim mapCol(1 To exCols)
    
    For i = 1 To exCols
        mapCol(i) = GetColIndex(loPos, loEx.ListColumns(i).Name)
    Next i
    
    Dim nRows As Long: nRows = UBound(dataPos, 1)
    Dim outArr() As Variant
    ReDim outArr(1 To nRows, 1 To exCols)
    
    Dim outN As Long: outN = 0
    Dim r As Long
    
    For r = 1 To nRows
        Dim vDt As Variant, vQtd As Variant, vTipo As Variant, vSpot As Variant, vStrike As Variant
        vDt = dataPos(r, cDt)
        vQtd = dataPos(r, cQtd)
        vTipo = dataPos(r, cTipo)
        vSpot = dataPos(r, cSpot)      ' Px Objeto
        vStrike = dataPos(r, cStrike)  ' Strike
        
        ' >>> ALTERAÇÃO CRÍTICA: parse BR de data (não usa IsDate/CDate direto)
        Dim dtOk As Boolean, dtLinha As Date
        dtLinha = ParseDateBR(vDt, dtOk)
        If Not dtOk Then GoTo NextRow
        
        If dtLinha <> dtVenc Then GoTo NextRow
        
        If Not IsNumeric(vQtd) Then GoTo NextRow
        If CDbl(vQtd) = 0 Then GoTo NextRow
        
        Dim optType As String
        optType = NormalizeOptionType(CStr(vTipo))
        If optType <> "CALL" And optType <> "PUT" Then GoTo NextRow
        
        ' >>> Parse BR de números (R$ 14,20 etc)
        Dim spotOk As Boolean, strikeOk As Boolean
        Dim spot As Double, strike As Double
        
        spot = ParseDoubleBR(vSpot, spotOk)
        strike = ParseDoubleBR(vStrike, strikeOk)
        If Not (spotOk And strikeOk) Then GoTo NextRow
        
        Dim isITM As Boolean
        If optType = "CALL" Then
            isITM = (spot >= strike)
        Else
            isITM = (spot <= strike)
        End If
        
        If isITM Then
            outN = outN + 1
            Dim c As Long
            For c = 1 To exCols
                If mapCol(c) > 0 Then
                    outArr(outN, c) = dataPos(r, mapCol(c))
                Else
                    outArr(outN, c) = vbNullString
                End If
            Next c
        End If
        
NextRow:
    Next r
    
    ' Escrever na TABEXERCICIO
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    
    LimparTabela loEx
    
    If outN = 0 Then
        Application.Calculation = xlCalculationAutomatic
        Application.EnableEvents = True
        Application.ScreenUpdating = True
        MsgBox "Nenhuma opção ITM encontrada para " & Format$(dtVenc, "dd/mm/yyyy") & ".", vbInformation
        Exit Sub
    End If
    
    ResizeTableRows loEx, outN
    
    Dim finalArr() As Variant
    ReDim finalArr(1 To outN, 1 To exCols)
    
    For r = 1 To outN
        For i = 1 To exCols
            finalArr(r, i) = outArr(r, i)
        Next i
    Next r
    
    loEx.DataBodyRange.Value2 = finalArr
    
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    
    MsgBox "OK: " & outN & " opções ITM enviadas para '" & TBL_EXERCICIO & "' (venc: " & Format$(dtVenc, "dd/mm/yyyy") & ").", vbInformation
End Sub

'========================
' HELPERS
'========================

Private Function PedirDataVencimento() As Date
    Dim s As String, d As Long, m As Long, y As Long, parts() As String
    
    s = InputBox("Digite o vencimento (Data Exercício) para filtrar, no formato dd/mm/aaaa:", _
                 "Vencimento das opções", Format$(Date, "dd/mm/yyyy"))
    s = Trim$(s)
    If Len(s) = 0 Then PedirDataVencimento = 0: Exit Function
    
    parts = Split(s, "/")
    If UBound(parts) <> 2 Then GoTo EH
    
    d = Val(parts(0)): m = Val(parts(1)): y = Val(parts(2))
    If d < 1 Or d > 31 Or m < 1 Or m > 12 Or y < 1900 Then GoTo EH
    
    PedirDataVencimento = DateSerial(y, m, d)
    Exit Function
EH:
    MsgBox "Data inválida: '" & s & "'. Use dd/mm/aaaa.", vbExclamation
    PedirDataVencimento = 0
End Function

Private Function FindTableByName(ByVal tableName As String) As ListObject
    Dim ws As Worksheet, lo As ListObject
    For Each ws In ThisWorkbook.Worksheets
        For Each lo In ws.ListObjects
            If StrComp(lo.Name, tableName, vbTextCompare) = 0 Then
                Set FindTableByName = lo
                Exit Function
            End If
        Next lo
    Next ws
    Set FindTableByName = Nothing
End Function

Private Function GetColIndex(ByVal lo As ListObject, ByVal headerName As String) As Long
    Dim lc As ListColumn
    For Each lc In lo.ListColumns
        If StrComp(Trim$(lc.Name), Trim$(headerName), vbTextCompare) = 0 Then
            GetColIndex = lc.Index
            Exit Function
        End If
    Next lc
    GetColIndex = 0
End Function

Private Function NormalizeOptionType(ByVal s As String) As String
    Dim t As String
    t = UCase$(Trim$(s))
    
    If t = "C" Or InStr(1, t, "CALL", vbTextCompare) > 0 Or InStr(1, t, "COMPRA", vbTextCompare) > 0 Then
        NormalizeOptionType = "CALL"
    ElseIf t = "P" Or InStr(1, t, "PUT", vbTextCompare) > 0 Or InStr(1, t, "VENDA", vbTextCompare) > 0 Then
        NormalizeOptionType = "PUT"
    Else
        NormalizeOptionType = vbNullString
    End If
End Function

' Converte "R$ 14,20", "14,20", "1.234,56" etc em Double
Private Function ParseDoubleBR(ByVal v As Variant, ByRef ok As Boolean) As Double
    On Error GoTo EH
    ok = False
    
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    
    If IsNumeric(v) Then
        ParseDoubleBR = CDbl(v)
        ok = True
        Exit Function
    End If
    
    Dim s As String
    s = CStr(v)
    s = Replace(s, "R$", "", 1, -1, vbTextCompare)
    s = Replace(s, Chr$(160), " ")
    s = Trim$(s)
    If Len(s) = 0 Then Exit Function
    
    s = Replace(s, ".", "")
    s = Replace(s, ",", Application.DecimalSeparator)
    
    ParseDoubleBR = CDbl(s)
    ok = True
    Exit Function
EH:
    ok = False
End Function

' >>> NOVO: parse de data dd/mm/aaaa mesmo se vier como texto
Private Function ParseDateBR(ByVal v As Variant, ByRef ok As Boolean) As Date
    On Error GoTo EH
    ok = False
    
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    
    ' Se já é serial de data (número)
    If IsNumeric(v) Then
        ParseDateBR = DateValue(CDate(v))
        ok = True
        Exit Function
    End If
    
    Dim s As String
    s = Trim$(CStr(v))
    If Len(s) = 0 Then Exit Function
    
    ' Se vier com hora, corta a parte da data
    ' Ex: "16/01/2026 00:00"
    Dim p As Long
    p = InStr(1, s, " ", vbTextCompare)
    If p > 0 Then s = Left$(s, p - 1)
    
    ' Aceita dd/mm/aaaa e dd-mm-aaaa
    s = Replace(s, "-", "/")
    
    Dim parts() As String
    parts = Split(s, "/")
    If UBound(parts) <> 2 Then GoTo EH
    
    Dim d As Long, m As Long, y As Long
    d = Val(parts(0)): m = Val(parts(1)): y = Val(parts(2))
    
    If d < 1 Or d > 31 Or m < 1 Or m > 12 Or y < 1900 Then GoTo EH
    
    ParseDateBR = DateSerial(y, m, d)
    ok = True
    Exit Function
EH:
    ok = False
End Function

Private Sub LimparTabela(ByVal lo As ListObject)
    On Error Resume Next
    If Not lo.DataBodyRange Is Nothing Then
        lo.DataBodyRange.ClearContents
        Do While lo.ListRows.Count > 0
            lo.ListRows(1).Delete
        Loop
    Else
        Do While lo.ListRows.Count > 0
            lo.ListRows(1).Delete
        Loop
    End If
    On Error GoTo 0
End Sub

Private Sub ResizeTableRows(ByVal lo As ListObject, ByVal nDataRows As Long)
    Dim headerTopLeft As Range
    Set headerTopLeft = lo.HeaderRowRange.Cells(1, 1)
    
    Dim newRange As Range
    Set newRange = headerTopLeft.Resize(RowSize:=nDataRows + 1, ColumnSize:=lo.ListColumns.Count)
    
    lo.Resize newRange
End Sub


