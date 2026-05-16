' Public-safe sanitized VBA module. Original business identifiers, e-mails and local paths were replaced with placeholders.
Attribute VB_Name = "modAtualizaTbRun1"
Option Explicit

'===========================
' BOTÃO
'===========================
Public Sub Atualizar_tbRun()
    Atualizar_tbRun_Run
End Sub

'===========================
' CORE
'===========================
Private Sub Atualizar_tbRun_Run()
    Dim wb As Object, wbRun As Object
    Dim lo As Object
    Dim wsRun As Object
    Dim runPath As String
    Dim lastRow As Long
    Dim arrData As Variant
    Dim stepName As String
    Dim lastCell As Range

    Dim oldCalc As Long
    Dim oldStatusBar As Variant

    On Error GoTo EH

    Set wb = ThisWorkbook

    'Performance
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    oldCalc = Application.Calculation
    Application.Calculation = xlCalculationManual
    oldStatusBar = Application.StatusBar
    Application.StatusBar = "Atualizando tbRun pela Run Bancários..."

    '1) tabela tbRun
    stepName = "Localizar tbRun"
    Set lo = GetTableByName(wb, "tbRun")
    If lo Is Nothing Then Err.Raise vbObjectError + 1000, , "Tabela 'tbRun' não encontrada (nome tem que ser exatamente tbRun)."

    '2) achar Run aberta (preferível)
    stepName = "Localizar Run bancários aberta"
    Set wbRun = FindOpenWorkbookByKeywords(Array("run", "banc"))

    '3) se não estiver aberta, pedir arquivo
    If wbRun Is Nothing Then
        stepName = "Selecionar/abrir Run bancários"
        runPath = PickExcelFile("Selecione o arquivo 'Run bancários' (xlsm/xlsx)")
        If Len(runPath) = 0 Then GoTo FINALIZA_OK 'usuário cancelou
        Set wbRun = Workbooks.Open(Filename:=runPath, ReadOnly:=True, UpdateLinks:=0, AddToMru:=False)
    End If

    '4) aba
    stepName = "Acessar aba Crédito bancário"
    Set wsRun = Nothing
    On Error Resume Next
    Set wsRun = wbRun.Worksheets("Crédito bancário")
    On Error GoTo EH
    If wsRun Is Nothing Then Err.Raise vbObjectError + 1001, , "Aba 'Crédito bancário' não encontrada na Run."

    '5) última linha REAL em A:M (não depende só da coluna A)
    stepName = "Identificar última linha com dados (A:M)"
    Set lastCell = wsRun.Range("A:M").Find(What:="*", LookIn:=xlValues, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If lastCell Is Nothing Then
        MsgBox "Não encontrei nenhum dado na aba 'Crédito bancário' (A:M). Não alterei a tbRun.", vbExclamation
        GoTo FINALIZA_OK
    End If

    lastRow = lastCell.Row

    'header é na linha 6, dados começam na 7
    If lastRow < 7 Then
        MsgBox "A Run parece não ter dados a partir de A7 (última linha encontrada em A:M = " & lastRow & ")." & vbCrLf & _
               "Não alterei a tbRun.", vbExclamation
        GoTo FINALIZA_OK
    End If

    '6) ler A7:M(lastRow)
    stepName = "Ler dados A7:M" & lastRow
    ReplaceTableData lo, wsRun, lastRow

    '7) escrever na tbRun
    stepName = "Escrever tbRun (Resize + Value2)"
    ReplaceTableData lo, wsRun, lastRow

    '8) fechar Run só se a gente abriu pelo picker (se já estava aberta, deixa aberta)
    '   (se quiser sempre deixar aberta, posso remover o close)
    If Len(runPath) > 0 Then
        On Error Resume Next
        wbRun.Close SaveChanges:=False
        On Error GoTo 0
    End If

FINALIZA_OK:
    Application.StatusBar = oldStatusBar
    Application.Calculation = oldCalc
    Application.EnableEvents = True
    Application.ScreenUpdating = True

    MsgBox "tbRun atualizada. Última linha usada na Run: " & lastRow, vbInformation
    Exit Sub

EH:
    'IMPORTANTE: não deixar cair aqui com Err=0 por falta de Exit Sub
    Application.StatusBar = oldStatusBar
    Application.Calculation = oldCalc
    Application.EnableEvents = True
    Application.ScreenUpdating = True

    MsgBox "Falhou no passo: " & stepName & vbCrLf & _
           "Erro: " & Err.Number & " - " & Err.Description, vbExclamation
End Sub

'===========================
' TABELA: Replace
'===========================
'===========================
' TABELA: Replace (por Header)
'===========================
Private Sub ReplaceTableData(ByVal lo As Object, ByVal wsRun As Object, ByVal lastRow As Long)
    Dim headers As Variant, dataArr As Variant
    Dim dict As Object
    Dim c As Long, srcIdx As Long
    Dim colName As String

    'headers e dados
    headers = wsRun.Range("A6:M6").Value2
    dataArr = wsRun.Range("A7:M" & lastRow).Value2

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    'map: header -> coluna (1..13)
    For c = 1 To 13
        colName = Trim$(CStr(headers(1, c)))
        If Len(colName) > 0 Then
            If Not dict.Exists(colName) Then dict.Add colName, c
        End If
    Next c

    'garante tamanho da tbRun (header + nRows)
    Dim nRows As Long
    nRows = UBound(dataArr, 1)

    Dim newRange As Range
    Set newRange = lo.Range.Resize(RowSize:=nRows + 1, ColumnSize:=lo.Range.Columns.Count)
    lo.Resize newRange

    'preenche cada coluna da tbRun se existir na Run
    For c = 1 To lo.ListColumns.Count
        colName = lo.ListColumns(c).Name

        If dict.Exists(colName) Then
            srcIdx = CLng(dict(colName))
            lo.ListColumns(c).DataBodyRange.Value2 = Get2DColumn(dataArr, srcIdx)
        Else
            'se quiser LIMPAR colunas que não existem na Run, descomente:
            'lo.ListColumns(c).DataBodyRange.ClearContents
        End If
    Next c
End Sub

'Extrai uma coluna de um array 2D e devolve como 2D (n,1) pra escrever em Range
Private Function Get2DColumn(ByVal arr As Variant, ByVal ColIndex As Long) As Variant
    Dim r As Long, n As Long
    Dim out() As Variant

    n = UBound(arr, 1)
    ReDim out(1 To n, 1 To 1)

    For r = 1 To n
        out(r, 1) = arr(r, ColIndex)
    Next r

    Get2DColumn = out
End Function


'===========================
' LOCALIZAR TABELA
'===========================
Private Function GetTableByName(ByVal wb As Object, ByVal tableName As String) As Object
    Dim ws As Object, lo As Object
    For Each ws In wb.Worksheets
        For Each lo In ws.ListObjects
            If StrComp(lo.Name, tableName, vbTextCompare) = 0 Then
                Set GetTableByName = lo
                Exit Function
            End If
        Next lo
    Next ws
    Set GetTableByName = Nothing
End Function

'===========================
' ACHAR WORKBOOK ABERTA
'===========================
Private Function FindOpenWorkbookByKeywords(ByVal keywords As Variant) As Object
    Dim wb As Workbook
    Dim nm As String, k As Variant
    Dim ok As Boolean

    For Each wb In Application.Workbooks
        nm = LCase$(wb.Name)
        ok = True
        For Each k In keywords
            If InStr(1, nm, LCase$(CStr(k)), vbTextCompare) = 0 Then
                ok = False: Exit For
            End If
        Next k
        If ok Then
            Set FindOpenWorkbookByKeywords = wb
            Exit Function
        End If
    Next wb

    Set FindOpenWorkbookByKeywords = Nothing
End Function

'===========================
' FILE PICKER
'===========================
Private Function PickExcelFile(ByVal title As String) As String
    Dim fd As FileDialog
    Set fd = Application.FileDialog(3) 'msoFileDialogFilePicker
    With fd
        .title = title
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Excel", "*.xls;*.xlsx;*.xlsm", 1
        If .Show <> -1 Then
            PickExcelFile = ""
        Else
            PickExcelFile = .SelectedItems(1)
        End If
    End With
End Function


