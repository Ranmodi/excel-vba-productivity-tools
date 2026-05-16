' Public-safe sanitized VBA module. Original business identifiers, e-mails and local paths were replaced with placeholders.
Attribute VB_Name = "modGain1"
Option Explicit

'=========================
' CONFIG
'=========================
Private Const PIVOT_NAME As String = "consolidadorv"   'nome da PivotTable (ou nome da aba, se for o caso)
Private Const TBL_MESA As String = "clientesmesa"      'ListObject (tabela com Conta)
Private Const COL_CONTA_MESA As String = "Conta"

Private Const FIELD_CONTA As String = "Conta"          'nome do campo na Pivot (Rows)
Private Const FIELD_RESULTADO As String = "Resultado"  'nome do DataField na Pivot (Values)

'Verde tipo imagem
Private Const GREEN_R As Long = 198
Private Const GREEN_G As Long = 239
Private Const GREEN_B As Long = 206

Public Sub PintarConsolidadorv_GanhoMaiorIgual5_V2()
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    
    On Error GoTo FIM
    
    Dim wb As Workbook: Set wb = ThisWorkbook
    
    '1) contas da mesa
    Dim dictMesa As Object: Set dictMesa = CreateObject("Scripting.Dictionary")
    dictMesa.CompareMode = vbTextCompare
    LoadMesaAccounts wb, dictMesa
    If dictMesa.Count = 0 Then GoTo FIM
    
    '2) acha Pivot
    Dim pt As PivotTable
    Set pt = FindPivotByNameOrSheet(wb, PIVOT_NAME)
    If pt Is Nothing Then Err.Raise vbObjectError + 10, , "Não encontrei a Pivot '" & PIVOT_NAME & "'."
    
    'garante atualizado
    pt.PivotCache.Refresh
    pt.RefreshTable
    
    '3) limpa pintura anterior no corpo (sem mexer em formatação condicional)
    ClearPivotBodyFill pt
    
    '4) percorre células de valores e marca >=5% no DataField Resultado
    Dim rngDB As Range
    Set rngDB = pt.DataBodyRange
    If rngDB Is Nothing Then GoTo FIM
    
    Dim dictContaOk As Object: Set dictContaOk = CreateObject("Scripting.Dictionary")
    dictContaOk.CompareMode = vbTextCompare
    
    Dim c As Range
    For Each c In rngDB.Cells
        If Not c.PivotCell Is Nothing Then
            If c.PivotCell.PivotCellType = xlPivotCellValue Then
                If IsResultadoCell(c, FIELD_RESULTADO) Then
                    
                    Dim p As Variant
                    p = ParsePercentBR(c.Value)
                    If Not IsEmpty(p) Then
                        If CDbl(p) >= 0.05 Then
                            
                            Dim conta As String
                            conta = GetRowItemCaption(c, FIELD_CONTA)
                            
                            If conta <> vbNullString Then
                                If dictMesa.Exists(conta) Then
                                    'pinta a linha do produto (linha do valor)
                                    PaintRowGreen_InPivot pt, c
                                    dictContaOk(conta) = True
                                End If
                            End If
                            
                        End If
                    End If
                    
                End If
            End If
        End If
    Next c
    
    '5) pinta também a linha "pai" da conta (onde aparece o texto da conta)
    If dictContaOk.Count > 0 Then
        PaintContaParentRows pt, dictContaOk
    End If
    
FIM:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

'=========================
' PIVOT HELPERS
'=========================
Private Function FindPivotByNameOrSheet(ByVal wb As Workbook, ByVal nameOrSheet As String) As PivotTable
    Dim ws As Worksheet, pt As PivotTable
    
    '1) por nome da PivotTable
    For Each ws In wb.Worksheets
        For Each pt In ws.PivotTables
            If LCase$(pt.Name) = LCase$(nameOrSheet) Then
                Set FindPivotByNameOrSheet = pt
                Exit Function
            End If
        Next pt
    Next ws
    
    '2) se for nome de aba, pega a primeira Pivot da aba
    On Error Resume Next
    Set ws = wb.Worksheets(nameOrSheet)
    On Error GoTo 0
    If Not ws Is Nothing Then
        If ws.PivotTables.Count > 0 Then
            Set FindPivotByNameOrSheet = ws.PivotTables(1)
            Exit Function
        End If
    End If
End Function

Private Sub ClearPivotBodyFill(ByVal pt As PivotTable)
    If pt.TableRange1 Is Nothing Then Exit Sub
    Dim rng As Range: Set rng = pt.TableRange1
    
    'limpa só abaixo do cabeçalho
    If rng.rows.Count <= 1 Then Exit Sub
    rng.Offset(1, 0).Resize(rng.rows.Count - 1, rng.Columns.Count).Interior.Pattern = xlNone
End Sub

Private Function IsResultadoCell(ByVal cell As Range, ByVal dataFieldName As String) As Boolean
    On Error Resume Next
    Dim df As PivotField
    Set df = cell.PivotCell.DataField
    On Error GoTo 0
    
    If df Is Nothing Then Exit Function
    
    'às vezes o caption vem "Soma de Resultado" etc.
    If InStr(1, df.Name, dataFieldName, vbTextCompare) > 0 Then
        IsResultadoCell = True
    End If
End Function

Private Function GetRowItemCaption(ByVal cell As Range, ByVal fieldName As String) As String
    'pega a "Conta" (RowItem) que contextualiza esta célula de valor
    On Error Resume Next
    Dim ri As PivotItem
    For Each ri In cell.PivotCell.RowItems
        If LCase$(ri.Parent.Name) = LCase$(fieldName) Then
            GetRowItemCaption = Trim$(ri.Caption)
            Exit Function
        End If
    Next ri
    On Error GoTo 0
End Function

'Pinta só dentro da área da Pivot (TableRange1), não a linha inteira da planilha
Private Sub PaintRowGreen_InPivot(ByVal pt As PivotTable, ByVal anyCellOnRow As Range)
    Dim rngPT As Range
    Set rngPT = pt.TableRange1
    If rngPT Is Nothing Then Exit Sub

    Dim r As Long
    r = anyCellOnRow.Row - rngPT.Row + 1
    If r < 1 Or r > rngPT.rows.Count Then Exit Sub

    rngPT.rows(r).Interior.Color = RGB(GREEN_R, GREEN_G, GREEN_B)
End Sub

'Pinta a linha "pai" da conta (onde aparece a conta) só dentro da Pivot
Private Sub PaintContaParentRows(ByVal pt As PivotTable, ByVal dictContaOk As Object)
    If pt.TableRange1 Is Nothing Then Exit Sub

    Dim rng As Range: Set rng = pt.TableRange1
    Dim firstCol As Range: Set firstCol = rng.Columns(1)

    Dim k As Variant, f As Range
    For Each k In dictContaOk.keys
        Set f = firstCol.Find(What:=CStr(k), LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False)
        If Not f Is Nothing Then
            PaintRowGreen_InPivot pt, f
        End If
    Next k
End Sub


'=========================
' MESA (clientesmesa)
'=========================
Private Sub LoadMesaAccounts(ByVal wb As Workbook, ByVal dictMesa As Object)
    Dim tbl As ListObject
    Set tbl = GetTableByName(wb, TBL_MESA)
    If tbl Is Nothing Then Err.Raise vbObjectError + 20, , "Não encontrei a tabela '" & TBL_MESA & "'."

    Dim idx As Long
    idx = GetColIndex(tbl, COL_CONTA_MESA)
    If idx = 0 Then Err.Raise vbObjectError + 21, , "Na tabela '" & TBL_MESA & "' não achei a coluna '" & COL_CONTA_MESA & "'."

    If tbl.DataBodyRange Is Nothing Then Exit Sub

    Dim r As Long, s As String
    For r = 1 To tbl.ListRows.Count
        s = Trim$(CStr(tbl.DataBodyRange.Cells(r, idx).Value))
        If s <> vbNullString Then dictMesa(s) = True
    Next r
End Sub

Private Function GetTableByName(ByVal wb As Workbook, ByVal tableName As String) As ListObject
    Dim ws As Worksheet, lo As ListObject
    For Each ws In wb.Worksheets
        For Each lo In ws.ListObjects
            If LCase$(lo.Name) = LCase$(tableName) Then
                Set GetTableByName = lo
                Exit Function
            End If
        Next lo
    Next ws
End Function

Private Function GetColIndex(ByVal tbl As ListObject, ByVal colName As String) As Long
    On Error Resume Next
    GetColIndex = tbl.ListColumns(colName).Index
    On Error GoTo 0
End Function

'=========================
' PARSER PT-BR (Resultado)
'=========================
Private Function ParsePercentBR(ByVal v As Variant) As Variant
    'Retorna:
    ' - Empty se inválido ("Sem PM", "", erro)
    ' - Double fração (0,05 = 5%)
    If IsError(v) Or IsEmpty(v) Then
        ParsePercentBR = Empty
        Exit Function
    End If

    Dim s As String
    s = Trim$(CStr(v))
    If s = vbNullString Then
        ParsePercentBR = Empty
        Exit Function
    End If

    If InStr(1, UCase$(s), "SEM PM", vbTextCompare) > 0 Then
        ParsePercentBR = Empty
        Exit Function
    End If

    If IsNumeric(v) Then
        Dim d As Double: d = CDbl(v)
        If Abs(d) <= 1# Then
            ParsePercentBR = d
        ElseIf Abs(d) <= 100# Then
            ParsePercentBR = d / 100#
        Else
            ParsePercentBR = Empty
        End If
        Exit Function
    End If

    Dim hasPct As Boolean
    hasPct = (InStr(1, s, "%", vbTextCompare) > 0)

    s = Replace$(s, "%", "")
    s = Replace$(s, " ", "")
    s = Replace$(s, ".", "")
    s = Replace$(s, ",", ".")
    If Not IsNumeric(s) Then
        ParsePercentBR = Empty
        Exit Function
    End If

    Dim x As Double: x = CDbl(s)
    If hasPct Then
        ParsePercentBR = x / 100#
    Else
        If Abs(x) <= 1# Then
            ParsePercentBR = x
        ElseIf Abs(x) <= 100# Then
            ParsePercentBR = x / 100#
        Else
            ParsePercentBR = Empty
        End If
    End If
End Function

