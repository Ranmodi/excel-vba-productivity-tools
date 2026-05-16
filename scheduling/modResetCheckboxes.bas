' Public-safe sanitized VBA module. Original business identifiers, e-mails and local paths were replaced with placeholders.
Attribute VB_Name = "modResetCheckboxes1"
Option Explicit

Public gNextRun As Date

'========================
' CONFIG
'========================
Private Const TARGET_SHEET As String = "Operacional Mesa"
Private Const TARGET_HOUR As Long = 7
Private Const TARGET_MIN As Long = 0
Private Const TARGET_SEC As Long = 0

Private Const LASTRUN_NAME As String = "_sysLastResetDate" 'Name escondido (gerenciador de nomes)

'========================
' SETUP (chame no Workbook_Open)
'========================
Public Sub SetupDailyReset()
    ScheduleDailyReset
    RunIfMissedToday
End Sub

'========================
' AGENDA / CANCELA
'========================
Public Sub ScheduleDailyReset()
    Dim proc As String
    proc = "'" & ThisWorkbook.Name & "'!DailyReset_Run"

    On Error Resume Next
    If gNextRun <> 0 Then Application.OnTime gNextRun, proc, , False
    On Error GoTo 0

    Dim t As Date
    t = Date + TimeSerial(TARGET_HOUR, TARGET_MIN, TARGET_SEC)
    If Now >= t Then t = DateAdd("d", 1, t)

    gNextRun = t
    Application.OnTime gNextRun, proc, , True
End Sub

Public Sub CancelDailyReset()
    Dim proc As String
    proc = "'" & ThisWorkbook.Name & "'!DailyReset_Run"

    On Error Resume Next
    If gNextRun <> 0 Then Application.OnTime gNextRun, proc, , False
    On Error GoTo 0
End Sub

'========================
' RODA (chamado pelo OnTime)
'========================
Public Sub DailyReset_Run()
    On Error GoTo Falhou

    If GetLastRunDate() <> Date Then
        ResetOperacionalMesaChecks TARGET_SHEET
        SetLastRunDate Date
    End If

    ScheduleDailyReset
    Exit Sub

Falhou:
    'Mesmo se falhar, tenta reagendar
    ScheduleDailyReset
End Sub

'========================
' SE ABRIR DEPOIS DAS 07:00, RODA IMEDIATO
'========================
Public Sub RunIfMissedToday()
    Dim t As Date
    t = Date + TimeSerial(TARGET_HOUR, TARGET_MIN, TARGET_SEC)

    If Now >= t Then
        If GetLastRunDate() <> Date Then
            DailyReset_Run
        End If
    End If
End Sub

'========================
' TESTES
'========================
Public Sub TESTE_ResetAgora()
    DailyReset_Run
End Sub

Public Sub TESTE_AgendarEm30s()
    Dim proc As String
    proc = "'" & ThisWorkbook.Name & "'!DailyReset_Run"

    On Error Resume Next
    If gNextRun <> 0 Then Application.OnTime gNextRun, proc, , False
    On Error GoTo 0

    gNextRun = Now + TimeSerial(0, 0, 30)
    Application.OnTime gNextRun, proc, , True
End Sub

'========================
' AÇÃO: ZERAR CHECKS
'========================
Private Sub ResetOperacionalMesaChecks(ByVal sheetName As String)
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(sheetName)

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    '1) Se as "checkbox" forem do tipo NOVO (na célula): basta zerar as colunas Status
    ResetStatusColumnsInTables ws
    ResetStatusColumnsByHeader ws 'fallback p/ ranges sem tabela

    '2) Se existirem checkboxes como controles (Form/ActiveX), também desmarca
    ResetFormControlCheckBoxes ws
    ResetActiveXCheckBoxes ws

    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

'---- 1A) Tabelas (ListObjects): coluna "Status" => FALSE (muito rápido)
Private Sub ResetStatusColumnsInTables(ByVal ws As Worksheet)
    Dim lo As ListObject, idx As Long
    For Each lo In ws.ListObjects
        idx = FindListColumnIndex(lo, "Status")
        If idx > 0 Then
            If Not lo.ListColumns(idx).DataBodyRange Is Nothing Then
                'não preenche blanks: só muda o range da coluna
                lo.ListColumns(idx).DataBodyRange.Value2 = False
            End If
        End If
    Next lo
End Sub

Private Function FindListColumnIndex(ByVal lo As ListObject, ByVal headerName As String) As Long
    Dim lc As ListColumn
    For Each lc In lo.ListColumns
        If LCase$(Trim$(CStr(lc.Name))) = LCase$(Trim$(headerName)) Then
            FindListColumnIndex = lc.Index
            Exit Function
        End If
    Next lc
    FindListColumnIndex = 0
End Function

'---- 1B) Fallback: procurar "Status" na linha de cabeçalho e zerar só booleanos (sem preencher vazios)
Private Sub ResetStatusColumnsByHeader(ByVal ws As Worksheet)
    Dim headerRow As Long: headerRow = 2 'no seu print, cabeçalho está na linha 2
    Dim lastCol As Long, col As Long, lastRow As Long
    Dim rngCol As Range

    lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column

    For col = 1 To lastCol
        If LCase$(Trim$(CStr(ws.Cells(headerRow, col).Value2))) = "status" Then
            lastRow = ws.Cells(ws.rows.Count, col).End(xlUp).Row
            If lastRow >= headerRow + 1 Then
                Set rngCol = ws.Range(ws.Cells(headerRow + 1, col), ws.Cells(lastRow, col))

                On Error Resume Next
                rngCol.SpecialCells(xlCellTypeConstants, xlLogical).Value2 = False
                rngCol.SpecialCells(xlCellTypeFormulas, xlLogical).Value2 = False
                On Error GoTo 0
            End If
        End If
    Next col
End Sub

'---- 2A) Form Controls
Private Sub ResetFormControlCheckBoxes(ByVal ws As Worksheet)
    Dim cb As CheckBox
    On Error Resume Next
    For Each cb In ws.CheckBoxes
        cb.Value = xlOff
        If Len(cb.LinkedCell) > 0 Then ws.Range(cb.LinkedCell).Value2 = False
    Next cb
    On Error GoTo 0
End Sub

'---- 2B) ActiveX
Private Sub ResetActiveXCheckBoxes(ByVal ws As Worksheet)
    Dim ole As OLEObject
    On Error Resume Next
    For Each ole In ws.OLEObjects
        If TypeName(ole.Object) = "CheckBox" Then
            ole.Object.Value = False
            If Len(ole.Object.LinkedCell) > 0 Then ws.Range(ole.Object.LinkedCell).Value2 = False
        End If
    Next ole
    On Error GoTo 0
End Sub

'========================
' PERSISTÊNCIA: última data executada (via Name)
'========================
Private Function GetLastRunDate() As Date
    On Error GoTo sem
    Dim s As String
    s = ThisWorkbook.names(LASTRUN_NAME).RefersTo
    s = Replace$(s, "=", vbNullString)
    s = Replace$(s, """", vbNullString)
    If Len(s) = 0 Then GoTo sem
    GetLastRunDate = DateValue(s)
    Exit Function
sem:
    GetLastRunDate = 0
End Function

Private Sub SetLastRunDate(ByVal d As Date)
    Dim v As String
    v = Format$(d, "yyyy-mm-dd")

    On Error Resume Next
    If NameExists(LASTRUN_NAME) Then
        ThisWorkbook.names(LASTRUN_NAME).RefersTo = "=""" & v & """"
    Else
        ThisWorkbook.names.Add Name:=LASTRUN_NAME, RefersTo:="=""" & v & """"
    End If
    On Error GoTo 0
End Sub

Private Function NameExists(ByVal nm As String) As Boolean
    On Error GoTo nao
    Dim x As Name
    Set x = ThisWorkbook.names(nm)
    NameExists = True
    Exit Function
nao:
    NameExists = False
End Function

