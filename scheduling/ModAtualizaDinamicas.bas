' Public-safe sanitized VBA module. Original business identifiers, e-mails and local paths were replaced with placeholders.
Attribute VB_Name = "ModAtualizaDinamicas"
Option Explicit

' ====== CONFIG ======
Private Const REFRESH_MINUTES As Double = 30#

' ====== CONTROLE ======
Private gNextRun As Date
Private gRunning As Boolean

' Inicia o agendamento (chame no Workbook_Open)
Public Sub StartPivotAutoRefresh(Optional ByVal minutes As Double = REFRESH_MINUTES)
    If minutes <= 0 Then minutes = REFRESH_MINUTES
    gRunning = True
    ScheduleNextRun minutes
End Sub

' Para o agendamento (chame no Workbook_BeforeClose)
Public Sub StopPivotAutoRefresh()
    On Error Resume Next
    gRunning = False
    If gNextRun <> 0 Then
        Application.OnTime EarliestTime:=gNextRun, Procedure:="RunPivotRefresh", Schedule:=False
    End If
    gNextRun = 0
    On Error GoTo 0
End Sub

' Executa o refresh e agenda o próximo
Public Sub RunPivotRefresh()
    If Not gRunning Then Exit Sub

    Dim oldCalc As XlCalculation
    Dim oldScreen As Boolean, oldEvents As Boolean, oldStatus As Boolean
    
    On Error GoTo CleanFail
    
    oldCalc = Application.Calculation
    oldScreen = Application.ScreenUpdating
    oldEvents = Application.EnableEvents
    oldStatus = Application.DisplayStatusBar
    
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayStatusBar = False
    Application.Calculation = xlCalculationManual
    
    RefreshAllPivotsLight
    
CleanExit:
    Application.Calculation = oldCalc
    Application.ScreenUpdating = oldScreen
    Application.EnableEvents = oldEvents
    Application.DisplayStatusBar = oldStatus
    
    ' agenda próximo (5 min)
    ScheduleNextRun REFRESH_MINUTES
    Exit Sub

CleanFail:
    ' em erro, restaura e tenta agendar de novo
    Resume CleanExit
End Sub

' Agenda a próxima execução
Private Sub ScheduleNextRun(ByVal minutes As Double)
    On Error Resume Next
    If gNextRun <> 0 Then
        Application.OnTime EarliestTime:=gNextRun, Procedure:="RunPivotRefresh", Schedule:=False
    End If
    On Error GoTo 0
    
    gNextRun = Now + TimeSerial(0, CLng(minutes), 0)
    Application.OnTime EarliestTime:=gNextRun, Procedure:="RunPivotRefresh", Schedule:=True
End Sub

' Atualiza SOMENTE pivôs do workbook, evitando refresh repetido do mesmo PivotCache
Private Sub RefreshAllPivotsLight()
    Dim wb As Workbook: Set wb = ThisWorkbook
    Dim ws As Worksheet
    Dim pt As PivotTable
    Dim dict As Object
    Dim key As String
    
    Set dict = CreateObject("Scripting.Dictionary")
    
    For Each ws In wb.Worksheets
        For Each pt In ws.PivotTables
            On Error Resume Next
            key = CStr(pt.PivotCache.Index) ' índice do cache no workbook
            On Error GoTo 0
            
            If Len(key) > 0 Then
                If Not dict.Exists(key) Then
                    dict.Add key, True
                    pt.PivotCache.Refresh ' refresh do cache 1 vez só
                End If
            Else
                ' fallback: se não conseguir o Index, tenta refresh do próprio pivô
                pt.RefreshTable
            End If
        Next pt
    Next ws
End Sub

