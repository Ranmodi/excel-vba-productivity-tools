' Public-safe sanitized VBA module. Original business identifiers, e-mails and local paths were replaced with placeholders.
Attribute VB_Name = "modAgendamentoEmail"
Option Explicit

Public NextRun As Date

Public Sub ScheduleEmail11()
    On Error Resume Next
    If NextRun <> 0 Then Application.OnTime NextRun, "RunEmail11", , False
    On Error GoTo 0

    ' Próxima 11:00
    NextRun = Date + TimeSerial(11, 0, 0)
    If Now >= NextRun Then NextRun = NextRun + 1 ' se já passou hoje, agenda amanhã

    Application.OnTime NextRun, "RunEmail11"
End Sub

Public Sub CancelEmail11()
    On Error Resume Next
    If NextRun <> 0 Then Application.OnTime NextRun, "RunEmail11", , False
    On Error GoTo 0
End Sub

Public Sub RunEmail11()
    On Error GoTo FIM

    ' chama sua macro:
    EnviarEmail_GanhosMesa_Anexo

FIM:
    ' reagenda para o próximo dia
    ScheduleEmail11
End Sub


