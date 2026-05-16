' Public-safe sanitized VBA module. Original business identifiers, e-mails and local paths were replaced with placeholders.
Attribute VB_Name = "modMonitorGanho1"
Option Explicit

' ====== CONFIG ======
Public Const THRESHOLD As Double = 0.05            ' 5%
Public Const INTERVAL_MIN As Double = 30            ' a cada 30 minutos
Public Const HORA_INICIO As Integer = 9            ' 09:00
Public Const HORA_FIM As Integer = 18              ' 18:00
Public Const EMAIL_DIARIO_HORA As Integer = 18     ' 18:05
Public Const EMAIL_DIARIO_MIN As Integer = 5

' Tabelas
Public Const TBL_POS As String = "posições"
Public Const TBL_CLIENTES As String = "clientesmesa"

' Colunas da "posições" (ajuste conforme seu arquivo)
Public Const COL_CONTA As String = "Conta"
Public Const COL_ATIVO As String = "Ativo"         ' ou "Produto"
Public Const COL_RESULT As String = "Resultado"    ' % (0,05 = 5%) OU 5 = 5% (vamos tratar)
' =====================

Private gEnabled As Boolean
Private gNextTick As Date

' Cache de alertas já emitidos (key -> timestamp)
Private gCache As Object  ' Scripting.Dictionary

' =========================
' LIGA / DESLIGA
' =========================
Public Sub Monitor_Start()
    gEnabled = True
    If gCache Is Nothing Then Set gCache = CreateObject("Scripting.Dictionary")

    Monitor_ScheduleNext
    MsgBox "Monitor de ganho >=" & Format(THRESHOLD, "0.00%") & " ligado.", vbInformation
End Sub

Public Sub Monitor_Stop()
    gEnabled = False
    On Error Resume Next
    Application.OnTime gNextTick, "Monitor_Tick", , False
    On Error GoTo 0
    MsgBox "Monitor desligado.", vbInformation
End Sub

' =========================
' AGENDA TICK
' =========================
Private Sub Monitor_ScheduleNext()
    On Error Resume Next
    Application.OnTime gNextTick, "Monitor_Tick", , False
    On Error GoTo 0

    gNextTick = Now + TimeSerial(0, INTERVAL_MIN, 0)
    Application.OnTime gNextTick, "Monitor_Tick"
End Sub

' =========================
' TICK
' =========================
Public Sub Monitor_Tick()
    On Error GoTo FIM

    If Not gEnabled Then Exit Sub
    If Not DentroDaJanela() Then
        Monitor_ScheduleNext
        Exit Sub
    End If

    Dim novidades As Collection
    Set novidades = CheckGanhoNovidades()

    If novidades.Count > 0 Then
        AvisoOperador novidades
        ' opcional: e-mail imediato para novidades (recomendo batelar, se quiser eu adapto)
        ' EmailNovidades novidades
    End If

    ' Resumo diário (só dispara na hora exata aproximada)
    If HoraDoResumoDiario() Then
        ' EmailResumoDiario
    End If

FIM:
    Monitor_ScheduleNext
End Sub

Private Function DentroDaJanela() As Boolean
    Dim h As Integer
    h = Hour(Now)
    DentroDaJanela = (h >= HORA_INICIO And h < HORA_FIM)
End Function

Private Function HoraDoResumoDiario() As Boolean
    ' janela de 60s em torno do horário
    Dim alvo As Date
    alvo = Date + TimeSerial(EMAIL_DIARIO_HORA, EMAIL_DIARIO_MIN, 0)
    HoraDoResumoDiario = (Abs(DateDiff("s", Now, alvo)) <= 30)
End Function

' =========================
' CORE: detecta novidades
' =========================
Private Function CheckGanhoNovidades() As Collection
    Dim out As New Collection

    Dim loPos As ListObject, loCli As ListObject
    Set loPos = FindTable(TBL_POS)
    Set loCli = FindTable(TBL_CLIENTES)

    If loPos Is Nothing Or loCli Is Nothing Then
        Set CheckGanhoNovidades = out
        Exit Function
    End If

    Dim dCli As Object: Set dCli = CreateObject("Scripting.Dictionary")
    CarregaClientesMesa loCli, dCli

    Dim idxConta As Long, idxAtivo As Long, idxRes As Long
    idxConta = ColIndex(loPos, COL_CONTA)
    idxAtivo = ColIndex(loPos, COL_ATIVO)
    idxRes = ColIndex(loPos, COL_RESULT)

    If idxConta = 0 Or idxAtivo = 0 Or idxRes = 0 Then
        Set CheckGanhoNovidades = out
        Exit Function
    End If

    Dim v, i As Long
    v = loPos.DataBodyRange.Value2   ' leitura única (rápido)

    Dim conta As String, ativo As String
    Dim res As Double, resNorm As Double
    Dim key As String

    For i = 1 To UBound(v, 1)
        conta = Trim$(CStr(v(i, idxConta)))
        If conta <> "" And dCli.Exists(conta) Then

            ativo = Trim$(CStr(v(i, idxAtivo)))
            res = ToDouble(v(i, idxRes))

            ' Normaliza: se vier 5 (percentual) vira 0,05; se vier 0,05 mantém
            If Abs(res) > 1 Then
                resNorm = res / 100#
            Else
                resNorm = res
            End If

            If resNorm >= THRESHOLD Then
                key = conta & "|" & ativo

                If Not gCache.Exists(key) Then
                    gCache.Add key, Now
                    out.Add "Conta " & conta & " | " & ativo & " | " & Format(resNorm, "0.00%")
                End If
            End If
        End If
    Next i

    Set CheckGanhoNovidades = out
End Function

Private Sub CarregaClientesMesa(ByVal loCli As ListObject, ByVal dCli As Object)
    Dim idx As Long: idx = ColIndex(loCli, "Conta")
    If idx = 0 Then Exit Sub

    Dim v, i As Long, conta As String
    v = loCli.DataBodyRange.Value2
    For i = 1 To UBound(v, 1)
        conta = Trim$(CStr(v(i, idx)))
        If conta <> "" Then dCli(conta) = True
    Next i
End Sub

' =========================
' AVISO (leve)
' =========================
Private Sub AvisoOperador(ByVal novidades As Collection)
    Dim s As String, i As Long
    s = "?? Ganho >= " & Format(THRESHOLD, "0.00%") & " (novidades):" & vbCrLf & vbCrLf
    For i = 1 To novidades.Count
        s = s & " " & novidades(i) & vbCrLf
        If i >= 12 Then
            s = s & " (mais itens)" & vbCrLf
            Exit For
        End If
    Next i

    ' Opção 1: status bar (não interrompe)
    Application.StatusBar = s

    ' Opção 2: MsgBox (interrompe - use só se quiser)
    ' MsgBox s, vbInformation, "Alertas - Mesa"
End Sub

' =========================
' Helpers
' =========================
Private Function FindTable(ByVal tableName As String) As ListObject
    Dim ws As Worksheet, lo As ListObject
    For Each ws In ThisWorkbook.Worksheets
        For Each lo In ws.ListObjects
            If StrComp(lo.Name, tableName, vbTextCompare) = 0 Then
                Set FindTable = lo
                Exit Function
            End If
        Next lo
    Next ws
End Function

Private Function ColIndex(ByVal lo As ListObject, ByVal colName As String) As Long
    Dim lc As ListColumn
    For Each lc In lo.ListColumns
        If StrComp(lc.Name, colName, vbTextCompare) = 0 Then
            ColIndex = lc.Index
            Exit Function
        End If
    Next lc
    ColIndex = 0
End Function

Private Function ToDouble(ByVal v As Variant) As Double
    On Error GoTo FIM
    If IsNumeric(v) Then ToDouble = CDbl(v)
FIM:
End Function

