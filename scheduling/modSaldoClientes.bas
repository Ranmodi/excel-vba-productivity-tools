' Public-safe sanitized VBA module. Original business identifiers, e-mails and local paths were replaced with placeholders.
Attribute VB_Name = "modSaldoClientestab"
Option Explicit

' =========================
' AGENDA (09:30 e 10:00)
' =========================
Private gRun0930 As Date
Private gRun1000 As Date
Private gEnabled As Boolean
Private gContaLen As Long ' tamanho padrão da conta (com zeros) vindo do "Saldo em Conta"

' Se o arquivo "Saldo em Conta.xlsx" estiver na mesma pasta do Operations Support, não precisa caminho fixo.
Private Const FALLBACK_FOLDER As String = "C:\Users\<USER>\<SANITIZED_PATH>"
Private Const SALDO_FILENAME As String = "Saldo em Conta.xlsx" ' ajuste se o nome for diferente

Public Sub StartDailySaldoUpdate()
    gEnabled = True
    ScheduleDailyTimes
End Sub

Public Sub StopDailySaldoUpdate()
    On Error Resume Next
    gEnabled = False

    If gRun0930 <> 0 Then Application.OnTime EarliestTime:=gRun0930, Procedure:="RunSaldoUpdate_0930", Schedule:=False
    If gRun1000 <> 0 Then Application.OnTime EarliestTime:=gRun1000, Procedure:="RunSaldoUpdate_1000", Schedule:=False

    gRun0930 = 0
    gRun1000 = 0
    On Error GoTo 0
End Sub

Private Sub ScheduleDailyTimes()
    If Not gEnabled Then Exit Sub

    ' cancela agendas anteriores (se houver)
    On Error Resume Next
    If gRun0930 <> 0 Then Application.OnTime EarliestTime:=gRun0930, Procedure:="RunSaldoUpdate_0930", Schedule:=False
    If gRun1000 <> 0 Then Application.OnTime EarliestTime:=gRun1000, Procedure:="RunSaldoUpdate_1000", Schedule:=False
    On Error GoTo 0

    ' agenda próximo horário (se já passou hoje, agenda amanhã)
    gRun0930 = NextOccurrence(TimeSerial(9, 30, 0))
    gRun1000 = NextOccurrence(TimeSerial(10, 0, 0))

    Application.OnTime EarliestTime:=gRun0930, Procedure:="RunSaldoUpdate_0930", Schedule:=True
    Application.OnTime EarliestTime:=gRun1000, Procedure:="RunSaldoUpdate_1000", Schedule:=True
End Sub

Private Function NextOccurrence(ByVal t As Date) As Date
    Dim d As Date
    d = Date + t
    If Now >= d Then d = DateAdd("d", 1, d)
    NextOccurrence = d
End Function

' wrappers para cada horário (assim você consegue cancelar individualmente)
Public Sub RunSaldoUpdate_0930()
    UpdateSaldoEmConta_ClientesMesa
    ' reagenda só esse slot para o próximo dia (mais robusto)
    If gEnabled Then
        gRun0930 = NextOccurrence(TimeSerial(9, 30, 0))
        Application.OnTime EarliestTime:=gRun0930, Procedure:="RunSaldoUpdate_0930", Schedule:=True
    End If
End Sub

Public Sub RunSaldoUpdate_1000()
    UpdateSaldoEmConta_ClientesMesa
    If gEnabled Then
        gRun1000 = NextOccurrence(TimeSerial(10, 0, 0))
        Application.OnTime EarliestTime:=gRun1000, Procedure:="RunSaldoUpdate_1000", Schedule:=True
    End If
End Sub


' =========================
' ATUALIZAÇÃO (LEVE)
' =========================
Public Sub UpdateSaldoEmConta_ClientesMesa()
    Dim oldCalc As XlCalculation
    Dim oldEvents As Boolean, oldScreen As Boolean

    On Error GoTo CleanFail

    oldCalc = Application.Calculation
    oldEvents = Application.EnableEvents
    oldScreen = Application.ScreenUpdating

    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    Dim lo As ListObject
    Set lo = FindListObjectByName(ThisWorkbook, "clientesmesa")
    If lo Is Nothing Then GoTo CleanExit

    Dim idxConta As Long, idxSaldo As Long
    idxConta = GetListColumnIndex(lo, "Conta")
    idxSaldo = GetListColumnIndex(lo, "Saldo em Conta")
    If idxConta = 0 Or idxSaldo = 0 Then GoTo CleanExit

    Dim saldoPath As String
    saldoPath = ResolveSaldoWorkbookPath()

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

    LoadSaldosToDict saldoPath, dict ' Conta -> Saldo

    ' se a tabela estiver vazia, sai
    If lo.DataBodyRange Is Nothing Then GoTo CleanExit

    ' lê contas em array e prepara output do saldo
    Dim rngConta As Range, rngSaldo As Range
    Set rngConta = lo.ListColumns(idxConta).DataBodyRange
    Set rngSaldo = lo.ListColumns(idxSaldo).DataBodyRange

    Dim vConta As Variant, vOut As Variant
    vConta = rngConta.Value2

    Dim n As Long, i As Long, key As String
    n = UBound(vConta, 1)
    ReDim vOut(1 To n, 1 To 1)

    For i = 1 To n
    Dim keyDigits As String, keyPad As String
    
    keyDigits = CanonConta(vConta(i, 1))
    If Len(keyDigits) = 0 Then
        vOut(i, 1) = 0
    Else
        keyPad = PadLeftZeros(keyDigits, gContaLen)
    
        If dict.Exists(keyPad) Then
            vOut(i, 1) = dict(keyPad)
        ElseIf dict.Exists(keyDigits) Then
            vOut(i, 1) = dict(keyDigits)
        Else
            vOut(i, 1) = 0
        End If
    End If

    Next i

    ' escreve SOMENTE a coluna alvo (bem leve)
    rngSaldo.Value2 = vOut

CleanExit:
    Application.Calculation = oldCalc
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreen
    Exit Sub

CleanFail:
    Resume CleanExit
End Sub


' =========================
' HELPERS
' =========================
Private Function ResolveSaldoWorkbookPath() As String
    Dim baseFolder As String
    baseFolder = ThisWorkbook.Path

    ' 1) tenta mesma pasta do Operations Support
    If Len(baseFolder) > 0 Then
        If FileExists(baseFolder & "\" & SALDO_FILENAME) Then
            ResolveSaldoWorkbookPath = baseFolder & "\" & SALDO_FILENAME
            Exit Function
        End If
    End If

    ' 2) fallback fixo (o caminho que você passou)
    ResolveSaldoWorkbookPath = FALLBACK_FOLDER & "\" & SALDO_FILENAME
End Function

Private Sub LoadSaldosToDict(ByVal wbPath As String, ByVal dict As Object)
    If Not FileExists(wbPath) Then Exit Sub

    Dim wbSrc As Workbook, wasOpen As Boolean
    wasOpen = False

    Dim wb As Workbook
    For Each wb In Application.Workbooks
        If LCase$(wb.FullName) = LCase$(wbPath) Then
            Set wbSrc = wb
            wasOpen = True
            Exit For
        End If
    Next wb

    If wbSrc Is Nothing Then
        Set wbSrc = Application.Workbooks.Open(Filename:=wbPath, ReadOnly:=True, UpdateLinks:=0, AddToMru:=False)
    End If

    Dim ws As Worksheet
    Dim data As Variant
    Dim cConta As Long, cSaldo As Long

    gContaLen = 0 ' zera e recalcula

    For Each ws In wbSrc.Worksheets
        If ws.UsedRange.rows.Count >= 2 Then
            data = ws.UsedRange.Value2
            cConta = FindHeaderIndex(data, "Conta")
            cSaldo = FindHeaderIndex(data, "Saldo em Conta")
            If cSaldo = 0 Then cSaldo = FindHeaderIndex(data, "Saldo")

            If cConta > 0 And cSaldo > 0 Then
                gContaLen = DetermineContaLen(data, cConta)
                FillDictFromArray data, cConta, cSaldo, dict
                Exit For
            End If
        End If
    Next ws

    If Not wasOpen Then wbSrc.Close SaveChanges:=False
End Sub


Private Sub FillDictFromArray(ByVal data As Variant, ByVal cConta As Long, ByVal cSaldo As Long, ByVal dict As Object)
    Dim r As Long, raw As String, keyDigits As String, keyPad As String, v As Variant

    For r = 2 To UBound(data, 1)
        keyDigits = CanonConta(data(r, cConta))
        If Len(keyDigits) > 0 Then
            keyPad = PadLeftZeros(keyDigits, gContaLen)

            v = data(r, cSaldo)
            If IsError(v) Or IsEmpty(v) Or v = "" Then v = 0

            ' guarda nas duas chaves:
            dict(keyPad) = v
            dict(keyDigits) = v
        End If
    Next r
End Sub


Private Function FindHeaderIndex(ByVal data As Variant, ByVal headerName As String) As Long
    ' Procura no 1º row do array (cabeçalho)
    Dim j As Long, s As String
    For j = 1 To UBound(data, 2)
        s = Trim$(CStr(data(1, j)))
        If StrComp(s, headerName, vbTextCompare) = 0 Then
            FindHeaderIndex = j
            Exit Function
        End If
    Next j
    FindHeaderIndex = 0
End Function

Private Function FindListObjectByName(ByVal wb As Workbook, ByVal tableName As String) As ListObject
    Dim ws As Worksheet, lo As ListObject
    For Each ws In wb.Worksheets
        For Each lo In ws.ListObjects
            If StrComp(lo.Name, tableName, vbTextCompare) = 0 Then
                Set FindListObjectByName = lo
                Exit Function
            End If
        Next lo
    Next ws
    Set FindListObjectByName = Nothing
End Function

Private Function GetListColumnIndex(ByVal lo As ListObject, ByVal colName As String) As Long
    Dim i As Long
    For i = 1 To lo.ListColumns.Count
        If StrComp(Trim$(lo.ListColumns(i).Name), colName, vbTextCompare) = 0 Then
            GetListColumnIndex = i
            Exit Function
        End If
    Next i
    GetListColumnIndex = 0
End Function

Private Function FileExists(ByVal fullPath As String) As Boolean
    On Error Resume Next
    FileExists = (Len(Dir$(fullPath, vbNormal)) > 0)
    On Error GoTo 0
End Function

Private Function CanonConta(ByVal v As Variant) As String
    ' mantém apenas dígitos
    Dim s As String, i As Long, ch As String, out As String
    s = Trim$(CStr(v))
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "#" Then out = out & ch
    Next i
    CanonConta = out
End Function

Private Function PadLeftZeros(ByVal digits As String, ByVal totalLen As Long) As String
    If totalLen <= 0 Then
        PadLeftZeros = digits
    ElseIf Len(digits) >= totalLen Then
        PadLeftZeros = digits
    Else
        PadLeftZeros = Right$(String$(totalLen, "0") & digits, totalLen)
    End If
End Function

Private Function DetermineContaLen(ByVal data As Variant, ByVal cConta As Long) As Long
    Dim r As Long, s As String, mx As Long
    For r = 2 To UBound(data, 1)
        s = CanonConta(data(r, cConta))
        If Len(s) > mx Then mx = Len(s)
    Next r
    DetermineContaLen = mx
End Function

