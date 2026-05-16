' Public-safe sanitized VBA module. Original business identifiers, e-mails and local paths were replaced with placeholders.
Attribute VB_Name = "modAtualizarClientes1"
Option Explicit

'=========================================================
'  CLIENTESMESA - ATUALIZAÇÃO LEVE + AGENDAMENTO 10h / 18h
'=========================================================

'===========================
' AGENDA DIÁRIA (10:10 e 18:10)
'===========================
Private gCliNext10 As Date
Private gCliNext18 As Date
Private gCliEnabled As Boolean

' Chame ao abrir o arquivo (Workbook_Open)
Public Sub StartDailyClientesMesa()
    gCliEnabled = True
    ScheduleClientesMesaDaily
End Sub

' Chame ao fechar o arquivo (Workbook_BeforeClose)
Public Sub StopDailyClientesMesa()
    On Error Resume Next
    gCliEnabled = False

    If gCliNext10 <> 0 Then Application.OnTime EarliestTime:=gCliNext10, Procedure:="RunClientesMesa_1010", Schedule:=False
    If gCliNext18 <> 0 Then Application.OnTime EarliestTime:=gCliNext18, Procedure:="RunClientesMesa_1810", Schedule:=False

    gCliNext10 = 0
    gCliNext18 = 0
    On Error GoTo 0
End Sub

Private Sub ScheduleClientesMesaDaily()
    If Not gCliEnabled Then Exit Sub

    ' cancela agendas anteriores (se houver)
    On Error Resume Next
    If gCliNext10 <> 0 Then Application.OnTime EarliestTime:=gCliNext10, Procedure:="RunClientesMesa_1000", Schedule:=False
    If gCliNext18 <> 0 Then Application.OnTime EarliestTime:=gCliNext18, Procedure:="RunClientesMesa_1800", Schedule:=False
    On Error GoTo 0

    gCliNext10 = NextOccurrence(TimeSerial(10, 10, 0))
    gCliNext18 = NextOccurrence(TimeSerial(18, 10, 0))

    Application.OnTime EarliestTime:=gCliNext10, Procedure:="RunClientesMesa_1000", Schedule:=True
    Application.OnTime EarliestTime:=gCliNext18, Procedure:="RunClientesMesa_1800", Schedule:=True
End Sub

Private Function NextOccurrence(ByVal t As Date) As Date
    Dim d As Date
    d = Date + t
    If Now >= d Then d = DateAdd("d", 1, d)
    NextOccurrence = d
End Function

' Wrappers (OnTime só chama Sub sem parâmetros)
Public Sub RunClientesMesa_1000()
    On Error GoTo FIM
    ' Silencioso (não exibe MsgBox)
    AtualizarClientesMesa_Automatico_Leve_Run 365, True
FIM:
    ' Reagenda para o próximo dia
    If gCliEnabled Then
        gCliNext10 = NextOccurrence(TimeSerial(10, 10, 0))
        Application.OnTime EarliestTime:=gCliNext10, Procedure:="RunClientesMesa_1000", Schedule:=True
    End If
End Sub

Public Sub RunClientesMesa_1800()
    On Error GoTo FIM
    AtualizarClientesMesa_Automatico_Leve_Run 365, True
FIM:
    If gCliEnabled Then
        gCliNext18 = NextOccurrence(TimeSerial(18, 10, 0))
        Application.OnTime EarliestTime:=gCliNext18, Procedure:="RunClientesMesa_1800", Schedule:=True
    End If
End Sub


'===========================
' MACRO PRINCIPAL (para botão)
'===========================
Public Sub AtualizarClientesMesa_Automatico_Leve()
    ' Modo "botão": mostra MsgBox no final
    AtualizarClientesMesa_Automatico_Leve_Run 365, False
End Sub

'=========================================================
' CORE (LEVE): Atualiza clientesmesa adicionando somente contas novas
' - dias: janela de dias para procurar operações no "record"
' - silent: True para não exibir MsgBox (modo agendado)
'=========================================================
Private Sub AtualizarClientesMesa_Automatico_Leve_Run(ByVal dias As Long, Optional ByVal silent As Boolean = False)
    Dim wb As Workbook
    Dim loBase As ListObject, loRec As ListObject, loCli As ListObject
    Dim arrBase, arrRecConta, arrRecData, arrCli
    Dim dictMesa As Object, dictExist As Object
    Dim dtIniS As Long, dtFimS As Long
    Dim i As Long, nAdd As Long
    Dim conta As String
    Dim serial As Long
    Dim toAdd() As Variant '2D (n,1)

    Dim oldCalc As XlCalculation
    Dim oldStatusBar As Variant

    On Error GoTo EH

    Set wb = ThisWorkbook

    ' Performance
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    oldCalc = Application.Calculation
    Application.Calculation = xlCalculationManual
    oldStatusBar = Application.StatusBar
    Application.StatusBar = "Atualizando clientesmesa..."

    dtFimS = CLng(Date)
    dtIniS = CLng(DateAdd("d", -dias, Date))

    ' Tabelas
    Set loBase = GetTableByName(wb, "base")
    Set loRec = GetTableByName(wb, "record")
    Set loCli = GetTableByName(wb, "clientesmesa")

    If loBase Is Nothing Then Err.Raise vbObjectError + 3000, , "Tabela 'base' não encontrada."
    If loRec Is Nothing Then Err.Raise vbObjectError + 3001, , "Tabela 'record' não encontrada."
    If loCli Is Nothing Then Err.Raise vbObjectError + 3002, , "Tabela 'clientesmesa' não encontrada."

    ' Dicionários
    Set dictMesa = CreateObject("Scripting.Dictionary")
    dictMesa.CompareMode = vbTextCompare

    Set dictExist = CreateObject("Scripting.Dictionary")
    dictExist.CompareMode = vbTextCompare

    '===========================
    ' 1) dictMesa: contas com operações nos últimos X dias (record)
    '===========================
    If Not loRec.DataBodyRange Is Nothing Then
        arrRecConta = Get2D(loRec.ListColumns("Conta").DataBodyRange)
        arrRecData = Get2D(loRec.ListColumns("Data").DataBodyRange)

        For i = 1 To UBound(arrRecConta, 1)
            conta = Trim$(CStr(arrRecConta(i, 1)))
            If Len(conta) > 0 Then
                If DateSerialFromVariant(arrRecData(i, 1), serial) Then
                    If serial >= dtIniS And serial <= dtFimS Then
                        If Not dictMesa.Exists(conta) Then dictMesa.Add conta, True
                    End If
                End If
            End If
        Next i
    End If

    '===========================
    ' 2) dictExist: contas já existentes na clientesmesa
    '===========================
    If Not loCli.DataBodyRange Is Nothing Then
        arrCli = Get2D(loCli.ListColumns("Conta").DataBodyRange)
        For i = 1 To UBound(arrCli, 1)
            conta = Trim$(CStr(arrCli(i, 1)))
            If Len(conta) > 0 Then
                If Not dictExist.Exists(conta) Then dictExist.Add conta, True
            End If
        Next i
    End If

    '===========================
    ' 3) Lista de inclusão: percorre base e pega só contas novas que estão em dictMesa
    '===========================
    If loBase.DataBodyRange Is Nothing Then GoTo FINALIZA

    arrBase = Get2D(loBase.ListColumns("Conta").DataBodyRange)

    ' pré-aloca no máximo o tamanho da base (pior caso)
    Dim tmp() As Variant
    ReDim tmp(1 To UBound(arrBase, 1)) '1D: ReDim Preserve é leve

    nAdd = 0
    For i = 1 To UBound(arrBase, 1)
        conta = Trim$(CStr(arrBase(i, 1)))
        If Len(conta) > 0 Then
            If dictMesa.Exists(conta) Then
                If Not dictExist.Exists(conta) Then
                    nAdd = nAdd + 1
                    tmp(nAdd) = conta
                    dictExist.Add conta, True
                End If
            End If
        End If
    Next i

    If nAdd = 0 Then GoTo FINALIZA

    ReDim Preserve tmp(1 To nAdd)

    ' monta 2D só no tamanho final
    ReDim toAdd(1 To nAdd, 1 To 1)
    For i = 1 To nAdd
        toAdd(i, 1) = tmp(i)
    Next i

    '===========================
    ' 4) Adiciona linhas de forma leve e escreve em lote
    '===========================
    If loCli.ShowTotals = False Then
        ' Resize (bem mais rápido que ListRows.Add em loop)
        Dim newRange As Range
        Set newRange = loCli.Range.Resize(loCli.Range.rows.Count + nAdd, loCli.Range.Columns.Count)
        loCli.Resize newRange
    Else
        ' Se tiver TotalsRow, usa Add (para não quebrar o total)
        Dim k As Long
        For k = 1 To nAdd
            loCli.ListRows.Add
        Next k
    End If

    ' Escreve as novas contas em lote, só na coluna Conta, nas últimas nAdd linhas
    Dim rngConta As Range, rngWrite As Range
    Set rngConta = loCli.ListColumns("Conta").DataBodyRange
    Set rngWrite = rngConta.rows(rngConta.rows.Count - nAdd + 1).Resize(nAdd, 1)
    rngWrite.Value2 = toAdd

FINALIZA:
    Application.StatusBar = oldStatusBar
    Application.Calculation = oldCalc
    Application.EnableEvents = True
    Application.ScreenUpdating = True

    If Not silent Then
        MsgBox "Concluído. Novas contas inseridas: " & nAdd, vbInformation
    End If
    Exit Sub

EH:
    Application.StatusBar = oldStatusBar
    Application.Calculation = oldCalc
    Application.EnableEvents = True
    Application.ScreenUpdating = True

    If Not silent Then
        MsgBox "Erro ao atualizar 'clientesmesa': " & Err.Description, vbExclamation
    End If
End Sub


'===========================
' AUX: localizar tabela pelo nome
'===========================
Private Function GetTableByName(ByVal wb As Workbook, ByVal tableName As String) As ListObject
    Dim ws As Worksheet, lo As ListObject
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
' AUX: pega serial de data rápido
' - Se a coluna Data for data numérica (serial), é MUITO rápido.
' - Se vier texto, tenta converter.
'===========================
Private Function DateSerialFromVariant(ByVal v As Variant, ByRef outSerial As Long) As Boolean
    On Error GoTo Falhou

    If IsError(v) Then GoTo Falhou
    If IsEmpty(v) Then GoTo Falhou
    If Len(Trim$(CStr(v))) = 0 Then GoTo Falhou

    If IsNumeric(v) Then
        outSerial = CLng(v)
        DateSerialFromVariant = True
        Exit Function
    End If

    If IsDate(v) Then
        outSerial = CLng(CDate(v))
        DateSerialFromVariant = True
        Exit Function
    End If

Falhou:
    DateSerialFromVariant = False
End Function

' Sempre devolve 2D (mesmo se a range tiver 1 célula)
Private Function Get2D(ByVal rng As Range) As Variant
    Dim v As Variant
    v = rng.Value2

    If IsArray(v) Then
        Get2D = v
    Else
        Dim a(1 To 1, 1 To 1) As Variant
        a(1, 1) = v
        Get2D = a
    End If
End Function

