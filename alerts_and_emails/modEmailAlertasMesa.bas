' Public-safe sanitized VBA module. Original business identifiers, e-mails and local paths were replaced with placeholders.
Attribute VB_Name = "modEmailAlertasMesa1"
Option Explicit

' ========= CONFIG =========
Private Const THRESHOLD As Double = 0.05 ' 5%

Private Const TBL_POS As String = "posições"
Private Const TBL_CLI As String = "clientesmesa"

Private Const SEND_FROM As String = "placeholder@example.com"
Private Const SEND_TO As String = "placeholder@example.com ; placeholder@example.com ; placeholder@example.com" ' ajuste
Private Const SEND_CC As String = ""                                ' ajuste

Private Const ONLY_MESA As Boolean = True
' ==========================

Public Sub EnviarEmail_GanhosMesa_Anexo()
    Dim rows As Collection
    Set rows = ColetarLinhasGanhos(ONLY_MESA)

    If rows.Count = 0 Then
        MsgBox "Nenhuma posição com Resultado >= " & Format(THRESHOLD, "0.00%") & ".", vbInformation
        Exit Sub
    End If

    Dim xlsxPath As String
    xlsxPath = GerarXlsxAlertas(rows)

    Dim subj As String
    subj = "Cliente da mesa com ganho! " & Format(Date, "dd/mm/yyyy")

    Dim body As String
    body = "Olá," & vbCrLf & vbCrLf & _
           "Segue em anexo a lista de posições com ganho >= " & Format(THRESHOLD, "0.00%") & _
           IIf(ONLY_MESA, " (somente clientes da mesa).", ".") & vbCrLf & _
           "Total de linhas: " & rows.Count & vbCrLf & _
           "Gerado em: " & Format(Now, "dd/mm/yyyy HH:nn") & vbCrLf & vbCrLf & _
           "Abs."

    EnviarOutlookComAnexo SEND_TO, SEND_CC, subj, body, SEND_FROM, xlsxPath
End Sub


' ==========================
' GERA XLSX (valores) + formata
' ==========================
Private Function GerarXlsxAlertas(ByVal rows As Collection) As String
    Dim wb As Workbook, ws As Worksheet
    Dim n As Long, i As Long

    Application.ScreenUpdating = False

    Set wb = Application.Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ws.Name = "Alertas"

    ' Cabeçalho
    ws.Range("A1:F1").Value = Array("Conta", "Nome", "Assessor", "Produto", "Resultado", "Valor Bruto")

    n = rows.Count
    If n > 0 Then
        Dim arr() As Variant
        ReDim arr(1 To n, 1 To 6)

        For i = 1 To n
            Dim r As Variant: r = rows(i)
            arr(i, 1) = r(1)                 ' Conta
            arr(i, 2) = r(2)                 ' Nome
            arr(i, 3) = r(3)                 ' Assessor
            arr(i, 4) = r(4)                 ' Produto
            arr(i, 5) = CDbl(r(5))           ' Resultado (decimal)
            arr(i, 6) = ToDoubleSafe(r(6))   ' Valor Bruto (número)
        Next i

        ws.Range("A2").Resize(n, 6).Value2 = arr
    End If

    ' Formatação
    With ws
        .Columns("A:F").EntireColumn.AutoFit
        .Columns("B").ColumnWidth = 22
        .Columns("C").ColumnWidth = 22
        .Columns("D").ColumnWidth = 14

        .Range("E2:E" & (n + 1)).NumberFormat = "0.00%"
        .Range("F2:F" & (n + 1)).NumberFormat = """R$ ""#,##0.00"

        ' Congelar cabeçalho
        .Range("A2").Select
        ActiveWindow.FreezePanes = True
    End With

    ' Transformar em Tabela (zebra + filtros)
    Dim lo As ListObject
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1").CurrentRegion, , xlYes)
    lo.Name = "tbAlertas"
    lo.TableStyle = "TableStyleMedium9" ' estilo parecido com cabeçalho escuro

    ' Condicional Resultado (verde/vermelho/amarelo)
    ApplyResultadoCF ws, n

    ' Salvar em TEMP
    Dim tempPath As String, fn As String
    tempPath = Environ$("TEMP")
    fn = "Alertas_Ganho_" & Format(Now, "yyyymmdd_HHMMSS") & ".xlsx"

    Dim full As String
    full = tempPath & "\" & fn

    Application.DisplayAlerts = False
    wb.SaveAs Filename:=full, FileFormat:=xlOpenXMLWorkbook ' xlsx
    wb.Close SaveChanges:=False
    Application.DisplayAlerts = True

    Application.ScreenUpdating = True

    GerarXlsxAlertas = full
End Function

Private Sub ApplyResultadoCF(ByVal ws As Worksheet, ByVal n As Long)
    If n <= 0 Then Exit Sub

    Dim rng As Range
    Set rng = ws.Range("E2:E" & (n + 1))

    rng.FormatConditions.Delete

    ' Verde >= threshold
    With rng.FormatConditions.Add(Type:=xlCellValue, Operator:=xlGreaterEqual, Formula1:="=" & THRESHOLD)
        .Interior.Color = RGB(198, 239, 206)
        .Font.Color = RGB(0, 97, 0)
        .Font.Bold = True
    End With

    ' Vermelho < 0
    With rng.FormatConditions.Add(Type:=xlCellValue, Operator:=xlLess, Formula1:="=0")
        .Interior.Color = RGB(255, 199, 206)
        .Font.Color = RGB(156, 0, 6)
        .Font.Bold = True
    End With

    ' Amarelo entre 0 e threshold
    With rng.FormatConditions.Add(Type:=xlCellValue, Operator:=xlBetween, Formula1:="=0", Formula2:="=" & THRESHOLD)
        .Interior.Color = RGB(255, 235, 156)
        .Font.Color = RGB(156, 101, 0)
        .Font.Bold = True
    End With
End Sub

Private Function ToDoubleSafe(ByVal v As Variant) As Double
    On Error GoTo FIM
    If IsNumeric(v) Then ToDoubleSafe = CDbl(v)
FIM:
End Function


' ==========================
' Outlook: texto + anexo
' ==========================
Private Sub EnviarOutlookComAnexo(ByVal toList As String, ByVal ccList As String, ByVal subj As String, _
                                 ByVal bodyText As String, ByVal sendFrom As String, ByVal attachPath As String)

    Dim olApp As Object, mail As Object, acc As Object
    Dim found As Boolean

    On Error Resume Next
    Set olApp = GetObject(, "Outlook.Application")
    If olApp Is Nothing Then Set olApp = CreateObject("Outlook.Application")
    On Error GoTo 0

    Set mail = olApp.CreateItem(0)
    mail.To = toList
    If ccList <> "" Then mail.CC = ccList
    mail.Subject = subj
    mail.body = bodyText

    If Len(Dir$(attachPath, vbNormal)) = 0 Then
        MsgBox "Anexo não encontrado:" & vbCrLf & attachPath, vbCritical
        Exit Sub
    End If

    mail.Attachments.Add attachPath

    ' enviar pela conta desejada
    found = False
    On Error Resume Next
    For Each acc In olApp.Session.Accounts
        If LCase$(acc.SmtpAddress) = LCase$(sendFrom) Then
            mail.SendUsingAccount = acc
            found = True
            Exit For
        End If
    Next acc
    On Error GoTo 0

    mail.Send
End Sub


' ==========================
' COLETA (a mesma ideia de antes)
' ==========================
Private Function ColetarLinhasGanhos(ByVal onlyMesa As Boolean) As Collection
    Dim out As New Collection

    Dim loPos As ListObject, loCli As ListObject
    Set loPos = FindTable(TBL_POS)
    If loPos Is Nothing Then Set ColetarLinhasGanhos = out: Exit Function

    Dim dMesa As Object
    If onlyMesa Then
        Set loCli = FindTable(TBL_CLI)
        If loCli Is Nothing Then Set ColetarLinhasGanhos = out: Exit Function

        Set dMesa = CreateObject("Scripting.Dictionary")
        CarregarContasMesa loCli, dMesa
    End If

    Dim iConta As Long, iNome As Long, iAss As Long, iProd As Long, iRes As Long, iVB As Long
    iConta = ColIndexFlex(loPos, Array("Conta"))
    iNome = ColIndexFlex(loPos, Array("Nome"))
    iAss = ColIndexFlex(loPos, Array("Assessor"))
    iProd = ColIndexFlex(loPos, Array("Produto"))
    iRes = ColIndexFlex(loPos, Array("Resultado"))
    iVB = ColIndexFlex(loPos, Array("Valor Bruto", "ValorBruto", "Financeiro", "Valor"))

    If iConta * iNome * iAss * iProd * iRes = 0 Then Set ColetarLinhasGanhos = out: Exit Function

    Dim v, r As Long
    v = loPos.DataBodyRange.Value2

    For r = 1 To UBound(v, 1)
        Dim conta As String: conta = Trim$(CStr(v(r, iConta)))
        If conta <> "" Then
            If (Not onlyMesa) Or dMesa.Exists(conta) Then

                Dim res As Double, ok As Boolean
                ok = TryParseResultado(v(r, iRes), res)
                If ok Then
                    If res >= THRESHOLD Then
                        Dim rowArr(1 To 6) As Variant
                        rowArr(1) = conta
                        rowArr(2) = Trim$(CStr(v(r, iNome)))
                        rowArr(3) = Trim$(CStr(v(r, iAss)))
                        rowArr(4) = Trim$(CStr(v(r, iProd)))
                        rowArr(5) = res
                        rowArr(6) = IIf(iVB > 0, v(r, iVB), vbNullString)
                        out.Add rowArr
                    End If
                End If

            End If
        End If
    Next r

    Set ColetarLinhasGanhos = out
End Function

Private Sub CarregarContasMesa(ByVal loCli As ListObject, ByVal d As Object)
    Dim iConta As Long: iConta = ColIndexFlex(loCli, Array("Conta"))
    If iConta = 0 Then Exit Sub

    Dim v, r As Long, conta As String
    v = loCli.DataBodyRange.Value2
    For r = 1 To UBound(v, 1)
        conta = Trim$(CStr(v(r, iConta)))
        If conta <> "" Then d(conta) = True
    Next r
End Sub

Private Function TryParseResultado(ByVal v As Variant, ByRef outRes As Double) As Boolean
    On Error GoTo Falha
    If IsError(v) Then GoTo Falha

    If VarType(v) = vbString Then
        Dim s As String: s = Trim$(CStr(v))
        If s = "" Then GoTo Falha
        If InStr(1, s, "SEM", vbTextCompare) > 0 Then GoTo Falha

        s = Replace(s, "%", "")
        s = Replace(s, ".", "")
        s = Replace(s, ",", ".")
        If Not IsNumeric(s) Then GoTo Falha

        outRes = CDbl(s)
        If Abs(outRes) > 1 Then outRes = outRes / 100#
        TryParseResultado = True
        Exit Function
    End If

    If IsNumeric(v) Then
        outRes = CDbl(v)
        If Abs(outRes) > 1 Then outRes = outRes / 100#
        TryParseResultado = True
        Exit Function
    End If

Falha:
    TryParseResultado = False
End Function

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

Private Function ColIndexFlex(ByVal lo As ListObject, ByVal names As Variant) As Long
    Dim lc As ListColumn, i As Long
    For Each lc In lo.ListColumns
        For i = LBound(names) To UBound(names)
            If StrComp(Trim$(lc.Name), CStr(names(i)), vbTextCompare) = 0 Then
                ColIndexFlex = lc.Index
                Exit Function
            End If
        Next i
    Next lc
    ColIndexFlex = 0
End Function


