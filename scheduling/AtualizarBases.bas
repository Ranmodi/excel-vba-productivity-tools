' Public-safe sanitized VBA module. Original business identifiers, e-mails and local paths were replaced with placeholders.
Attribute VB_Name = "AtualizarBases"
Option Explicit

'=========================================================
' ATUALIZAR BASES (original + robustez) + AGENDAMENTO 09:30/10:00/18:00
'=========================================================

' ====== CONFIG ======
Private Const DEFAULT_FOLDER As String = "C:\Users\<USER>\<SANITIZED_PATH>"

' ===========================
' AGENDA DIÁRIA (09:30, 10:00, 18:00)
' ===========================
Private gBasesNext0930 As Date
Private gBasesNext1000 As Date
Private gBasesNext1800 As Date
Private gBasesEnabled As Boolean

Public Sub StartDailyAtualizarBases()
    gBasesEnabled = True
    ScheduleAtualizarBasesDaily
End Sub

Public Sub StopDailyAtualizarBases()
    On Error Resume Next
    gBasesEnabled = False

    If gBasesNext0930 <> 0 Then Application.OnTime EarliestTime:=gBasesNext0930, Procedure:="RunAtualizarBases_0930", Schedule:=False
    If gBasesNext1000 <> 0 Then Application.OnTime EarliestTime:=gBasesNext1000, Procedure:="RunAtualizarBases_1000", Schedule:=False
    If gBasesNext1800 <> 0 Then Application.OnTime EarliestTime:=gBasesNext1800, Procedure:="RunAtualizarBases_1800", Schedule:=False

    gBasesNext0930 = 0
    gBasesNext1000 = 0
    gBasesNext1800 = 0
    On Error GoTo 0
End Sub

Private Sub ScheduleAtualizarBasesDaily()
    If Not gBasesEnabled Then Exit Sub

    ' cancela anteriores
    On Error Resume Next
    If gBasesNext0930 <> 0 Then Application.OnTime EarliestTime:=gBasesNext0930, Procedure:="RunAtualizarBases_0930", Schedule:=False
    If gBasesNext1000 <> 0 Then Application.OnTime EarliestTime:=gBasesNext1000, Procedure:="RunAtualizarBases_1000", Schedule:=False
    If gBasesNext1800 <> 0 Then Application.OnTime EarliestTime:=gBasesNext1800, Procedure:="RunAtualizarBases_1800", Schedule:=False
    On Error GoTo 0

    gBasesNext0930 = NextOccurrence(TimeSerial(9, 30, 0))
    gBasesNext1000 = NextOccurrence(TimeSerial(10, 0, 0))
    gBasesNext1800 = NextOccurrence(TimeSerial(18, 0, 0))

    Application.OnTime EarliestTime:=gBasesNext0930, Procedure:="RunAtualizarBases_0930", Schedule:=True
    Application.OnTime EarliestTime:=gBasesNext1000, Procedure:="RunAtualizarBases_1000", Schedule:=True
    Application.OnTime EarliestTime:=gBasesNext1800, Procedure:="RunAtualizarBases_1800", Schedule:=True
End Sub

Private Function NextOccurrence(ByVal t As Date) As Date
    Dim d As Date
    d = Date + t
    If Now >= d Then d = DateAdd("d", 1, d)
    NextOccurrence = d
End Function

Public Sub RunAtualizarBases_0930()
    On Error GoTo FIM
    AtualizarBasesDaMesa_Silent
FIM:
    If gBasesEnabled Then
        gBasesNext0930 = NextOccurrence(TimeSerial(9, 30, 0))
        Application.OnTime EarliestTime:=gBasesNext0930, Procedure:="RunAtualizarBases_0930", Schedule:=True
    End If
End Sub

Public Sub RunAtualizarBases_1000()
    On Error GoTo FIM
    AtualizarBasesDaMesa_Silent
FIM:
    If gBasesEnabled Then
        gBasesNext1000 = NextOccurrence(TimeSerial(10, 0, 0))
        Application.OnTime EarliestTime:=gBasesNext1000, Procedure:="RunAtualizarBases_1000", Schedule:=True
    End If
End Sub

Public Sub RunAtualizarBases_1800()
    On Error GoTo FIM
    AtualizarBasesDaMesa_Silent
FIM:
    If gBasesEnabled Then
        gBasesNext1800 = NextOccurrence(TimeSerial(18, 0, 0))
        Application.OnTime EarliestTime:=gBasesNext1800, Procedure:="RunAtualizarBases_1800", Schedule:=True
    End If
End Sub


'========================================
' Macro principal (manual): atualiza Base e Posições + MsgBox
'========================================
Public Sub AtualizarBasesDaMesa()
    Dim msgBase As String
    Dim msgPos As String

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    msgBase = AtualizarDeArquivo("Base External Provider", "Base", "base", True)
    msgPos = AtualizarDeArquivo("Posição Investment Desk", "Posições", "posições", True)

    Application.ScreenUpdating = True
    Application.EnableEvents = True

    MsgBox msgBase & vbCrLf & vbCrLf & msgPos, vbInformation, "Atualização de Bases"
End Sub

'========================================
' Versão silenciosa (agendado): sem MsgBox e sem FileDialog
'========================================
Public Sub AtualizarBasesDaMesa_Silent()
    Dim msgBase As String
    Dim msgPos As String

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    msgBase = AtualizarDeArquivo("Base External Provider", "Base", "base", False)
    msgPos = AtualizarDeArquivo("Posição Investment Desk", "Posições", "posições", False)

    Application.ScreenUpdating = True
    Application.EnableEvents = True
End Sub


'=========================================================
' Atualiza UMA tabela (ListObject) a partir de um arquivo
' (pasta DEFAULT_FOLDER ou FileDialog no manual).
' - Mapeia por NOME de coluna (case-insensitive)
' - NÃO altera formatação, só valores
' - ROBUSTO: tenta abrir o arquivo encontrado; se falhar, tenta o próximo match
'=========================================================
Private Function AtualizarDeArquivo( _
                ByVal nomeArquivoSemExt As String, _
                ByVal destSheetName As String, _
                ByVal destTableName As String, _
                ByVal allowDialog As Boolean) As String

    Dim folderPath As String
    Dim fileMask As String
    Dim fullPath As String

    Dim wbSrc As Workbook
    Dim wsSrc As Worksheet
    Dim loDest As ListObject
    Dim headerRow As Long
    Dim colSrcCount As Long
    Dim headers As Variant
    Dim destColCount As Long
    Dim destIdx As Long
    Dim srcIdx As Long
    Dim srcIdxPrimeira As Long
    Dim destCol As ListColumn
    Dim missingCols As String
    Dim rowCount As Long
    Dim lastRow As Long
    Dim rngSrc As Range, rngDest As Range
    Dim msg As String

    On Error GoTo TrataErro

    folderPath = DEFAULT_FOLDER
    If Right$(folderPath, 1) <> "\" Then folderPath = folderPath & "\"

    fileMask = nomeArquivoSemExt & "*.xls*"

    ' 1) tenta achar e ABRIR (se o primeiro match for ruim, tenta o próximo)
    fullPath = FindFirstOpenableMatch(folderPath, fileMask, wbSrc)

    ' 2) se não achou (ou não abriu), no manual deixa o usuário escolher
    If wbSrc Is Nothing Then
        If allowDialog Then
            Dim fd As FileDialog
            Set fd = Application.FileDialog(msoFileDialogFilePicker)
            With fd
                .title = "Selecione o arquivo para atualizar '" & destTableName & "' (esperado: " & nomeArquivoSemExt & ")"
                .AllowMultiSelect = False
                .InitialFileName = folderPath
                .Filters.Clear
                .Filters.Add "Arquivos do Excel", "*.xls;*.xlsx;*.xlsm;*.xlsb"
                If .Show <> -1 Then
                    AtualizarDeArquivo = "Arquivo não encontrado ou não selecionado para: " & nomeArquivoSemExt & "*.xls*"
                    Exit Function
                End If
                fullPath = .SelectedItems(1)
            End With

            ' tenta abrir o escolhido
            Set wbSrc = Workbooks.Open(Filename:=fullPath, ReadOnly:=True)
        Else
            AtualizarDeArquivo = "Arquivo não encontrado (modo automático): " & nomeArquivoSemExt & "*.xls*"
            Exit Function
        End If
    End If

    Set wsSrc = wbSrc.Worksheets(1)
    Set loDest = ThisWorkbook.Worksheets(destSheetName).ListObjects(destTableName)

    headerRow = 1

    ' cabeçalho
    colSrcCount = wsSrc.Cells(headerRow, wsSrc.Columns.Count).End(xlToLeft).Column
    headers = wsSrc.Range(wsSrc.Cells(headerRow, 1), wsSrc.Cells(headerRow, colSrcCount)).Value

    destColCount = loDest.ListColumns.Count
    Dim srcColIndex() As Long
    ReDim srcColIndex(1 To destColCount)

    missingCols = ""
    srcIdxPrimeira = 0

    For destIdx = 1 To destColCount
        Set destCol = loDest.ListColumns(destIdx)
        srcIdx = FindColumnIndex(headers, destCol.Name)
        srcColIndex(destIdx) = srcIdx

        If srcIdx > 0 Then
            If srcIdxPrimeira = 0 Then srcIdxPrimeira = srcIdx
        Else
            If missingCols <> "" Then missingCols = missingCols & ", "
            missingCols = missingCols & """" & destCol.Name & """"
        End If
    Next destIdx

    If srcIdxPrimeira = 0 Then
        AtualizarDeArquivo = "Nenhuma coluna do arquivo corresponde aos títulos da tabela '" & destTableName & "'."
        Exit Function
    End If

    lastRow = wsSrc.Cells(wsSrc.rows.Count, srcIdxPrimeira).End(xlUp).Row
    rowCount = lastRow - headerRow

    ' desconsidera última linha
    If rowCount > 0 Then rowCount = rowCount - 2

    If rowCount <= 0 Then
        AtualizarDeArquivo = "Arquivo '" & wbSrc.Name & "' não possui linhas de dados para atualizar a tabela '" & destTableName & "'."
        Exit Function
    End If

    ' resize destino
    Dim hdr As Range, newTableRange As Range
    Set hdr = loDest.HeaderRowRange.Cells(1)
    Set newTableRange = hdr.Resize(rowCount + 1, destColCount)
    loDest.Resize newTableRange

    ' copia colunas (valores)
    For destIdx = 1 To destColCount
        srcIdx = srcColIndex(destIdx)
        If srcIdx > 0 Then
            Set rngSrc = wsSrc.Range(wsSrc.Cells(headerRow + 1, srcIdx), wsSrc.Cells(headerRow + rowCount, srcIdx))
            Set rngDest = loDest.ListColumns(destIdx).DataBodyRange
            rngDest.Value = rngSrc.Value
        End If
    Next destIdx

    msg = "Tabela '" & destTableName & "' atualizada a partir de '" & wbSrc.Name & "' com " & rowCount & " linha(s)."
    If missingCols <> "" Then
        msg = msg & vbCrLf & "Colunas não encontradas no arquivo origem: " & missingCols
    End If

    AtualizarDeArquivo = msg
    Exit Function

TrataErro:
    AtualizarDeArquivo = "Erro ao atualizar tabela '" & destTableName & "': " & Err.Description
End Function


'=========================================================
' Tenta abrir o primeiro arquivo "válido" que bate com a máscara.
' - Ignora "~$"
' - Se o primeiro match não abre (erro 52 etc.), tenta o próximo.
' Retorna o caminho do que abriu (ou vazio).
'=========================================================
Private Function FindFirstOpenableMatch(ByVal folderWithSlash As String, ByVal mask As String, ByRef wbOut As Workbook) As String
    Dim f As String, p As String
    Dim errN As Long

    If Len(folderWithSlash) = 0 Then Exit Function

    f = Dir$(folderWithSlash & mask)
    Do While Len(f) > 0
        If Left$(f, 2) <> "~$" Then
            p = folderWithSlash & f

            On Error Resume Next
            Set wbOut = Workbooks.Open(Filename:=p, ReadOnly:=True)
            errN = Err.Number
            On Error GoTo 0

            If Not wbOut Is Nothing Then
                FindFirstOpenableMatch = p
                Exit Function
            End If
        End If
        f = Dir$()
    Loop
End Function


'=========================================================
' Procura o índice de uma coluna dentro do array de cabeçalhos
' (case-insensitive). Retorna 0 se não encontrar.
'=========================================================
Private Function FindColumnIndex(ByVal headers As Variant, ByVal colName As String) As Long
    Dim i As Long
    Dim maxCol As Long

    On Error GoTo FIM

    maxCol = UBound(headers, 2)
    For i = 1 To maxCol
        If StrComp(CStr(headers(1, i)), colName, vbTextCompare) = 0 Then
            FindColumnIndex = i
            Exit Function
        End If
    Next i
FIM:
End Function


