' Public-safe sanitized VBA module. Original business identifiers, e-mails and local paths were replaced with placeholders.
Attribute VB_Name = "modemailSaldo"
Option Explicit

'=========================================================
' ALERTA: CONTAS NEGATIVAS (últimos 2 dias registrados no "record")
' - Lê contas que operaram nos 2 dias mais recentes existentes na tabela "record"
' - Busca saldo no arquivo "Saldo em conta" (mesma pasta OU fallback OneDrive)
' - Se saldo < 0, envia e-mail para o assessor (tabela "base") conforme modelo
' - Remetente: placeholder@example.com
' - CC fixo: lucas.morandi@... ; otavio.juca@...
' - Late binding (não precisa marcar referência do Outlook)
'=========================================================

'>>> AJUSTES (se precisar)
Private Const RECORD_TABLE_NAME As String = "record"
Private Const BASE_TABLE_NAME   As String = "base"

Private Const SALDO_SHEET_NAME  As String = "Export" 'nome da aba dentro do arquivo de saldo
Private Const SALDO_FILE_HINT_1 As String = "saldo"
Private Const SALDO_FILE_HINT_2 As String = "conta"

Private Const SENDER_SMTP As String = "placeholder@example.com"
Private Const CC_LIST As String = "placeholder@example.com; placeholder@example.com"

'FALLBACK FIXO (quando ThisWorkbook.Path vem vazio/URL/inesperado)
Private Const BASE_FALLBACK_FOLDER As String = "C:\Users\<USER>\<SANITIZED_PATH>"

'Se quiser forçar um tamanho fixo de conta (p/ pad com zeros), ajuste aqui.
'Se deixar 0, o código calcula automaticamente pelo maior tamanho encontrado (mínimo 6).
Private Const FORCE_ACCOUNT_LEN As Long = 0

'=========================================================
' MACRO PRINCIPAL
'=========================================================
Public Sub EnviarAlertasContaNegativa(Optional ByVal previewOnly As Boolean = True)
    Dim stepName As String
    Dim errNum As Long, errDesc As String

    Dim appCalc As XlCalculation
    Dim appSU As Boolean, appEV As Boolean, appDA As Boolean
    Dim appATL As Boolean

    Dim loRecord As ListObject, loBase As ListObject
    Dim accountsOper As Object 'dict
    Dim dictSaldo As Object    'dict: conta -> saldo
    Dim dictBaseEmail As Object 'dict: conta -> email assessor

    Dim maxDateN As Long, prevDateN As Long
    Dim accLen As Long

    Dim saldoPath As String
    Dim wbSaldo As Workbook
    Dim workFolder As String

    Dim outApp As Object, outAcct As Object

    Dim k As Variant, acc As String, bal As Double, toEmail As String
    Dim sentCount As Long, negCount As Long, missSaldo As Long, missBase As Long

    On Error GoTo EH

    '----- performance (sem piscar/travar)
    stepName = "perf_on"
    appCalc = Application.Calculation
    appSU = Application.ScreenUpdating
    appEV = Application.EnableEvents
    appDA = Application.DisplayAlerts
    appATL = Application.AskToUpdateLinks

    With Application
        .ScreenUpdating = False
        .EnableEvents = False
        .DisplayAlerts = False
        .AskToUpdateLinks = False
        .Calculation = xlCalculationManual
    End With

    '----- achar tabelas
    stepName = "get_tables"
    Set loRecord = GetListObjectByName(ThisWorkbook, RECORD_TABLE_NAME)
    If loRecord Is Nothing Then Err.Raise vbObjectError + 101, , "Tabela '" & RECORD_TABLE_NAME & "' não encontrada."

    Set loBase = GetListObjectByName(ThisWorkbook, BASE_TABLE_NAME)
    If loBase Is Nothing Then Err.Raise vbObjectError + 102, , "Tabela '" & BASE_TABLE_NAME & "' não encontrada."

    '----- descobrir últimos 2 dias registrados e contas que operaram neles
    stepName = "extract_accounts_last2days"
    Set accountsOper = CreateObject("Scripting.Dictionary")
    accountsOper.CompareMode = 1 'TextCompare

    ExtractAccountsLastTwoDates loRecord, accountsOper, maxDateN, prevDateN, accLen

    If accountsOper.Count = 0 Then
        MsgBox "Nenhuma conta encontrada nos últimos 2 dias do '" & RECORD_TABLE_NAME & "'.", vbInformation
        GoTo SAFE_EXIT
    End If

    '----- abrir arquivo de saldo e montar dicionário conta->saldo
    stepName = "open_saldo_file"

    '1) se o arquivo já estiver aberto no Excel, usa ele
    Set wbSaldo = GetWorkbookIfOpenLike("Saldo em conta")

    '2) se não estiver aberto, resolve pasta de trabalho (ThisWorkbook.Path OU fallback OneDrive)
    If wbSaldo Is Nothing Then
        workFolder = ResolveWorkingFolder(ThisWorkbook)

        saldoPath = FindSaldoWorkbookPath(workFolder)
        If Len(saldoPath) = 0 Then
            Err.Raise vbObjectError + 103, , _
                "Não encontrei o arquivo de saldo na pasta:" & vbCrLf & workFolder & vbCrLf & _
                "Procurei por arquivos contendo '" & SALDO_FILE_HINT_1 & "' e '" & SALDO_FILE_HINT_2 & "'."
        End If

        Set wbSaldo = OpenWorkbookReadOnly(saldoPath)
    End If

    stepName = "build_saldo_dict"
    Set dictSaldo = BuildSaldoDictionary(wbSaldo, SALDO_SHEET_NAME, accLen)

    '----- montar dicionário da base conta->email assessor
    stepName = "build_base_dict"
    Set dictBaseEmail = BuildBaseEmailDictionary(loBase, accLen)

    '----- Outlook
    stepName = "outlook_init"
    Set outApp = GetOutlookApp()
    Set outAcct = GetOutlookAccount(outApp, SENDER_SMTP) 'pode retornar Nothing; ainda tentamos SentOnBehalfOfName

    '----- enviar e-mails
    stepName = "loop_send"
    sentCount = 0: negCount = 0: missSaldo = 0: missBase = 0

    For Each k In accountsOper.keys
        acc = CStr(k)

        If Not dictBaseEmail.Exists(acc) Then
            missBase = missBase + 1
            GoTo NextAcc
        End If
        If Not dictSaldo.Exists(acc) Then
            missSaldo = missSaldo + 1
            GoTo NextAcc
        End If

        bal = CDbl(dictSaldo(acc))
        If bal < 0 Then
            negCount = negCount + 1
            toEmail = CStr(dictBaseEmail(acc))

            SendContaNegativaEmail _
                outApp:=outApp, _
                sendAcct:=outAcct, _
                toEmail:=toEmail, _
                ccEmails:=CC_LIST, _
                conta:=acc, _
                saldoNeg:=bal, _
                previewOnly:=previewOnly

            sentCount = sentCount + 1
        End If

NextAcc:
    Next k

    '----- fechar saldo (só fecha se abriu via código; se estava aberto, mantém aberto)
    stepName = "close_saldo"
    'Se quiser fechar sempre, deixe como está.
    'Se não quiser fechar quando já estava aberto, troque por controle via flag.
    SafeCloseWB wbSaldo

SAFE_EXIT:
    stepName = "perf_off"
    With Application
        .Calculation = appCalc
        .AskToUpdateLinks = appATL
        .DisplayAlerts = appDA
        .EnableEvents = appEV
        .ScreenUpdating = appSU
    End With

    MsgBox _
        "Concluído." & vbCrLf & _
        "Dias analisados: " & IIf(prevDateN > 0, Format$(maxDateN, "dd/mm/yyyy") & " e " & Format$(prevDateN, "dd/mm/yyyy"), Format$(maxDateN, "dd/mm/yyyy")) & vbCrLf & _
        "Contas (com operação): " & accountsOper.Count & vbCrLf & _
        "Contas negativas: " & negCount & vbCrLf & _
        "E-mails " & IIf(previewOnly, "abertos (preview)", "enviados") & ": " & sentCount & vbCrLf & _
        "Sem e-mail na base: " & missBase & vbCrLf & _
        "Sem saldo no arquivo: " & missSaldo, _
        vbInformation, "Conta negativa"
    Exit Sub

EH:
    errNum = Err.Number
    errDesc = Err.Description

    On Error Resume Next
    SafeCloseWB wbSaldo
    With Application
        .Calculation = appCalc
        .AskToUpdateLinks = appATL
        .DisplayAlerts = appDA
        .EnableEvents = appEV
        .ScreenUpdating = appSU
    End With

    MsgBox "Erro no alerta de conta negativa:" & vbCrLf & _
           "Etapa: " & stepName & vbCrLf & _
           "Err " & errNum & " - " & IIf(Len(errDesc) = 0, "(sem descrição)", errDesc), _
           vbExclamation, "Conta negativa"
End Sub

'=========================================================
' RESOLVE PASTA (ThisWorkbook.Path vs OneDrive fallback)
'=========================================================
Private Function ResolveWorkingFolder(ByVal wb As Workbook) As String
    Dim p As String
    p = wb.Path

    'Se vier vazio ou URL (SharePoint/OneDrive web), usa fallback fixo
    If Len(p) = 0 Or InStr(1, p, "://", vbTextCompare) > 0 Then
        ResolveWorkingFolder = BASE_FALLBACK_FOLDER
        Exit Function
    End If

    'Se não existir como pasta local, também cai no fallback
    If Not FolderExists(p) Then
        ResolveWorkingFolder = BASE_FALLBACK_FOLDER
        Exit Function
    End If

    ResolveWorkingFolder = p
End Function

Private Function FolderExists(ByVal folderPath As String) As Boolean
    On Error GoTo FAIL
    If Len(folderPath) = 0 Then Exit Function
    If Right$(folderPath, 1) = "\" Then folderPath = Left$(folderPath, Len(folderPath) - 1)
    FolderExists = (Dir$(folderPath, vbDirectory) <> vbNullString)
    Exit Function
FAIL:
    FolderExists = False
End Function

'=========================================================
' CORE: extrai contas que operaram nos 2 dias mais recentes do record
'=========================================================
Private Sub ExtractAccountsLastTwoDates(ByVal loRecord As ListObject, ByVal outAccounts As Object, _
                                       ByRef maxDateN As Long, ByRef prevDateN As Long, ByRef accLen As Long)
    Dim arr As Variant
    Dim cConta As Long, cData As Long
    Dim i As Long
    Dim dN As Long
    Dim rawAcc As String, normAcc As String
    Dim maxLenFound As Long
    Dim tmp As String

    If loRecord.DataBodyRange Is Nothing Then Exit Sub

    cConta = FindListColumnIndex(loRecord, "conta")
    If cConta = 0 Then Err.Raise vbObjectError + 201, , "Coluna de CONTA não encontrada na tabela '" & loRecord.Name & "'."

    cData = FindListColumnIndex(loRecord, "data")
    If cData = 0 Then Err.Raise vbObjectError + 202, , "Coluna de DATA não encontrada na tabela '" & loRecord.Name & "'."

    arr = loRecord.DataBodyRange.Value2

    maxDateN = 0
    prevDateN = 0
    maxLenFound = 0

    '1) descobrir os 2 maiores dias (distinct)
    For i = 1 To UBound(arr, 1)
        dN = ToDateNumber(arr(i, cData))
        If dN > 0 Then
            If dN > maxDateN Then
                prevDateN = maxDateN
                maxDateN = dN
            ElseIf dN <> maxDateN And dN > prevDateN Then
                prevDateN = dN
            End If
        End If

        tmp = DigitsOnly(arr(i, cConta))
        If Len(tmp) > maxLenFound Then maxLenFound = Len(tmp)
    Next i

    If maxDateN = 0 Then Exit Sub

    '2) tamanho de conta (p/ manter zeros)
    If FORCE_ACCOUNT_LEN > 0 Then
        accLen = FORCE_ACCOUNT_LEN
    Else
        accLen = maxLenFound
        If accLen < 6 Then accLen = 6
    End If

    '3) coletar contas dos dois dias
    For i = 1 To UBound(arr, 1)
        dN = ToDateNumber(arr(i, cData))
        If dN = maxDateN Or (prevDateN > 0 And dN = prevDateN) Then
            rawAcc = CStr(arr(i, cConta))
            normAcc = NormalizeAccount(rawAcc, accLen)
            If Len(normAcc) > 0 Then
                If Not outAccounts.Exists(normAcc) Then outAccounts.Add normAcc, True
            End If
        End If
    Next i
End Sub

'=========================================================
' BASE: dicionário conta -> email do assessor
'=========================================================
Private Function BuildBaseEmailDictionary(ByVal loBase As ListObject, ByVal accLen As Long) As Object
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1 'TextCompare

    If loBase.DataBodyRange Is Nothing Then
        Set BuildBaseEmailDictionary = dict
        Exit Function
    End If

    Dim arr As Variant, i As Long
    Dim cConta As Long, cEmail As Long
    Dim acc As String, email As String

    cConta = FindListColumnIndex(loBase, "conta")
    If cConta = 0 Then Err.Raise vbObjectError + 301, , "Coluna 'Conta' não encontrada na tabela '" & loBase.Name & "'."

    'seu cabeçalho específico:
    cEmail = FindListColumnIndex(loBase, "E-mail Assessor")
    If cEmail = 0 Then Err.Raise vbObjectError + 302, , "Coluna 'E-mail Assessor' não encontrada na tabela '" & loBase.Name & "'."

    arr = loBase.DataBodyRange.Value2

    For i = 1 To UBound(arr, 1)
        acc = NormalizeAccount(arr(i, cConta), accLen)
        email = Trim$(CStr(arr(i, cEmail)))

        If Len(acc) > 0 And Len(email) > 0 Then
            If Not dict.Exists(acc) Then dict.Add acc, email
        End If
    Next i

    Set BuildBaseEmailDictionary = dict
End Function

'=========================================================
' SALDO: dicionário conta -> saldo (Double)
'=========================================================
Private Function BuildSaldoDictionary(ByVal wbSaldo As Workbook, ByVal sheetName As String, ByVal accLen As Long) As Object
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1 'TextCompare

    Dim ws As Worksheet
    Set ws = GetSheetByName(wbSaldo, sheetName)
    If ws Is Nothing Then
        Err.Raise vbObjectError + 401, , "Aba '" & sheetName & "' não encontrada no arquivo de saldo: " & wbSaldo.Name
    End If

    Dim lo As ListObject
    Dim headerRng As Range, dataRng As Range
    Dim arr As Variant
    Dim cConta As Long, cSaldo As Long
    Dim i As Long
    Dim acc As String
    Dim saldoVal As Double

    If ws.ListObjects.Count > 0 Then
        Set lo = ws.ListObjects(1)
        If lo.DataBodyRange Is Nothing Then
            Set BuildSaldoDictionary = dict
            Exit Function
        End If
        Set headerRng = lo.HeaderRowRange
        Set dataRng = lo.DataBodyRange
    Else
        If ws.UsedRange.rows.Count < 2 Then
            Set BuildSaldoDictionary = dict
            Exit Function
        End If
        Set headerRng = ws.UsedRange.rows(1)
        Set dataRng = ws.UsedRange.Offset(1, 0).Resize(ws.UsedRange.rows.Count - 1, ws.UsedRange.Columns.Count)
    End If

    cConta = FindHeaderIndex(headerRng, "conta")
    If cConta = 0 Then Err.Raise vbObjectError + 402, , "Coluna 'Conta' não encontrada na aba '" & sheetName & "'."

    cSaldo = FindHeaderIndex(headerRng, "saldo")
    If cSaldo = 0 Then Err.Raise vbObjectError + 403, , "Coluna 'Saldo' não encontrada na aba '" & sheetName & "'."

    arr = dataRng.Value2

    For i = 1 To UBound(arr, 1)
        acc = NormalizeAccount(arr(i, cConta), accLen)
        If Len(acc) > 0 Then
            saldoVal = ParseNumber(arr(i, cSaldo))
            If Not dict.Exists(acc) Then dict.Add acc, saldoVal
        End If
    Next i

    Set BuildSaldoDictionary = dict
End Function

'=========================================================
' OUTLOOK: envia e-mail no modelo
'=========================================================
Private Sub SendContaNegativaEmail(ByVal outApp As Object, ByVal sendAcct As Object, _
                                  ByVal toEmail As String, ByVal ccEmails As String, _
                                  ByVal conta As String, ByVal saldoNeg As Double, _
                                  ByVal previewOnly As Boolean)
    Dim mail As Object
    Set mail = outApp.CreateItem(0) 'olMailItem

    Dim subj As String
    subj = "Conta negativa - " & conta

    Dim bodyHtml As String
    bodyHtml = ""
    bodyHtml = bodyHtml & "<p>Prezado(a), tudo bem?</p>"
    bodyHtml = bodyHtml & "<p>Venho informar que a <b>conta</b> " & conta & " está negativa em <b>" & FormatBRL(saldoNeg) & "</b></p>"
    bodyHtml = bodyHtml & "<p>Sugerimos atuação, para que seu cliente não tenha cobrança de juros e IOF sobre o <b>saldo</b> negativo.</p>"
    bodyHtml = bodyHtml & "<p>Atenciosamente,</p>"

    With mail
        .To = toEmail
        .CC = ccEmails
        .Subject = subj

        'remetente
        If Not sendAcct Is Nothing Then
            On Error Resume Next
            .SendUsingAccount = sendAcct
            On Error GoTo 0
        Else
            On Error Resume Next
            .SentOnBehalfOfName = SENDER_SMTP
            On Error GoTo 0
        End If

        .HTMLBody = bodyHtml

        If previewOnly Then
            .Display
        Else
            .Send
        End If
    End With
End Sub

Private Function GetOutlookApp() As Object
    On Error Resume Next
    Set GetOutlookApp = GetObject(, "Outlook.Application")
    On Error GoTo 0
    If GetOutlookApp Is Nothing Then
        Set GetOutlookApp = CreateObject("Outlook.Application")
    End If
End Function

Private Function GetOutlookAccount(ByVal outApp As Object, ByVal smtp As String) As Object
    Dim ns As Object, accts As Object, a As Object
    On Error Resume Next
    Set ns = outApp.Session
    Set accts = ns.Accounts
    On Error GoTo 0

    If accts Is Nothing Then Exit Function

    For Each a In accts
        On Error Resume Next
        If LCase$(CStr(a.SmtpAddress)) = LCase$(smtp) Then
            Set GetOutlookAccount = a
            Exit Function
        End If
        On Error GoTo 0
    Next a
End Function

'=========================================================
' UTIL: achar tabela por nome
'=========================================================
Private Function GetListObjectByName(ByVal wb As Workbook, ByVal loName As String) As ListObject
    Dim ws As Worksheet, lo As ListObject
    For Each ws In wb.Worksheets
        For Each lo In ws.ListObjects
            If LCase$(lo.Name) = LCase$(loName) Then
                Set GetListObjectByName = lo
                Exit Function
            End If
        Next lo
    Next ws
End Function

Private Function FindListColumnIndex(ByVal lo As ListObject, ParamArray patterns() As Variant) As Long
    Dim i As Long, p As Long
    Dim colName As String

    For i = 1 To lo.ListColumns.Count
        colName = LCase$(CStr(lo.ListColumns(i).Name))
        For p = LBound(patterns) To UBound(patterns)
            If InStr(1, colName, LCase$(CStr(patterns(p))), vbTextCompare) > 0 Then
                FindListColumnIndex = i
                Exit Function
            End If
        Next p
    Next i
End Function

Private Function FindHeaderIndex(ByVal headerRow As Range, ParamArray patterns() As Variant) As Long
    Dim c As Long, p As Long
    Dim v As String

    For c = 1 To headerRow.Columns.Count
        v = LCase$(Trim$(CStr(headerRow.Cells(1, c).Value2)))
        For p = LBound(patterns) To UBound(patterns)
            If InStr(1, v, LCase$(CStr(patterns(p))), vbTextCompare) > 0 Then
                FindHeaderIndex = c
                Exit Function
            End If
        Next p
    Next c
End Function

'=========================================================
' UTIL: arquivo "Saldo em conta" (FSO - mais robusto)
'=========================================================
Private Function FindSaldoWorkbookPath(ByVal folderPath As String) As String
    Dim fso As Object, fld As Object, fil As Object
    Dim low As String

    If Len(folderPath) = 0 Then Exit Function
    If Right$(folderPath, 1) <> "\" Then folderPath = folderPath & "\"

    Set fso = CreateObject("Scripting.FileSystemObject")
    On Error GoTo FAIL
    Set fld = fso.GetFolder(folderPath)

    '1) primeiro tenta "Saldo em conta*.xls*"
    For Each fil In fld.Files
        low = LCase$(fil.Name)
        If InStr(1, low, "saldo em conta", vbTextCompare) > 0 Then
            If Right$(low, 4) = "xlsx" Or Right$(low, 4) = "xlsm" Or Right$(low, 4) = "xlsb" Or Right$(low, 3) = "xls" Then
                FindSaldoWorkbookPath = fil.Path
                Exit Function
            End If
        End If
    Next fil

    '2) senão, procura por hints "saldo" e "conta"
    For Each fil In fld.Files
        low = LCase$(fil.Name)
        If InStr(1, low, LCase$(SALDO_FILE_HINT_1), vbTextCompare) > 0 And InStr(1, low, LCase$(SALDO_FILE_HINT_2), vbTextCompare) > 0 Then
            If Right$(low, 4) = "xlsx" Or Right$(low, 4) = "xlsm" Or Right$(low, 4) = "xlsb" Or Right$(low, 3) = "xls" Then
                FindSaldoWorkbookPath = fil.Path
                Exit Function
            End If
        End If
    Next fil

FAIL:
End Function

Private Function OpenWorkbookReadOnly(ByVal fullPath As String) As Workbook
    Dim wb As Workbook
    Dim wbName As String

    wbName = Mid$(fullPath, InStrRev(fullPath, "\") + 1)

    On Error Resume Next
    Set wb = Workbooks(wbName)
    On Error GoTo 0

    If wb Is Nothing Then
        Set wb = Workbooks.Open(Filename:=fullPath, ReadOnly:=True, UpdateLinks:=0, AddToMru:=False)
    End If

    Set OpenWorkbookReadOnly = wb
End Function

Private Function GetWorkbookIfOpenLike(ByVal nameLike As String) As Workbook
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        If InStr(1, LCase$(wb.Name), LCase$(nameLike), vbTextCompare) > 0 Then
            Set GetWorkbookIfOpenLike = wb
            Exit Function
        End If
    Next wb
End Function

Private Sub SafeCloseWB(ByVal wb As Workbook)
    On Error Resume Next
    If Not wb Is Nothing Then
        wb.Close SaveChanges:=False
    End If
End Sub

Private Function GetSheetByName(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If LCase$(ws.Name) = LCase$(sheetName) Then
            Set GetSheetByName = ws
            Exit Function
        End If
    Next ws
End Function

'=========================================================
' UTIL: normalização de conta (mantém/pad com zeros)
'=========================================================
Private Function NormalizeAccount(ByVal v As Variant, ByVal accLen As Long) As String
    Dim s As String
    s = DigitsOnly(v)

    If Len(s) = 0 Then Exit Function

    If accLen > 0 And Len(s) < accLen Then
        s = String$(accLen - Len(s), "0") & s
    End If

    NormalizeAccount = s
End Function

Private Function DigitsOnly(ByVal v As Variant) As String
    Dim s As String, i As Long, ch As String, out As String

    If IsError(v) Then Exit Function
    s = CStr(v)

    s = Replace(s, ".", "")
    s = Replace(s, ",", "")

    out = ""
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then out = out & ch
    Next i

    DigitsOnly = out
End Function

'=========================================================
' UTIL: datas
'=========================================================
Private Function ToDateNumber(ByVal v As Variant) As Long
    On Error GoTo FIM
    If IsDate(v) Then
        ToDateNumber = CLng(DateValue(CDate(v)))
    ElseIf IsNumeric(v) Then
        ToDateNumber = CLng(DateValue(CDate(v)))
    End If
FIM:
End Function

'=========================================================
' UTIL: números / moeda
'=========================================================
Private Function ParseNumber(ByVal v As Variant) As Double
    Dim s As String, neg As Boolean

    If IsError(v) Then Exit Function
    If IsNumeric(v) Then
        ParseNumber = CDbl(v)
        Exit Function
    End If

    s = Trim$(CStr(v))
    If Len(s) = 0 Then Exit Function

    s = Replace(s, "R$", "", , , vbTextCompare)
    s = Replace(s, ChrW(160), "")
    s = Replace(s, " ", "")

    If Left$(s, 1) = "(" And Right$(s, 1) = ")" Then
        neg = True
        s = Mid$(s, 2, Len(s) - 2)
    End If

    s = Replace(s, ".", "")
    s = Replace(s, ",", ".")

    ParseNumber = Val(IIf(neg, "-" & s, s))
End Function

Private Function FormatBRL(ByVal v As Double) As String
    Dim ts As String, ds As String
    Dim s As String

    ts = Application.International(xlThousandsSeparator)
    ds = Application.International(xlDecimalSeparator)

    s = Format$(Abs(v), "#,##0.00")

    s = Replace(s, ts, "X")
    s = Replace(s, ds, "Y")
    s = Replace(s, "X", ".")
    s = Replace(s, "Y", ",")

    FormatBRL = "R$ " & IIf(v < 0, "-", "") & s
End Function

'=========================================================
' MACROS "VISÍVEIS" NO ALT+F8
'=========================================================
Public Sub RodarContaNegativa_Preview()
    EnviarAlertasContaNegativa True   'abre os e-mails (não envia)
End Sub

Public Sub RodarContaNegativa_Enviar()
    EnviarAlertasContaNegativa False  'envia de fato
End Sub


