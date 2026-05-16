' Public-safe sanitized VBA module. Original business identifiers, e-mails and local paths were replaced with placeholders.
Attribute VB_Name = "EmailRespaldo"
Option Explicit

' ===========================
'  MACROS PÚBLICAS
' ===========================

Sub EnviarRespaldo_Ordem()
    Call EnviarRespaldo("ordem", False)
End Sub

Sub EnviarRespaldo_Stop()
    Call EnviarRespaldo("stop", True)
End Sub

' ===========================
'  CORE GENÉRICO
' ===========================

Private Sub EnviarRespaldo(ByVal nomeTabela As String, ByVal isStop As Boolean)
    Dim wsPush As Worksheet
    Dim lo As ListObject
    Dim conta As Variant
    Dim emailDestino As String
    Dim assessorconta As String
    Dim corpoHTML As String

    Dim incluirStops As Boolean
    Dim pctGain As Double, pctLoss As Double

    Dim olApp As Object
    Dim olMail As Object

    On Error GoTo TrataErro

    Set wsPush = ThisWorkbook.Worksheets("Push")
    Set lo = wsPush.ListObjects(nomeTabela)

    ' --- Validação básica da tabela ---
    If lo.DataBodyRange Is Nothing Then
        MsgBox "A tabela '" & nomeTabela & "' não possui linhas preenchidas.", vbExclamation
        Exit Sub
    End If

    ' Conta usada para buscar o e-mail (pegando da 1ª linha de dados)
    conta = lo.ListColumns("Conta").DataBodyRange.Cells(1, 1).Value

    emailDestino = GetEmailClientePorConta(conta)
    If emailDestino = "" Then
        MsgBox "Não foi encontrado e-mail na tabela 'base' para a conta: " & conta, vbExclamation
        Exit Sub
    End If

    assessorconta = GetEmailAssessorPorConta(conta)
    If assessorconta = "" Then
        MsgBox "Não foi encontrado e-mail do assessor na tabela 'base' para a conta: " & conta, vbExclamation
        Exit Sub
    End If

    ' --- Montar corpo HTML ---
    If isStop Then
        corpoHTML = MontarCorpoStopHTML(lo)
    Else
        incluirStops = PerguntarStops(pctGain, pctLoss)
        corpoHTML = MontarCorpoOrdemHTML_ComStops(lo, incluirStops, pctGain, pctLoss)
    End If

    ' --- Criar e-mail no Outlook ---
    On Error Resume Next
    Set olApp = GetObject(, "Outlook.Application")
    On Error GoTo TrataErro

    If olApp Is Nothing Then
        Set olApp = CreateObject("Outlook.Application")
    End If

    If olApp Is Nothing Then
        MsgBox "Não foi possível abrir o Outlook.", vbCritical
        Exit Sub
    End If

    Set olMail = olApp.CreateItem(0) 'olMailItem

    With olMail
        .To = emailDestino
        .Subject = "Respaldo de Ordem" & " - " & conta
        .CC = assessorconta & " ; " & "placeholder@example.com" & " ; " & "placeholder@example.com"

        ' >>> FORÇA REMETENTE <<<
        ForcarRemetente olApp, olMail, "placeholder@example.com"

        .HTMLBody = corpoHTML
        .Display ' troque para .Send quando quiser enviar direto
    End With

    ' Inserir assinatura (imagem "lucas" na aba Push)
    InserirAssinaturaManager olMail

    ' Registro dos envios (mantive igual seu fluxo)
    If isStop Then
        RegistrarEnvioStop lo      ' tabela stop  -> registrostop
    Else
        RegistrarEnvioOrdem lo     ' tabela ordem -> registro
    End If

    Exit Sub

TrataErro:
    MsgBox "Erro ao enviar o e-mail de respaldo (" & nomeTabela & "): " & Err.Description, vbCritical
End Sub


' ===========================
'  BUSCA DE E-MAIL NA TABELA CLIENTESMESA
' ===========================

Private Function GetEmailClientePorConta(ByVal conta As Variant) As String
    Dim wsCli As Worksheet
    Dim loCli As ListObject
    Dim rngConta As Range
    Dim cel As Range
    Dim idx As Long
    
    On Error GoTo FIM
    
    Set wsCli = ThisWorkbook.Worksheets("Base")
    Set loCli = wsCli.ListObjects("base")
    Set rngConta = loCli.ListColumns("Conta").DataBodyRange
    
    Set cel = rngConta.Find(What:=conta, LookIn:=xlValues, LookAt:=xlWhole)
    
    If Not cel Is Nothing Then
        idx = cel.Row - rngConta.Row + 1
        GetEmailClientePorConta = loCli.ListColumns("E-Mail Comunicação").DataBodyRange.Cells(idx, 1).Value
    Else
        GetEmailClientePorConta = ""
    End If
    
    Exit Function
FIM:
    GetEmailClientePorConta = ""
End Function

' ===========================
'  BUSCA DE E-MAIL ASSESSOR NA TABELA CLIENTESMESA
' ===========================

Private Function GetEmailAssessorPorConta(ByVal conta As Variant) As String
    Dim wsCli As Worksheet
    Dim loCli As ListObject
    Dim rngConta As Range
    Dim cel As Range
    Dim idx As Long
    
    On Error GoTo FIM
    
    Set wsCli = ThisWorkbook.Worksheets("Base")
    Set loCli = wsCli.ListObjects("base")
    Set rngConta = loCli.ListColumns("Conta").DataBodyRange
    
    Set cel = rngConta.Find(What:=conta, LookIn:=xlValues, LookAt:=xlWhole)
    
    If Not cel Is Nothing Then
        idx = cel.Row - rngConta.Row + 1
        GetEmailAssessorPorConta = loCli.ListColumns("E-mail Assessor").DataBodyRange.Cells(idx, 1).Value
    Else
        GetEmailAssessorPorConta = ""
    End If
    
    Exit Function
FIM:
    GetEmailAssessorPorConta = ""
End Function

' ===========================
'  MONTAGEM DO CORPO HTML - ORDEM
' ===========================

Private Function MontarCorpoOrdemHTML(ByVal lo As ListObject) As String
    Dim rngAtivo As Range
    Dim lastIdx As Long
    Dim colIni As Long, colFim As Long
    Dim htmlTabela As String
    Dim corpo As String
    
    Set rngAtivo = lo.ListColumns("Ativo").DataBodyRange
    
    ' Última linha preenchida em "Ativo"
    lastIdx = rngAtivo.Cells(rngAtivo.rows.Count).End(xlUp).Row - rngAtivo.Row + 1
    
    ' Colunas de Ativo até Validade dentro da ListObject
    colIni = lo.ListColumns("Ativo").Index
    colFim = lo.ListColumns("Validade").Index
    
    htmlTabela = BuildHTMLTableFromListObject(lo, colIni, colFim, lastIdx)
    
    corpo = "<html><body>" & _
            "<p>Boa tarde! Espero que esteja bem.</p>" & _
            "<p>Conforme alinhado, solicitamos seu de acordo para darmos prosseguimento à execução da operação descrita abaixo.</p>" & _
            "<br>" & _
            htmlTabela & _
            "</body></html>"
    
    MontarCorpoOrdemHTML = corpo
End Function

' ===========================
'  MONTAGEM DO CORPO HTML - STOP
' ===========================

Private Function MontarCorpoStopHTML(ByVal lo As ListObject) As String
    Dim rngAtivo As Range
    Dim lastIdx As Long
    Dim headers As Variant
    Dim htmlTabela As String
    Dim corpo As String
    
    Set rngAtivo = lo.ListColumns("Ativo").DataBodyRange
    
    ' Última linha preenchida em "Ativo"
    lastIdx = rngAtivo.Cells(rngAtivo.rows.Count).End(xlUp).Row - rngAtivo.Row + 1
    
    ' Ordem e nomes das colunas desejadas
    headers = Array("Ativo", "C/V", "Limite Cima", "Disparo Cima", _
                    "Limite Baixo", "Disparo Baixo", "Conta", _
                    "Quantidade", "Validade")
    
    htmlTabela = BuildHTMLTableFromColumns(lo, headers, lastIdx)
    
    corpo = "<html><body>" & _
            "<p>Boa tarde! Espero que esteja bem.</p>" & _
            "<p>Conforme alinhado, solicitamos seu de acordo para darmos prosseguimento à execução da operação descrita abaixo.</p>" & _
            "<br>" & _
            htmlTabela & _
            "</body></html>"
    
    MontarCorpoStopHTML = corpo
End Function

' ===========================
'  HELPERS PARA TABELAS HTML
' ===========================

Private Function BuildHTMLTableFromListObject(ByVal lo As ListObject, _
                                              ByVal startColIndex As Long, _
                                              ByVal endColIndex As Long, _
                                              ByVal rowCount As Long) As String
    Dim html As String
    Dim i As Long, r As Long
    Dim txt As String
    
    html = "<table border='1' cellpadding='4' cellspacing='0' " & _
           "style='border-collapse:collapse;font-family:Calibri;font-size:11pt;'>"
    
    ' Cabeçalho
    html = html & "<tr>"
    For i = startColIndex To endColIndex
        html = html & "<th style='background-color:#1f4e79;color:#ffffff;'>" & _
                      EncodeHTML(lo.ListColumns(i).Name) & "</th>"
    Next i
    html = html & "</tr>"
    
    ' Linhas de dados
    For r = 1 To rowCount
        html = html & "<tr>"
        For i = startColIndex To endColIndex
            txt = lo.ListColumns(i).DataBodyRange.Cells(r, 1).text  ' valor formatado
            If Len(txt) = 0 Then
                html = html & "<td>&nbsp;</td>"
            Else
                html = html & "<td>" & EncodeHTML(txt) & "</td>"
            End If
        Next i
        html = html & "</tr>"
    Next r
    
    html = html & "</table>"
    
    BuildHTMLTableFromListObject = html
End Function

Private Function BuildHTMLTableFromColumns(ByVal lo As ListObject, _
                                           ByVal headers As Variant, _
                                           ByVal rowCount As Long) As String
    Dim html As String
    Dim i As Long, r As Long
    Dim txt As String
    Dim col As ListColumn
    
    html = "<table border='1' cellpadding='4' cellspacing='0' " & _
           "style='border-collapse:collapse;font-family:Calibri;font-size:11pt;'>"
    
    ' Cabeçalho
    html = html & "<tr>"
    For i = LBound(headers) To UBound(headers)
        html = html & "<th style='background-color:#1f4e79;color:#ffffff;'>" & _
                      EncodeHTML(CStr(headers(i))) & "</th>"
    Next i
    html = html & "</tr>"
    
    ' Linhas de dados
    For r = 1 To rowCount
        html = html & "<tr>"
        For i = LBound(headers) To UBound(headers)
            Set col = lo.ListColumns(CStr(headers(i)))
            txt = col.DataBodyRange.Cells(r, 1).text   ' valor formatado
            If Len(txt) = 0 Then
                html = html & "<td>&nbsp;</td>"
            Else
                html = html & "<td>" & EncodeHTML(txt) & "</td>"
            End If
        Next i
        html = html & "</tr>"
    Next r
    
    html = html & "</table>"
    
    BuildHTMLTableFromColumns = html
End Function

Private Function EncodeHTML(ByVal text As String) As String
    Dim s As String
    s = text
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    s = Replace(s, """", "&quot;")
    EncodeHTML = s
End Function

' ===========================
'  INSERIR ASSINATURA (IMAGEM "otavio")
' ===========================

Private Sub InserirAssinaturaManager(ByVal olMail As Object)
    On Error GoTo FIM
    
    Dim ws As Worksheet
    Dim shp As Shape
    Dim wdDoc As Object
    Dim wdSel As Object
    
    ' Ajuste a aba abaixo se a imagem "otavio" estiver em outra planilha
    Set ws = ThisWorkbook.Worksheets("Push")
    Set shp = ws.Shapes("lucas")
    
    shp.Copy
    
    Set wdDoc = olMail.GetInspector.WordEditor
    Set wdSel = wdDoc.Application.Selection
    
    ' 6 = wdStory (final do documento)
    wdSel.EndKey 6
    wdSel.TypeParagraph
    wdSel.Paste
    
FIM:
End Sub

Private Function PerguntarStops(ByRef pctGain As Double, ByRef pctLoss As Double) As Boolean
    Dim resp As VbMsgBoxResult
    Dim ok As Boolean

    pctGain = 0
    pctLoss = 0

    resp = MsgBox("Já quer inserir os STOPS agora?" & vbCrLf & _
                  "Se SIM, vou pedir %Gain e %Loss.", _
                  vbYesNo + vbQuestion, "Stops")

    If resp <> vbYes Then
        PerguntarStops = False
        Exit Function
    End If

    ok = InputPercent("Informe o % de GAIN (ex: 4 ou 4%):", pctGain)
    If Not ok Then
        PerguntarStops = False
        Exit Function
    End If

    ok = InputPercent("Informe o % de LOSS (ex: 5 ou 5%):", pctLoss)
    If Not ok Then
        PerguntarStops = False
        Exit Function
    End If

    PerguntarStops = True
End Function


Private Function InputPercent(ByVal prompt As String, ByRef pct As Double) As Boolean
    Dim s As String, decSep As String
    Dim v As Double

    s = InputBox(prompt, "Stops")
    If Len(s) = 0 Then
        InputPercent = False 'cancel / vazio
        Exit Function
    End If

    s = Trim$(s)
    s = Replace(s, "%", "")
    s = Replace(s, " ", "")

    decSep = Application.International(xlDecimalSeparator)
    If decSep = "," Then
        s = Replace(s, ".", ",")
    Else
        s = Replace(s, ",", ".")
    End If

    On Error GoTo Falhou
    v = CDbl(s)
    On Error GoTo 0

    If v < 0 Then GoTo Falhou

    ' se o cara digitar 4, vira 4% => 0,04
    If v > 1 Then v = v / 100#

    pct = v
    InputPercent = True
    Exit Function

Falhou:
    InputPercent = False
End Function

Private Function MontarCorpoOrdemHTML_ComStops(ByVal lo As ListObject, _
                                               ByVal incluirStops As Boolean, _
                                               ByVal pctGain As Double, _
                                               ByVal pctLoss As Double) As String
    Dim rngAtivo As Range
    Dim lastIdx As Long
    Dim colIni As Long, colFim As Long
    Dim htmlOrdem As String, htmlStops As String
    Dim corpo As String

    Set rngAtivo = lo.ListColumns("Ativo").DataBodyRange
    lastIdx = rngAtivo.Cells(rngAtivo.rows.Count).End(xlUp).Row - rngAtivo.Row + 1

    colIni = lo.ListColumns("Ativo").Index
    colFim = lo.ListColumns("Validade").Index

    htmlOrdem = BuildHTMLTableFromListObject(lo, colIni, colFim, lastIdx)

    corpo = "<html><body>" & _
            "<p>Boa tarde! Espero que esteja bem.</p>" & _
            "<p>Conforme alinhado, solicitamos seu de acordo para darmos prosseguimento à execução da operação descrita abaixo.</p>" & _
            "<br>" & _
            htmlOrdem

    If incluirStops Then
        htmlStops = BuildHTMLStopTableFromOrdem(lo, lastIdx, pctGain, pctLoss)
        corpo = corpo & _
                "<br><br>" & _
                "<p>Após ordem executada, iremos inserir os stops conforme abaixo:</p>" & _
                "<br>" & _
                htmlStops
    End If

    corpo = corpo & "</body></html>"

    MontarCorpoOrdemHTML_ComStops = corpo
End Function

Private Function BuildHTMLStopTableFromOrdem(ByVal loOrdem As ListObject, _
                                             ByVal rowCount As Long, _
                                             ByVal pctGain As Double, _
                                             ByVal pctLoss As Double) As String
    Dim html As String
    Dim r As Long

    Dim ativo As String, entrada As String, cvOrdem As String, cvStop As String
    Dim conta As String, qtd As String, validade As String
    Dim limCima As Double, limBaixo As Double
    Dim limCimaTxt As String, limBaixoTxt As String
    Dim gainTxt As String, lossTxt As String

    html = "<table border='1' cellpadding='4' cellspacing='0' " & _
           "style='border-collapse:collapse;font-family:Calibri;font-size:11pt;'>"

    ' Cabeçalho
    html = html & "<tr>"
    html = html & "<th style='background-color:#1f4e79;color:#ffffff;'>Ativo</th>"
    html = html & "<th style='background-color:#1f4e79;color:#ffffff;'>Entrada</th>"
    html = html & "<th style='background-color:#1f4e79;color:#ffffff;'>% Gain</th>"
    html = html & "<th style='background-color:#1f4e79;color:#ffffff;'>% Loss</th>"
    html = html & "<th style='background-color:#1f4e79;color:#ffffff;'>C/V</th>"
    html = html & "<th style='background-color:#1f4e79;color:#ffffff;'>Limite Cima</th>"
    html = html & "<th style='background-color:#1f4e79;color:#ffffff;'>Disparo Cima</th>"
    html = html & "<th style='background-color:#1f4e79;color:#ffffff;'>Limite Baixo</th>"
    html = html & "<th style='background-color:#1f4e79;color:#ffffff;'>Disparo Baixo</th>"
    html = html & "<th style='background-color:#1f4e79;color:#ffffff;'>Conta</th>"
    html = html & "<th style='background-color:#1f4e79;color:#ffffff;'>Quantidade</th>"
    html = html & "<th style='background-color:#1f4e79;color:#ffffff;'>Validade</th>"
    html = html & "</tr>"

    gainTxt = Format$(pctGain, "0%")
    lossTxt = Format$(pctLoss, "0%")
    validade = "VAC"

    For r = 1 To rowCount
        ativo = loOrdem.ListColumns("Ativo").DataBodyRange.Cells(r, 1).text
        entrada = loOrdem.ListColumns("Preço").DataBodyRange.Cells(r, 1).text
        If Len(Trim$(entrada)) = 0 Then entrada = "M"

        cvOrdem = UCase$(Trim$(loOrdem.ListColumns("C/V").DataBodyRange.Cells(r, 1).text))
        If cvOrdem = "C" Then
            cvStop = "V"
            limCima = 1# + pctGain
            limBaixo = 1# - pctLoss
        ElseIf cvOrdem = "V" Then
            cvStop = "C"
            limCima = 1# + pctLoss
            limBaixo = 1# - pctGain
        Else
            cvStop = cvOrdem
            limCima = 1# + pctGain
            limBaixo = 1# - pctLoss
        End If

        limCimaTxt = Format$(limCima, "0%")
        limBaixoTxt = Format$(limBaixo, "0%")

        conta = loOrdem.ListColumns("Conta").DataBodyRange.Cells(r, 1).text
        qtd = loOrdem.ListColumns("Quantidade").DataBodyRange.Cells(r, 1).text

        html = html & "<tr style='background-color:#ffffff;'>"
        html = html & "<td>" & EncodeHTML(ativo) & "</td>"
        html = html & "<td>" & EncodeHTML(entrada) & "</td>"
        html = html & "<td>" & EncodeHTML(gainTxt) & "</td>"
        html = html & "<td>" & EncodeHTML(lossTxt) & "</td>"
        html = html & "<td>" & EncodeHTML(cvStop) & "</td>"
        html = html & "<td>" & EncodeHTML(limCimaTxt) & "</td>"
        html = html & "<td>" & EncodeHTML(limCimaTxt) & "</td>"
        html = html & "<td>" & EncodeHTML(limBaixoTxt) & "</td>"
        html = html & "<td>" & EncodeHTML(limBaixoTxt) & "</td>"
        html = html & "<td>" & EncodeHTML(conta) & "</td>"
        html = html & "<td>" & EncodeHTML(qtd) & "</td>"
        html = html & "<td>" & EncodeHTML(validade) & "</td>"
        html = html & "</tr>"
    Next r

    html = html & "</table>"

    BuildHTMLStopTableFromOrdem = html
End Function
Private Sub ForcarRemetente(ByVal olApp As Object, ByVal olMail As Object, ByVal senderSmtp As String)
    On Error Resume Next

    Dim acc As Object
    Dim Target As String
    Target = LCase$(Trim$(senderSmtp))

    ' Tenta SendUsingAccount (melhor)
    For Each acc In olApp.Session.Accounts
        If LCase$(Trim$(acc.SmtpAddress)) = Target Then
            Set olMail.SendUsingAccount = acc
            Exit Sub
        End If
    Next acc

    ' Fallback: "Em nome de" (depende de permissão)
    olMail.SentOnBehalfOfName = senderSmtp
End Sub



