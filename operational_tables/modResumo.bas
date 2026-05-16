' Public-safe sanitized VBA module. Original business identifiers, e-mails and local paths were replaced with placeholders.
Attribute VB_Name = "modResumo1"

Option Explicit

Sub AtualizarResumoOverview()

    Dim wsO As Worksheet, wsR As Worksheet
    Dim tbl As ListObject
    Dim iData As Long, iFee As Long, iFin As Long, iConta As Long
    Dim rw As Range
    Dim vData, vFee, vFin, vConta
    
    Dim dtDia As Date, dtHoje As Date
    Dim dtSemIni As Date, dtSemFim As Date
    Dim dtMesIni As Date, dtMesFim As Date
    
    Dim recDia As Double, recSem As Double, recMes As Double
    Dim finDia As Double, finSem As Double, finMes As Double
    
    Dim dictDia As Object, dictSem As Object, dictMes As Object
    
    On Error GoTo TrataErro
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    '--- folhas
    Set wsO = ThisWorkbook.Worksheets("Overview")
    Set wsR = ThisWorkbook.Worksheets("Record")
    Set tbl = wsR.ListObjects("record")
    
    '--- índices das colunas na tabela "record"
    '   AJUSTE os nomes caso sejam diferentes aí
    iData = tbl.ListColumns("Data").Index
    iFee = tbl.ListColumns("Fee $").Index
    iFin = tbl.ListColumns("Financeiro").Index
    iConta = tbl.ListColumns("Conta").Index
    
    '--- datas de referência
    dtHoje = Date
    
    If IsDate(wsO.Range("C2").Value) Then
        dtDia = wsO.Range("C2").Value
    Else
        dtDia = dtHoje
        wsO.Range("C2").Value = dtDia
    End If
    
    'semana vigente (segunda a sexta **do hoje**)
    dtSemIni = dtHoje - Weekday(dtHoje, vbMonday) + 1   'segunda
    dtSemFim = dtSemIni + 4                             'sexta
    
    'mês vigente (do hoje)
    dtMesIni = DateSerial(Year(dtHoje), Month(dtHoje), 1)
    dtMesFim = DateSerial(Year(dtHoje), Month(dtHoje) + 1, 0)
    
    'dicionários para CPFs distintos
    Set dictDia = CreateObject("Scripting.Dictionary")
    Set dictSem = CreateObject("Scripting.Dictionary")
    Set dictMes = CreateObject("Scripting.Dictionary")
    
    '--- percorre a tabela "record" uma única vez
    For Each rw In tbl.DataBodyRange.rows
        
        vData = rw.Columns(iData).Value
        If IsDate(vData) Then
            
            vFee = rw.Columns(iFee).Value
            If Not IsNumeric(vFee) Then vFee = 0
            
            vFin = rw.Columns(iFin).Value
            If Not IsNumeric(vFin) Then vFin = 0
            
            vConta = rw.Columns(iConta).Value
            
            'DIA (C2)
            If vData = dtDia Then
                recDia = recDia + vFee
                finDia = finDia + vFin
                If vConta <> "" Then
                    If Not dictDia.Exists(CStr(vConta)) Then _
                        dictDia.Add CStr(vConta), True
                End If
            End If
            
            'SEMANA vigente (segsex do hoje)
            If vData >= dtSemIni And vData <= dtSemFim Then
                recSem = recSem + vFee
                finSem = finSem + vFin
                If vConta <> "" Then
                    If Not dictSem.Exists(CStr(vConta)) Then _
                        dictSem.Add CStr(vConta), True
                End If
            End If
            
            'MÊS vigente (mes do hoje)
            If vData >= dtMesIni And vData <= dtMesFim Then
                recMes = recMes + vFee
                finMes = finMes + vFin
                If vConta <> "" Then
                    If Not dictMes.Exists(CStr(vConta)) Then _
                        dictMes.Add CStr(vConta), True
                End If
            End If
        
        End If
    Next rw
    
    '--- escreve resultados na caixinha nova
    
    'Receita
    wsO.Range("C4").Value = recDia   'dia
    wsO.Range("D4").Value = recSem   'semana vigente
    wsO.Range("E4").Value = recMes   'mês vigente
    
    'Financeiro
    wsO.Range("C5").Value = finDia
    wsO.Range("D5").Value = finSem
    wsO.Range("E5").Value = finMes
    
    'CPF's operados
    wsO.Range("C6").Value = dictDia.Count
    wsO.Range("D6").Value = dictSem.Count
    wsO.Range("E6").Value = dictMes.Count
    
    'formatos básicos (opcional, pode tirar se já estiver formatado)
    wsO.Range("C4:E5").NumberFormat = """R$"" #,##0.00"
    wsO.Range("C6:E6").NumberFormat = "0"
    
SaidaLimpa:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Exit Sub
    
TrataErro:
    MsgBox "Erro ao atualizar resumo: " & Err.Description, vbExclamation
    Resume SaidaLimpa

End Sub



