' Public-safe sanitized VBA module. Original business identifiers, e-mails and local paths were replaced with placeholders.
Attribute VB_Name = "DestacarConta"
Option Explicit

' Destaca as células da coluna "Conta" na tabela "registro"
' para a conta informada, apenas nas linhas com Data = hoje.

Public Sub DestacarContaHoje()
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim contaBusca As String
    Dim hoje As Date
    Dim idxConta As Long, idxData As Long
    Dim r As Long
    Dim celConta As Range, celData As Range
    
    On Error GoTo TrataErro
    
    ' Pergunta a conta ao usuário
    contaBusca = InputBox("Informe o número da conta que deseja destacar (apenas registros de hoje):", _
                          "Destacar Conta")
    
    ' Se cancelar ou deixar em branco, sai
    If contaBusca = vbNullString Then Exit Sub
    
    Set ws = ThisWorkbook.Worksheets("Registro")
    Set lo = ws.ListObjects("registro")
    
    ' Índices das colunas dentro da ListObject
    idxConta = lo.ListColumns("Conta").Index
    idxData = lo.ListColumns("Data").Index
    
    hoje = Date
    
    Application.ScreenUpdating = False
    
    ' 1) Limpa destaque anterior na coluna Conta para registros de hoje
    For r = 1 To lo.ListRows.Count
        Set celData = lo.DataBodyRange.Cells(r, idxData)
        Set celConta = lo.DataBodyRange.Cells(r, idxConta)
        
        If Not IsError(celData.Value) Then
            If Int(celData.Value) = hoje Then
                celConta.Interior.ColorIndex = xlNone
            End If
        End If
    Next r
    
    ' 2) Destaca apenas as linhas de hoje para a conta informada
    For r = 1 To lo.ListRows.Count
        Set celData = lo.DataBodyRange.Cells(r, idxData)
        Set celConta = lo.DataBodyRange.Cells(r, idxConta)
        
        If Not IsError(celData.Value) Then
            If Int(celData.Value) = hoje Then
                If CStr(celConta.Value) = contaBusca Then
                    celConta.Interior.Color = vbYellow   ' cor do destaque
                End If
            End If
        End If
    Next r

Saida:
    Application.ScreenUpdating = True
    Exit Sub

TrataErro:
    MsgBox "Erro ao destacar contas na tabela 'registro': " & Err.Description, vbCritical
    Resume Saida
End Sub




