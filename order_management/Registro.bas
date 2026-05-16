' Public-safe sanitized VBA module. Original business identifiers, e-mails and local paths were replaced with placeholders.
Attribute VB_Name = "Registro1"
Option Explicit

' Registra cada linha enviada da tabela "ordem"
' na aba Registro, tabela "registro",
' copiando as colunas por NOME e preenchendo "Data" com Now.

Public Sub RegistrarEnvioOrdem(ByVal loOrdem As ListObject)
    Dim wsReg As Worksheet
    Dim loReg As ListObject
    Dim rngAtivo As Range
    Dim lastIdx As Long
    Dim r As Long
    Dim newRow As ListRow
    Dim srcCol As ListColumn
    Dim destCol As ListColumn
    Dim colName As String
    
    On Error GoTo TrataErro
    
    ' Aba e tabela de registro
    Set wsReg = ThisWorkbook.Worksheets("Registro")
    Set loReg = wsReg.ListObjects("registro")
    
    ' Coluna Ativo define até onde foi enviado
    Set rngAtivo = loOrdem.ListColumns("Ativo").DataBodyRange
    lastIdx = rngAtivo.Cells(rngAtivo.rows.Count).End(xlUp).Row - rngAtivo.Row + 1
    
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    
    ' Para cada linha enviada
    For r = 1 To lastIdx
        Set newRow = loReg.ListRows.Add
        
        ' Preenche a coluna Data com data/hora do registro
        On Error Resume Next
        newRow.Range.Columns(loReg.ListColumns("Data").Index).Value = Now
        On Error GoTo TrataErro
        
        ' Copia as colunas da tabela ordem para registro, por nome
        For Each srcCol In loOrdem.ListColumns
            colName = srcCol.Name
            
            ' Não sobrescrever a coluna Data do registro
            If StrComp(colName, "Data", vbTextCompare) <> 0 Then
                On Error Resume Next
                Set destCol = loReg.ListColumns(colName)
                On Error GoTo TrataErro
                
                If Not destCol Is Nothing Then
                    newRow.Range.Columns(destCol.Index).Value = _
                        srcCol.DataBodyRange.Cells(r, 1).Value  ' só valor
                End If
            End If
            
            Set destCol = Nothing
        Next srcCol
    Next r

Saida:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

TrataErro:
    MsgBox "Erro ao registrar envio na aba Registro: " & Err.Description, vbCritical
    Resume Saida
End Sub


Public Sub RegistrarEnvioStop(ByVal loStop As ListObject)
    Dim wsReg As Worksheet
    Dim loReg As ListObject
    Dim rngAtivo As Range
    Dim lastIdx As Long
    Dim r As Long
    Dim newRow As ListRow
    Dim srcCol As ListColumn
    Dim destCol As ListColumn
    Dim colName As String
    
    On Error GoTo TrataErro
    
    ' Aba e tabela de registro dos STOPs
    Set wsReg = ThisWorkbook.Worksheets("Registro")
    Set loReg = wsReg.ListObjects("registrostop")
    
    ' Usa a coluna Ativo da tabela stop para saber até onde registrar
    Set rngAtivo = loStop.ListColumns("Ativo").DataBodyRange
    lastIdx = rngAtivo.Cells(rngAtivo.rows.Count).End(xlUp).Row - rngAtivo.Row + 1
    
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    
    ' Para cada linha enviada no e-mail de STOP
    For r = 1 To lastIdx
        Set newRow = loReg.ListRows.Add
        
        ' Data/hora do registro
        On Error Resume Next
        newRow.Range.Columns(loReg.ListColumns("Data").Index).Value = Now
        On Error GoTo TrataErro
        
        ' Copia colunas por NOME: só copia se existir em registrostop
        For Each srcCol In loStop.ListColumns
            colName = srcCol.Name
            
            ' Não sobrescrever a coluna Data
            If StrComp(colName, "Data", vbTextCompare) <> 0 Then
                On Error Resume Next
                Set destCol = loReg.ListColumns(colName)
                On Error GoTo TrataErro
                
                If Not destCol Is Nothing Then
                    newRow.Range.Columns(destCol.Index).Value = _
                        srcCol.DataBodyRange.Cells(r, 1).Value   ' só valor
                End If
            End If
            
            Set destCol = Nothing
        Next srcCol
    Next r

Saida:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

TrataErro:
    MsgBox "Erro ao registrar envio de STOP na aba Registro: " & Err.Description, vbCritical
    Resume Saida
End Sub


