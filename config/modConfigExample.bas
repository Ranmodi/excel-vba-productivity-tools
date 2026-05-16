Attribute VB_Name = "modConfigExample"
Option Explicit

' Public-safe configuration template.
' Copy this module to your private workbook and replace placeholders locally.

Public Const OPERATIONS_EMAIL As String = "operations@example.com"
Public Const MANAGER_EMAIL As String = "manager@example.com"
Public Const INVESTMENT_DESK_ROOT_ENV As String = "INVESTMENT_DESK_ROOT"
Public Const PROVIDER_BASE_FILE_HINT As String = "Provider Base"
Public Const OPERATIONS_SUPPORT_FILE_HINT As String = "Operations Support"

Public Function GetConfiguredRootFolder() As String
    Dim p As String
    p = Environ$(INVESTMENT_DESK_ROOT_ENV)
    If Len(Trim$(p)) = 0 Then
        p = ThisWorkbook.Path
    End If
    GetConfiguredRootFolder = p
End Function
