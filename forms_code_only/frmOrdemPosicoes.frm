' Public-safe sanitized VBA module. Original business identifiers, e-mails and local paths were replaced with placeholders.
VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmOrdemPosições 
   Caption         =   "Posições"
   ClientHeight    =   12420
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   9885.001
   ' OleObjectBlob removed in public-safe version; binary .frx layout intentionally excluded.
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmOrdemPosições"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public NumItens As Long
Public Usar() As Boolean
Public CV() As String
Public Preco() As String
Public Confirmado As Boolean

Private Const LINHA_ALTURA As Long = 22

Public Sub Setup(ByVal conta As String, _
                 ByRef arrAtivo() As String, _
                 ByRef arrQtd() As Variant, _
                 ByRef arrRes() As String, _
                 ByVal n As Long)
    
    Dim i As Long
    Dim topPos As Long
    Dim chk As MSForms.CheckBox
    Dim lbl As MSForms.Label
    Dim cbo As MSForms.ComboBox
    Dim txt As MSForms.TextBox
    
    Me.Caption = "Ordem a partir das posições"
    Me.lblTitulo.Caption = "Conta: " & conta & "  |  Selecione as posições e preencha C/V e Preço."
    
    NumItens = n
    ReDim Usar(1 To n)
    ReDim CV(1 To n)
    ReDim Preco(1 To n)
    
    fraLista.Controls.Clear
    topPos = 6
    
    For i = 1 To n
        ' CheckBox
        Set chk = fraLista.Controls.Add("Forms.CheckBox.1", "chk_" & i, True)
        chk.Caption = ""
        chk.Left = 6
        chk.Top = topPos + 3
        chk.Width = 12
        
        ' Label com info da posição
        Set lbl = fraLista.Controls.Add("Forms.Label.1", "lbl_" & i, True)
        lbl.Left = 24
        lbl.Top = topPos + 3
        lbl.Width = 260
        lbl.Caption = Format(i, "00") & " - " & arrAtivo(i) & _
                      " | Qtd " & arrQtd(i) & _
                      IIf(arrRes(i) <> "", " | Res " & arrRes(i), "")
        
        ' ComboBox C/V
        Set cbo = fraLista.Controls.Add("Forms.ComboBox.1", "cboCV_" & i, True)
        cbo.Left = 300
        cbo.Top = topPos
        cbo.Width = 40
        cbo.AddItem "C"
        cbo.AddItem "V"
        
        ' TextBox Preço
        Set txt = fraLista.Controls.Add("Forms.TextBox.1", "txtPreco_" & i, True)
        txt.Left = 350
        txt.Top = topPos
        txt.Width = 80
        txt.text = "MERCADO"
        
        topPos = topPos + LINHA_ALTURA
    Next i
    
    fraLista.ScrollHeight = topPos + 4
End Sub

Private Sub cmdOK_Click()
    Dim i As Long
    On Error GoTo FIM
    
    If NumItens = 0 Then GoTo FIM
    
    For i = 1 To NumItens
        Usar(i) = fraLista.Controls("chk_" & i).Value
        CV(i) = UCase(Trim(fraLista.Controls("cboCV_" & i).text))
        Preco(i) = Trim(fraLista.Controls("txtPreco_" & i).text)
    Next i
    
    Confirmado = True
    Me.Hide
    Exit Sub
    
FIM:
    Confirmado = False
    Me.Hide
End Sub

Private Sub cmdCancelar_Click()
    Confirmado = False
    Me.Hide
End Sub


