' Public-safe sanitized VBA module. Original business identifiers, e-mails and local paths were replaced with placeholders.
VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmPrecosStop 
   Caption         =   "Stop's"
   ClientHeight    =   11295
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6960
   ' OleObjectBlob removed in public-safe version; binary .frx layout intentionally excluded.
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmPrecosStop"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' ==== campos internos (privados) ====
Private mOrdemDescricoes() As String
Private mAtivos() As String
Private mPrecos() As Double
Private mNumLinhas As Long
Private mCancelado As Boolean

' ==== propriedades públicas para o módulo chamar ====
Public Property Get Cancelado() As Boolean
    Cancelado = mCancelado
End Property

Public Property Get Precos() As Variant
    ' devolve o array de preços como Variant
    Precos = mPrecos
End Property

Public Property Get NumLinhas() As Long
    NumLinhas = mNumLinhas
End Property

Private Sub UserForm_Initialize()
    mCancelado = True
End Sub

Public Sub Setup(ByVal conta As String, ByVal nomeCliente As String, _
                 ByVal dataRef As Date, _
                 ByRef descricoes() As String, _
                 ByRef ativosArray() As String)

    Dim i As Long, topPos As Single
    Dim lbl As MSForms.Label
    Dim txt As MSForms.TextBox
    
    mOrdemDescricoes = descricoes
    mAtivos = ativosArray
    mNumLinhas = UBound(descricoes)
    ReDim mPrecos(1 To mNumLinhas)
    
    Me.lblTitulo.Caption = "Conta: " & conta & _
        IIf(nomeCliente <> "", " - Cliente: " & nomeCliente, "") & _
        "  |  Data: " & Format(dataRef, "dd/mm/yyyy")
    
    fraLista.ScrollTop = 0
    fraLista.ScrollHeight = mNumLinhas * 22 + 10
    
    topPos = 5
    For i = 1 To mNumLinhas
        ' Label da ordem
        Set lbl = fraLista.Controls.Add("Forms.Label.1", "lbl" & i)
        lbl.Caption = Format(i, "00") & " - " & descricoes(i)
        lbl.Left = 5
        lbl.Top = topPos
        lbl.Width = fraLista.Width - 80
        lbl.Height = 18
        
        ' TextBox para preço executado
        Set txt = fraLista.Controls.Add("Forms.TextBox.1", "txt" & i)
        txt.Left = fraLista.Width - 70
        txt.Top = topPos - 2
        txt.Width = 60
        txt.Height = 18
        txt.TextAlign = fmTextAlignRight
        txt.text = ""   ' garante que começa em branco
        
        topPos = topPos + 22
    Next i
End Sub

Private Sub cmdOK_Click()
    Dim i As Long, v As Double, txt As MSForms.TextBox
    
    For i = 1 To mNumLinhas
        Set txt = fraLista.Controls("txt" & i)
        
        If Trim(txt.text) = "" Then
            If MsgBox("Preço executado não informado para a linha " & i & "." & vbCrLf & _
                      "Deseja voltar e completar?", vbYesNo + vbQuestion) = vbYes Then
                txt.SetFocus
                Exit Sub
            Else
                mPrecos(i) = 0
            End If
        Else
            On Error Resume Next
            v = CDbl(txt.text)
            On Error GoTo 0
            If v <= 0 Then
                MsgBox "Preço inválido na linha " & i & ".", vbExclamation
                txt.SetFocus
                Exit Sub
            End If
            mPrecos(i) = v
        End If
    Next i
    
    mCancelado = False
    Me.Hide
End Sub

Private Sub cmdCancelar_Click()
    mCancelado = True
    Me.Hide
End Sub


