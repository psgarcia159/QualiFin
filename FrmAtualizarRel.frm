VERSION 5.00
Begin VB.Form FrmAtualizarRel 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Atualizar Relatórios"
   ClientHeight    =   3870
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5895
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmAtualizarRel.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3870
   ScaleWidth      =   5895
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Fechar"
      Height          =   375
      Left            =   4560
      TabIndex        =   8
      Top             =   3420
      Width           =   1215
   End
   Begin VB.CommandButton cmdAtualizar 
      Caption         =   "ATUALIZAR AGORA"
      Height          =   375
      Left            =   2640
      TabIndex        =   6
      Top             =   2340
      Width           =   3135
   End
   Begin VB.CommandButton cmdDesmarcar 
      Caption         =   "Desmarcar Todos"
      Height          =   375
      Left            =   4260
      TabIndex        =   5
      Top             =   420
      Width           =   1515
   End
   Begin VB.CommandButton cmdMarcar 
      Caption         =   "Marcar Todos"
      Height          =   375
      Left            =   2640
      TabIndex        =   4
      Top             =   420
      Width           =   1515
   End
   Begin VB.Frame Frame1 
      Height          =   75
      Left            =   60
      TabIndex        =   2
      Top             =   3240
      Width           =   6315
   End
   Begin VB.ListBox lstRelatorios 
      Height          =   2760
      Left            =   120
      Sorted          =   -1  'True
      Style           =   1  'Checkbox
      TabIndex        =   1
      Top             =   420
      Width           =   2355
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "ATENÇÃO: Esta operação pode demorar algum tempo para concluir a depender da quantidade de relatórios marcados."
      Height          =   675
      Left            =   2640
      TabIndex        =   7
      Top             =   1620
      Width           =   3135
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Marque os relatórios que deseja atualizar e clique no botão abaixo."
      Height          =   435
      Left            =   2640
      TabIndex        =   3
      Top             =   1080
      Width           =   3135
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Relatórios Encontrados:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2355
   End
End
Attribute VB_Name = "FrmAtualizarRel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdAtualizar_Click()
  Dim XLT_ARQ As String, XLT_ARQTEMP As String
  Dim XLO_CRRELATORIO As New CRAXDRT.Report
  Dim XLO_CRAPLICACAO As New CRAXDRT.Application
  Dim XLI_I As Integer
    
  For XLI_I = 0 To lstRelatorios.ListCount - 1
    If lstRelatorios.Selected(XLI_I) Then
      Set XLO_CRRELATORIO = XLO_CRAPLICACAO.OpenReport(App.Path & _
        "\Relatorios\" & lstRelatorios.Text, 1)
      XLO_CRRELATORIO.Database.Verify
      XLO_CRRELATORIO.SaveAs App.Path & "\Relatorios\" & lstRelatorios.Text, cr80FileFormat
'      Set XLO_CRRELATORIO = Nothing
'      If DeleteFile(App.Path & "\Relatorios\" & lstRelatorios.Text) = 0 Then
'        MsgBox "Não foi possível atualizar o relatório " & lstRelatorios.Text & Chr(13) & _
'          "Verifique se ele não está aberto e tente novamente", vbCritical, "Erro"
'      Else
'        Set XLO_CRRELATORIO = XLO_CRAPLICACAO.OpenReport(App.Path & _
'          "\Relatorios\Temp_" & lstRelatorios.Text)
'        XLO_CRRELATORIO.SaveAs App.Path & "\Relatorios\" & _
'          lstRelatorios.Text, cr80FileFormat
'        Set XLO_CRRELATORIO = Nothing
'      End If
'      DeleteFile App.Path & "\Relatorios\Temp_" & lstRelatorios.Text
    End If
  Next
  MsgBox "Atualização concluída", vbInformation, "Atualização de Relatórios"
  cmdDesmarcar_Click
End Sub

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub cmdDesmarcar_Click()
  Dim XLI_I As Integer

  For XLI_I = 0 To lstRelatorios.ListCount - 1
    lstRelatorios.Selected(XLI_I) = False
  Next
End Sub

Private Sub cmdMarcar_Click()
  Dim XLI_I As Integer

  For XLI_I = 0 To lstRelatorios.ListCount - 1
    lstRelatorios.Selected(XLI_I) = True
  Next
End Sub

Private Sub Form_Load()
  Dim XLT_ARQ As String
  
  XLT_ARQ = Dir(App.Path & "\Relatorios\*.rpt")
  lstRelatorios.AddItem XLT_ARQ
  XLT_ARQ = Dir
  While XLT_ARQ <> ""
    lstRelatorios.AddItem XLT_ARQ
    XLT_ARQ = Dir
  Wend
End Sub

