VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmMesTrabalho 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Mês de Trabalho"
   ClientHeight    =   2655
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   4560
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   2655
   ScaleWidth      =   4560
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton CmdSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   3240
      TabIndex        =   5
      Top             =   2040
      Width           =   1095
   End
   Begin VB.CommandButton CmdLimparMesAtual 
      Caption         =   "Limpar Atual"
      Height          =   375
      Left            =   2040
      TabIndex        =   4
      Top             =   2040
      Width           =   1095
   End
   Begin VB.CommandButton cmdGravar 
      Caption         =   "Gravar"
      Height          =   375
      Left            =   840
      TabIndex        =   3
      Top             =   2040
      Width           =   1095
   End
   Begin VB.Frame FraPeriodo 
      Caption         =   "Mês"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   120
      TabIndex        =   0
      Top             =   840
      Width           =   2490
      Begin MSComCtl2.DTPicker dtpPeriodo 
         Height          =   315
         Left            =   360
         TabIndex        =   1
         Top             =   300
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MM/yyyy"
         Format          =   103546883
         CurrentDate     =   40742.7886342593
      End
   End
   Begin VB.Label lblMesAtual 
      Caption         =   "Mês Atual:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   360
      Width           =   3855
   End
End
Attribute VB_Name = "frmMesTrabalho"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdGravar_Click()
    XGT_MESTRABALHO = "01/" & Format(dtpPeriodo.Value, "mm/yyyy")
    lblMesAtual.Caption = "Mês Atual: " & Format(XGT_MESTRABALHO, "mm/yyyy")
    MdiPrincipal.BarraStatus.Panels(8).Text = Format(XGT_MESTRABALHO, "mm/yyyy")
End Sub

Private Sub CmdLimparMesAtual_Click()
    XGT_MESTRABALHO = "00:00:00"
    lblMesAtual.Caption = "Mês Atual: Nenhum"
    MdiPrincipal.BarraStatus.Panels(8).Text = ""
End Sub

Private Sub CmdSair_Click()
    Unload Me
End Sub

Private Sub Form_Load()

    If (XGT_MESTRABALHO = "00:00:00") Then
        lblMesAtual.Caption = "Mês Atual: Nenhum"
        dtpPeriodo.Value = "01/" & Format(Now, "mm/yyyy")
    Else
        lblMesAtual.Caption = "Mês Atual: " & Format(XGT_MESTRABALHO, "mm/yyyy")
    End If

End Sub
