VERSION 5.00
Object = "{0DF767BD-777E-11D5-AF6E-008048E23503}#1.0#0"; "SHELLVIEW.OCX"
Begin VB.Form FrmSelecionarPasta 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Selecionar Pasta"
   ClientHeight    =   4515
   ClientLeft      =   4290
   ClientTop       =   2955
   ClientWidth     =   4080
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4515
   ScaleWidth      =   4080
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox TxtNomeArquivo 
      Height          =   330
      Left            =   1530
      TabIndex        =   0
      Top             =   150
      Width           =   2325
   End
   Begin ShellView.FolderTree FolderTree1 
      Height          =   2835
      Left            =   180
      TabIndex        =   5
      Top             =   1170
      Width           =   3675
      _ExtentX        =   6482
      _ExtentY        =   5001
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Indentation     =   120,189
   End
   Begin VB.TextBox TxtCaminho 
      Height          =   330
      Left            =   180
      TabIndex        =   4
      Top             =   780
      Width           =   3675
   End
   Begin VB.CommandButton CmdRetornar 
      Caption         =   "&Retornar"
      Height          =   315
      Left            =   2940
      TabIndex        =   3
      Top             =   4110
      Width           =   915
   End
   Begin VB.CommandButton CmdConfirmar 
      Caption         =   "&Confirmar"
      Height          =   315
      Left            =   1950
      TabIndex        =   2
      Top             =   4110
      Width           =   915
   End
   Begin VB.CommandButton CmdNovaPasta 
      Caption         =   "&Nova Pasta"
      Height          =   315
      Left            =   195
      TabIndex        =   1
      Top             =   4110
      Width           =   1035
   End
   Begin VB.Label Label1 
      Caption         =   "Nome do Arquivo:"
      Height          =   210
      Left            =   195
      TabIndex        =   7
      Top             =   210
      Width           =   1365
   End
   Begin VB.Label LblConvenio 
      Caption         =   "Selecione uma pasta:"
      ForeColor       =   &H00C00000&
      Height          =   240
      Left            =   180
      TabIndex        =   6
      Top             =   540
      Width           =   1725
   End
End
Attribute VB_Name = "FrmSelecionarPasta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CmdNovaPasta_Click()
  FolderTree1.CreateNewFolder
End Sub

Private Sub CmdConfirmar_Click()
  If TxtNomeArquivo.Text = "" Then
    MsgBox "Nome do arquivo deve ser definido.", vbCritical + vbOKOnly, "ATENÇÃO"
    TxtNomeArquivo.SetFocus
    Exit Sub
  End If
  If TypeName(FolderTree1.SelectedFolder) = "Folder" Then
     m_SelectedPath = FolderTree1.SelectedFolder.Items.Item.Path
  Else
     m_SelectedPath = FolderTree1.SelectedFolder.Path
  End If
  
  XGT_ARQUIVO = TxtNomeArquivo.Text
  XGT_LOCALARQ = TxtCaminho.Text & "\"
    
  Unload Me
End Sub

Private Sub CmdRetornar_Click()
  m_SelectedPath = ""
  Unload Me
End Sub

Private Sub FolderTree1_SelectionChange(ByVal SelFolder As Object)
   On Error Resume Next
   TxtCaminho.Text = SelFolder.Items.Item.Path
   CmdConfirmar.Enabled = SelFolder.Items.Item.IsFileSystem
End Sub

Private Sub Form_Load()
   CmdConfirmar.Enabled = False
   With FolderTree1
        Set .RootFolder = .ShellNameSpace(0) '0 - desktop
        Set .SelectedFolder = .ShellNameSpace(App.Path)
        TxtNomeArquivo.Text = XGT_ARQUIVO
   End With
End Sub
