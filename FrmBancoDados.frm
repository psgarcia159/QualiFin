VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form FrmBancoDados 
   Caption         =   "Banco de Dados"
   ClientHeight    =   1785
   ClientLeft      =   3285
   ClientTop       =   2220
   ClientWidth     =   6180
   Icon            =   "FrmBancoDados.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   1785
   ScaleWidth      =   6180
   Begin Threed.SSPanel SSPanel1 
      Height          =   1710
      Left            =   30
      TabIndex        =   0
      Top             =   45
      Width           =   6135
      _Version        =   65536
      _ExtentX        =   10821
      _ExtentY        =   3016
      _StockProps     =   15
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.CommandButton CmdGravar 
         Caption         =   "&Gravar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   4920
         TabIndex        =   4
         Top             =   1215
         Width           =   1095
      End
      Begin VB.CommandButton CmdProcuraBD 
         Caption         =   "&Procura"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3735
         TabIndex        =   3
         Top             =   1215
         Width           =   1095
      End
      Begin Threed.SSPanel TxtArquivoBD 
         DataField       =   "RaizBanco"
         DataSource      =   "DataPadroes"
         Height          =   645
         Left            =   1470
         TabIndex        =   1
         Top             =   300
         Width           =   4560
         _Version        =   65536
         _ExtentX        =   8043
         _ExtentY        =   1138
         _StockProps     =   15
         BackColor       =   12632256
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BorderWidth     =   1
         BevelOuter      =   1
         BevelInner      =   1
         Alignment       =   1
      End
      Begin VB.Label Label19 
         Caption         =   "Nome Arquivo:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   120
         TabIndex        =   2
         Top             =   480
         Width           =   1290
      End
   End
   Begin MSComDlg.CommonDialog DlgAbrirFigura 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "FrmBancoDados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub CmdConfirmar_Click()

End Sub

Private Sub CmdGravar_Click()
    If NomeSgbd = "Access" Then
'        If Not ExisteEmpresa Then 'Cadastrando uma nova empresa
'            'Abre o banco de Dados de Padroes
'            ConexaoPadroes.Provider = "Microsoft.Jet.OLEDB.3.51"
'            ConexaoPadroes.Open App.Path & "\Padroes.mdb", "admin", ""
'
'            sql = "INSERT INTO Padroes (raizbanco) " & _
'                  "VALUES ('" & TxtArquivoBD.Caption & "')"
'            ConexaoPadroes.Execute sql
'
'            ConexaoPadroes.Close
'        ElseIf PadCaminho <> TxtArquivoBD Then 'foi alterado o caminho do banco
            'ConexaoPadroes.Provider = "Microsoft.Jet.OLEDB.3.51"
            ConexaoPadroes.Provider = "Microsoft.Jet.OLEDB.4.0"
            ConexaoPadroes.Open App.Path & "\Padroes.mdb", "admin", ""
        
            ConexaoPadroes.Execute "UPDATE Padroes SET RaizBanco = '" & TxtArquivoBD.Caption & "' "
            ConexaoPadroes.Close
'        End If
    End If
    Unload Me
End Sub

Private Sub CmdProcuraBD_Click()
    Dim GuardaCaminho As String
    DlgAbrirFigura.Action = 1
    GuardaCaminho = TxtArquivoBD.Caption
    If DlgAbrirFigura.FileName <> "" Then
        GuardaCaminho = DlgAbrirFigura.FileName
    End If
        
    If UCase$(Mid(GuardaCaminho, (Len(GuardaCaminho) - 11), 12)) = "QUALIFIN.MDB" Then
        TxtArquivoBD.Caption = GuardaCaminho
    End If
End Sub

Private Sub Form_Activate()
     Set Formulario = FrmMultiEmpresa
    
End Sub

Private Sub Form_Load()
    Dim ResPadrao As Object
    
    ManutencaoJanelasAtivas "I", "FrmMultiEmpresas"
    
    'ConexaoPadroes.Provider = "Microsoft.Jet.OLEDB.3.51"
    ConexaoPadroes.Provider = "Microsoft.Jet.OLEDB.4.0"
    ConexaoPadroes.Open App.Path & "\Padroes.mdb", "admin", ""
                     
    QOpenRecordsetPadroes ResPadrao, "Select * from Padroes", Dinamico
    
    TxtArquivoBD.Caption = ResPadrao!raizbanco
    ResPadrao.Close
    ConexaoPadroes.Close
End Sub

