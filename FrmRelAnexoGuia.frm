VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form FrmRelAnexoGuia 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Anexo da Guia"
   ClientHeight    =   1290
   ClientLeft      =   3240
   ClientTop       =   2250
   ClientWidth     =   3750
   Icon            =   "FrmRelAnexoGuia.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1290
   ScaleWidth      =   3750
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin Threed.SSCommand CmdImprimir 
      Height          =   285
      Left            =   1755
      TabIndex        =   1
      Top             =   960
      Width           =   945
      _Version        =   65536
      _ExtentX        =   1667
      _ExtentY        =   503
      _StockProps     =   78
      Caption         =   "&Imprimir"
      RoundedCorners  =   0   'False
   End
   Begin Threed.SSCommand CmdCancelar 
      Height          =   285
      Left            =   2760
      TabIndex        =   2
      Top             =   960
      Width           =   945
      _Version        =   65536
      _ExtentX        =   1667
      _ExtentY        =   503
      _StockProps     =   78
      Caption         =   "&Cancelar"
      RoundedCorners  =   0   'False
   End
   Begin MSMask.MaskEdBox MskNumdocumento 
      Height          =   315
      Left            =   1620
      TabIndex        =   0
      Top             =   360
      Width           =   1530
      _ExtentX        =   2699
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   10
      PromptChar      =   " "
   End
   Begin VB.Label LblDarf 
      Alignment       =   1  'Right Justify
      Caption         =   "Documento:"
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
      Left            =   420
      TabIndex        =   3
      Top             =   405
      Width           =   1140
   End
End
Attribute VB_Name = "FrmRelAnexoGuia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub CmdCancelar_Click()
    Unload Me
End Sub
Private Sub cmdImprimir_Click()
    Dim XTipo As String
    Dim FiltroDarf As String
       
    'Documento
    FiltroDarf = "Documento: " & Right(MskNumdocumento.Text, 7)
    
    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelAnexoGuia WHERE ConsFINRelAnexoGuia.deen_nr_DarfDam = '" & Right(MskNumdocumento.Text, 7) & "' and empr_cd_empresa = " & PCodEmpresa & "")
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
    
    'Carrega o relatório
    FrmVisRelatorios.Caption = "Anexo da Guia de Recolhimento"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelAnexoGuia.rpt")
    
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
        
    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("CodEmpresa").Text = Chr(34) + CStr(PCodEmpresa) + Chr(34)
        .GetItemByName("FiltroDarf").Text = Chr(34) + FiltroDarf + Chr(34)
    End With
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    
End Sub

Private Sub Form_Activate()
     Set Formulario = FrmRelAnexoGuia
End Sub

Private Sub Form_Load()
    subManutencaoJanelasAtivas "I", "FrmRelAnexoGuia"
End Sub

