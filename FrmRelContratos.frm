VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmRelContratos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Demonstrativo do Saldo dos Contratos"
   ClientHeight    =   1650
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5760
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelContratos.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1650
   ScaleWidth      =   5760
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   375
      Left            =   3060
      TabIndex        =   1
      Top             =   1140
      Width           =   1215
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   4380
      TabIndex        =   0
      Top             =   1140
      Width           =   1215
   End
   Begin MSAdodcLib.Adodc DatFornecedor 
      Height          =   330
      Left            =   1740
      Top             =   180
      Visible         =   0   'False
      Width           =   2565
      _ExtentX        =   4524
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "DatFornecedor"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSDataListLib.DataCombo CboFornecedor 
      Bindings        =   "FrmRelContratos.frx":2AFA
      Height          =   315
      Left            =   1260
      TabIndex        =   2
      Top             =   195
      Width           =   3945
      _ExtentX        =   6959
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "focl_tx_RazaoSocial"
      BoundColumn     =   "focl_cd_forncli"
      Text            =   "CboFornecedor"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSCommand CmdLimpar 
      Height          =   330
      Left            =   5235
      TabIndex        =   3
      Top             =   180
      Width           =   360
      _Version        =   65536
      _ExtentX        =   635
      _ExtentY        =   582
      _StockProps     =   78
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MouseIcon       =   "FrmRelContratos.frx":2B16
      Picture         =   "FrmRelContratos.frx":2F68
   End
   Begin MSAdodcLib.Adodc datContrato 
      Height          =   330
      Left            =   1740
      Top             =   660
      Visible         =   0   'False
      Width           =   2565
      _ExtentX        =   4524
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "DatFornecedor"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSDataListLib.DataCombo cboContrato 
      Bindings        =   "FrmRelContratos.frx":307A
      Height          =   315
      Left            =   1260
      TabIndex        =   5
      Top             =   675
      Width           =   3945
      _ExtentX        =   6959
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "iden_tx_descricao"
      BoundColumn     =   "iden_cd_projeto"
      Text            =   "CboFornecedor"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSCommand SSCommand1 
      Height          =   330
      Left            =   5235
      TabIndex        =   6
      Top             =   660
      Width           =   360
      _Version        =   65536
      _ExtentX        =   635
      _ExtentY        =   582
      _StockProps     =   78
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MouseIcon       =   "FrmRelContratos.frx":3094
      Picture         =   "FrmRelContratos.frx":34E6
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Contrato:"
      Height          =   225
      Left            =   120
      TabIndex        =   7
      Top             =   720
      Width           =   1110
   End
   Begin VB.Label LblNomeFantasia 
      Alignment       =   1  'Right Justify
      Caption         =   "Fornecedor:"
      Height          =   225
      Left            =   120
      TabIndex        =   4
      Top             =   240
      Width           =   1110
   End
End
Attribute VB_Name = "FrmRelContratos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub CmdImprimir_Click()
  Dim FiltroForn As String, FiltroContrato As String
    
  Me.MousePointer = vbHourglass
  XGT_CONJUNCAO = ""
  XGT_SELECAO = ""
  
  'Fornecedor
  If Trim$(CboFornecedor.Text) <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "focl_cd_forncli = " & CboFornecedor.BoundText
    XGT_CONJUNCAO = " AND "
    FiltroForn = "Fornecedor: " & Trim$(CboFornecedor.Text)
  Else
    FiltroForn = "Fornecedor: Geral"
  End If

  'Contrato
  If Trim$(cboContrato.Text) <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "iden_cd_projeto = " & cboContrato.BoundText
    XGT_CONJUNCAO = " AND "
    FiltroContrato = "Contrato: " & Trim$(cboContrato.Text)
  Else
    FiltroContrato = "Contrato: Geral"
  End If
          
  'Filtra a empresa Ativa
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa = " & CStr(PCodEmpresa)
  
  'Abre os recordsets e verifica se eles possuem dados
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINContratos WHERE " & XGT_SELECAO)
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Carrega os relatórios
  FrmVisRelatorios.Caption = "Demonstrativo de Saldo de Fornecedores"
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelContratos.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FiltroFornecedor").Text = Chr(34) + FiltroForn + Chr(34)
    .GetItemByName("FiltroContrato").Text = Chr(34) + FiltroContrato + Chr(34)
  End With
  
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
  
  Me.MousePointer = vbDefault
  
End Sub

Private Sub CmdLimpar_Click()
  CboFornecedor.Text = ""
End Sub

Private Sub Form_Load()
  subConectarControleDadosNV DatFornecedor, _
    "SELECT * FROM FornClientes WHERE focl_tx_classe = 'F' ORDER BY focl_tx_razaosocial", _
    Estatico
  subConectarControleDadosNV datContrato, "SELECT * FROM Identificadores", Estatico
End Sub

Private Sub SSCommand1_Click()
  cboContrato.Text = ""
End Sub
