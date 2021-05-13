VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelInformeRendimento 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Relatório da Conta Fornecedores"
   ClientHeight    =   1800
   ClientLeft      =   3465
   ClientTop       =   3210
   ClientWidth     =   7200
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelInformeRendimento.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1800
   ScaleWidth      =   7200
   StartUpPosition =   1  'CenterOwner
   Begin Threed.SSPanel SSPanel2 
      Height          =   1245
      Left            =   60
      TabIndex        =   7
      Top             =   90
      Width           =   7080
      _Version        =   65536
      _ExtentX        =   12488
      _ExtentY        =   2196
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin Threed.SSFrame FraTipo 
         Height          =   540
         Left            =   105
         TabIndex        =   11
         Top             =   60
         Width           =   4245
         _Version        =   65536
         _ExtentX        =   7488
         _ExtentY        =   952
         _StockProps     =   14
         Caption         =   "Tipo"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.OptionButton OptJuridica 
            Caption         =   "Pessoa Jurídica"
            Height          =   195
            Left            =   540
            TabIndex        =   0
            Top             =   240
            Value           =   -1  'True
            Width           =   1470
         End
         Begin VB.OptionButton OptFisica 
            Caption         =   "Pessoa Física"
            Height          =   195
            Left            =   2460
            TabIndex        =   1
            Top             =   255
            Width           =   1470
         End
      End
      Begin MSDataListLib.DataCombo CboFornecedor 
         Bindings        =   "FrmRelInformeRendimento.frx":2AFA
         Height          =   315
         Left            =   1050
         TabIndex        =   3
         Top             =   750
         Width           =   5580
         _ExtentX        =   9843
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
         Height          =   315
         Left            =   6645
         TabIndex        =   6
         Top             =   750
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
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
         MouseIcon       =   "FrmRelInformeRendimento.frx":2B16
         Picture         =   "FrmRelInformeRendimento.frx":2F68
      End
      Begin Threed.SSPanel PanAno 
         Height          =   465
         Left            =   4530
         TabIndex        =   9
         Top             =   150
         Width           =   1665
         _Version        =   65536
         _ExtentX        =   2937
         _ExtentY        =   820
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin MSComCtl2.DTPicker dtpInicio 
            Height          =   315
            Left            =   645
            TabIndex        =   2
            Top             =   75
            Width           =   780
            _ExtentX        =   1376
            _ExtentY        =   556
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CustomFormat    =   "yyyy"
            Format          =   70320131
            CurrentDate     =   38018
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            Caption         =   "Ano:"
            Height          =   195
            Left            =   165
            TabIndex        =   10
            Top             =   120
            Width           =   435
         End
      End
      Begin VB.Label LblNomeFantasia 
         Alignment       =   1  'Right Justify
         Caption         =   "Fornecedor:"
         Height          =   225
         Left            =   90
         TabIndex        =   8
         Top             =   795
         Width           =   930
      End
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   345
      Left            =   6120
      TabIndex        =   5
      Top             =   1410
      Width           =   1035
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   345
      Left            =   5025
      TabIndex        =   4
      Top             =   1410
      Width           =   1035
   End
   Begin MSAdodcLib.Adodc DatFornecedor 
      Height          =   330
      Left            =   2055
      Top             =   1365
      Visible         =   0   'False
      Width           =   2370
      _ExtentX        =   4180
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
End
Attribute VB_Name = "FrmRelInformeRendimento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim XBanco As String
Dim XAgencia As String, XConta As String

Sub SubRelResumoCCForn()
  FrmRelInformeRendimento.Caption = "Resumo Conta Corrente Fornecedor"
End Sub

Private Sub CmdLimpar_Click()
    CboFornecedor.Text = ""
End Sub

Private Sub Form_Load()
  Set Formulario = FrmRelInformeRendimento
    
  dtpInicio.Value = "01/01/" & Str(Year(Now) - 1)

  subManutencaoJanelasAtivas "I", "FrmRelInformeRendimento"
  subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'F' AND focl_tx_Tipo = 'J' ORDER BY focl_tx_razaosocial", Estatico
End Sub

Private Sub cmdCancelar_Click()
  Unload Me
End Sub

Private Sub cmdImprimir_Click()
  Dim xsaldo As Single
  Dim XData As String
    
  FrmRelInformeRendimento.MousePointer = vbHourglass
  XGT_CONJUNCAO = ""
  XGT_SELECAO = ""
  
  'Fornecedor
  If CboFornecedor.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "focl_cd_forncli = " & CboFornecedor.BoundText
    XGT_CONJUNCAO = " AND "
  Else
    If OptJuridica.Value = True Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "focl_tx_Tipo = 'J'"
        XGT_CONJUNCAO = " AND "
    Else
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "focl_tx_Tipo = 'F'"
        XGT_CONJUNCAO = " AND "
    End If
  End If
  
  'Ano
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "year(nofi_dt_entrada) = " & Year(dtpInicio.Value) & ""
  XGT_CONJUNCAO = " AND "
          
  'Tipo Base
  If OptJuridica.Value = True Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                    "(desc_tx_tipoBase = '2')"
    XGT_CONJUNCAO = " AND "
  Else
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                    "(desc_tx_tipoBase = '2' or desc_tx_tipoBase = '3' or desc_tx_tipoBase is null)"
    XGT_CONJUNCAO = " AND "
  End If
          
  'Filtra a empresa Ativa
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa = " & CStr(PCodEmpresa)
  
  'Abre os recordsets e verifica se eles possuem dados
   Set XGO_RSRELATORIO = ConexaoRelatorio.Execute( _
    "SELECT * FROM ConsFINRelInformeRendimento WHERE " & XGT_SELECAO & _
    " ORDER BY nofi_dt_entrada")

  If XGO_RSRELATORIO.EOF Then
    MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
    Me.MousePointer = vbDefault
    Exit Sub
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Carrega os relatórios
  FrmVisRelatorios.Caption = "Informe de Rendimento"
  If OptJuridica.Value = True Then
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelInformeRendimento.rpt")
  Else
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelInformeRendimentoPF.rpt")
  End If
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("Ano").Text = Chr(34) + CStr(Year(dtpInicio.Value)) + Chr(34)
    .GetItemByName("Data").Text = Chr(34) + CStr(Format(Now, "dd/MM/yyyy")) + Chr(34)
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
  End With
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
  
  Me.MousePointer = vbDefault
End Sub

Private Sub OptFisica_Click()
    subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'F' AND focl_tx_Tipo = 'F' ORDER BY focl_tx_razaosocial", Estatico
    CboFornecedor.Text = ""
End Sub

Private Sub OptJuridica_Click()
    subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'F' AND focl_tx_Tipo = 'J' ORDER BY focl_tx_razaosocial", Estatico
    CboFornecedor.Text = ""
End Sub
