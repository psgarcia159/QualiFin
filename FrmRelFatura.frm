VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmRelFatura 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Relatório de Notas Fiscais sem Fatura"
   ClientHeight    =   1890
   ClientLeft      =   3225
   ClientTop       =   3510
   ClientWidth     =   5205
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelFatura.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1890
   ScaleWidth      =   5205
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   4080
      TabIndex        =   6
      Top             =   1440
      Width           =   1035
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   375
      Left            =   2940
      TabIndex        =   5
      Top             =   1440
      Width           =   1035
   End
   Begin VB.Frame FraTipoMovimentacao 
      Caption         =   "Tipo:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   780
      Left            =   885
      TabIndex        =   0
      Top             =   60
      Width           =   3435
      Begin VB.OptionButton OptEntrada 
         Caption         =   "A Receber"
         Height          =   200
         Left            =   405
         TabIndex        =   1
         Top             =   375
         Width           =   1215
      End
      Begin VB.OptionButton OptSaida 
         Caption         =   "A Pagar"
         Height          =   200
         Left            =   2130
         TabIndex        =   2
         Top             =   375
         Value           =   -1  'True
         Width           =   870
      End
   End
   Begin MSAdodcLib.Adodc DatFornecedor 
      Height          =   330
      Left            =   180
      Top             =   1440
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
      Bindings        =   "FrmRelFatura.frx":2AFA
      Height          =   315
      Left            =   1230
      TabIndex        =   3
      Top             =   975
      Width           =   3855
      _ExtentX        =   6800
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "focl_tx_fantasia"
      BoundColumn     =   "focl_cd_forncli"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label LblNomeFantasia 
      Alignment       =   1  'Right Justify
      Caption         =   "Fornecedor:"
      Height          =   225
      Left            =   60
      TabIndex        =   4
      Top             =   1020
      Width           =   1125
   End
End
Attribute VB_Name = "FrmRelFatura"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
  Dim FiltroTipo As String, XTitulo As String, Xtipo As String, FiltroFornCli As String
  
  FrmRelFatura.MousePointer = vbHourglass
  XGT_CONJUNCAO = ""
  XGT_SELECAO = ""
                  
  'Tipo
  If OptSaida.Value = True Then
    Xtipo = "S" 'Saida
  Else
    Xtipo = "E" 'Entrada
  End If
  XGT_SELECAO = "ConsFINNotasFiscais.nofi_tx_tipomov = '" & Xtipo & "'"
  XGT_CONJUNCAO = " AND "
  
  'Fornecedor
  If Trim$(CboFornecedor.Text) <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINNotasFiscais.focl_tx_fantasia = '" & CboFornecedor.Text & "'"
    XGT_CONJUNCAO = " AND "
    If OptSaida.Value = True Then
      FiltroFornCli = "Fornecedor: " & Trim$(CboFornecedor.Text)
    Else
      FiltroFornCli = "Cliente: " & Trim$(CboFornecedor.Text)
    End If
  Else
    If OptSaida.Value = True Then
      FiltroFornCli = "Fornecedor: Geral"
    Else
      FiltroFornCli = "Cliente: Geral"
    End If
  End If
  
  'Filtra a empresa Ativa
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINNotasFiscais.empr_cd_empresa = " & CStr(PCodEmpresa)
  
  'Abre os recordsets e verifica se eles possuem dados
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINNotasFiscais WHERE " & XGT_SELECAO)
  If XGO_RSRELATORIO.EOF Then
    MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
    FrmRelFluxoCaixa.MousePointer = vbDefault
    Exit Sub
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Carrega o relatório
  If OptSaida.Value = True Then
    FrmVisRelatorios.Caption = "Relação de Notas Fiscais sem Fatura (Contas a Pagar)"
    XTitulo = "Relação de Notas Fiscais sem Fatura (Contas a Pagar)"
  Else
    FrmVisRelatorios.Caption = "Relação de Notas Fiscais sem Fatura (Contas a Receber)"
    XTitulo = "Relação de Notas Fiscais sem Fatura (Contas a Receber)"
  End If
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelNotasFiscaisSemFatura.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa os Relatório
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("Tipo").Text = Chr(34) + Xtipo + Chr(34)
    .GetItemByName("Titulo").Text = Chr(34) + XTitulo + Chr(34)
    .GetItemByName("Fornecedor").Text = Chr(34) + FiltroFornCli + Chr(34)
    .GetItemByName("CodEmpresa").Text = Chr(34) + CStr(PCodEmpresa) + Chr(34)
  End With
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
  FrmRelFatura.MousePointer = vbDefault
End Sub

Private Sub Form_Load()
    Set Formulario = FrmRelFatura
    subManutencaoJanelasAtivas "I", "FrmRelFatura"
    subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'F' ORDER BY focl_tx_fantasia ", Estatico
End Sub

Private Sub OptEntrada_Click()
    subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'C' ORDER BY focl_tx_fantasia ", Estatico
    CboFornecedor.Text = ""
    LblNomeFantasia.Caption = "Cliente: "
End Sub

Private Sub OptSaida_Click()
    subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'F' ORDER BY focl_tx_fantasia ", Estatico
    CboFornecedor.Text = ""
    LblNomeFantasia.Caption = "Fornecedor: "
End Sub
