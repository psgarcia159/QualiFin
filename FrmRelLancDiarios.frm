VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelLancDiarios 
   Caption         =   "Lançamentos Diários"
   ClientHeight    =   2595
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6585
   LinkTopic       =   "Form1"
   ScaleHeight     =   2595
   ScaleWidth      =   6585
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir..."
      Height          =   375
      Left            =   4200
      TabIndex        =   12
      Top             =   2160
      Width           =   1035
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   5400
      TabIndex        =   11
      Top             =   2160
      Width           =   1035
   End
   Begin VB.Frame FraPeriodo 
      Caption         =   "Período"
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
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6375
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3240
         TabIndex        =   1
         Top             =   360
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   60948481
         CurrentDate     =   37456
      End
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1200
         TabIndex        =   2
         Top             =   360
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   60948481
         CurrentDate     =   37456
      End
      Begin VB.Label Lblinicio 
         Alignment       =   2  'Center
         Caption         =   "Início:"
         Height          =   255
         Left            =   300
         TabIndex        =   4
         Top             =   345
         Width           =   735
      End
      Begin VB.Label Lblfim 
         Alignment       =   2  'Center
         Caption         =   "Fim:"
         Height          =   255
         Left            =   2820
         TabIndex        =   3
         Top             =   345
         Width           =   375
      End
   End
   Begin Threed.SSFrame FraStatus 
      Height          =   645
      Left            =   120
      TabIndex        =   5
      Top             =   960
      Width           =   6405
      _Version        =   65536
      _ExtentX        =   11298
      _ExtentY        =   1138
      _StockProps     =   14
      Caption         =   "Incluir Status"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.CheckBox ChkRealizado 
         Caption         =   "Realizado"
         Height          =   225
         Left            =   960
         TabIndex        =   7
         Top             =   270
         Width           =   1395
      End
      Begin VB.CheckBox ChkCompromissado 
         Caption         =   "Compromissado"
         Height          =   210
         Left            =   3480
         TabIndex        =   6
         Top             =   285
         Width           =   1470
      End
   End
   Begin MSDataListLib.DataCombo CboFornecedor 
      Bindings        =   "FrmRelLancDiarios.frx":0000
      Height          =   330
      Left            =   1080
      TabIndex        =   9
      Top             =   1680
      Width           =   4995
      _ExtentX        =   8811
      _ExtentY        =   582
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "focl_tx_RazaoSocial"
      BoundColumn     =   "focl_cd_FornCli"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSCommand CmdLimparFornecedor 
      Height          =   330
      Left            =   6120
      TabIndex        =   10
      Top             =   1680
      Width           =   360
      _Version        =   65536
      _ExtentX        =   635
      _ExtentY        =   582
      _StockProps     =   78
      MouseIcon       =   "FrmRelLancDiarios.frx":001C
      Picture         =   "FrmRelLancDiarios.frx":046E
   End
   Begin MSAdodcLib.Adodc DatFornecedor 
      Height          =   330
      Left            =   120
      Top             =   2040
      Visible         =   0   'False
      Width           =   1995
      _ExtentX        =   3519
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
   Begin VB.Label LblFornecedor 
      Alignment       =   1  'Right Justify
      Caption         =   "Fornecedor:"
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   1680
      Width           =   900
   End
End
Attribute VB_Name = "FrmRelLancDiarios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CboFornecedor_Change()
    If CboFornecedor.Text <> "" Then
        DatFornecedor.Recordset.Bookmark = CboFornecedor.SelectedItem
    End If

End Sub
Private Sub cmdCancelar_Click()
Unload Me
End Sub

Private Sub cmdImprimir_Click()
Dim FiltroCliente As String
Dim FiltroStatus As String
Dim FiltroPeriodo As String

XGT_SELECAO = "ConsFinRelLancDiarios.empr_cd_empresa = " & CStr(PCodEmpresa)

If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
          XGT_CONJUNCAO = " AND "
          XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "(ConsFinRelLancDiarios.dupl_dt_ProcPagamento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
            " AND ConsFinRelLancDiarios.dupl_dt_ProcPagamento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
          FiltroPeriodo = "Período (Data do PP): " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
          XGT_CONJUNCAO = " AND "
          XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "(ConsFinRelLancDiarios.dupl_dt_ProcPagamento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ")"
          FiltroPeriodo = "Período (Data de Emissão): A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
ElseIf IsNull(dtpInicio.Value) And (Not IsNull(dtpFim.Value)) Then
          XGT_CONJUNCAO = " AND "
          XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "(ConsFinRelLancDiarios.dupl_dt_ProcPagamento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
          FiltroPeriodo = "Período (Data de Emissão): Até " & Format$(dtpFim.Value, "dd/mm/yy")
        Else
          FiltroPeriodo = "Período: Geral"
End If


If (ChkRealizado.Value = 1) And (ChkCompromissado.Value = 0) Then
    XGT_SELECAO = XGT_SELECAO & " AND ConsFinRelLancDiarios.nofi_tx_status = 'R'"
    FiltroStatus = "Status: Realizado"
ElseIf (ChkRealizado.Value = 0) And (ChkCompromissado.Value = 1) Then
    XGT_SELECAO = XGT_SELECAO & " AND ConsFinRelLancDiarios.nofi_tx_status = 'C'"
    FiltroStatus = "Status: Compromissado"
End If

If CboFornecedor.Text <> "" Then
XGT_SELECAO = XGT_SELECAO & " AND ConsFinRelLancDiarios.focl_cd_FornCli = " & CboFornecedor.BoundText
FiltroFornecedor = "Fornecedor: " & CboFornecedor.Text
End If

  'Abre os recordsets e verifica se eles possuem dados
Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & CStr(PCodEmpresa))
Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFinRelLancDiarios WHERE " & XGT_SELECAO & " ORDER BY ConsFinRelLancDiarios.dupl_dt_ProcPagamento") '13/03/09
If XGO_RSRELATORIO.EOF Then
    MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
    FrmRelLancDiarios.MousePointer = vbDefault
    Exit Sub
End If

FrmVisRelatorios.Caption = "Lançamentos Diários"

Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelLancDiarios.rpt")
'Passa o recordset para o relatório
XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
With XGR_RELATORIO.FormulaFields
    .GetItemByName("Periodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
    .GetItemByName("FiltroFornecedor").Text = Chr(34) & FiltroFornecedor & Chr(34)
    .GetItemByName("FiltroStatus").Text = Chr(34) & FiltroStatus & Chr(34)
End With

With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
End With

FrmRelLancDiarios.MousePointer = vbDefault

End Sub

Private Sub CmdLimparFornecedor_Click()
    CboFornecedor.BoundText = 0
    CboFornecedor.Text = ""
End Sub

Private Sub Form_Load()
  subConectarControleDadosNV DatFornecedor, "SELECT distinct(focl_tx_RazaoSocial), focl_cd_FornCli FROM ConsFinRelLancDiarios where empr_cd_empresa = " & PCodEmpresa & " ORDER BY focl_tx_RazaoSocial", Estatico

End Sub


