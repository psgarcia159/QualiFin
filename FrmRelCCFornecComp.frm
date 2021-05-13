VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelCCFornecComp 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Relatório da Conta Fornecedores"
   ClientHeight    =   2235
   ClientLeft      =   3465
   ClientTop       =   3210
   ClientWidth     =   8550
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelCCFornecComp.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2235
   ScaleWidth      =   8550
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   345
      Left            =   7470
      TabIndex        =   6
      Top             =   1845
      Width           =   1035
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   345
      Left            =   6345
      TabIndex        =   5
      Top             =   1845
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
      Left            =   1575
      TabIndex        =   7
      Top             =   135
      Width           =   5355
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   975
         TabIndex        =   0
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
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
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   64618497
         CurrentDate     =   37455
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3255
         TabIndex        =   1
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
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
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   64618497
         CurrentDate     =   37455
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         Height          =   195
         Left            =   2715
         TabIndex        =   9
         Top             =   345
         Width           =   495
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Início:"
         Height          =   195
         Left            =   435
         TabIndex        =   8
         Top             =   345
         Width           =   495
      End
   End
   Begin MSAdodcLib.Adodc DatFornecedor 
      Height          =   330
      Left            =   2055
      Top             =   1920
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
   Begin MSDataListLib.DataCombo CboFornecedor 
      Bindings        =   "FrmRelCCFornecComp.frx":2AFA
      Height          =   315
      Left            =   1230
      TabIndex        =   2
      Top             =   1035
      Width           =   6930
      _ExtentX        =   12224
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
      Left            =   8175
      TabIndex        =   11
      Top             =   1035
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
      MouseIcon       =   "FrmRelCCFornecComp.frx":2B16
      Picture         =   "FrmRelCCFornecComp.frx":2F68
   End
   Begin MSMask.MaskEdBox MskPcr 
      Height          =   330
      Left            =   1230
      TabIndex        =   3
      Top             =   1425
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   582
      _Version        =   393216
      MaxLength       =   20
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      PromptChar      =   " "
   End
   Begin MSDataListLib.DataCombo CboPcr 
      Bindings        =   "FrmRelCCFornecComp.frx":307A
      Height          =   330
      Left            =   1995
      TabIndex        =   4
      Top             =   1425
      Width           =   6165
      _ExtentX        =   10874
      _ExtentY        =   582
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "desccombo"
      BoundColumn     =   "cere_cd_estruturado"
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
   Begin Threed.SSCommand cmdLimparCC 
      Height          =   315
      Left            =   8175
      TabIndex        =   12
      Top             =   1425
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
      Enabled         =   0   'False
      MouseIcon       =   "FrmRelCCFornecComp.frx":308F
      Picture         =   "FrmRelCCFornecComp.frx":34E1
   End
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   135
      Top             =   1920
      Visible         =   0   'False
      Width           =   1815
      _ExtentX        =   3201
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
      Caption         =   "DatPcr"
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
   Begin VB.Label LblPcr 
      Alignment       =   1  'Right Justify
      Caption         =   "Centro Custo:"
      Height          =   195
      Left            =   0
      TabIndex        =   13
      Top             =   1485
      Width           =   1215
   End
   Begin VB.Label LblNomeFantasia 
      Alignment       =   1  'Right Justify
      Caption         =   "Fornecedor:"
      Height          =   225
      Left            =   15
      TabIndex        =   10
      Top             =   1080
      Width           =   1200
   End
End
Attribute VB_Name = "FrmRelCCFornecComp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim XBanco As String
Dim XAgencia As String, XConta As String

Sub SubRelResumoCCForn()
  FrmRelCCFornec.Caption = "Resumo Conta Corrente Fornecedor"
End Sub

Sub SubRelCCFornBCaixa()
  FrmRelCCFornec.Caption = "Conta Corrente Fornecedor (Base Caixa)"
  fraPeriodo.Caption = "Período (Vencimento/Pagamento)"
  CmdLimpar.Visible = False
  CboFornecedor.Width = 4005
End Sub

Sub SubRelCCFornBComp()
  FrmRelCCFornec.Caption = "Conta Corrente Fornecedor (Base Competência)"
  fraPeriodo.Caption = "Período (Competência)"
  'CmdLimpar.Visible = False
  'CboFornecedor.Width = 4005
End Sub

Sub SubRelCCAdiant()
  FrmRelCCFornec.Caption = "Conta Corrente Adiantamento Fornecedor"
  CmdLimpar.Visible = False
  CboFornecedor.Width = 4005
End Sub

Sub SubRelDemSaldo()
  fraPeriodo.Visible = False
  LblNomeFantasia.Top = 405
  CboFornecedor.Top = 360
  CmdImprimir.Top = 975
  CmdCancelar.Top = 975
  FrmRelCCFornec.Height = 1830
  FrmRelCCFornec.Caption = "Demonstrativo de Saldo de Fornecedor"
End Sub

Private Sub CboPcr_Change()
    If CboPcr.Text <> "" Then
        DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
        If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
            MsgBox "Este item do Centro de Custo não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPcr.BoundText = MskPcr.Text
            CboPcr.SetFocus
            Exit Sub
        End If
        MskPcr.Text = CboPcr.BoundText
    End If
End Sub



Private Sub CmdLimpar_Click()
    CboFornecedor.BoundText = 0
    CboFornecedor.Text = ""
End Sub

Private Sub cmdLimparCC_Click()
    CboPcr.BoundText = 0
    CboPcr.Text = ""
    MskPcr.PromptInclude = True
    MskPcr.Text = ""
    MskPcr.PromptInclude = False
End Sub

Private Sub Form_Load()
  Set Formulario = FrmRelCCFornec
  If XFormulario = "RelDemSaldo" Then
    SubRelDemSaldo
  ElseIf XFormulario = "RelCCAdiant" Then
    SubRelCCAdiant
  ElseIf XFormulario = "RelCCFornBComp" Then
    SubRelCCFornBComp
  ElseIf XFormulario = "RelCCFornBCaixa" Then
    SubRelCCFornBCaixa
  ElseIf XFormulario = "RelResumoCCForn" Then
    SubRelResumoCCForn
  End If
  subManutencaoJanelasAtivas "I", "FrmRelCCFornec"
  subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'F' ORDER BY focl_tx_razaosocial", Estatico
  subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and cere_tx_tipo = 'A' ORDER BY cere_cd_estruturado", Estatico
End Sub

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub CmdImprimir_Click()
  Dim FiltroPeriodo As String
  Dim FiltroSaldoAnt As String
  Dim FiltroForn As String
  Dim FiltroPcr As String
  Dim xsaldo As Single
  Dim XData As String
  Dim XLT_SQLSALDOANT As String
  Dim XLO_RSSALDOANT As ADODB.Recordset
  Dim XLT_CONJUNCAOANT As String
    
  FrmRelCCFornec.MousePointer = vbHourglass
  XGT_CONJUNCAO = ""
  XGT_SELECAO = ""
  XLT_CONJUNCAOANT = ""
  XLT_SQLSALDOANT = ""
  
  'Fornecedor
  If CboFornecedor.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "focl_cd_forncli = " & CboFornecedor.BoundText
    XGT_CONJUNCAO = " AND "
    XLT_CONJUNCAOANT = " AND "
  End If
  
  'PCR
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "cere_cd_pcr = " & DatPcr.Recordset.Fields!cere_cd_pcr
    FiltroPcr = "Centro de Custo: " & CboPcr.Text
    XGT_CONJUNCAO = " AND "
    XLT_CONJUNCAOANT = " AND "
  Else
      FiltroPcr = "Centro de Custo: Geral"
  End If
  
  XLT_SQLSALDOANT = XGT_SELECAO
  
  'Período
  If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "dtentrada >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
      " AND dtentrada <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
  ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "dtentrada >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
  ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "dtentrada <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "dd/mm/yy")
  Else
    FiltroPeriodo = "Período: Geral"
  End If
  
  'Saldo Anterior
  If Not IsNull(dtpInicio.Value) Then
    XLT_SQLSALDOANT = XLT_SQLSALDOANT & XLT_CONJUNCAOANT & _
    "dtentrada < " & FunNuloData(dtpInicio.Value, NomeSgbd)
  Else
    XLT_SQLSALDOANT = "nofi_nr_fatura = -1"
  End If

  'Filtra apenas forncedores
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "focl_tx_classe = 'F'"
  XGT_CONJUNCAO = " AND "

  'Filtra a empresa Ativa
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa = " & CStr(PCodEmpresa)
  
  'Abre os recordsets e verifica se eles possuem dados
'  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute( _
'    "SELECT * FROM ConsFinRelCCFornCliComp WHERE " & XGT_SELECAO & _
'    " ORDER BY nofi_nr_fatura, valorParcela DESC")
'  Set XLO_RSSALDOANT = ConexaoRelatorio.Execute( _
'    "SELECT * FROM ConsFinRelCCFornCliComp WHERE " & XLT_SQLSALDOANT)

  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute( _
    "SELECT * FROM ConsFINFornCompetencia WHERE " & XGT_SELECAO & _
    " ORDER BY nofi_nr_fatura, valorParcela DESC")
  Set XLO_RSSALDOANT = ConexaoRelatorio.Execute( _
    "SELECT * FROM ConsFINFornCompetencia WHERE " & XLT_SQLSALDOANT)

  If XGO_RSRELATORIO.EOF Then
    MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
    Me.MousePointer = vbDefault
    Exit Sub
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Carrega os relatórios
  If XFormulario = "RelCCFornBComp" Then
    FrmVisRelatorios.Caption = "Conta Corrente Fornecedores (Base Competência)"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelCCFornecBComp.rpt")
  End If
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("FiltroPcr").Text = Chr(34) + FiltroPcr + Chr(34)
    .GetItemByName("Periodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
    .GetItemByName("Codigo").Text = PCodEmpresa
  End With
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_RSSALDOANT, "SaldoAnt"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
  
  Me.MousePointer = vbDefault
End Sub


Private Sub MskPcr_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then MskPcr_LostFocus
End Sub

Private Sub MskPcr_LostFocus()
    MskPcr.PromptInclude = False
    If MskPcr.Text <> "" Then
        If Len(MskPcr.Text) <> Len(pPCRmascara) And pPCRnivel = 1 Then
            MskPcr.Text = funFormataCCusto(MskPcr.Text)
        End If
        MskPcr.Mask = pPCRmascara
        MskPcr.PromptInclude = True
        CboPcr.BoundText = MskPcr.Text
        If CboPcr.Text = "" Then
            MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            If MskPcr.Visible = True Then MskPcr.SetFocus
        End If
    End If
    MskPcr.PromptInclude = True
End Sub

