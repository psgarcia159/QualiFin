VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelCCFornec 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Relatório da Conta Fornecedores"
   ClientHeight    =   1950
   ClientLeft      =   3465
   ClientTop       =   3210
   ClientWidth     =   5550
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelCCFornec.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1950
   ScaleWidth      =   5550
   StartUpPosition =   1  'CenterOwner
   Begin Threed.SSPanel PanResumido 
      Height          =   375
      Left            =   135
      TabIndex        =   10
      Top             =   1515
      Width           =   2415
      _Version        =   65536
      _ExtentX        =   4260
      _ExtentY        =   661
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.24
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.CheckBox ChkResumido 
         Caption         =   "Resumido"
         Height          =   210
         Left            =   270
         TabIndex        =   11
         Top             =   75
         Width           =   1965
      End
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   4470
      TabIndex        =   7
      Top             =   1515
      Width           =   1035
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   375
      Left            =   3330
      TabIndex        =   6
      Top             =   1515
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
      Top             =   75
      Width           =   5355
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   975
         TabIndex        =   8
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
         Format          =   57606145
         CurrentDate     =   37455
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3255
         TabIndex        =   9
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
         Format          =   57606145
         CurrentDate     =   37455
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         Height          =   195
         Left            =   2715
         TabIndex        =   3
         Top             =   345
         Width           =   495
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Início:"
         Height          =   195
         Left            =   435
         TabIndex        =   2
         Top             =   345
         Width           =   495
      End
   End
   Begin MSAdodcLib.Adodc DatFornecedor 
      Height          =   330
      Left            =   180
      Top             =   750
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
      Bindings        =   "FrmRelCCFornec.frx":2AFA
      Height          =   315
      Left            =   1170
      TabIndex        =   1
      Top             =   1035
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
      Left            =   5145
      TabIndex        =   5
      Top             =   1020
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
      MouseIcon       =   "FrmRelCCFornec.frx":2B16
      Picture         =   "FrmRelCCFornec.frx":2F68
   End
   Begin VB.Label LblNomeFantasia 
      Alignment       =   1  'Right Justify
      Caption         =   "Fornecedor:"
      Height          =   225
      Left            =   30
      TabIndex        =   4
      Top             =   1080
      Width           =   1110
   End
End
Attribute VB_Name = "FrmRelCCFornec"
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
  FraPeriodo.Caption = "Período (Vencimento/Pagamento)"
  CmdLimpar.Visible = False
  CboFornecedor.Width = 4005
End Sub

Sub SubRelCCFornBComp()
  FrmRelCCFornec.Caption = "Conta Corrente Fornecedor (Base Competência)"
  FraPeriodo.Caption = "Período (Competência)"
  CmdLimpar.Visible = False
  CboFornecedor.Width = 4005
End Sub

Sub SubRelCCAdiant()
  FrmRelCCFornec.Caption = "Conta Corrente Adiantamento Fornecedor"
  CmdLimpar.Visible = False
  CboFornecedor.Width = 4005
End Sub

Sub SubRelDemSaldo()
  FraPeriodo.Visible = False
  LblNomeFantasia.Top = 405
  CboFornecedor.Top = 360
  CmdImprimir.Top = 975
  CmdCancelar.Top = 975
  FrmRelCCFornec.Height = 1830
  FrmRelCCFornec.Caption = "Demonstrativo de Saldo de Fornecedor"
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
End Sub

Private Sub cmdCancelar_Click()
  Unload Me
End Sub

Private Sub cmdImprimir_Click()
  Dim FiltroPeriodo As String
  Dim FiltroSaldoAnt As String
  Dim FiltroForn As String
  Dim xsaldo As Single
  Dim XData As String
  Dim XLT_SQLSALDOANT As String
  Dim XLO_RSSALDOANT As ADODB.Recordset

  FrmRelCCFornec.MousePointer = vbHourglass
  XGT_CONJUNCAO = ""
  XGT_SELECAO = ""
  XLT_SQLSALDOANT = ""
  
  'Verificações
  If (XFormulario = "RelCCAdiant" Or XFormulario = "RelCCFornBComp" Or _
    XFormulario = "RelCCFornBCaixa") And Trim$(CboFornecedor.Text) = "" Then
    MsgBox "O campo 'Fornecedor' é obrigatório!", vbCritical, "ATENÇÃO!"
    CboFornecedor.SetFocus
    FrmRelCCFornec.MousePointer = vbDefault
    Exit Sub
  End If
  
  'Redireciona para a impressão do Rel. CC Fornecedores (Base Competência)
  If XFormulario = "RelCCFornBComp" Then
    funCCFornecedorBComp
    Exit Sub
  End If
  
  'Fornecedor
  If Trim$(CboFornecedor.Text) <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "focl_cd_forncli = " & CboFornecedor.BoundText
    XGT_CONJUNCAO = " AND "
    FiltroForn = "Fornecedor: " & Trim$(CboFornecedor.Text)
  Else
    FiltroForn = "Fornecedor: Geral"
  End If
  
  XLT_SQLSALDOANT = XGT_SELECAO
  
  'Período
  If XFormulario = "RelCCAdiant" Then
    If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
        " AND dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ""
      XGT_CONJUNCAO = " AND "
      FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
    ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ""
      XGT_CONJUNCAO = " AND "
      FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
    ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ""
      XGT_CONJUNCAO = " AND "
      FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "dd/mm/yy")
    Else
      FiltroPeriodo = "Período: Geral"
    End If
  ElseIf XFormulario = "RelCCFornBComp" Or XFormulario = "RelResumoCCForn" Then
    If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "nofi_dt_entrada >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
        " AND nofi_dt_entrada <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ""
      XGT_CONJUNCAO = " AND "
      FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
    ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "nofi_dt_entrada >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ""
      XGT_CONJUNCAO = " AND "
      FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
    ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "nofi_dt_entrada <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ""
      XGT_CONJUNCAO = " AND "
      FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "dd/mm/yy")
    Else
      FiltroPeriodo = "Período: Geral"
    End If
  ElseIf XFormulario = "RelCCFornBCaixa" Then
    If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "dupl_dt_vencimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
        " AND dupl_dt_vencimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ""
      XGT_CONJUNCAO = " AND "
      FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
    ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "dupl_dt_vencimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ""
      XGT_CONJUNCAO = " AND "
      FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
    ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "dupl_dt_vencimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ""
      XGT_CONJUNCAO = " AND "
      FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "dd/mm/yy")
    Else
      FiltroPeriodo = "Período: Geral"
    End If
  End If
  
  'Saldo Anterior
  If XFormulario = "RelCCFornBComp" Then
    If Not IsNull(dtpInicio.Value) Then
      XLT_SQLSALDOANT = XLT_SQLSALDOANT & XGT_CONJUNCAO & _
        "nofi_dt_entrada < " & FunNuloData(dtpInicio.Value, NomeSgbd)
    Else
      XLT_SQLSALDOANT = "nofi_nr_fatura = -1"
    End If
  End If
          
  'Filtra a empresa Ativa
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa = " & CStr(PCodEmpresa)
  
  'Abre os recordsets e verifica se eles possuem dados
  If XFormulario = "RelCCFornBComp" Then
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute( _
      "SELECT * FROM ConsFINFornComp WHERE " & XGT_SELECAO & _
      " ORDER BY nofi_nr_fatura, dupl_vl_valor DESC")
    Set XLO_RSSALDOANT = ConexaoRelatorio.Execute( _
      "SELECT * FROM ConsFINFornComp WHERE " & XLT_SQLSALDOANT)
  Else
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute( _
      "SELECT * FROM ConsFINRelFornecedor WHERE " & XGT_SELECAO)
  End If
  If XGO_RSRELATORIO.EOF Then
    MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
    FrmRelCCFornec.MousePointer = vbDefault
    Exit Sub
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Calculo do Saldo Anterior
  FiltroSaldoAnt = ""
  xsaldo = 0
  If (Not IsNull(dtpInicio.Value)) Then
    If XFormulario = "RelCCAdiant" Then
      XData = dtpInicio.Value
      If CboFornecedor.Text <> "" Then
        FiltroSaldoAnt = " AND dupl_dt_pagrec < '" & Format$(dtpInicio.Value, "mm/dd/yyyy") & "' AND focl_cd_forncli = '" & CboFornecedor.BoundText & "'"
      Else
        FiltroSaldoAnt = " AND dupl_dt_pagrec < '" & Format$(dtpInicio.Value, "mm/dd/yyyy") & "'"
      End If

        Dim ResTotal As Object
        Dim ResAdiant As Object
        SubQOpenRecordset ResTotal, "SELECT sum(dupl_vl_valor) as Adiantamento FROM ConsFINRelFornecedor WHERE (ConsFINRelFornecedor.tido_tx_adiantamento='1' or ConsFINRelFornecedor.tido_tx_sigla='REST')  and ConsFINRelFornecedor.dupl_tx_debcred='D' and ConsFINRelFornecedor.dupl_tx_status='R' " & FiltroSaldoAnt, Estatico
        xsaldo = FunNuloVal(ResTotal!Adiantamento)
        SubQOpenRecordset ResAdiant, "SELECT sum(dupl_vl_valor) as Descontos FROM ConsFINRelFornecedor WHERE (tido_tx_sigla='DEV'  or tido_tx_prestcontas='1' or desc_tx_tipo = 'DA') and tido_tx_sigla<>'REST' and dupl_tx_status='R'   " & FiltroSaldoAnt, Estatico
        xsaldo = xsaldo - FunNuloVal(ResAdiant!Descontos)
        ResTotal.Close
        ResAdiant.Close
    End If
  End If
  
  'Carrega os relatórios
  If XFormulario = "RelDemSaldo" Then
    FrmVisRelatorios.Caption = "Demonstrativo de Saldo de Fornecedores"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\Relsaldofornec.rpt")
  ElseIf XFormulario = "RelCCAdiant" Then
    FrmVisRelatorios.Caption = "Conta Corrente Adiantamento a Fornecedores"
    If ChkResumido.Value = 1 Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\Relccadiantfornecresumido.rpt")
    Else
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\Relccadiantfornec.rpt")
    End If
  ElseIf XFormulario = "RelCCFornBComp" Then
    FrmVisRelatorios.Caption = "Conta Corrente Fornecedores (Base Competência)"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelCCFornecBComp.rpt")
  ElseIf XFormulario = "RelCCFornBCaixa" Then
    FrmVisRelatorios.Caption = "Conta Corrente Fornecedores (Base Caixa)"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelCCFornecBCaixa.rpt")
  ElseIf XFormulario = "RelResumoCCForn" Then
    FrmVisRelatorios.Caption = "Resumo Conta Corrente Fornecedores"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelResumoCCFornec.rpt")
  End If
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    If XFormulario <> "RelResumoCCForn" Then
      .GetItemByName("Fornecedor").Text = Chr(34) + FiltroForn + Chr(34)
    End If
    If (XFormulario = "RelCCFornBComp") Or (XFormulario = "RelResumoCCForn") Then
      .GetItemByName("Periodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
    End If
    If XFormulario = "RelCCAdiant" Then
      .GetItemByName("Periodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
      .GetItemByName("SaldoAnterior").Text = Chr(34) + Format$(xsaldo, "Standard") + Chr(34)
      .GetItemByName("Data").Text = Chr(34) + XData + Chr(34)
    End If
    .GetItemByName("Codigo").Text = PCodEmpresa
  End With
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  If XFormulario = "RelCCFornBComp" Then
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_RSSALDOANT, "SaldoAnt"
  End If
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
  FrmRelCCFornec.MousePointer = vbDefault
  
End Sub

Private Function funCCFornecedorBComp()
  Dim FiltroPeriodo As String
  Dim XLT_SQLSALDOANT As String
  Dim XLO_RSSALDOANT As ADODB.Recordset
    
  FrmRelCCFornec.MousePointer = vbHourglass
  XGT_CONJUNCAO = ""
  XGT_SELECAO = ""
  XLT_SQLSALDOANT = ""
  
  'Fornecedor
  If CboFornecedor.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "focl_cd_forncli = " & CboFornecedor.BoundText
    XGT_CONJUNCAO = " AND "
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
    XLT_SQLSALDOANT = XLT_SQLSALDOANT & XGT_CONJUNCAO & _
    "dtentrada < " & FunNuloData(dtpInicio.Value, NomeSgbd)
  Else
    XLT_SQLSALDOANT = "nofi_nr_fatura = -1"
  End If
          
  'Filtra a empresa Ativa
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa = " & CStr(PCodEmpresa)
  
  'Abre os recordsets e verifica se eles possuem dados
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute( _
    "SELECT * FROM ConsFINFornComp WHERE " & XGT_SELECAO & _
    " ORDER BY nofi_nr_fatura, valorParcela DESC")
  Set XLO_RSSALDOANT = ConexaoRelatorio.Execute( _
    "SELECT * FROM ConsFINFornComp WHERE " & XLT_SQLSALDOANT)

  If XGO_RSRELATORIO.EOF Then
    MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
    Me.MousePointer = vbDefault
    Exit Function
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
    .GetItemByName("Periodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
    .GetItemByName("Codigo").Text = PCodEmpresa
  End With
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_RSSALDOANT, "SaldoAnt"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
  
  Me.MousePointer = vbDefault
End Function
