VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form FrmRelVerificacaoMensal 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Verificação Mensal"
   ClientHeight    =   9840
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   11145
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9840
   ScaleWidth      =   11145
   ShowInTaskbar   =   0   'False
   Begin VB.CheckBox chkAcompanhamentoLucratividade 
      Caption         =   "Acompanhamento de Lucratividade"
      Enabled         =   0   'False
      Height          =   255
      Left            =   240
      TabIndex        =   31
      Top             =   2040
      Value           =   1  'Checked
      Width           =   3015
   End
   Begin VB.CheckBox chkOrcadoxRealizado 
      Caption         =   "Orçado x Realizado "
      Enabled         =   0   'False
      Height          =   375
      Left            =   240
      TabIndex        =   30
      Top             =   6600
      Value           =   1  'Checked
      Width           =   1815
   End
   Begin Threed.SSFrame SSFrame 
      Height          =   1575
      Left            =   120
      TabIndex        =   26
      Top             =   6960
      Width           =   3735
      _Version        =   65536
      _ExtentX        =   6588
      _ExtentY        =   2778
      _StockProps     =   14
      Caption         =   "Por Centro de Resultado"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.CheckBox ChkDemonstrativosPorCentroResultado 
         Caption         =   "Dem. Custo Por Centro de Resultado"
         Enabled         =   0   'False
         Height          =   255
         Left            =   120
         TabIndex        =   29
         Top             =   360
         Value           =   1  'Checked
         Width           =   3255
      End
      Begin VB.CheckBox chkAcompanhamentoLucratividadeCentroResultado 
         Caption         =   "Acompanhamento de Lucratividade"
         Enabled         =   0   'False
         Height          =   255
         Left            =   120
         TabIndex        =   28
         Top             =   720
         Value           =   1  'Checked
         Width           =   3015
      End
      Begin VB.CheckBox chkOrcadoxRealizadoCentroResultado 
         Caption         =   "Orçado x Realizado "
         Enabled         =   0   'False
         Height          =   375
         Left            =   120
         TabIndex        =   27
         Top             =   1050
         Value           =   1  'Checked
         Width           =   1815
      End
   End
   Begin VB.CommandButton CmdMarcarTodos 
      Caption         =   "Marcar Todos"
      Height          =   375
      Left            =   4320
      TabIndex        =   25
      Top             =   8880
      Width           =   1275
   End
   Begin VB.CommandButton CmdLimparTodos 
      Caption         =   "Limpar Todos"
      Height          =   375
      Left            =   5760
      TabIndex        =   24
      Top             =   8880
      Width           =   1275
   End
   Begin VB.ListBox lsbCR 
      Height          =   7935
      Left            =   4320
      Style           =   1  'Checkbox
      TabIndex        =   22
      Top             =   480
      Width           =   6615
   End
   Begin VB.Frame frmRegime 
      Caption         =   "Regime"
      Height          =   615
      Left            =   120
      TabIndex        =   19
      Top             =   8640
      Width           =   3735
      Begin VB.OptionButton optRegimeCompetencia 
         Caption         =   "Competência"
         Height          =   255
         Left            =   1680
         TabIndex        =   21
         Top             =   240
         Width           =   1455
      End
      Begin VB.OptionButton optRegimeCaixa 
         Caption         =   "Caixa"
         Height          =   255
         Left            =   360
         TabIndex        =   20
         Top             =   240
         Value           =   -1  'True
         Width           =   975
      End
   End
   Begin VB.CheckBox chkFaturamentoEstado 
      Caption         =   "Faturamento Por Estado"
      Enabled         =   0   'False
      Height          =   255
      Left            =   240
      TabIndex        =   18
      Top             =   5160
      Value           =   1  'Checked
      Width           =   3615
   End
   Begin VB.CheckBox chkFaturamentoEmitidoAnteriorRecebidoAtual 
      Caption         =   "Faturamento emitido em meses anteriores e recebido no mês atual "
      Enabled         =   0   'False
      Height          =   375
      Left            =   240
      TabIndex        =   17
      Top             =   4320
      Value           =   1  'Checked
      Width           =   3615
   End
   Begin VB.TextBox txtFatorFaturamentoLiquido 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   2040
      TabIndex        =   15
      Top             =   1440
      Width           =   1785
   End
   Begin VB.CheckBox chkQuadroMensalCR 
      Caption         =   "Quadro Mensal CR"
      Enabled         =   0   'False
      Height          =   375
      Left            =   240
      TabIndex        =   14
      Top             =   3120
      Value           =   1  'Checked
      Width           =   1815
   End
   Begin VB.CheckBox chkQuadroMensal 
      Caption         =   "Quadro Mensal"
      Enabled         =   0   'False
      Height          =   375
      Left            =   240
      TabIndex        =   13
      Top             =   3480
      Value           =   1  'Checked
      Width           =   1575
   End
   Begin VB.CheckBox chkFaturamentoTotalRecebidoMes 
      Caption         =   "Faturamento total recebido no mês"
      Enabled         =   0   'False
      Height          =   255
      Left            =   240
      TabIndex        =   12
      Top             =   4800
      Value           =   1  'Checked
      Width           =   2895
   End
   Begin VB.CheckBox chkFaturamentoEmitidoMesRecebidoApos 
      Caption         =   "Faturamento emitido no mês e recebido após"
      Enabled         =   0   'False
      Height          =   255
      Left            =   240
      TabIndex        =   11
      Top             =   3960
      Value           =   1  'Checked
      Width           =   3615
   End
   Begin VB.OptionButton optExportar 
      Caption         =   "Exportar"
      Height          =   255
      Left            =   1920
      TabIndex        =   10
      Top             =   120
      Width           =   1335
   End
   Begin VB.OptionButton optImprimir 
      Caption         =   "Imprimir"
      Height          =   255
      Left            =   240
      TabIndex        =   9
      Top             =   120
      Value           =   -1  'True
      Width           =   1335
   End
   Begin VB.CheckBox chkDemonstrativoCustoRateio 
      Caption         =   "Dem. Custo Rateio"
      Enabled         =   0   'False
      Height          =   255
      Left            =   240
      TabIndex        =   8
      Top             =   2760
      Value           =   1  'Checked
      Width           =   2775
   End
   Begin VB.CheckBox chkDemonstrativoCustoAnalitico 
      Caption         =   "Dem. Custo Analítico Geral"
      Enabled         =   0   'False
      Height          =   255
      Left            =   240
      TabIndex        =   7
      Top             =   5880
      Value           =   1  'Checked
      Width           =   2775
   End
   Begin VB.CheckBox chkDemonstrativoCustoSintetico 
      Caption         =   "Dem. Custo Sintético Geral"
      Enabled         =   0   'False
      Height          =   255
      Left            =   240
      TabIndex        =   6
      Top             =   5520
      Value           =   1  'Checked
      Width           =   2775
   End
   Begin VB.CheckBox chkCapitalGiro 
      Caption         =   "Capital de Giro"
      Enabled         =   0   'False
      Height          =   255
      Left            =   240
      TabIndex        =   5
      Top             =   2400
      Value           =   1  'Checked
      Width           =   1935
   End
   Begin VB.CheckBox chkVerificacaoMensal 
      Caption         =   "Verificação Mensal"
      Enabled         =   0   'False
      Height          =   255
      Left            =   240
      TabIndex        =   4
      Top             =   6240
      Value           =   1  'Checked
      Width           =   1815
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
      Height          =   765
      Left            =   240
      TabIndex        =   0
      Top             =   480
      Width           =   3570
      Begin MSComCtl2.DTPicker dtpPeriodo 
         Height          =   315
         Left            =   1080
         TabIndex        =   1
         Top             =   300
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MM/yyyy"
         Format          =   64684035
         CurrentDate     =   40742.7886342593
      End
      Begin VB.Label LblInicio 
         Alignment       =   1  'Right Justify
         Caption         =   "Início:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   540
         TabIndex        =   2
         Top             =   345
         Width           =   495
      End
   End
   Begin MSAdodcLib.Adodc DatBanco 
      Height          =   330
      Left            =   240
      Top             =   9360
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
      Caption         =   "DatBanco"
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
   Begin MSAdodcLib.Adodc DatCR 
      Height          =   330
      Left            =   2760
      Top             =   9360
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
      Caption         =   "DatCR"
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
   Begin VB.CommandButton CmdExecutar 
      Caption         =   "Imprimir..."
      Height          =   375
      Left            =   9720
      TabIndex        =   3
      Top             =   8880
      Width           =   1275
   End
   Begin VB.Label lblCR 
      Caption         =   "Centros de Resultado:"
      Height          =   255
      Left            =   4320
      TabIndex        =   23
      Top             =   120
      Width           =   6420
   End
   Begin VB.Label lblFatorFaturamentoLiquido 
      Caption         =   "Fator Faturamento Líquido:"
      Height          =   375
      Left            =   240
      TabIndex        =   16
      Top             =   1440
      Width           =   1695
   End
End
Attribute VB_Name = "FrmRelVerificacaoMensal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim FiltroStatus As String, FiltroPeriodo As String, FiltroMoeda As String, FiltroCCusto As String, FiltroEmissao As String, FiltroCompetencia As String, FiltroIdentificador As String, FiltroTitulo As String, FiltroAcumulado As String, FiltroPA As String, FiltroCCorrente As String
Private Const BIF_RETURNONLYFSDIRS = 1
Private Const BIF_DONTGOBELOWDOMAIN = 2
Private Const MAX_PATH = 260

Private Declare Function SHBrowseForFolder Lib "shell32" (lpbi As BrowseInfo) As Long

Private Declare Function SHGetPathFromIDList Lib "shell32" (ByVal pidList As Long, ByVal lpBuffer As String) As Long

Private Declare Function lstrcat Lib "kernel32" Alias "lstrcatA" (ByVal lpString1 As String, ByVal lpString2 As String) As Long

Private Type BrowseInfo
   hWndOwner As Long
   pIDLRoot As Long
   pszDisplayName As Long
   lpszTitle As Long
   ulFlags As Long
   lpfnCallback As Long
   lParam As Long
   iImage As Long
End Type


Private Const COMPETENCIAATUAL_PAGODEPOIS = 1
Private Const COMPETENCIAANTERIORES_PAGOCOMPETENCIAATUAL = 2
Private Const PAGOMESATUALBASECAIXA = 3
Private Const FATURAMENTOPORESTADO = 4



Private Sub SubPreparaRelatorio(XLO_CRRELATORIO As CRAXDRT.Report, XLT_SELECAO As String)
  Dim XLP_IMPRESSORA As Printer
  
  'Faz a seleção dos registros
  If XLT_SELECAO <> "" Then
    XLO_CRRELATORIO.RecordSelectionFormula = XLT_SELECAO
  End If
  
  'Configura a página de acordo com as configurações da impressora atual
  Set XLP_IMPRESSORA = Printer
  If XFormulario <> "RelDAM" Then
    If XLO_CRRELATORIO.PaperSize <> crPaperA4 Then
      If XLP_IMPRESSORA.PaperSize = vbPRPSA4 Then
        XLO_CRRELATORIO.PaperSize = crPaperA4
        'Corrigindo as margens para relatório feito em Carta
        'Paisagem
        If XLO_CRRELATORIO.PaperOrientation = crLandscape Then
          XLO_CRRELATORIO.LeftMargin = 1475
          XLO_CRRELATORIO.RightMargin = 1190
        'Retrato
        Else
          If XLO_CRRELATORIO.LeftMargin > 280 Then
            XLO_CRRELATORIO.LeftMargin = XLO_CRRELATORIO.LeftMargin - 280
          End If
          If (XLO_CRRELATORIO.RightMargin > 56) Then
            XLO_CRRELATORIO.RightMargin = XLO_CRRELATORIO.RightMargin - 56
          End If
        End If
      Else
        XLO_CRRELATORIO.PaperSize = crPaperLetter
      End If
    End If
  End If
  
  'Verifica as diferenças entre as tabelas do banco e do relatório e atualiza
  XLO_CRRELATORIO.Database.Verify
End Sub

Private Sub Imprimir()
 Dim FiltroPeriodo As String         'Filtro do Período que será apresentado no Relatório
    Dim XLO_RS As ADODB.Recordset
    Dim XLD_INSS As Double
    Dim XLD_IRPJ As Double
    Dim XLD_COFINS As Double
    Dim XLD_PIS As Double
    Dim XLD_CPP As Double
    Dim XLD_SIMPLESNACIONAL As String
    
    Dim XLD_CSLL As Double
    Dim XLS_DATAINICIO As String
    Dim XLS_DATAFIM As String
        
    Me.MousePointer = vbHourglass
    
    XGT_SELECAO = ""
    
    FiltroPeriodo = "Período: " & Format(dtpPeriodo, "MM/yyyy")
                                    
    XLS_DATAINICIO = CDate("01/" & Format(dtpPeriodo.Value, "MM/YYYY"))
    XLS_DATAFIM = DateAdd("d", -1, DateAdd("m", 1, CDate("01/" & Format(dtpPeriodo.Value, "MM/YYYY"))))
    XLS_DATAINICIO = FunNuloData(XLS_DATAINICIO, NomeSgbd)
    XLS_DATAFIM = FunNuloData(XLS_DATAFIM, NomeSgbd)
    
    XGT_SQL = _
        "select top 1 prov_vl_inss from " & _
        "provisao " & _
        "inner join notasfiscais on notasfiscais.nofi_nr_provisao = provisao.nofi_nr_provisao " & _
        "where " & _
        "not prov_vl_inss is null " & _
        "and notasfiscais.nofi_dt_emissao between  " & XLS_DATAINICIO & " and " & XLS_DATAFIM & " " & _
        "and empr_cd_empresa = " & PCodEmpresa
                
    SubQOpenRecordset XLO_RS, XGT_SQL, Estatico
    If Not XLO_RS.EOF And Not XLO_RS.BOF Then
        XLD_INSS = XLO_RS!prov_vl_inss
    End If
    XLO_RS.Close
    
    XGT_SQL = "SELECT empr_vl_IRPJ, empr_vl_CSLL, empr_vl_COFINS, empr_vl_PIS, empr_vl_CPP, empr_tx_simplesnacional FROM EMPRESAS WHERE EMPR_CD_EMPRESA = " & PCodEmpresa
    SubQOpenRecordset XLO_RS, XGT_SQL, Estatico
    If Not XLO_RS.EOF And Not XLO_RS.BOF Then
        XLD_IRPJ = XLO_RS!empr_vl_IRPJ
        XLD_CSLL = XLO_RS!empr_vl_CSLL
        XLD_COFINS = XLO_RS!empr_vl_COFINS
        XLD_PIS = XLO_RS!empr_vl_PIS
        XLD_CPP = IIf(IsNull(XLO_RS!empr_vl_CPP), 0, XLO_RS!empr_vl_CPP)
        XLD_SIMPLESNACIONAL = XLO_RS!empr_tx_simplesnacional
    End If
    XLO_RS.Close
    Set XLO_RS = Nothing
    
    
    DatCR.Recordset.MoveFirst
    Dim XLT_CR As String
    Dim XLI_I As Integer
    For XLI_I = 0 To lsbCR.ListCount - 1
        If lsbCR.Selected(XLI_I) Then
              XLT_CR = XLT_CR & RTrim(LTrim(Split(lsbCR.List(XLI_I), "-")(0))) & ","
              
              If lsbCR.SelCount = 1 Then
                 DatCR.Recordset.Move (XLI_I)
              End If
        End If
            
    Next XLI_I
 
    If (XLT_CR <> "") Then
        XLT_CR = Mid(XLT_CR, 1, Len(XLT_CR) - 1)
    End If
    
    
    If (XLD_SIMPLESNACIONAL = "S") Then
        'XGT_SELECAO = "EXEC pr_sel_verificacaomensalSuperSimples @mes = " & FunNuloData(dtpPeriodo.Value, NomeSgbd) & ", @contasalario = 340, @decimoterceiro = 343, @ferias = 345, @inss = 341, @fgts = 342, @irpj = 412, @cofins = 395, @csll = 409, @Iss = 414, @pis = 394, @empresa = " & CStr(PCodEmpresa) & ", @aliquotaIRPJ = " & Replace(CStr(XLD_IRPJ), ",", ".") & ", @aliquotaCSLL = " & Replace(CStr(XLD_CSLL), ",", ".") & ",@aliquotaPIS = " & Replace(CStr(XLD_PIS), ",", ".") & ", @aliquotaCOFINS = " & Replace(CStr(XLD_COFINS), ",", ".") & ", @aliquotaCPP = " & Replace(CStr(XLD_CPP), ",", ".") & ", @crs = '" & XLT_CR & "'"
        XGT_SELECAO = "EXEC pr_sel_verificacaomensalSuperSimples @mes = " & FunNuloData(dtpPeriodo.Value, NomeSgbd) & ", @contasalario = 919, @decimoterceiro = 922, @ferias = 924, @inss = 920, @fgts = 921, @irpj = 978, @cofins = 968, @csll = 976, @Iss = 979, @pis = 967, @empresa = " & CStr(PCodEmpresa) & ", @aliquotaIRPJ = " & Replace(CStr(XLD_IRPJ), ",", ".") & ", @aliquotaCSLL = " & Replace(CStr(XLD_CSLL), ",", ".") & ",@aliquotaPIS = " & Replace(CStr(XLD_PIS), ",", ".") & ", @aliquotaCOFINS = " & Replace(CStr(XLD_COFINS), ",", ".") & ", @aliquotaCPP = " & Replace(CStr(XLD_CPP), ",", ".") & ", @crs = '" & XLT_CR & "'"
    Else
        XGT_SELECAO = "EXEC pr_sel_verificacaomensal @mes = " & FunNuloData(dtpPeriodo.Value, NomeSgbd) & _
            ", @contaSalarioCusto = 1997" & _
            ", @decimoTerceiroCusto = 1985" & _
            ", @feriasCusto = 1986" & _
            ", @inssCusto = 1983" & _
            ", @fgtsCusto = 1984" & _
            ", @irpjCusto = 412" & _
            ", @cofinsCusto = 395" & _
            ", @csllCusto = 409" & _
            ", @IssCusto = 6486" & _
            ", @pisCusto = 394" & _
            ", @contaSalarioDespesa = 340" & _
            ", @decimoTerceiroDespesa = 343" & _
            ", @feriasDespesa = 345" & _
            ", @inssDespesa = 341" & _
            ", @fgtsDespesa = 342" & _
            ", @irpjDespesa = 412" & _
            ", @cofinsDespesa = 395" & _
            ", @csllDespesa = 409" & _
            ", @IssDespesa = 6486" & _
            ", @pisDespesa = 394"
        XGT_SELECAO = XGT_SELECAO & _
            ", @empresa = " & CStr(PCodEmpresa) & _
            ", @aliquotaIRPJ = " & Replace(CStr(XLD_IRPJ), ",", ".") & _
            ", @aliquotaCSLL = " & Replace(CStr(XLD_CSLL), ",", ".") & _
            ", @crs = '" & XLT_CR & "'" & _
            ", @competencia = " & IIf(optRegimeCaixa.Value, "0", "1")
    End If
    
    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(XGT_SELECAO)
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        FrmRelTransfBancaria.MousePointer = vbDefault
        Exit Sub
    End If
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas where empr_cd_empresa = " & CStr(PCodEmpresa))
    
    'Carrega os relatórios
    FrmVisRelatorios.Caption = "Relação de Transferências Bancárias"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelVerificacaoMensal.rpt")
            
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
    
    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("FiltroPeriodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
        .GetItemByName("CodEmpresa").Text = Chr(34) & PCodEmpresa & Chr(34)
        .GetItemByName("INSS").Text = Chr(34) & XLD_INSS & Chr(34)
        .GetItemByName("IRPJ").Text = Chr(34) & XLD_IRPJ & Chr(34)
        If (XLD_SIMPLESNACIONAL = "S") Then
            .GetItemByName("COFINS").Text = Chr(34) & XLD_COFINS & Chr(34)
            .GetItemByName("PIS").Text = Chr(34) & XLD_PIS & Chr(34)
        End If
        .GetItemByName("CSLL").Text = Chr(34) & XLD_CSLL & Chr(34)
        
        .GetItemByName("CPP").Text = Chr(34) & XLD_CPP & Chr(34)
        
    End With
    XGR_RELATORIO.ParameterFields.GetItemByName("SuperSimples").AddCurrentValue (XLD_SIMPLESNACIONAL)
   
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    Me.MousePointer = vbDefault
End Sub

Private Sub Exportar()
  'Opens a Browse Folders Dialog Box that displays the
    'directories in your computer
    Dim lpIDList As Long ' Declare Varibles
    Dim sBuffer As String
    Dim szTitle As String
    Dim tBrowseInfo As BrowseInfo
    
 
        
    Me.MousePointer = vbHourglass
    szTitle = "Escolha um diretório"
      
    ' Text to appear in the the gray area under the title bar
    ' telling you what to do
    
    With tBrowseInfo
       .hWndOwner = Me.hwnd ' Owner Form
       .lpszTitle = lstrcat(szTitle, "")
       .ulFlags = BIF_RETURNONLYFSDIRS
    End With
    
    lpIDList = SHBrowseForFolder(tBrowseInfo)
    
    If (lpIDList) Then
       sBuffer = Space(MAX_PATH)
       SHGetPathFromIDList lpIDList, sBuffer
       sBuffer = Left(sBuffer, InStr(sBuffer, vbNullChar) - 1)
    End If
    
    sBuffer = sBuffer & "\"
    
    If (optRegimeCompetencia.Value) Then
        If chkAcompanhamentoLucratividade.Value = 1 Then AcompanhamentoLucratividade sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-01-LUCRATIVIDADE REAL BASE COMPETENCIA.pdf", 0, "", "", ""
    Else
        If chkAcompanhamentoLucratividade.Value = 1 Then AcompanhamentoLucratividade sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-01-LUCRATIVIDADE REAL BASE CAIXA.pdf", 0, "", "", ""
    End If
    
    If chkCapitalGiro.Value = 1 Then CapitalGiro sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-02-CAPITAL DE GIRO.pdf"
    If chkDemonstrativoCustoRateio.Value = 1 Then DemonstrativoCustoRateio sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-03-DC RATEIO.pdf"
    If chkQuadroMensalCR.Value = 1 Then QuadroMensalCR sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-04-DC QUADRO MENSAL CR.pdf"
    If chkQuadroMensal.Value = 1 Then QuadroMensal sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-05-DC QUADRO MENSAL.pdf"
    
    'If chkFaturamentoEmitidoMesRecebidoApos.Value = 1 Then FaturamentoCompetencia sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-06-FAT COMPETENCIA ATUAL PAGO APOS.pdf", CInt(COMPETENCIAATUAL_PAGODEPOIS)
    'If chkFaturamentoEmitidoAnteriorRecebidoAtual.Value = 1 Then FaturamentoCompetencia sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-07-FAT COMPETENCIA ANTERIOR PAGO COMPETENCIA.pdf", CInt(COMPETENCIAANTERIORES_PAGOCOMPETENCIAATUAL)
    
    If chkFaturamentoEmitidoMesRecebidoApos.Value = 1 Then FaturamentoCompetencia sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-06-FAT EMISSAO ATUAL PAGO APOS BASE COMPETENCIA.pdf", CInt(COMPETENCIAATUAL_PAGODEPOIS)
    If chkFaturamentoEmitidoAnteriorRecebidoAtual.Value = 1 Then FaturamentoCompetencia sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-07-FAT EMISSAO ANTERIOR PAGO EMISSAO BASE COMPETENCIA.pdf", CInt(COMPETENCIAANTERIORES_PAGOCOMPETENCIAATUAL)
    
    If chkFaturamentoTotalRecebidoMes.Value = 1 Then FaturamentoCaixa sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-08-FAT TOTAL MES BASE CAIXA.pdf", CInt(PAGOMESATUALBASECAIXA)
    If chkFaturamentoEstado.Value = 1 Then FaturamentoCaixa sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-09-FAT POR ESTADO BASE CAIXA.pdf", CInt(FATURAMENTOPORESTADO)
    
    If (optRegimeCaixa.Value) Then
        If chkDemonstrativoCustoSintetico.Value = 1 Then DemonstrativoCustoPorCaixa sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-10-DC SINTETICO.pdf", False, "", "", ""
        If chkDemonstrativoCustoAnalitico.Value = 1 Then DemonstrativoCustoPorCaixa sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-11-DC ANALITICO.pdf", True, "", "", ""
    Else
        FiltroTitulo = "Demonstrativo de Custo por C. Custo Bruto (Competencia) - Sintético"
        If chkDemonstrativoCustoSintetico.Value = 1 Then DemonstrativoCustoPorCompetencia sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-10-DC SINTETICO.pdf", "PC", "S", "", "", "", "PC"
        FiltroTitulo = "Demonstrativo de Custo por C. Custo Bruto (Competencia) - Analítico"
        If chkDemonstrativoCustoAnalitico.Value = 1 Then DemonstrativoCustoPorCompetencia sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-11-DC ANALITICO.pdf", "PC", "A", "", "", "", "PC"
    End If
    
    If chkOrcadoxRealizado.Value = 1 Then OrcadoVersusRealizado sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-12-ORCADO X REALIZADO.pdf", 0, "", ""
    If chkVerificacaoMensal.Value = 1 Then VerificaoMensal sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-13-VERIFICACAO MENSAL.pdf"
    
    Dim i As Integer
    i = 14
    
    DatCR.Recordset.MoveFirst
    Dim XLI_I As Integer
    For XLI_I = 0 To lsbCR.ListCount - 1
        
        If lsbCR.Selected(XLI_I) Then
            'XLT_CR = XLT_CR & RTrim(LTrim(Split(lsbCR.List(XLI_I), "-")(0))) & ","
            If ChkDemonstrativosPorCentroResultado.Value = 1 Then
                If (optRegimeCaixa.Value) Then
                    DemonstrativoCustoPorCaixa sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-" & Format(i, "0#") & "-" & DatCR.Recordset("cere_cd_estruturado") & "-" & Replace(Replace(DatCR.Recordset("cere_tx_descricao"), "/", "-"), ":", "") & "-DC SINTETICO.pdf", False, DatCR.Recordset("cere_cd_EstrutSM"), DatCR.Recordset("cere_cd_estruturado"), DatCR.Recordset("cere_tx_descricao")
                Else
                    FiltroTitulo = "Demonstrativo de Custo por C. Custo Bruto (Competencia) - Sintético"
                    DemonstrativoCustoPorCompetencia sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-" & Format(i, "0#") & "-" & DatCR.Recordset("cere_cd_estruturado") & "-" & Replace(Replace(DatCR.Recordset("cere_tx_descricao"), "/", "-"), ":", "") & "-DC SINTETICO.pdf", "CR", "S", DatCR.Recordset("cere_cd_EstrutSM"), DatCR.Recordset("cere_cd_estruturado"), DatCR.Recordset("cere_tx_descricao"), "PC"
                End If
                i = i + 1
                    
                If (optRegimeCaixa.Value) Then
                    DemonstrativoCustoPorCaixa sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-" & Format(i, "0#") & "-" & DatCR.Recordset("cere_cd_estruturado") & "-" & Replace(Replace(DatCR.Recordset("cere_tx_descricao"), "/", "-"), ":", "") & "-DC ANALITICO.pdf", True, DatCR.Recordset("cere_cd_EstrutSM"), DatCR.Recordset("cere_cd_estruturado"), DatCR.Recordset("cere_tx_descricao")
                Else
                    FiltroTitulo = "Demonstrativo de Custo por C. Custo Bruto (Competencia) - Analítico"
                    DemonstrativoCustoPorCompetencia sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-" & Format(i, "0#") & "-" & DatCR.Recordset("cere_cd_estruturado") & "-" & Replace(Replace(DatCR.Recordset("cere_tx_descricao"), "/", "-"), ":", "") & "-DC ANALITICO.pdf", "CR", "A", DatCR.Recordset("cere_cd_EstrutSM"), DatCR.Recordset("cere_cd_estruturado"), DatCR.Recordset("cere_tx_descricao"), "PC"
                End If
                
                i = i + 1
                
            End If
            
            If chkAcompanhamentoLucratividadeCentroResultado.Value = 1 Then
                If (optRegimeCompetencia.Value) Then
                    AcompanhamentoLucratividade sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-" & Format(i, "0#") & "-" & DatCR.Recordset("cere_cd_estruturado") & "-" & Replace(Replace(DatCR.Recordset("cere_tx_descricao"), "/", "-"), ":", "") & "-LUCRATIVIDADE REAL.pdf", CInt(DatCR.Recordset("cere_cd_Pcr")), CStr(DatCR.Recordset("cere_cd_estruturado")), CStr(DatCR.Recordset("cere_tx_descricao")), dtpPeriodo.Value
                Else
                    AcompanhamentoLucratividade sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-" & Format(i, "0#") & "-" & DatCR.Recordset("cere_cd_estruturado") & "-" & Replace(Replace(DatCR.Recordset("cere_tx_descricao"), "/", "-"), ":", "") & "-LUCRATIVIDADE REAL.pdf", CInt(DatCR.Recordset("cere_cd_Pcr")), CStr(DatCR.Recordset("cere_cd_estruturado")), CStr(DatCR.Recordset("cere_tx_descricao")), IIf(Not IsNull(DatCR.Recordset("cofa_dt_inicio")), DatCR.Recordset("cofa_dt_inicio"), "")
                End If
            End If
            
            i = i + 1
            
            If chkOrcadoxRealizadoCentroResultado.Value = 1 Then
                OrcadoVersusRealizado sBuffer & Format(dtpPeriodo.Value, "yyyy_MM") & "-" & Format(i, "0#") & "-" & DatCR.Recordset("cere_cd_estruturado") & "-" & Replace(Replace(DatCR.Recordset("cere_tx_descricao"), "/", "-"), ":", "") & "-ORCADO X REALIZADO.pdf", CInt(DatCR.Recordset("cere_cd_Pcr")), CStr(DatCR.Recordset("cere_cd_estruturado")), CStr(DatCR.Recordset("cere_tx_descricao"))
            End If
            
            i = i + 1
        End If
    DatCR.Recordset.MoveNext
    Next XLI_I
  
    
    Me.MousePointer = vbDefault
    MsgBox "Operação efetuada com sucesso", vbInformation, "Informação"
End Sub

Public Sub FaturamentoCaixa(ByVal path As String, ByVal Tipo As Integer)
   Dim FiltroStatus As String
  Dim FiltroPeriodo As String
  
  Dim XLI_STATUS As Integer
  Dim XLT_FILTRO As String
  Dim XLT_STATUS As String
    
    
    Dim XLD_INICIOPAGAMENTO As Date
    Dim XLD_FIMPAGAMENTO As Date
    
    Set XGR_RELATORIO = Nothing
    XGT_SELECAO = ""
  
    
    XLD_INICIOPAGAMENTO = CDate("01/" & Format(dtpPeriodo.Value, "MM/yyyy"))
    XLD_FIMPAGAMENTO = DateAdd("d", -1, DateAdd("m", 1, XLD_INICIOPAGAMENTO))
    
    Me.MousePointer = vbHourglass
     XGT_CONJUNCAO = ""
     XGT_SELECAO = ""
     XGT_SELECAO = ""
    
    'identificador
    FiltroIdentificador = "Identificador: Geral"
     
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "ConsFATRelatorios.dupl_dt_pagrec >= " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & _
        " AND ConsFATRelatorios.dupl_dt_pagrec <= " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd)
        
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Pag.: " & Format$(XLD_INICIOPAGAMENTO, "dd/mm/yy") & " a " & Format$(XLD_FIMPAGAMENTO, "dd/mm/yy")
     
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATRelatorios.dupl_tx_status = 'R'"
    FiltroStatus = "Status: Realizado"
    
    'Filtra a empresa Ativa
    XGT_CONJUNCAO = " AND "
    XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFATRelatorios.empr_cd_empresa = " & CStr(PCodEmpresa)

    ' Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas where empr_cd_empresa = " & CStr(PCodEmpresa))
     

    'Ordenação
     XGT_SELECAO = XGT_SELECAO + " ORDER BY dupl_dt_PagRec"
     Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFATRelatorios WHERE " & XGT_SELECAO)
    
    If Not XGO_RSRELATORIO.EOF Then
    
        If (Tipo = PAGOMESATUALBASECAIXA) Then
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(Replace(App.path, "QualiFin", "Qualifats") + "\Relatorios\RelFaturamentoCaixa.rpt")
        ElseIf (Tipo = FATURAMENTOPORESTADO) Then
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(Replace(App.path, "QualiFin", "Qualifats") + "\Relatorios\RelFaturamentoCaixaEstado.rpt")
        End If
        
        'Passa o recordset para o relatório
        XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
      
        'Ativa os Relatórios
        With XGR_RELATORIO.FormulaFields
            .GetItemByName("AgruparMes").Text = Chr(34) & "1" & Chr(34)
            .GetItemByName("CodEmpresa").Text = PCodEmpresa
            .GetItemByName("FiltroStatus").Text = Chr(34) & FiltroStatus & Chr(34)
            .GetItemByName("FiltroPeriodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
            .GetItemByName("FiltroPcr").Text = Chr(34) & "Centro de Custo: Geral" & Chr(34)
        End With
    
        FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
      
        SubPreparaRelatorio XGR_RELATORIO, ""
    
        XGR_RELATORIO.EnableParameterPrompting = False
        XGR_RELATORIO.ExportOptions.FormatType = crEFTPortableDocFormat
        XGR_RELATORIO.ExportOptions.DestinationType = crEDTDiskFile
        XGR_RELATORIO.ExportOptions.PDFExportAllPages = True
        XGR_RELATORIO.ExportOptions.DiskFileName = path
        XGR_RELATORIO.Export (False)

    End If
End Sub


Public Sub FaturamentoCompetencia(ByVal path As String, ByVal Tipo As Integer)
 Dim FiltroForn As String
  Dim FiltroStatus As String  'Armazenar filtro do status p/ relatório
  Dim FiltroPeriodo As String
  Dim FiltroPeriodoPagamento As String
  Dim XLI_STATUS As Integer
  Dim XLT_FILTRO As String
  Dim XLT_STATUS As String
    
    
    Dim XLD_INICIOPAGAMENTO As Date
    Dim XLD_FIMPAGAMENTO As Date
    
    Set XGR_RELATORIO = Nothing
    XGT_SELECAO = ""
  
    
    XLD_INICIOPAGAMENTO = CDate("01/" & Format(dtpPeriodo.Value, "MM/yyyy"))
    XLD_FIMPAGAMENTO = DateAdd("d", -1, DateAdd("m", 1, XLD_INICIOPAGAMENTO))
    
    Me.MousePointer = vbHourglass
     XGT_CONJUNCAO = ""
     XGT_SELECAO = ""
     XGT_SELECAO = "focl_tx_Classe = 'C' AND ConsFATSFaturamento.tido_tx_sigla = 'NFFS' "
    
    'Fornecedor
    FiltroForn = "Fornecedor: Geral"
   
     

   
    'identificador
    FiltroIdentificador = "Identificador: Geral"
    
'    If (Tipo = COMPETENCIAATUAL_PAGODEPOIS) Then
'
'        XGT_CONJUNCAO = " AND "
'        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
'            "ConsFATSFaturamento.nofi_dt_entrada >= " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & _
'            " AND ConsFATSFaturamento.nofi_dt_entrada <= " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd)
'
'        XGT_CONJUNCAO = " AND "
'
'        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATSFaturamento.dupl_dt_pagrec > " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd)
'
'        XGT_CONJUNCAO = " AND "
'
'        FiltroPeriodo = "Comp.: " & Format$(XLD_INICIOPAGAMENTO, "dd/mm/yy") & " a " & Format$(XLD_FIMPAGAMENTO, "dd/mm/yy")
'        FiltroPeriodoPagamento = "Pag.: A partir de " & Format$(DateAdd("d", 1, XLD_FIMPAGAMENTO), "dd/mm/yy")
'    ElseIf (Tipo = COMPETENCIAANTERIORES_PAGOCOMPETENCIAATUAL) Then
'
'        XGT_CONJUNCAO = " AND "
'        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATSFaturamento.nofi_dt_entrada < " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd)
'
'        XGT_CONJUNCAO = " AND "
'
'        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
'         "(ConsFATSFaturamento.dupl_dt_pagrec >= " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & " AND ConsFATSFaturamento.dupl_dt_pagrec <= " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd) & ") "
'        XGT_CONJUNCAO = " AND "
'
'        FiltroPeriodo = "Comp.: Até a " & Format$(DateAdd("d", -1, XLD_INICIOPAGAMENTO), "dd/mm/yy")
'        FiltroPeriodoPagamento = "Pag.: " & Format$(XLD_INICIOPAGAMENTO, "dd/mm/yy") & " a " & Format$(XLD_FIMPAGAMENTO, "dd/mm/yy")
'    End If

    'Emissão
    If (Tipo = COMPETENCIAATUAL_PAGODEPOIS) Then

        XGT_CONJUNCAO = " AND "
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "ConsFATSFaturamento.nofi_dt_emissao >= " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & _
            " AND ConsFATSFaturamento.nofi_dt_emissao <= " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd)

        XGT_CONJUNCAO = " AND "

        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATSFaturamento.dupl_dt_pagrec > " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd)

        XGT_CONJUNCAO = " AND "

        FiltroPeriodo = "Emissão: " & Format$(XLD_INICIOPAGAMENTO, "dd/mm/yy") & " a " & Format$(XLD_FIMPAGAMENTO, "dd/mm/yy")
        FiltroPeriodoPagamento = "Pag.: A partir de " & Format$(DateAdd("d", 1, XLD_FIMPAGAMENTO), "dd/mm/yy")
    ElseIf (Tipo = COMPETENCIAANTERIORES_PAGOCOMPETENCIAATUAL) Then

        XGT_CONJUNCAO = " AND "
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATSFaturamento.nofi_dt_emissao < " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd)

        XGT_CONJUNCAO = " AND "

        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
         "(ConsFATSFaturamento.dupl_dt_pagrec >= " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & " AND ConsFATSFaturamento.dupl_dt_pagrec <= " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd) & ") "
        XGT_CONJUNCAO = " AND "

        FiltroPeriodo = "Emissão.: Até a " & Format$(DateAdd("d", -1, XLD_INICIOPAGAMENTO), "dd/mm/yy")
        FiltroPeriodoPagamento = "Pag.: " & Format$(XLD_INICIOPAGAMENTO, "dd/mm/yy") & " a " & Format$(XLD_FIMPAGAMENTO, "dd/mm/yy")
    End If
    
     
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATSFaturamento.nofi_tx_status not  in ('X4', 'X5', 'Z')"
    FiltroStatus = "Status: Exceto cancelados"
    
    'Filtra a empresa Ativa
    XGT_CONJUNCAO = " AND "
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATSFaturamento.empr_cd_empresa = " & CStr(PCodEmpresa)

    ' Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas where empr_cd_empresa = " & CStr(PCodEmpresa))
     

    'Ordenação
     XGT_SELECAO = XGT_SELECAO + " ORDER BY nofi_dt_entrada"
     Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFATSFaturamento WHERE " & XGT_SELECAO)
    
    If Not XGO_RSRELATORIO.EOF Then
    
        'Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(Replace(App.path, "QualiFin", "Qualifats") + "\Relatorios\RelFaturamentoComp.rpt")
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(Replace(App.path, "QualiFin", "Qualifats") + "\Relatorios\RelFaturamentoEmissao.rpt")
        
    
        'Passa o recordset para o relatório
        XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
      
        'Ativa os Relatórios
        With XGR_RELATORIO.FormulaFields
            .GetItemByName("CodEmpresa").Text = PCodEmpresa
            .GetItemByName("FiltroStatus").Text = Chr(34) & FiltroStatus & Chr(34)
            If (FiltroPeriodoPagamento <> "") Then
                .GetItemByName("FiltroPeriodo").Text = Chr(34) & FiltroPeriodo & "-" & FiltroPeriodoPagamento & Chr(34)
            Else
                .GetItemByName("FiltroPeriodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
            End If
            .GetItemByName("FiltroIdentificador").Text = Chr(34) + FiltroIdentificador + Chr(34)

        End With
    
        FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
      
        SubPreparaRelatorio XGR_RELATORIO, ""
    
        XGR_RELATORIO.EnableParameterPrompting = False
        XGR_RELATORIO.ExportOptions.FormatType = crEFTPortableDocFormat
        XGR_RELATORIO.ExportOptions.DestinationType = crEDTDiskFile
        XGR_RELATORIO.ExportOptions.PDFExportAllPages = True
        XGR_RELATORIO.ExportOptions.DiskFileName = path
        XGR_RELATORIO.Export (False)


    End If
End Sub


Public Sub CapitalGiro(ByVal path As String)

    Set XGR_RELATORIO = Nothing

    Me.MousePointer = vbHourglass
    Dim FiltroStatus As String, FiltroPeriodo As String
    Dim FiltroBanco As String, FiltroConcilia As String
    Dim XStatus As String
    Dim XLO_RSSALDOANT As ADODB.Recordset
    Dim XLO_RSCCORRENTE As ADODB.Recordset
    Dim XLO_RSEMPRESA As ADODB.Recordset ' Declaração em 11/08/08 - Patrícia.
  
    Dim XLD_INICIOPAGAMENTO As Date
    Dim XLD_FIMPAGAMENTO As Date
    Set XGR_RELATORIO = Nothing
       
    XGT_SELECAO = ""
  
    XGT_SELECAO = "EXEC pr_sel_CapitalGiro @empresa = " & CStr(PCodEmpresa) & ", "
     
    
    XLD_INICIOPAGAMENTO = CDate("01/" & Format(dtpPeriodo.Value, "MM/yyyy"))
    XLD_FIMPAGAMENTO = DateAdd("d", -1, DateAdd("m", 1, XLD_INICIOPAGAMENTO))
    
    XGT_SELECAO = XGT_SELECAO & "@iniciopagamento = " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & ", @fimpagamento = " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd) & ", "
    FiltroPeriodo = "Pag.: " & Format$(XLD_INICIOPAGAMENTO, "dd/mm/yy") & " a " & Format$(XLD_FIMPAGAMENTO, "dd/mm/yy")

    
    'Status
    XStatus = "R;"
    XGT_SELECAO = XGT_SELECAO & "@status = '" & XStatus & "',"
    
   
    FiltroStatus = "Status: Realizado"
    
    
    'Conciliação
    XGT_SELECAO = XGT_SELECAO & "@conciliado = 1, "
    XGT_SELECAO = XGT_SELECAO & "@naoconciliado = 1, "
    FiltroConcilia = "Conciliado e Não Conciliado"
    
    DatBanco.Recordset.MoveFirst
   
    Dim XLT_CONTAS As String
    Dim XLI_I As Integer
    XLT_CONTAS = ""
    
    DatBanco.Recordset.MoveFirst
    While Not DatBanco.Recordset.EOF
    
        XLT_CONTAS = XLT_CONTAS & DatBanco.Recordset.Fields("coco_cd_codigo") & ";"
    
        DatBanco.Recordset.MoveNext
    Wend
    
    XGT_SELECAO = XGT_SELECAO & "@contas = '" & XLT_CONTAS & "', "
    FiltroBanco = "Banco, Agência e Conta: Diversos"
    
    XGT_SELECAO = XGT_SELECAO & "@apenassaldo = 1, "
    XGT_SELECAO = XGT_SELECAO & "@apenascontascorrentes = 1, "
    XGT_SELECAO = XGT_SELECAO & "@apenascontasprovisao = 1, "
    
    XGT_SELECAO = XGT_SELECAO & "@emissaoretencao = " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & ", "
    
    XGT_SELECAO = XGT_SELECAO & "@tipodocDistribuicao = 132"
    
    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(XGT_SELECAO)
    If Not XGO_RSRELATORIO.EOF Then
        
        Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & CStr(PCodEmpresa))
        
        'Abre os relatórios
      
        
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelCapitalGiro.rpt")
        
        XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
    
      
        'Ativa os Relatórios
      
        With XGR_RELATORIO.FormulaFields
          .GetItemByName("Periodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
          .GetItemByName("Banco").Text = Chr(34) & FiltroBanco & Chr(34)
          .GetItemByName("TituloSaldoAnoAnterior").Text = Chr(34) & "SALDO EM 31/12/" & CStr(Year(XLD_INICIOPAGAMENTO) - 1) & ":" & Chr(34)
          .GetItemByName("TituloSaldoUltimoDiaPeriodo").Text = Chr(34) & "SALDO EM " & Format(XLD_FIMPAGAMENTO, "dd/MM/yyyy") & ":" & Chr(34)
          .GetItemByName("Concilia").Text = Chr(34) & FiltroConcilia & Chr(34)
          .GetItemByName("Status").Text = Chr(34) & FiltroStatus & Chr(34)
          .GetItemByName("CodEmpresa").Text = Chr(34) & CStr(PCodEmpresa) & Chr(34)
        End With
      
        FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
        
        ' Text to appear in the the gray area under the title bar
        ' telling you what to do
        
        SubPreparaRelatorio XGR_RELATORIO, ""
        
        XGR_RELATORIO.EnableParameterPrompting = False
        XGR_RELATORIO.ExportOptions.FormatType = crEFTPortableDocFormat
        XGR_RELATORIO.ExportOptions.DestinationType = crEDTDiskFile
        XGR_RELATORIO.ExportOptions.PDFExportAllPages = True
        XGR_RELATORIO.ExportOptions.DiskFileName = path
        XGR_RELATORIO.Export (False)

    End If

End Sub



Public Sub DemonstrativoCustoRateio(ByVal path As String)
  Dim XLT_FiltroPeriodo As String, _
    XLT_FiltroMoeda As String, _
    XLT_FiltroCCusto  As String, _
    XLT_FiltroTitulo As String, _
    XLT_FiltroIdentificador As String, _
    XLT_FiltroPContas As String, _
    XLT_FILTROACUMULADO As String
  Dim XLO_COMANDO As New ADODB.Command        'Comando para stored procedure
  
  Set XGR_RELATORIO = Nothing
  Me.MousePointer = vbHourglass
   Dim XLD_INICIOPAGAMENTO As Date
    Dim XLD_FIMPAGAMENTO As Date
       
    XGT_SELECAO = ""
    
    XLD_INICIOPAGAMENTO = CDate("01/" & Format(dtpPeriodo.Value, "MM/yyyy"))
    XLD_FIMPAGAMENTO = DateAdd("d", -1, DateAdd("m", 1, XLD_INICIOPAGAMENTO))
    
  With XLO_COMANDO
    .CommandText = "sp_ORCRelCustosRateio"
    .CommandType = adCmdStoredProc
    Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
    'Cria automaticamente todos os parâmetros dentro do objeto Comando
    .Parameters.Refresh
  End With
  
  'Filtro da data
  XLO_COMANDO.Parameters(1).Value = XLD_INICIOPAGAMENTO
  XLO_COMANDO.Parameters(2).Value = XLD_FIMPAGAMENTO
  XLT_FiltroPeriodo = "De " & Format(XLD_INICIOPAGAMENTO, "dd/MM/yyyy") & " até " & Format(XLD_FIMPAGAMENTO, "dd/MM/yyyy")
    
  'Identificador
    XLO_COMANDO.Parameters(3).Value = ""
    XLT_FiltroIdentificador = "Identificador: Geral"
  
    XLO_COMANDO.Parameters(4).Value = 0
    XLT_FiltroMoeda = "Moeda: Real"
  
  'Codigo da empresa
  XLO_COMANDO.Parameters(5).Value = PCodEmpresa
  
    'Abre o recordset
    Set XGO_RSRELATORIO = XLO_COMANDO.Execute
    If Not XGO_RSRELATORIO.EOF Then
            Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas where empr_cd_empresa =  " & CStr(PCodEmpresa))
            
            'Carrega o relatório
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(Replace(App.path, "QualiFin", "QualiOrc") + "\Relatorios\RelDemCustos_Rateio.rpt")
            
            'Passa o recordset para o relatório
            XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
            
            'Ativa os Relatórios
            With XGR_RELATORIO.FormulaFields
              .GetItemByName("FiltroPeriodo").Text = Chr(34) + XLT_FiltroPeriodo + Chr(34)
              .GetItemByName("FiltroIdentificador").Text = Chr(34) + XLT_FiltroIdentificador + Chr(34)
              .GetItemByName("FiltroMoeda").Text = Chr(34) + XLT_FiltroMoeda + Chr(34)
              .GetItemByName("CodEmpresa").Text = PCodEmpresa
            End With
            FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
              
            
            
             SubPreparaRelatorio XGR_RELATORIO, ""
              
              XGR_RELATORIO.EnableParameterPrompting = False
              XGR_RELATORIO.ExportOptions.FormatType = crEFTPortableDocFormat
              XGR_RELATORIO.ExportOptions.DestinationType = crEDTDiskFile
              XGR_RELATORIO.ExportOptions.PDFExportAllPages = True
              XGR_RELATORIO.ExportOptions.DiskFileName = path
              XGR_RELATORIO.Export (False)
      
    End If
End Sub



Private Sub DemonstrativoCustoPorCompetencia(ByVal path As String, XLT_TIPOGRUPO As String, XLT_TIPOREL As String, ByVal estruturadocrsm As String, ByVal EstruturadoCr As String, ByVal DescricaoCr As String, XLT_TIPOPLANO As String)
  
    Dim ConRelDem As StructRelDem
    Dim XLT_CONSULTA As String
    Dim XFO_SUBRELATORIO As ADODB.Recordset
    Dim XLD_INICIOPAGAMENTO As Date
    Dim XLD_FIMPAGAMENTO As Date
    
    FiltroIdentificador = "Identificador: Geral"
    FiltroCCorrente = "Conta Corrente: Geral"
    FiltroMoeda = "Moeda: Geral"
    FiltroPeriodo = "Período: Geral"
    FiltroStatus = "Status: Geral"
    
    XLD_INICIOPAGAMENTO = CDate("01/" & Format(dtpPeriodo.Value, "MM/yyyy"))
    XLD_FIMPAGAMENTO = DateAdd("d", -1, DateAdd("m", 1, XLD_INICIOPAGAMENTO))
    
    XLT_CONSULTA = "ConsFINDemFinCompBruto"
    XGT_SELECAO = XLT_CONSULTA & ".empr_cd_empresa = " & PCodEmpresa
    
    XGT_SELECAO = XGT_SELECAO & " AND DTENTRADA BETWEEN " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & " AND " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd)
    FiltroCompetencia = "Competência: " & Format$(XLD_INICIOPAGAMENTO, "dd/mm/yy") & " a " & Format$(XLD_FIMPAGAMENTO, "dd/mm/yy")

    XGT_SELECAO = XGT_SELECAO & " AND (STATUS = 'C' or STATUS = 'R')"
    FiltroStatus = "Status: Compromissado e Realizado"
    
    If XLT_TIPOGRUPO = "CR" Then
        XGT_SELECAO = XGT_SELECAO & " AND CentroResultados.cere_cd_EstrutSM LIKE '" & estruturadocrsm & "%'"
        FiltroCCusto = "Centro de Custo: " & EstruturadoCr & " - " & DescricaoCr
    End If
    
    'Preenche a estrutura que será passada por parametro para criar a consulta
    With ConRelDem
        .TipoPlano = "PC"
        .TipoRel = "S"
        .Agrupamento = XLT_TIPOGRUPO
        .ConsultaBase = XLT_CONSULTA
        .Selecao = XGT_SELECAO
        .TemIndexador = False
    End With
    
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & CStr(PCodEmpresa))
  
    'Abre o recordset do relatório. Parte sintética:
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(funSQLRelDemCustos(ConRelDem))
    'Verifica se o recordset possui registros
    If Not XGO_RSRELATORIO.EOF Then
                
        'Abre o recordset do relatório. Parte analítica:
        If XLT_TIPOREL = "A" Then
            ConRelDem.TipoRel = "A"
            Set XFO_SUBRELATORIO = ConexaoRelatorio.Execute(funSQLRelDemCustos(ConRelDem))
        End If
        
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelDemCustoCR_Acum.rpt")
        XGR_RELATORIO.FormulaFields.GetItemByName("FiltroCCusto").Text = Chr(34) + FiltroCCusto + Chr(34)
        
        'Passa os parâmetros e filtros
        With XGR_RELATORIO.FormulaFields
            .GetItemByName("CodEmpresa").Text = PCodEmpresa
            .GetItemByName("Titulo").Text = Chr(34) & FiltroTitulo & Chr(34)
            .GetItemByName("FiltroEmissao").Text = Chr(34) + FiltroCompetencia + Chr(34)
            .GetItemByName("FiltroIdentificador").Text = Chr(34) + FiltroIdentificador + Chr(34)
            .GetItemByName("FiltroCCorrente").Text = Chr(34) + FiltroCCorrente + Chr(34)
            .GetItemByName("FiltroMoeda").Text = Chr(34) + FiltroMoeda + Chr(34)
            .GetItemByName("FiltroPeriodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
            .GetItemByName("FiltroStatus").Text = Chr(34) + FiltroStatus + Chr(34)
            .GetItemByName("FTipoPlano").Text = Chr(34) + XLT_TIPOPLANO + Chr(34)
            .GetItemByName("FTipoRel").Text = Chr(34) + XLT_TIPOREL + Chr(34)
            .GetItemByName("FNivel").Text = Chr(34) + "SINTETICO" + Chr(34)
            .GetItemByName("TemIndexador").Text = ConRelDem.TemIndexador
        End With
      
        'Passa o recordset para o relatório
        XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
        
        If XLT_TIPOREL = "A" Then
            FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XFO_SUBRELATORIO, "Analitico"
        End If
        
        FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
        
        SubPreparaRelatorio XGR_RELATORIO, ""
        
        XGR_RELATORIO.EnableParameterPrompting = False
        XGR_RELATORIO.ExportOptions.FormatType = crEFTPortableDocFormat
        XGR_RELATORIO.ExportOptions.DestinationType = crEDTDiskFile
        XGR_RELATORIO.ExportOptions.PDFExportAllPages = True
        XGR_RELATORIO.ExportOptions.DiskFileName = path
        XGR_RELATORIO.Export (False)
    End If
End Sub


Public Sub DemonstrativoCustoPorCaixa(ByVal path As String, ByVal analitico As Boolean, ByVal estruturadocrsm As String, ByVal EstruturadoCr As String, ByVal DescricaoCr As String)
    Dim XLT_FiltroPeriodo As String, _
      XLT_FiltroMoeda As String, _
      XLT_FiltroCCusto  As String, _
      XLT_FiltroTitulo As String, _
      XLT_FiltroIdentificador As String, _
      XLT_FiltroPContas As String
    
    Dim XLO_COMANDO As New ADODB.Command        'Comando para stored procedure
    Dim XLD_INICIOPAGAMENTO As Date
    Dim XLD_FIMPAGAMENTO As Date
    
    
    
    Me.MousePointer = vbHourglass
    Set XGR_RELATORIO = Nothing
    XGT_SELECAO = ""
    
    XLD_INICIOPAGAMENTO = CDate("01/" & Format(dtpPeriodo.Value, "MM/yyyy"))
    XLD_FIMPAGAMENTO = DateAdd("d", -1, DateAdd("m", 1, XLD_INICIOPAGAMENTO))
    
    XLO_COMANDO.Parameters.Refresh
    
  
    With XLO_COMANDO
        .CommandText = "sp_ORCRelCustos_Mensal"
        .CommandType = adCmdStoredProc
        Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
        'Cria automaticamente todos os parâmetros dentro do objeto Comando
        .Parameters.Refresh
    End With

    'Filtro da data
    XLO_COMANDO.Parameters(1).Value = XLD_INICIOPAGAMENTO
    XLO_COMANDO.Parameters(2).Value = XLD_FIMPAGAMENTO
    XLT_FiltroPeriodo = "De " & XLD_INICIOPAGAMENTO & " até " & XLD_FIMPAGAMENTO
  
    XLO_COMANDO.Parameters(3).Value = "0"
    XLO_COMANDO.Parameters(4).Value = "a"
    XLT_FiltroPContas = "Plano de Contas: Geral"
   
    'Centro Custos
    '  If CboPcr.Text <> "" Then
    '    DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
    '    XLO_COMANDO.Parameters(5).Value = DatPcr.Recordset.Fields("cere_cd_EstrutSM").Value
    '    XLT_FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado").Value + _
    '      " - " + DatPcr.Recordset.Fields("cere_tx_descricao").Value
    '  Else
    XLO_COMANDO.Parameters(5).Value = estruturadocrsm
    If (estruturadocrsm <> "") Then
        XLT_FiltroCCusto = "Centro de Custo: " & EstruturadoCr & " " & DescricaoCr
    Else
        XLT_FiltroCCusto = "Centro de Custo: Geral"
    End If
    

    'Identificador
    XLO_COMANDO.Parameters(6).Value = ""
    XLT_FiltroIdentificador = "Identificador: Geral"
  
    XLO_COMANDO.Parameters(7).Value = 0
    XLT_FiltroMoeda = "Moeda: Real"

    'Codigo da empresa
    XLO_COMANDO.Parameters(8).Value = PCodEmpresa

    'Tipo do relatório (analítico / sintético)
    If analitico = True Then
        XLO_COMANDO.Parameters(9).Value = "A"
        XLT_FiltroTitulo = "Demonstrativo de Custos Analítico Mensal"
    Else
        XLO_COMANDO.Parameters(9).Value = "S"
        XLT_FiltroTitulo = "Demonstrativo de Custos Sintético Mensal"
    End If
  
    'Filtro de Plano Contábil
    XLO_COMANDO.Parameters(10).Value = "PC"
    'Filtro do Plano Alternativo
    XLO_COMANDO.Parameters(11).Value = 0
    
    'Abre o recordset
    Set XGO_RSRELATORIO = XLO_COMANDO.Execute
    If Not XGO_RSRELATORIO.EOF Then
        
          Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
        
          'Carrega o relatório
          If analitico = True Then
              Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(Replace(App.path, "QualiFin", "QualiOrc") + "\Relatorios\RelDemCustos_Mensal_Analitico_ExibeCR.rpt")
          Else
              Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(Replace(App.path, "QualiFin", "QualiOrc") + "\Relatorios\RelDemCustos_Mensal_Sintetico.rpt")
          End If
        
          'Passa o recordset para o relatório
          XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
        
          'Ativa os Relatórios
          With XGR_RELATORIO.FormulaFields
              .GetItemByName("Titulo").Text = Chr(34) + XLT_FiltroTitulo + Chr(34)
              .GetItemByName("FiltroPeriodo").Text = Chr(34) + XLT_FiltroPeriodo + Chr(34)
              .GetItemByName("FiltroCC").Text = Chr(34) + XLT_FiltroCCusto + Chr(34)
              .GetItemByName("FiltroIdentificador").Text = Chr(34) + XLT_FiltroIdentificador + Chr(34)
              .GetItemByName("FiltroMoeda").Text = Chr(34) + XLT_FiltroMoeda + Chr(34)
              .GetItemByName("FiltroPA").Text = Chr(34) + "" + Chr(34)
              .GetItemByName("CodEmpresa").Text = PCodEmpresa
              .GetItemByName("FTipo").Text = Chr(34) + XLO_COMANDO.Parameters(10).Value + Chr(34)
              .GetItemByName("FResultado").Text = Chr(34) + Trim(Str(1)) + Chr(34)
          End With
          FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
          
          SubPreparaRelatorio XGR_RELATORIO, ""
          
          XGR_RELATORIO.EnableParameterPrompting = False
          XGR_RELATORIO.ExportOptions.FormatType = crEFTPortableDocFormat
          XGR_RELATORIO.ExportOptions.DestinationType = crEDTDiskFile
          XGR_RELATORIO.ExportOptions.PDFExportAllPages = True
          XGR_RELATORIO.ExportOptions.DiskFileName = path
          XGR_RELATORIO.Export (False)
      
    End If
End Sub


Public Sub VerificaoMensal(ByVal path As String)
    Dim FiltroPeriodo As String         'Filtro do Período que será apresentado no Relatório
    Dim XLO_RS As ADODB.Recordset
    Dim XLD_INSS As Double
    Dim XLD_IRPJ As Double
    Dim XLD_COFINS As Double
    Dim XLD_PIS As Double
    Dim XLD_CPP As Double
    Dim XLD_SIMPLESNACIONAL As String
    Dim XLD_CSLL As Double
    Dim XLD_INICIOPAGAMENTO As Date
    Dim XLD_FIMPAGAMENTO As Date
    Dim XLS_DATAINICIO As Date
    Dim XLS_DATAFIM As Date
    
    Set XGR_RELATORIO = Nothing
    Me.MousePointer = vbHourglass
    
    XGT_SELECAO = ""
    
    FiltroPeriodo = "Período: " & Format(dtpPeriodo, "MM/yyyy")
                                    
    XLS_DATAINICIO = CDate("01/" & Format(dtpPeriodo.Value, "MM/YYYY"))
    XLS_DATAFIM = DateAdd("d", -1, DateAdd("m", 1, CDate("01/" & Format(dtpPeriodo.Value, "MM/YYYY"))))
    
    XGT_SQL = _
        "select top 1 prov_vl_inss from " & _
        "provisao " & _
        "inner join notasfiscais on notasfiscais.nofi_nr_provisao = provisao.nofi_nr_provisao " & _
        "where " & _
        "not prov_vl_inss is null " & _
        "and notasfiscais.nofi_dt_emissao between  " & FunNuloData(XLS_DATAINICIO, NomeSgbd) & " and " & FunNuloData(XLS_DATAFIM, NomeSgbd) & " " & _
        "and empr_cd_empresa = " & PCodEmpresa
                
    SubQOpenRecordset XLO_RS, XGT_SQL, Estatico
    If Not XLO_RS.EOF And Not XLO_RS.BOF Then
        XLD_INSS = XLO_RS!prov_vl_inss
    End If
    XLO_RS.Close
    
    XGT_SQL = "SELECT empr_vl_IRPJ, empr_vl_CSLL, empr_vl_COFINS, empr_vl_PIS, empr_vl_CPP, empr_tx_simplesnacional FROM EMPRESAS WHERE EMPR_CD_EMPRESA = " & PCodEmpresa
    SubQOpenRecordset XLO_RS, XGT_SQL, Estatico
    If Not XLO_RS.EOF And Not XLO_RS.BOF Then
        XLD_IRPJ = XLO_RS!empr_vl_IRPJ
        XLD_CSLL = XLO_RS!empr_vl_CSLL
        XLD_COFINS = XLO_RS!empr_vl_COFINS
        XLD_PIS = XLO_RS!empr_vl_PIS
        XLD_CPP = IIf(IsNull(XLO_RS!empr_vl_CPP), 0, XLO_RS!empr_vl_CPP)
        XLD_SIMPLESNACIONAL = XLO_RS!empr_tx_simplesnacional
    End If
    XLO_RS.Close
    Set XLO_RS = Nothing
    
        
        
    DatCR.Recordset.MoveFirst
    Dim XLT_CR As String
    Dim XLI_I As Integer
    For XLI_I = 0 To lsbCR.ListCount - 1
        If lsbCR.Selected(XLI_I) Then
              XLT_CR = XLT_CR & RTrim(LTrim(Split(lsbCR.List(XLI_I), "-")(0))) & ","
              
              If lsbCR.SelCount = 1 Then
                 DatCR.Recordset.Move (XLI_I)
              End If
        End If
            
    Next XLI_I
 
    If (XLT_CR <> "") Then
        XLT_CR = Mid(XLT_CR, 1, Len(XLT_CR) - 1)
    End If
    
    If (XLD_SIMPLESNACIONAL = "S") Then
        XGT_SELECAO = "EXEC pr_sel_verificacaomensalSuperSimples @mes = " & FunNuloData(dtpPeriodo.Value, NomeSgbd) & ", @contasalario = 340, @decimoterceiro = 343, @ferias = 345, @inss = 341, @fgts = 342, @irpj = 412, @cofins = 395, @csll = 409, @Iss = 414, @pis = 394, @empresa = " & CStr(PCodEmpresa) & ", @aliquotaIRPJ = " & Replace(CStr(XLD_IRPJ), ",", ".") & ", @aliquotaCSLL = " & Replace(CStr(XLD_CSLL), ",", ".") & ",@aliquotaPIS = " & Replace(CStr(XLD_PIS), ",", ".") & ", @aliquotaCOFINS = " & Replace(CStr(XLD_COFINS), ",", ".") & ", @aliquotaCPP = " & Replace(CStr(XLD_CPP), ",", ".") & ", @crs = '" & XLT_CR & "'"
    Else
        'XGT_SELECAO = "EXEC pr_sel_verificacaomensal @mes = " & FunNuloData(dtpPeriodo.Value, NomeSgbd) & ", @contasalario = 340, @decimoterceiro = 343, @ferias = 345, @inss = 341, @fgts = 342, @irpj = 412, @cofins = 395, @csll = 409, @Iss = 414, @pis = 394, @empresa = " & CStr(PCodEmpresa) & ", @aliquotaIRPJ = " & Replace(CStr(XLD_IRPJ), ",", ".") & ", @aliquotaCSLL = " & Replace(CStr(XLD_CSLL), ",", ".") & ", @crs = '" & XLT_CR & "'"
        XGT_SELECAO = "EXEC pr_sel_verificacaomensal @mes = " & FunNuloData(dtpPeriodo.Value, NomeSgbd) & _
            ", @contaSalarioCusto = 1997" & _
            ", @decimoTerceiroCusto = 1985" & _
            ", @feriasCusto = 1986" & _
            ", @inssCusto = 1983" & _
            ", @fgtsCusto = 1984" & _
            ", @irpjCusto = 412" & _
            ", @cofinsCusto = 395" & _
            ", @csllCusto = 409" & _
            ", @IssCusto = 6486" & _
            ", @pisCusto = 394" & _
            ", @contaSalarioDespesa = 340" & _
            ", @decimoTerceiroDespesa = 343" & _
            ", @feriasDespesa = 345" & _
            ", @inssDespesa = 341" & _
            ", @fgtsDespesa = 342" & _
            ", @irpjDespesa = 412" & _
            ", @cofinsDespesa = 395" & _
            ", @csllDespesa = 409" & _
            ", @IssDespesa = 6486" & _
            ", @pisDespesa = 394"
        XGT_SELECAO = XGT_SELECAO & _
            ", @empresa = " & CStr(PCodEmpresa) & _
            ", @aliquotaIRPJ = " & Replace(CStr(XLD_IRPJ), ",", ".") & _
            ", @aliquotaCSLL = " & Replace(CStr(XLD_CSLL), ",", ".") & _
            ", @crs = '" & XLT_CR & "'" & _
            ", @competencia = " & IIf(optRegimeCaixa.Value, "0", "1")
    End If
    
    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(XGT_SELECAO)
    If Not XGO_RSRELATORIO.EOF Then
            
            Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas where empr_cd_empresa = " & CStr(PCodEmpresa))
            
            'Carrega os relatórios
            FrmVisRelatorios.Caption = "Relação de Transferências Bancárias"
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelVerificacaoMensal.rpt")
                    
            'Passa o recordset para o relatório
            XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
            
            'Ativa os Relatórios
            With XGR_RELATORIO.FormulaFields
               .GetItemByName("FiltroPeriodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
                .GetItemByName("CodEmpresa").Text = Chr(34) & PCodEmpresa & Chr(34)
                .GetItemByName("INSS").Text = Chr(34) & XLD_INSS & Chr(34)
                .GetItemByName("IRPJ").Text = Chr(34) & XLD_IRPJ & Chr(34)
                If (XLD_SIMPLESNACIONAL = "S") Then
                    .GetItemByName("COFINS").Text = Chr(34) & XLD_COFINS & Chr(34)
                    .GetItemByName("PIS").Text = Chr(34) & XLD_PIS & Chr(34)
                End If
                .GetItemByName("CSLL").Text = Chr(34) & XLD_CSLL & Chr(34)
                
                .GetItemByName("CPP").Text = Chr(34) & XLD_CPP & Chr(34)
                
                
            End With
            XGR_RELATORIO.ParameterFields.GetItemByName("SuperSimples").AddCurrentValue (XLD_SIMPLESNACIONAL)
            
            FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
            
            ' Text to appear in the the gray area under the title bar
            ' telling you what to do
            
            SubPreparaRelatorio XGR_RELATORIO, ""
            
            XGR_RELATORIO.EnableParameterPrompting = False
            XGR_RELATORIO.ExportOptions.FormatType = crEFTPortableDocFormat
            XGR_RELATORIO.ExportOptions.DestinationType = crEDTDiskFile
            XGR_RELATORIO.ExportOptions.PDFExportAllPages = True
            XGR_RELATORIO.ExportOptions.DiskFileName = path
            XGR_RELATORIO.Export (False)
            
    End If
End Sub


Public Sub AcompanhamentoLucratividade(ByVal path As String, ByVal CodigoCR As Integer, EstruturadoCr As String, DescricaoCr As String, DataInicio As String)
    Dim FiltroPeriodo As String
    Dim FiltroCentroCusto As String
    Dim FiltroStatus As String
    Dim XLT_TITULO As String
    Dim XLO_RSGRAFICO As ADODB.Recordset
    Dim XLD_INICIOPAGAMENTO As Date
    Dim XLD_FIMPAGAMENTO As Date
    Dim XLD_FATORLIQUIDO As Double
    Dim XLT_CONSULTA As String
    Dim Status As String
    Dim XLT_PROVISAO As Integer
    
    XLT_PROVISAO = 0
    
    If DataInicio = "" Then
        XLD_INICIOPAGAMENTO = CDate("01/01/" & Format(dtpPeriodo.Value, "yyyy"))
    ElseIf (optRegimeCompetencia.Value) Then
        XLD_INICIOPAGAMENTO = CDate("01/01/" & Format(dtpPeriodo.Value, "yyyy"))
    Else
        XLD_INICIOPAGAMENTO = DateAdd("m", -2, CDate("01/" & Format$(DataInicio, "MM/YYYY")))
    End If
    
    XLD_FIMPAGAMENTO = DateAdd("d", -1, DateAdd("m", 1, CDate("01/" & Format(dtpPeriodo.Value, "MM/yyyy"))))
  
    If (txtFatorFaturamentoLiquido.Text <> "") Then
        XLD_FATORLIQUIDO = CDbl(txtFatorFaturamentoLiquido.Text)
    Else
        XLD_FATORLIQUIDO = 100
    End If

    Me.MousePointer = vbHourglass
    XGT_SELECAO = ""
    
    FiltroPeriodo = "Período: " & Format$(XLD_INICIOPAGAMENTO, "MM/yy") & " a " & Format$(XLD_FIMPAGAMENTO, "MM/yy")
     
    If Trim$(EstruturadoCr) <> "" Then
      FiltroCentroCusto = "Centro de Custo: " + EstruturadoCr & " - " & DescricaoCr
    Else
      FiltroCentroCusto = "Centro de Custo: Geral"
    End If

    If optRegimeCaixa.Value = True Then
      Status = "dupl_tx_status"
      FiltroStatus = "Status: Realizado"
    Else
      Status = "nofi_tx_status"
      FiltroStatus = "Status: Compromissado e Realizado"
    End If
    
    'Abre os recordsets e verifica se eles possuem dados
    If txtFatorFaturamentoLiquido.Text = "" Then
        If (optRegimeCompetencia.Value) Then
            XLT_TITULO = "Acompanhamento de Lucratividade - Base Comp."
            'XLT_CONSULTA = "ConsFINRelAcompComp"
            If Trim$(EstruturadoCr) <> "" Then
                Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("exec pr_sel_acompanhamentolucratividadeCompetencia " & CStr(PCodEmpresa) & ", " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & ", " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd) & ", " & CStr(CodigoCR) & ", " & Str(XLT_PROVISAO))
            Else
                Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("exec pr_sel_acompanhamentolucratividadeCompetencia  @empresa = " & CStr(PCodEmpresa) & ", @inicio = " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & ", @fim = " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd) & ", @cr = Null, @considerarProvisao = " & Str(XLT_PROVISAO))
            End If
        Else
            XLT_TITULO = "Acompanhamento de Lucratividade - Base Caixa"
            XLT_CONSULTA = "ConsFINRelAcompCaixa"
        End If
        
        If (optRegimeCompetencia.Value) Then
            If Trim$(EstruturadoCr) <> "" Then
                Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("exec pr_sel_acompanhamentolucratividadeCompetencia " & CStr(PCodEmpresa) & ", " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & ", " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd) & ", " & CStr(CodigoCR) & ", " & Str(XLT_PROVISAO))
            Else
                Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("exec pr_sel_acompanhamentolucratividadeCompetencia  @empresa = " & CStr(PCodEmpresa) & ", @inicio = " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & ", @fim = " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd) & ", @cr = Null, @considerarProvisao = " & Str(XLT_PROVISAO))
            End If
        Else
            If Trim$(EstruturadoCr) <> "" Then
                Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM " & XLT_CONSULTA & " WHERE empr_cd_empresa = " & PCodEmpresa & " AND DATA BETWEEN " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & " AND " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd) & " AND " & Status & " IN('C', 'R') AND cere_cd_pcr = " & CStr(CodigoCR))
            Else
                Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM " & XLT_CONSULTA & " WHERE empr_cd_empresa = " & PCodEmpresa & " AND DATA BETWEEN " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & " AND " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd) & " AND " & Status & " IN('C', 'R') ")
            End If
        End If
        
    Else
        If (optRegimeCompetencia.Value) Then
            XLT_TITULO = "Acompanhamento de Lucratividade - Base Comp."
            'XLT_CONSULTA = "ConsFINRelAcompComp"
            
            If Trim$(EstruturadoCr) <> "" Then
                Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("exec pr_sel_acompanhamentolucratividadeCompetencia " & CStr(PCodEmpresa) & ", " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & ", " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd) & ", " & CStr(CodigoCR) & ", " & Str(XLT_PROVISAO))
            Else
                Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("exec pr_sel_acompanhamentolucratividadeCompetencia  @empresa = " & CStr(PCodEmpresa) & ", @inicio = " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & ", @fim = " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd) & ", @cr = Null, @considerarProvisao = " & Str(XLT_PROVISAO))
            End If
            
            'If Trim$(EstruturadoCr) <> "" Then
                'Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM " & XLT_CONSULTA & " WHERE empr_cd_empresa = " & PCodEmpresa & " AND DATA BETWEEN " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & " AND " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd) & " AND " & Status & " IN('C', 'R') AND cere_cd_pcr = " & CStr(CodigoCR))
            'Else
                'Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM " & XLT_CONSULTA & " WHERE empr_cd_empresa = " & PCodEmpresa & " AND DATA BETWEEN " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & " AND " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd) & " AND " & Status & " IN('C', 'R') ")
            'End If
        Else
            XLT_TITULO = "Acompanhamento de Lucratividade - Base Caixa"
            
            If Trim$(EstruturadoCr) <> "" Then
                Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("exec pr_sel_acompanhamentolucratividade " & CStr(PCodEmpresa) & ", " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & ", " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd) & ", " & Replace(Format(XLD_FATORLIQUIDO, "0.00"), ",", ".") & ", " & CStr(CodigoCR))
            Else
                Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("exec pr_sel_acompanhamentolucratividade " & CStr(PCodEmpresa) & ", " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & ", " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd) & ", " & Replace(Format(XLD_FATORLIQUIDO, "0.00"), ",", "."))
            End If
        End If
    End If
    
'    If (optRegimeCompetencia.Value) Then
'        If Trim$(EstruturadoCr) <> "" Then
'            Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("exec pr_sel_acompLucratividadeComp " & CStr(PCodEmpresa) & ", " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & ", " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd) & ", " & CStr(CodigoCR))
'        Else
'            Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("exec pr_sel_acompLucratividadeComp " & CStr(PCodEmpresa) & ", " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & ", " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd))
'        End If
'    Else
'        If Trim$(EstruturadoCr) <> "" Then
'            Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("exec pr_sel_acompanhamentolucratividade " & CStr(PCodEmpresa) & ", " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & ", " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd) & ", " & Replace(Format(XLD_FATORLIQUIDO, "0.00"), ",", ".") & ", " & CStr(CodigoCR))
'        Else
'            Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("exec pr_sel_acompanhamentolucratividade " & CStr(PCodEmpresa) & ", " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & ", " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd) & ", " & Replace(Format(XLD_FATORLIQUIDO, "0.00"), ",", "."))
'        End If
'    End If
  
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        Me.MousePointer = vbDefault
        Exit Sub
    End If
    
    Set XLO_RSGRAFICO = XGO_RSRELATORIO
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
    'Carrega os relatórios
    FrmVisRelatorios.Caption = XLT_TITULO
    
    If txtFatorFaturamentoLiquido.Text = "" Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path & "\Relatorios\RelAcompanhamento.rpt")
    Else
        If (optRegimeCompetencia.Value) Then
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path & "\Relatorios\RelAcompanhamentoCompetencia.rpt")
        Else
            If Trim$(EstruturadoCr) <> "" Then
                Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path & "\Relatorios\RelAcompanhamentoComReceita.rpt")
            Else
                Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path & "\Relatorios\RelAcompanhamentoComReceitaGeral.rpt")
            End If
        End If
    End If
    
'    If Trim$(EstruturadoCr) <> "" Then
'        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path & "\Relatorios\RelAcompanhamentoComReceita.rpt")
'    Else
'       If (optRegimeCompetencia.Value) Then
'          Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path & "\Relatorios\RelAcompanhamento.rpt")
'       Else
'          Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path & "\Relatorios\RelAcompanhamentoComReceitaGeral.rpt")
'       End If
'    End If
  
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
    
    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields
      .GetItemByName("FiltroPeriodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
      .GetItemByName("CodEmpresa").Text = PCodEmpresa
      If txtFatorFaturamentoLiquido.Text <> "" And optRegimeCaixa.Value Then
          .GetItemByName("FatorLiquido").Text = Chr(34) & "Fator Líquido: " & CStr(Format(XLD_FATORLIQUIDO, "0.00")) & "%" & Chr(34)
      End If
      .GetItemByName("Titulo").Text = Chr(34) & XLT_TITULO & Chr(34)
      .GetItemByName("FiltroCentroCusto").Text = Chr(34) + FiltroCentroCusto + Chr(34)
      .GetItemByName("FiltroStatus").Text = Chr(34) & FiltroStatus & Chr(34)
    End With
    
    With FrmVisRelatorios
      .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
      .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_RSGRAFICO, "grafico"
      .subAlterarTipoGrafico XGR_RELATORIO, "Grafico", 1
      
    End With
  
    SubPreparaRelatorio XGR_RELATORIO, ""
    
    XGR_RELATORIO.EnableParameterPrompting = False
    XGR_RELATORIO.ExportOptions.FormatType = crEFTPortableDocFormat
    XGR_RELATORIO.ExportOptions.DestinationType = crEDTDiskFile
    XGR_RELATORIO.ExportOptions.PDFExportAllPages = True
    XGR_RELATORIO.ExportOptions.DiskFileName = path
    XGR_RELATORIO.Export (False)
    
    Me.MousePointer = vbDefault
End Sub


Public Sub OrcadoVersusRealizado(ByVal path As String, ByVal CodigoCR As Integer, EstruturadoCr As String, DescricaoCr As String)

  Dim FiltroPeriodo As String, FiltroMoeda As String, FiltroCCusto  As String
  
  Dim XLT_SQL As String
  Dim XLT_CONSULTA_ORC As String, XLT_CONSULTA_CUS As String          'Consulta a ser usada para orçamento
  Dim XLT_CONDICAOORC As String, XLT_CONDICAOCUS As String            'Filtro para as sub-consultas de orçamento e custo
  Dim XLT_CONDICAOORC_ACUM As String, XLT_CONDICAOCUS_ACUM As String  'Filtro para as sub-consultas de orçamento e custo acumulados
  Dim XLT_CONDICAOPC As String
  Dim XLT_CONDICAOPCRc As String, XLT_CONDICAOPCRd As String, XLT_CONDICAOPCR As String 'Filtro de centro de custo para as sub-consultas
  Dim XLT_ChaveRelatorio As String
  Dim XLT_SQL_INSTABORCADO As String
  Dim XLT_SQL_INSTabOrcadoAnt As String
  Dim XLT_SQL_INSTabRealizadoC As String
  Dim XLT_SQL_INSTabRealizadoD As String
  Dim XLT_SQL_INSTabRealizadoAntC As String
  Dim XLT_SQL_INSTabRealizadoAntD As String
  Dim XLT_SQL_DELTabTemp As String
  Dim XLD_VALORRATEADO As Double
  Dim XLD_VALORRATEADOACC As Double
  Dim XLT_SQL_INSTABORCADO_ADM_ANT As String
  Dim XLT_SQL_INSTABORCADO_ADM_MES As String
  
  
  Dim XLD_INICIOPAGAMENTO As Date
  Dim XLD_FIMPAGAMENTO As Date


  XLD_INICIOPAGAMENTO = CDate("01/01/" & Format(dtpPeriodo.Value, "yyyy"))
  XLD_FIMPAGAMENTO = DateAdd("d", -1, DateAdd("m", 1, CDate("01/" & Format(dtpPeriodo.Value, "MM/yyyy"))))
    
  XLT_ChaveRelatorio = Format(Date + Time, "yyyymmddhhnnss") ' Incluir o nome da maquina do usuário
  
  Me.MousePointer = vbHourglass
  FiltroPeriodo = "Período: Geral"
  FiltroMoeda = "Moeda: Real"
  FiltroCCusto = "Centro de Custo: Geral"

 
    XLT_CONSULTA_CUS = "ConsORCLancamentoPC"
    XLT_CONSULTA_ORC = "ConsORCOrcamentoPC"

  
  XLT_SQL = ""
  XLT_CONDICAOPC = "empr_cd_empresa = " & CStr(PCodEmpresa)
  XLT_CONDICAOORC = XLT_CONSULTA_ORC & ".empr_cd_empresa = " & CStr(PCodEmpresa)
  XLT_CONDICAOCUS = XLT_CONSULTA_CUS & ".empr_cd_empresa = " & CStr(PCodEmpresa)
  XLT_CONDICAOORC_ACUM = XLT_CONSULTA_ORC & ".empr_cd_empresa = " & CStr(PCodEmpresa)
  XLT_CONDICAOCUS_ACUM = XLT_CONSULTA_CUS & ".empr_cd_empresa = " & CStr(PCodEmpresa)
  XLT_CONDICAOPCRc = " AND (" & XLT_CONSULTA_CUS & ".natu_cd_natureza = 3 OR " & XLT_CONSULTA_CUS & ".natu_cd_natureza = 4)"
  XLT_CONDICAOPCRd = " AND (" & XLT_CONSULTA_CUS & ".natu_cd_natureza = 3 OR " & XLT_CONSULTA_CUS & ".natu_cd_natureza = 4)"

  'Período
  XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & _
    XLT_CONSULTA_ORC & ".orca_nr_mes = " & Month(dtpPeriodo.Value) & _
    " AND " & XLT_CONSULTA_ORC & ".orca_nr_ano = " & Year(dtpPeriodo.Value)
  XLT_CONDICAOCUS = XLT_CONDICAOCUS & " AND " & _
    XLT_CONSULTA_CUS & ".lanc_dt_data >= " & FunNuloData(dtpPeriodo.Value, NomeSgbd) & _
    " AND " & XLT_CONSULTA_CUS & ".lanc_dt_data < " & FunNuloData(DateAdd("m", 1, dtpPeriodo.Value), NomeSgbd)
  'Periodo Acumulado
  XLT_CONDICAOORC_ACUM = XLT_CONDICAOORC_ACUM & " AND " & _
    XLT_CONSULTA_ORC & ".orca_nr_mes <= " & Month(dtpPeriodo.Value) & _
    " AND " & XLT_CONSULTA_ORC & ".orca_nr_ano = " & Year(dtpPeriodo.Value)
  XLT_CONDICAOCUS_ACUM = XLT_CONDICAOCUS_ACUM & " AND " & _
    XLT_CONSULTA_CUS & ".lanc_dt_data < " & FunNuloData(DateAdd("m", 1, dtpPeriodo.Value), NomeSgbd) & _
    " AND " & XLT_CONSULTA_CUS & ".lanc_dt_data >= " & FunNuloData("01/01/" & Year(dtpPeriodo.Value), NomeSgbd)
  FiltroPeriodo = "Período: " & Year(dtpPeriodo.Value)
  
    
    
    If (EstruturadoCr <> "") Then
        'Orcamento
        XLT_CONDICAOPCR = " AND " & XLT_CONSULTA_ORC & ".cere_cd_EstrutSM LIKE '" & RTrim(LTrim(Replace(EstruturadoCr, ".", ""))) & "%'"
    
        'Custo
        XLT_CONDICAOPCRc = XLT_CONDICAOPCRc & " AND " & XLT_CONSULTA_CUS & ".CodPCREstSMCredito LIKE '" & RTrim(LTrim(Replace(EstruturadoCr, ".", ""))) & "%'"
        XLT_CONDICAOPCRd = XLT_CONDICAOPCRd & " AND " & XLT_CONSULTA_CUS & ".CodPCREstSMDebito LIKE '" & RTrim(LTrim(Replace(EstruturadoCr, ".", ""))) & "%'"
        FiltroCCusto = "Centro de Custo: " + EstruturadoCr + " - " + DescricaoCr
    End If
    
  'Revisão
  XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA_ORC & ".orca_tx_UltRevisao = 'S'"
  XLT_CONDICAOORC_ACUM = XLT_CONDICAOORC_ACUM & " AND " & XLT_CONSULTA_ORC & ".orca_tx_UltRevisao = 'S'"

  
    XLT_SQL = "SELECT plco_cd_Estruturado, plco_cd_UltNivel, plco_tx_DescContabil, empr_cd_Empresa, plco_cd_EstrutSM, plco_tx_tipo, "
    'Valor Orçado do Mês
'    XLT_SQL = XLT_SQL & _
'      "(SELECT  isnull(SUM(VALOR),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
'        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
'        " TIPO = 'VL_ORCADO' AND " & _
'        " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
'        ") AS VL_ORCADO, "
'    'Valor Realizado (Crédito) do Mês
'    XLT_SQL = XLT_SQL & _
'      "(SELECT  isnull(SUM(Credito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
'        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
'        " TIPO = 'VL_REA_CRE' AND " & _
'        " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
'        ") AS VL_REA_CRE, "
'    'Valor Realizado (Débito) do Mês
'    XLT_SQL = XLT_SQL & _
'      "(SELECT  isnull(SUM(Debito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
'        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
'        " TIPO = 'VL_REA_DEB' AND " & _
'        " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
'        ") AS VL_REA_DEB, "
'    'Valor Orçado Acumulado
'    XLT_SQL = XLT_SQL & _
'      "(SELECT  isnull(SUM(VALOR),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
'        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
'        " TIPO = 'VL_ORCADO_ANT' AND " & _
'        " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
'        ") AS VL_ORCADO_ANT, "
'    'Valor Realizado (Crédito) Acumulado
'    XLT_SQL = XLT_SQL & _
'      "(SELECT  isnull(SUM(Credito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
'        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
'        " TIPO = 'VL_REA_CRE_ANT' AND " & _
'        " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
'        ") AS VL_REA_CRE_ANT, "
'    'Valor Realizado (Débito) Acumulado
'    XLT_SQL = XLT_SQL & _
'      "(SELECT  isnull(SUM(Debito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
'        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
'        " TIPO = 'VL_REA_DEB_ANT' AND " & _
'        " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
'        ") AS VL_REA_DEB_ANT "
'    'Filtro da Consulta Principal
'    XLT_SQL = XLT_SQL & _
'      "FROM  PlanoContas " & _
'      "WHERE (" & XLT_CONDICAOPC & ") " & _
'      "ORDER BY plco_cd_estruturado "

    'Valor Orçado do Mês
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(VALOR),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_ORCADO' AND " & _
        " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
        ") AS VL_ORCADO, "
    'Valor Realizado (Crédito) do Mês
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(Credito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_REA_CRE' AND " & _
        " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
        ") AS VL_REA_CRE, "
    'Valor Realizado (Débito) do Mês
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(Debito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_REA_DEB' AND " & _
        " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
        ") AS VL_REA_DEB, "
    'Valor Orçado Acumulado
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(VALOR),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_ORCADO_ANT' AND " & _
        " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
        ") AS VL_ORCADO_ANT, "
    'Valor Realizado (Crédito) Acumulado
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(Credito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_REA_CRE_ANT' AND " & _
        " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
        ") AS VL_REA_CRE_ANT, "
    'Valor Realizado (Débito) Acumulado
    
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(Debito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_REA_DEB_ANT' AND " & _
        " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
        ") AS VL_REA_DEB_ANT, "
      XLT_SQL = XLT_SQL & _
      "(SELECT  SUM(Administracao) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_ORCADM_ANT' " & _
        ") AS VL_ORCADM_ANT, "
        XLT_SQL = XLT_SQL & _
    "(SELECT  TOP 1 Administracao FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_ORCADM_MES' " & _
        ") AS VL_ORCADM_MES "
    'Filtro da Consulta Principal
    XLT_SQL = XLT_SQL & _
      "FROM  PlanoContas " & _
      "WHERE (" & XLT_CONDICAOPC & ") " & _
      "ORDER BY plco_cd_estruturado "
      
'    'Monta os SQL de INSERT na tabela temporaria
'    'Valor Orçado do Mês

   XLT_SQL_INSTABORCADO = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_ORCADO' AS TIPO, " & _
                            " plco_cd_EstrutSM, " & _
                            " isnull(SUM(VALOR),0) AS VALOR, " & _
                            " 0 AS CREDITO, " & _
                            " 0 AS DEBITO, " & _
                            " isnull(SUM(orca_vl_administracao), 0) Administracao " & _
                            " FROM " & XLT_CONSULTA_ORC & _
                            " WHERE " & XLT_CONDICAOORC & XLT_CONDICAOPCR & _
                            " GROUP BY plco_cd_EstrutSM"

   XLT_SQL_INSTABORCADO_ADM_MES = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT TOP 1 '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_ORCADM_MES' AS TIPO, " & _
                            " NULL AS plco_cd_EstrutSM, " & _
                            " 0 AS VALOR, " & _
                            " 0 AS CREDITO, " & _
                            " 0 AS DEBITO, " & _
                            " orca_vl_administracao AS Administracao " & _
                            " FROM " & XLT_CONSULTA_ORC & _
                            " WHERE " & XLT_CONDICAOORC & XLT_CONDICAOPCR
                            
    'Valor Realizado (Crédito) do Mês
    XLT_SQL_INSTabRealizadoC = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_REA_CRE' AS TIPO, " & _
                            " plco_cd_EstrutSM, " & _
                            " 0 AS VALOR, " & _
                            " isnull(SUM(Credito),0) AS CREDITO, " & _
                            " 0 AS DEBITO, " & _
                            " 0 Administracao " & _
                            " FROM " & XLT_CONSULTA_CUS & _
                            " WHERE " & XLT_CONDICAOCUS & XLT_CONDICAOPCRc & _
                            " GROUP BY plco_cd_EstrutSM"

    'Valor Realizado (Débito) do Mês
    XLT_SQL_INSTabRealizadoD = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_REA_DEB' AS TIPO, " & _
                            " plco_cd_EstrutSM, " & _
                            " 0 AS VALOR, " & _
                            " 0 AS CREDITO, " & _
                            " isnull(SUM(Debito),0) AS DEBITO, " & _
                            " 0 Administracao " & _
                            " FROM " & XLT_CONSULTA_CUS & _
                            " WHERE " & XLT_CONDICAOCUS & XLT_CONDICAOPCRd & _
                            " GROUP BY plco_cd_EstrutSM"


    'Valor Orçado Acumulado
    XLT_SQL_INSTabOrcadoAnt = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_ORCADO_ANT' AS TIPO, " & _
                            " plco_cd_EstrutSM, " & _
                            " isnull(SUM(VALOR),0) AS VALOR, " & _
                            " 0 AS CREDITO, " & _
                            " 0 AS DEBITO, " & _
                            " isnull(SUM(orca_vl_administracao), 0) Administracao " & _
                            " FROM " & XLT_CONSULTA_ORC & _
                            " WHERE " & XLT_CONDICAOORC_ACUM & XLT_CONDICAOPCR & _
                            " GROUP BY plco_cd_EstrutSM"
                            
    XLT_SQL_INSTABORCADO_ADM_ANT = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_ORCADM_ANT' AS TIPO, " & _
                            " CONVERT(VARCHAR, ConsORCOrcamentoPC.orca_nr_mes) plco_cd_EstrutSM, " & _
                            " 0 AS VALOR, " & _
                            " 0 AS CREDITO, " & _
                            " 0 AS DEBITO, " & _
                            " SUM(DISTINCT orca_vl_administracao) Administracao " & _
                            " FROM " & XLT_CONSULTA_ORC & _
                            " WHERE " & XLT_CONDICAOORC_ACUM & XLT_CONDICAOPCR & _
                            " GROUP BY CONVERT(VARCHAR, ConsORCOrcamentoPC.orca_nr_mes)"
    
    'Valor Realizado (Crédito) Acumulado
    XLT_SQL_INSTabRealizadoAntC = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_REA_CRE_ANT' AS TIPO, " & _
                            " plco_cd_EstrutSM, " & _
                            " 0 AS VALOR, " & _
                            " isnull(SUM(Credito),0) AS CREDITO, " & _
                            " 0 AS DEBITO, " & _
                            " 0 Administracao " & _
                            " FROM " & XLT_CONSULTA_CUS & _
                            " WHERE " & XLT_CONDICAOCUS_ACUM & XLT_CONDICAOPCRc & _
                            " GROUP BY plco_cd_EstrutSM"
    
    'Valor Realizado (Débito) Acumulado
    XLT_SQL_INSTabRealizadoAntD = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_REA_DEB_ANT' AS TIPO, " & _
                            " plco_cd_EstrutSM, " & _
                            " 0 AS VALOR, " & _
                            " 0 AS CREDITO, " & _
                            " isnull(SUM(Debito),0) AS DEBITO, " & _
                            " 0 Administracao " & _
                            " FROM " & XLT_CONSULTA_CUS & _
                            " WHERE " & XLT_CONDICAOCUS_ACUM & XLT_CONDICAOPCRd & _
                            " GROUP BY plco_cd_EstrutSM"
                            
                            
  'Monta o SQL de DELETE da tabela temporária
  XLT_SQL_DELTabTemp = "DELETE FROM TAB_TMP_ORCADO_REALIZADO WHERE CHAVE = '" & XLT_ChaveRelatorio & "'"
  
  ' Popula a tabela temporária
  ConexaoRelatorio.Execute XLT_SQL_DELTabTemp
  ConexaoRelatorio.Execute XLT_SQL_INSTABORCADO
  ConexaoRelatorio.Execute XLT_SQL_INSTabOrcadoAnt
  ConexaoRelatorio.Execute XLT_SQL_INSTABORCADO_ADM_MES
  ConexaoRelatorio.Execute XLT_SQL_INSTABORCADO_ADM_ANT
  ConexaoRelatorio.Execute XLT_SQL_INSTabRealizadoC
  ConexaoRelatorio.Execute XLT_SQL_INSTabRealizadoD
  ConexaoRelatorio.Execute XLT_SQL_INSTabRealizadoAntC
  ConexaoRelatorio.Execute XLT_SQL_INSTabRealizadoAntD

  '****************************************************
  'Abre o recordset
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(XLT_SQL)
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas where empr_cd_empresa = " & PCodEmpresa)
  
  
  'XLD_VALORRATEADO = (-1) * funRelRateio(EstruturadoCr)
  'XLD_VALORRATEADOACC = (-1) * funRelRateioAcumulado(EstruturadoCr)
  XLD_VALORRATEADO = 0
  XLD_VALORRATEADOACC = 0

  'Abre o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(Replace(App.path, "QualiFin", "QualiOrc") + "\Relatorios\RelOrcadoRealizado.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa o Relatório
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("FiltroCC").Text = Chr(34) + FiltroCCusto + Chr(34)
    .GetItemByName("FiltroMoeda").Text = Chr(34) + FiltroMoeda + Chr(34)
    .GetItemByName("FiltroPeriodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FResultado").Text = Chr(34) + Str(1) + Chr(34)
    .GetItemByName("FAdministracao").Text = Chr(34) + Str(1) + Chr(34)
    .GetItemByName("FTipo").Text = Chr(34) + "PC" + Chr(34)
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  End With
  
    XGR_RELATORIO.ParameterFields.GetItemByName("AdministracaoMes").AddCurrentValue (XLD_VALORRATEADO)
    XGR_RELATORIO.ParameterFields.GetItemByName("AdministracaoAcumulado").AddCurrentValue (XLD_VALORRATEADOACC)
  
    SubPreparaRelatorio XGR_RELATORIO, ""

    XGR_RELATORIO.EnableParameterPrompting = False
    XGR_RELATORIO.ExportOptions.FormatType = crEFTPortableDocFormat
    XGR_RELATORIO.ExportOptions.DestinationType = crEDTDiskFile
    XGR_RELATORIO.ExportOptions.PDFExportAllPages = True
    XGR_RELATORIO.ExportOptions.DiskFileName = path
    XGR_RELATORIO.Export (False)
  
  ' Limpa a tabela temporária
  ConexaoRelatorio.Execute XLT_SQL_DELTabTemp


End Sub

Public Sub QuadroMensal(ByVal path As String)
  Set XGR_RELATORIO = Nothing
    Dim XLT_FiltroPeriodo As String, _
    XLT_FiltroMoeda As String, _
    XLT_FiltroCCusto  As String, _
    XLT_FiltroTitulo As String, _
    XLT_FiltroIdentificador As String, _
    XLT_FiltroPContas As String, _
    XLT_FILTROACUMULADO As String
  Dim XLO_COMANDO As New ADODB.Command  'Comando para stored procedure
  Dim XLD_INICIOPAGAMENTO As Date
  Dim XLD_FIMPAGAMENTO As Date
  Dim XLD_ACUMULATIVO As Date
  Dim funRelQuadro As Boolean
  
  
  XLD_INICIOPAGAMENTO = CDate("01/" & Format(dtpPeriodo.Value, "MM/yyyy"))
  XLD_FIMPAGAMENTO = DateAdd("d", -1, DateAdd("m", 1, XLD_INICIOPAGAMENTO))
  XLD_ACUMULATIVO = CDate("01/01/" & Format(dtpPeriodo.Value, "yyyy"))
  
  With XLO_COMANDO
    .CommandText = "sp_ORCRelCustosQuadro"
    .CommandType = adCmdStoredProc
    Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
    'Cria automaticamente todos os parâmetros dentro do objeto Comando
    .Parameters.Refresh
  End With
  
  'Filtro da data
  XLO_COMANDO.Parameters(1).Value = XLD_INICIOPAGAMENTO
  XLO_COMANDO.Parameters(2).Value = XLD_FIMPAGAMENTO
  XLO_COMANDO.Parameters(3).Value = XLD_ACUMULATIVO
  XLO_COMANDO.Parameters(4).Value = XLD_FIMPAGAMENTO
  XLT_FiltroPeriodo = "De " & XLD_INICIOPAGAMENTO & " até " & XLD_FIMPAGAMENTO
  XLT_FILTROACUMULADO = "Acumulado Desde: " & XLD_ACUMULATIVO
  
  'Conta contábil
    XLO_COMANDO.Parameters(5).Value = "0"
    XLO_COMANDO.Parameters(6).Value = "a"
    XLT_FiltroPContas = "Plano de Contas: Geral"

  'Centro Custos
    XLO_COMANDO.Parameters(7).Value = ""
    XLT_FiltroCCusto = "Centro de Custo: Geral"
    
  'Identificador
    XLO_COMANDO.Parameters(8).Value = ""
    XLT_FiltroIdentificador = "Identificador: Geral"

  'Moeda
    XLO_COMANDO.Parameters(9).Value = 0
    XLT_FiltroMoeda = "Moeda: Real"

  'Codigo da empresa
  XLO_COMANDO.Parameters(10).Value = PCodEmpresa

  'Filtro de Plano Contábil
  XLO_COMANDO.Parameters(11).Value = "PC"
  
  'Filtro do Plano Alternativo
  XLO_COMANDO.Parameters(12).Value = 0
    
  'Abre o recordset
  Set XGO_RSRELATORIO = XLO_COMANDO.Execute
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem lançamentos para o período escolhido", vbInformation, _
      "Relatório sem dados"
    funRelQuadro = False
    Exit Sub
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Carrega o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(Replace(App.path, "QualiFin", "QualiOrc") + "\Relatorios\RelDemCustos_Quadro.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("FiltroPeriodo").Text = Chr(34) + XLT_FiltroPeriodo + Chr(34)
    .GetItemByName("FiltroAcumulado").Text = Chr(34) + XLT_FILTROACUMULADO + Chr(34)
    .GetItemByName("FiltroCC").Text = Chr(34) + XLT_FiltroCCusto + Chr(34)
    .GetItemByName("FiltroIdentificador").Text = Chr(34) + XLT_FiltroIdentificador + Chr(34)
    .GetItemByName("FiltroMoeda").Text = Chr(34) + XLT_FiltroMoeda + Chr(34)
    .GetItemByName("FiltroPA").Text = Chr(34) + "" + Chr(34)
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FTipo").Text = Chr(34) + XLO_COMANDO.Parameters(11).Value + Chr(34)
    .GetItemByName("FResultado").Text = Chr(34) & "1" & Chr(34)
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  End With
         
    SubPreparaRelatorio XGR_RELATORIO, ""
    
    XGR_RELATORIO.EnableParameterPrompting = False
    XGR_RELATORIO.ExportOptions.FormatType = crEFTPortableDocFormat
    XGR_RELATORIO.ExportOptions.DestinationType = crEDTDiskFile
    XGR_RELATORIO.ExportOptions.PDFExportAllPages = True
    XGR_RELATORIO.ExportOptions.DiskFileName = path
    XGR_RELATORIO.Export (False)

End Sub

Public Sub QuadroMensalCR(ByVal path As String)
  Set XGR_RELATORIO = Nothing
  Dim XLT_FiltroPeriodo As String, _
    XLT_FiltroMoeda As String, _
    XLT_FiltroCCusto  As String, _
    XLT_FiltroTitulo As String, _
    XLT_FiltroIdentificador As String, _
    XLT_FiltroPContas As String, _
    XLT_FILTROACUMULADO As String, _
    XLT_FiltroStatusCR As String
  Dim XLO_COMANDO As New ADODB.Command        'Comando para stored procedure
  
  
   Dim XLD_INICIOPAGAMENTO As Date
  Dim XLD_FIMPAGAMENTO As Date
  Dim XLD_ACUMULATIVO As Date
  
  
  XLD_INICIOPAGAMENTO = CDate("01/" & Format(dtpPeriodo.Value, "MM/yyyy"))
  XLD_FIMPAGAMENTO = DateAdd("d", -1, DateAdd("m", 1, XLD_INICIOPAGAMENTO))
  XLD_ACUMULATIVO = CDate("01/01/" & Format(dtpPeriodo.Value, "yyyy"))
  
  
  With XLO_COMANDO
    .CommandText = "sp_ORCRelCustosQuadroCR"
    .CommandType = adCmdStoredProc
    Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
    'Cria automaticamente todos os parâmetros dentro do objeto Comando
    .Parameters.Refresh
  End With
  
  'Filtro da data
  XLO_COMANDO.Parameters(1).Value = XLD_INICIOPAGAMENTO
  XLO_COMANDO.Parameters(2).Value = XLD_FIMPAGAMENTO
  XLO_COMANDO.Parameters(3).Value = XLD_ACUMULATIVO
  XLO_COMANDO.Parameters(4).Value = XLD_FIMPAGAMENTO
  XLT_FiltroPeriodo = "De " & XLD_INICIOPAGAMENTO & " até " & XLD_FIMPAGAMENTO
  XLT_FILTROACUMULADO = "Acumulado Desde: " & XLD_ACUMULATIVO

  'Identificador
    XLO_COMANDO.Parameters(5).Value = ""
    XLT_FiltroIdentificador = "Identificador: Geral"

  'Moeda
    XLO_COMANDO.Parameters(6).Value = 0
    XLT_FiltroMoeda = "Moeda: Real"

  'Codigo da empresa
  XLO_COMANDO.Parameters(7).Value = PCodEmpresa
  
  'Conta contábil
    XLO_COMANDO.Parameters(8).Value = ""
    XLO_COMANDO.Parameters(9).Value = ""
    XLT_FiltroPContas = "Plano de Contas: Geral"

  'Status do Centro de resultado apenas Ativos

    XLO_COMANDO.Parameters(10).Value = "A"
    XLO_COMANDO.Parameters(11).Value = "A"
    XLT_FiltroStatusCR = "Status CR: Ativo"

  'Abre o recordset
  Set XGO_RSRELATORIO = XLO_COMANDO.Execute
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem lançamentos para o período escolhido", vbInformation, _
      "Relatório sem dados"
    Exit Sub
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Carrega o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(Replace(App.path, "QualiFin", "QualiOrc") + "\Relatorios\RelDemCustos_QuadroCR.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("FiltroPeriodo").Text = Chr(34) + XLT_FiltroPeriodo + Chr(34)
    .GetItemByName("FiltroAcumulado").Text = Chr(34) + XLT_FILTROACUMULADO + Chr(34)
    .GetItemByName("FiltroConta").Text = Chr(34) + XLT_FiltroPContas + Chr(34)
    .GetItemByName("FiltroIdentificador").Text = Chr(34) + XLT_FiltroIdentificador + Chr(34)
    .GetItemByName("FiltroMoeda").Text = Chr(34) + XLT_FiltroMoeda + Chr(34)
    .GetItemByName("FiltroStatusCR").Text = Chr(34) + XLT_FiltroStatusCR + Chr(34)
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FResultado").Text = Chr(34) & "1" & Chr(34)
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  End With
  
    SubPreparaRelatorio XGR_RELATORIO, ""
    
    XGR_RELATORIO.EnableParameterPrompting = False
    XGR_RELATORIO.ExportOptions.FormatType = crEFTPortableDocFormat
    XGR_RELATORIO.ExportOptions.DestinationType = crEDTDiskFile
    XGR_RELATORIO.ExportOptions.PDFExportAllPages = True
    XGR_RELATORIO.ExportOptions.DiskFileName = path
    XGR_RELATORIO.Export (False)

End Sub

Private Sub chkDemonstrativoCustoAnalitico_Click()
    If chkDemonstrativoCustoAnalitico.Value = 1 Or _
        chkDemonstrativoCustoSintetico.Value = 1 Or _
        ChkDemonstrativosPorCentroResultado.Value = 1 Then
        optRegimeCaixa.Enabled = True
        optRegimeCompetencia.Enabled = True
    Else
        optRegimeCaixa.Enabled = False
        optRegimeCompetencia.Enabled = False
    End If
End Sub

Private Sub chkDemonstrativoCustoSintetico_Click()
    If chkDemonstrativoCustoAnalitico.Value = 1 Or _
        chkDemonstrativoCustoSintetico.Value = 1 Or _
        ChkDemonstrativosPorCentroResultado.Value = 1 Then
        optRegimeCaixa.Enabled = True
        optRegimeCompetencia.Enabled = True
    Else
        optRegimeCaixa.Enabled = False
        optRegimeCompetencia.Enabled = False
    End If
End Sub

Private Sub ChkDemonstrativosPorCentroResultado_Click()
    If chkDemonstrativoCustoAnalitico.Value = 1 Or _
        chkDemonstrativoCustoSintetico.Value = 1 Or _
        ChkDemonstrativosPorCentroResultado.Value = 1 Then
        optRegimeCaixa.Enabled = True
        optRegimeCompetencia.Enabled = True
    Else
        optRegimeCaixa.Enabled = False
        optRegimeCompetencia.Enabled = False
    End If
End Sub

Private Sub CmdExecutar_Click()
    
   If optImprimir.Value = True Then
        Imprimir
   Else
        Exportar
    
   End If
   Me.MousePointer = vbDefault
End Sub


Private Sub CmdLimparTodos_Click()
Dim XLI_I As Integer
    For XLI_I = 0 To lsbCR.ListCount - 1
        lsbCR.Selected(XLI_I) = False
    Next XLI_I

End Sub

Private Sub CmdMarcarTodos_Click()
    Dim XLI_I As Integer
    For XLI_I = 0 To lsbCR.ListCount - 1
        lsbCR.Selected(XLI_I) = True
    Next XLI_I
End Sub

Private Sub Form_Load()

    txtFatorFaturamentoLiquido.BackColor = &H8000000F
    txtFatorFaturamentoLiquido.Enabled = False
        
    If (XGT_MESTRABALHO = "00:00:00") Then
        dtpPeriodo.Value = CDate("01/" & Format(Now, "MM/yyyy"))
    Else
        dtpPeriodo.Value = XGT_MESTRABALHO
    End If
    
    'subConectarControleDadosNV DatCR, "SELECT cere_cd_pcr, cere_cd_Estruturado, cere_tx_Descricao, cere_cd_estrutsm FROM CentroResultados WHERE cere_tx_status = 'A' AND cere_tx_Tipo = 'A' AND empr_cd_Empresa = " & PCodEmpresa & " ORDER BY cere_cd_Estruturado", Estatico
    subConectarControleDadosNV DatCR, "SELECT CentroResultados.cere_cd_pcr, cere_cd_Estruturado, cere_tx_Descricao, cere_cd_estrutsm, MIN(ContratosFATS.cofa_dt_inicio) cofa_dt_inicio FROM CentroResultados " & _
    "LEFT JOIN ContratosFATS ON ContratosFATS.cere_cd_Pcr = CentroResultados.cere_cd_Pcr AND ContratosFATS.empr_cd_Empresa = CentroResultados.empr_cd_Empresa " & _
    "WHERE cere_tx_status = 'A' AND cere_tx_Tipo = 'A' AND CentroResultados.empr_cd_Empresa = " & PCodEmpresa & "" & _
    "GROUP BY CentroResultados.cere_cd_pcr, cere_cd_Estruturado, cere_tx_Descricao, cere_cd_estrutsm ORDER BY cere_cd_Estruturado", Estatico
    
    If Not DatCR.Recordset.EOF Then
    
        DatCR.Recordset.MoveFirst
        While Not DatCR.Recordset.EOF
          
          lsbCR.AddItem (DatCR.Recordset("cere_cd_Estruturado") & " - " & DatCR.Recordset("cere_tx_Descricao"))
        
          DatCR.Recordset.MoveNext
        Wend
    End If
    
    Dim XLI_I As Integer
    For XLI_I = 0 To lsbCR.ListCount - 1
        lsbCR.Selected(XLI_I) = True
    Next XLI_I
    
    'Alteração filtro CC por CGC Raiz - Samuel 27/09/18
    If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
        subConectarControleDadosNV DatBanco, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
    Else
        subConectarControleDadosNV DatBanco, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    End If
End Sub

Private Sub optExportar_Click()
 
    CmdExecutar.Caption = "Exportar..."
     chkVerificacaoMensal.Value = 1
     chkCapitalGiro.Value = 1
     chkDemonstrativoCustoSintetico.Value = 1
     chkDemonstrativoCustoAnalitico.Value = 1
     chkDemonstrativoCustoRateio.Value = 1
    chkFaturamentoEmitidoMesRecebidoApos.Value = 1
    chkFaturamentoEmitidoAnteriorRecebidoAtual.Value = 1
    chkFaturamentoTotalRecebidoMes.Value = 1
    chkFaturamentoEstado.Value = 1
     ChkDemonstrativosPorCentroResultado.Value = 1
     chkAcompanhamentoLucratividadeCentroResultado.Value = 1
     chkAcompanhamentoLucratividade.Value = 1
     chkOrcadoxRealizado.Value = 1
     chkQuadroMensal.Value = 1
     chkQuadroMensalCR.Value = 1
     
     txtFatorFaturamentoLiquido.Text = ""
      txtFatorFaturamentoLiquido.BackColor = &H80000005
        txtFatorFaturamentoLiquido.Enabled = True
     
     chkAcompanhamentoLucratividade.Enabled = True
     
     chkVerificacaoMensal.Enabled = True
     chkCapitalGiro.Enabled = True
     chkDemonstrativoCustoSintetico.Enabled = True
     chkDemonstrativoCustoAnalitico.Enabled = True
     chkDemonstrativoCustoRateio.Enabled = True
      chkFaturamentoEmitidoMesRecebidoApos.Enabled = True
    chkFaturamentoEmitidoAnteriorRecebidoAtual.Enabled = True
    chkFaturamentoTotalRecebidoMes.Enabled = True
    chkFaturamentoEstado.Enabled = True
     ChkDemonstrativosPorCentroResultado.Enabled = True
     chkAcompanhamentoLucratividadeCentroResultado.Enabled = True
     chkOrcadoxRealizadoCentroResultado.Enabled = True
     chkOrcadoxRealizado.Enabled = True
     chkQuadroMensal.Enabled = True
     chkQuadroMensalCR.Enabled = True
     
End Sub

Private Sub optImprimir_Click()
     CmdExecutar.Caption = "Imprimir..."
     chkVerificacaoMensal.Value = 1
     chkCapitalGiro.Value = 1
     chkDemonstrativoCustoSintetico.Value = 1
     chkDemonstrativoCustoAnalitico.Value = 1
     chkDemonstrativoCustoRateio.Value = 1
         chkFaturamentoEmitidoMesRecebidoApos.Value = 1
    chkFaturamentoEmitidoAnteriorRecebidoAtual.Value = 1
    chkFaturamentoTotalRecebidoMes.Value = 1
    chkFaturamentoEstado.Value = 1
     ChkDemonstrativosPorCentroResultado.Value = 1
     chkAcompanhamentoLucratividade.Value = 1
     chkOrcadoxRealizado.Value = 1
     chkQuadroMensal.Value = 1
     chkQuadroMensalCR.Value = 1
     
     txtFatorFaturamentoLiquido.Text = ""
    txtFatorFaturamentoLiquido.BackColor = &H8000000F
    txtFatorFaturamentoLiquido.Enabled = False
        
     chkVerificacaoMensal.Enabled = False
     chkCapitalGiro.Enabled = False
     chkDemonstrativoCustoSintetico.Enabled = False
     chkDemonstrativoCustoAnalitico.Enabled = False
     chkDemonstrativoCustoRateio.Enabled = False
       chkFaturamentoEmitidoMesRecebidoApos.Enabled = False
    chkFaturamentoEmitidoAnteriorRecebidoAtual.Enabled = False
    chkFaturamentoTotalRecebidoMes.Enabled = False
    chkFaturamentoEstado.Enabled = False
     ChkDemonstrativosPorCentroResultado.Enabled = False
     chkAcompanhamentoLucratividadeCentroResultado.Enabled = False
     chkOrcadoxRealizadoCentroResultado.Enabled = False
     chkAcompanhamentoLucratividade.Enabled = False
     chkOrcadoxRealizado.Enabled = False
     chkQuadroMensal.Enabled = False
     chkQuadroMensalCR.Enabled = False

     
End Sub

Private Function funRelRateio(CodigoEstruturado As String) As Double
  Dim XLO_COMANDO As New ADODB.Command
  Dim XLO_RS As ADODB.Recordset
  
  Dim XLD_INICIO As Date
  Dim XLD_FIM As Date
  
  XLD_INICIO = dtpPeriodo.Value
  XLD_FIM = DateAdd("d", -1, DateAdd("m", 1, XLD_INICIO))
  
  
  With XLO_COMANDO
    .CommandText = "sp_ORCRelCustosRateio"
    .CommandType = adCmdStoredProc
    Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
    'Cria automaticamente todos os parâmetros dentro do objeto Comando
    .Parameters.Refresh
  End With
  
  'Filtro da data
  XLO_COMANDO.Parameters(1).Value = Format(XLD_INICIO, "dd/MM/yyyy")
  XLO_COMANDO.Parameters(2).Value = Format(XLD_FIM, "dd/MM/yyyy")
  XLO_COMANDO.Parameters(3).Value = ""
  
  'Moeda
  XLO_COMANDO.Parameters(4).Value = 0


  'Codigo da empresa
  XLO_COMANDO.Parameters(5).Value = PCodEmpresa
  
  'Abre o recordset
  Set XLO_RS = XLO_COMANDO.Execute
  
  While Not XLO_RS.EOF
    
    If (XLO_RS!CodEstruturado = CodigoEstruturado) Then
        If Not IsNull(XLO_RS!ValorRateado) Then
            funRelRateio = XLO_RS!ValorRateado
            XLO_RS.MoveLast
        End If
    End If
    XLO_RS.MoveNext
  Wend
  
  
End Function

Private Function funRelRateioAcumulado(CodigoEstruturado As String) As Double
  Dim XLO_COMANDO As New ADODB.Command
  Dim XLO_RS As ADODB.Recordset
  
  Dim XLD_INICIO As Date
  Dim XLD_FIM As Date
  
  XLD_INICIO = "01/01/" & CStr(Year(dtpPeriodo.Value))
  XLD_FIM = DateAdd("d", -1, DateAdd("m", 1, dtpPeriodo.Value))
  
  
  With XLO_COMANDO
    .CommandText = "sp_ORCRelCustosRateio"
    .CommandType = adCmdStoredProc
    Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
    'Cria automaticamente todos os parâmetros dentro do objeto Comando
    .Parameters.Refresh
  End With
  
  'Filtro da data
  XLO_COMANDO.Parameters(1).Value = Format(XLD_INICIO, "dd/MM/yyyy")
  XLO_COMANDO.Parameters(2).Value = Format(XLD_FIM, "dd/MM/yyyy")
  XLO_COMANDO.Parameters(3).Value = ""
  
  'Moeda
  XLO_COMANDO.Parameters(4).Value = 0

  'Codigo da empresa
  XLO_COMANDO.Parameters(5).Value = PCodEmpresa
  
  'Abre o recordset
  Set XLO_RS = XLO_COMANDO.Execute
  
  While Not XLO_RS.EOF
    
    If (XLO_RS!CodEstruturado = CodigoEstruturado) Then
        If Not IsNull(XLO_RS!ValorRateado) Then
            funRelRateioAcumulado = XLO_RS!ValorRateado
            XLO_RS.MoveLast
        End If
    End If
    XLO_RS.MoveNext
  Wend
  
  
End Function
