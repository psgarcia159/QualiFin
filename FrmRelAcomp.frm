VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelAcomp 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatório de Acompanhamento de Lucratividade"
   ClientHeight    =   3795
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9105
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelAcomp.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3795
   ScaleWidth      =   9105
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtFatorFaturamentoLiquido 
      Alignment       =   1  'Right Justify
      BackColor       =   &H8000000F&
      Enabled         =   0   'False
      Height          =   315
      Left            =   5640
      TabIndex        =   23
      Top             =   1200
      Width           =   1800
   End
   Begin VB.CheckBox ChkFaturamentoForaCompetencia 
      Caption         =   "Incluir Faturamento Fora do Período"
      Height          =   255
      Left            =   120
      TabIndex        =   21
      Top             =   1200
      Width           =   3375
   End
   Begin VB.Frame FraStatus 
      Caption         =   "Status:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   120
      TabIndex        =   17
      Top             =   1800
      Width           =   5295
      Begin VB.CheckBox ChkRealizado 
         Caption         =   "Realizado"
         Height          =   255
         Left            =   3840
         TabIndex        =   20
         Top             =   240
         Width           =   1215
      End
      Begin VB.CheckBox ChkCompromissado 
         Caption         =   "Compromissado"
         Height          =   255
         Left            =   2160
         TabIndex        =   19
         Top             =   240
         Width           =   1455
      End
      Begin VB.CheckBox ChkPrevisto 
         Caption         =   "Previsto"
         Height          =   255
         Left            =   840
         TabIndex        =   18
         Top             =   240
         Width           =   1335
      End
   End
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   2520
      Top             =   2760
      Visible         =   0   'False
      Width           =   2355
      _ExtentX        =   4154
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
   Begin VB.Frame fraPeriodo 
      Caption         =   " Período (Venc./Pagto.): "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   915
      Left            =   3960
      TabIndex        =   11
      Top             =   120
      Width           =   4815
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   780
         TabIndex        =   12
         Top             =   300
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "MM/yyyy"
         Format          =   83034115
         CurrentDate     =   37873
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   2940
         TabIndex        =   14
         Top             =   300
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "MM/yyyy"
         Format          =   83034115
         CurrentDate     =   37873
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         Height          =   195
         Left            =   2280
         TabIndex        =   15
         Top             =   360
         Width           =   555
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Inicio:"
         Height          =   195
         Left            =   180
         TabIndex        =   13
         Top             =   360
         Width           =   555
      End
   End
   Begin VB.Frame frmGrafico 
      Caption         =   "Tipo do Gráfico: "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   5520
      TabIndex        =   4
      Top             =   1800
      Width           =   3375
      Begin VB.CommandButton cmdGrafico 
         Caption         =   "Alterar..."
         Height          =   315
         Left            =   1920
         TabIndex        =   5
         Top             =   240
         Width           =   1155
      End
      Begin VB.Label lblGrafico 
         Caption         =   "Label1"
         Height          =   195
         Left            =   240
         TabIndex        =   10
         Top             =   300
         Width           =   2175
      End
   End
   Begin VB.Frame frmBase 
      Caption         =   " Base: "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   915
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   3615
      Begin VB.OptionButton optComp 
         Caption         =   "Base Competência"
         Height          =   255
         Left            =   1440
         TabIndex        =   16
         Top             =   360
         Width           =   1695
      End
      Begin VB.OptionButton optCaixa 
         Caption         =   "Base Caixa"
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   360
         Value           =   -1  'True
         Width           =   1335
      End
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   7680
      TabIndex        =   1
      Top             =   3240
      Width           =   1215
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   5880
      TabIndex        =   0
      Top             =   3240
      Width           =   1215
   End
   Begin MSMask.MaskEdBox MskPcr 
      Height          =   330
      Left            =   1320
      TabIndex        =   6
      Top             =   2640
      Width           =   855
      _ExtentX        =   1508
      _ExtentY        =   582
      _Version        =   393216
      MaxLength       =   20
      PromptChar      =   " "
   End
   Begin MSDataListLib.DataCombo CboPcr 
      Bindings        =   "FrmRelAcomp.frx":2AFA
      Height          =   330
      Left            =   2280
      TabIndex        =   7
      Top             =   2640
      Width           =   6645
      _ExtentX        =   11721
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
   Begin Threed.SSCommand cmdLimpaPcr 
      Height          =   315
      Left            =   8520
      TabIndex        =   8
      Top             =   1440
      Width           =   315
      _Version        =   65536
      _ExtentX        =   556
      _ExtentY        =   556
      _StockProps     =   78
      MouseIcon       =   "FrmRelAcomp.frx":2B0F
      Picture         =   "FrmRelAcomp.frx":2B2B
   End
   Begin VB.Label lblFatorFaturamentoLiquido 
      Caption         =   "Fator Faturamento Líquido:"
      Height          =   375
      Left            =   3720
      TabIndex        =   22
      Top             =   1200
      Width           =   1695
   End
   Begin VB.Label LblPcr 
      Alignment       =   1  'Right Justify
      Caption         =   "Centro Custo:"
      Height          =   195
      Left            =   120
      TabIndex        =   9
      Top             =   2640
      Width           =   1080
   End
End
Attribute VB_Name = "FrmRelAcomp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XFI_GRAFICO As Integer

Private Sub Form_Load()
  
  'Carrega o recordset dos Centro de Custos
  subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and cere_tx_tipo = 'A' ORDER BY cere_cd_estruturado", Estatico

  
  'Defino o tipo do gráfico padrão
  XFI_GRAFICO = 0
  lblGrafico.Caption = funNomeGrafico(XFI_GRAFICO)
 
  ChkPrevisto.Value = 1
  ChkCompromissado.Value = 1
  ChkRealizado.Value = 1
  
  ChkPrevisto.Enabled = False
  ChkCompromissado.Enabled = False
  ChkRealizado.Enabled = False

  'Define o período
  dtpInicio.Value = Format(Now, "\01/\01/yy")
  dtpFim.Value = Format(Now, "\01/\12/yy")
End Sub

Private Sub AcompanhamentoLucratividade()
 Dim FiltroPeriodo As String, FiltroCentroCusto As String, FiltroStatus As String, XLT_TITULO As String
  Dim XLO_RSGRAFICO As ADODB.Recordset
  Dim XLT_CONSULTA As String
  Dim XLD_DATAINI As Date
  Dim XLD_DATAFIM As Date
  Dim XLI_MES As Integer
  Dim XStatus As String, XStatus2 As String
  Dim XLI_ANO As Integer
  Dim Status As String
  Dim XLT_PROVISAO As Integer
  Dim XLT_CR As String

  Me.MousePointer = vbHourglass
  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""
  XLT_PROVISAO = 0
  XLT_CR = ""
  
  IsNull (XLT_CR)
  
  'Nome da consulta principal de acordo com base caixa ou comp.
  If optCaixa.Value = True Then
    XLT_TITULO = "Acompanhamento de Lucratividade - Base Caixa"
    XLT_CONSULTA = "ConsFINRelAcompCaixa"
  Else
    XLT_TITULO = "Acompanhamento de Lucratividade - Base Comp."
    XLT_CONSULTA = "ConsFINRelAcompComp"
  End If
    
  'Período
  If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XLD_DATAINI = CVDate("01/" & Format$(dtpInicio.Value, "MM/yy"))
    XLI_MES = Int(Format$(dtpFim.Value, "MM"))
    XLI_ANO = Int(Format$(dtpFim.Value, "yy"))
    If XLI_MES = 12 Then
        XLI_MES = 1
        XLI_ANO = XLI_ANO + 1
    Else
        XLI_MES = XLI_MES + 1
    End If
    XLD_DATAFIM = CVDate("01/" & Str(XLI_MES) & "/" & Str(XLI_ANO)) - 1
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "DATA >= " & FunNuloData(XLD_DATAINI, NomeSgbd) & " AND DATA <= " & FunNuloData(XLD_DATAFIM, NomeSgbd)
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "MM/yy") & " a " & Format$(dtpFim.Value, "MM/yy")
  ElseIf (Not IsNull(dtpInicio.Value) And IsNull(dtpFim.Value)) Then
    XLD_DATAINI = CVDate("01/" & Format$(dtpInicio.Value, "MM/yy"))
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "DATA >= " & FunNuloData(XLD_DATAINI, NomeSgbd)
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "MM/yy")
  ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XLI_MES = Int(Format$(dtpFim.Value, "MM"))
    XLI_ANO = Int(Format$(dtpFim.Value, "yy"))
    If XLI_MES = 12 Then
        XLI_MES = 1
        XLI_ANO = XLI_ANO + 1
    Else
        XLI_MES = XLI_MES + 1
    End If
    XLD_DATAFIM = CVDate("01/" & Str(XLI_MES) & "/" & Str(XLI_ANO)) - 1
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "DATA <= " & FunNuloData(XLD_DATAFIM, NomeSgbd)
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "MM/yy")
  Else
    FiltroPeriodo = "Período: Geral"
  End If
  
  
    If Trim$(CboPcr.Text) <> "" Then
      DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
          "cere_cd_pcr = '" & DatPcr.Recordset.Fields("cere_cd_pcr") & "'"
      FiltroCentroCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
          " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
    Else
      FiltroCentroCusto = "Centro de Custo: Geral"
    End If
  
  
  If optCaixa.Value = True Then
    Status = "dupl_tx_status"
  Else
    Status = "nofi_tx_status"
  End If
  
  
     'Status
    'If ChkPrevisto.Value = ChkCompromissado.Value And ChkPrevisto.Value = ChkRealizado.Value Then
      'FiltroStatus = "Status: Geral"
      'XStatus = "T" 'Todos
              
      'garantir que notas canceladas não entrem nos relatórios
      'XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "(" & Status & " = 'P' " & _
                  " OR " & Status & " = 'C' OR " & Status & " = 'R')"
    'Else
      If optComp.Value = True Then
        'If ChkCompromissado.Value = 1 Then  'Previsto e Compromissado
          'XStatus = "P"
          'XStatus2 = "C"
          'FiltroStatus = "Status: Previsto e Compromissado"
        'ElseIf ChkRealizado.Value = 1 Then  'Previsto e Realizado
          'XStatus = "P"
          'XStatus2 = "R"
          'FiltroStatus = "Status: Previsto e Realizado"
        'Else
          'XStatus = "P" 'Previsto
          'FiltroStatus = "Status: Previsto"
        'End If
      'ElseIf ChkCompromissado.Value = 1 Then
        'If ChkRealizado.Value = 1 Then   'Compromissado e Realizado
          XStatus = "C"
          XStatus2 = "R"
          FiltroStatus = "Status: Compromissado e Realizado"
        'Else
          'XStatus = "C" 'Compromissado
          'FiltroStatus = "Status: Compromissado"
      ElseIf optCaixa.Value = True Then
        XStatus = "R" 'Realizado
        FiltroStatus = "Status: Realizado"
      End If
      
      If XStatus2 <> "" Then 'Foi escolhido dois status
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "(" & Status & " = '" & XStatus & _
          "' OR " & Status & " = '" & XStatus2 & "')"
      Else
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & Status & " = '" & XStatus & "'"
      End If
 
  'Filtra a empresa Ativa
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa = " & PCodEmpresa
   
  'Abre os recordsets e verifica se eles possuem dados
  If optCaixa.Value = True Then
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM " & XLT_CONSULTA & " WHERE " & XGT_SELECAO)
    Else
        If Trim$(CboPcr.Text) <> "" Then
            Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("exec pr_sel_acompanhamentolucratividadeCompetencia " & CStr(PCodEmpresa) & ", " & FunNuloData(XLD_DATAINI, NomeSgbd) & ", " & FunNuloData(XLD_DATAFIM, NomeSgbd) & ", " & CStr(DatPcr.Recordset.Fields("cere_cd_pcr")) & ", " & Str(XLT_PROVISAO))
        Else
            Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("exec pr_sel_acompanhamentolucratividadeCompetencia  @empresa = " & CStr(PCodEmpresa) & ", @inicio = " & FunNuloData(XLD_DATAINI, NomeSgbd) & ", @fim = " & FunNuloData(XLD_DATAFIM, NomeSgbd) & ", @cr = Null, @considerarProvisao = " & Str(XLT_PROVISAO))
        End If
    End If
    
  If XGO_RSRELATORIO.EOF Then
    MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
    Me.MousePointer = vbDefault
    Exit Sub
  End If
  Set XLO_RSGRAFICO = XGO_RSRELATORIO
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Carrega os relatórios
  If optCaixa.Value = True Then
    FrmVisRelatorios.Caption = "Relação de Pagamentos - Analítico"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelAcompanhamento.rpt")
    Else
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelAcompanhamentoCompetencia.rpt")
        'Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelAcompanhamentoCompetenciaNovo.rpt")
    End If
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("Titulo").Text = Chr(34) & XLT_TITULO & Chr(34)
    .GetItemByName("FiltroPeriodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
    .GetItemByName("FiltroCentroCusto").Text = Chr(34) + FiltroCentroCusto + Chr(34)
    .GetItemByName("FiltroStatus").Text = Chr(34) & FiltroStatus & Chr(34)
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_RSGRAFICO, "grafico"
    .subAlterarTipoGrafico XGR_RELATORIO, "Grafico", XFI_GRAFICO
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
  Me.MousePointer = vbDefault
End Sub

Private Sub AcompanhamentoLucratividadeComFaturamentoForaCompetencia()
    Dim FiltroPeriodo As String
    Dim FiltroCentroCusto As String
    Dim FiltroStatus As String
    
    Dim XLT_TITULO As String
    Dim XLO_RSGRAFICO As ADODB.Recordset
    Dim XLD_DATAINI As Date
    Dim XLD_DATAFIM As Date
    Dim XLD_FATORLIQUIDO As Double
    
    If (txtFatorFaturamentoLiquido.Text <> "") Then
        XLD_FATORLIQUIDO = CDbl(txtFatorFaturamentoLiquido.Text)
    Else
        XLD_FATORLIQUIDO = 100
    End If
    
        

    Me.MousePointer = vbHourglass
    XGT_SELECAO = ""
    XLT_TITULO = "Acompanhamento de Lucratividade - Base Caixa"
    XLD_DATAINI = CVDate("01/" & Format$(dtpInicio.Value, "MM/yyyy"))
    XLD_DATAFIM = DateAdd("d", -1, DateAdd("m", 1, CVDate("01/" & Format$(dtpFim.Value, "MM/yyyy"))))
    
    FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "MM/yy") & " a " & Format$(dtpFim.Value, "MM/yy")
    
    If Trim$(CboPcr.Text) <> "" Then
      DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
      FiltroCentroCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") & " - " & DatPcr.Recordset.Fields("cere_tx_descricao")
    Else
      FiltroCentroCusto = "Centro de Custo: Geral"
    End If
    
    
    FiltroStatus = "Status: Realizado"
  
    If Trim$(CboPcr.Text) <> "" Then
        Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("exec pr_sel_acompanhamentolucratividade " & CStr(PCodEmpresa) & ", " & FunNuloData(XLD_DATAINI, NomeSgbd) & ", " & FunNuloData(XLD_DATAFIM, NomeSgbd) & ", " & Replace(Format(XLD_FATORLIQUIDO, "0.00"), ",", ".") & ", " & CStr(DatPcr.Recordset.Fields("cere_cd_pcr")))
    Else
        Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("exec pr_sel_acompanhamentolucratividade " & CStr(PCodEmpresa) & ", " & FunNuloData(XLD_DATAINI, NomeSgbd) & ", " & FunNuloData(XLD_DATAFIM, NomeSgbd) & ", " & Replace(Format(XLD_FATORLIQUIDO, "0.00"), ",", "."))
    End If
  
  
  If XGO_RSRELATORIO.EOF Then
    MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
    Me.MousePointer = vbDefault
    Exit Sub
  End If
  Set XLO_RSGRAFICO = XGO_RSRELATORIO
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Carrega os relatórios
  FrmVisRelatorios.Caption = XLT_TITULO
  
  If Trim$(CboPcr.Text) <> "" Then
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelAcompanhamentoComReceita.rpt")
  Else
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelAcompanhamentoComReceitaGeral.rpt")
  End If
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("Titulo").Text = Chr(34) & XLT_TITULO & Chr(34)
    .GetItemByName("FiltroPeriodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
    .GetItemByName("FatorLiquido").Text = Chr(34) & "Fator Líquido: " & CStr(Format(XLD_FATORLIQUIDO, "0.00")) & "%" & Chr(34)
    .GetItemByName("FiltroCentroCusto").Text = Chr(34) + FiltroCentroCusto + Chr(34)
    .GetItemByName("FiltroStatus").Text = Chr(34) & FiltroStatus & Chr(34)
  End With
  
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_RSGRAFICO, "grafico"
    .subAlterarTipoGrafico XGR_RELATORIO, "Grafico", XFI_GRAFICO
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
  Me.MousePointer = vbDefault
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

Private Sub ChkFaturamentoForaCompetencia_Click()
    txtFatorFaturamentoLiquido.Text = ""
    If ChkFaturamentoForaCompetencia.Value = 1 Then
        optCaixa.Value = True
        optCaixa.Enabled = False
        optComp.Enabled = False
        txtFatorFaturamentoLiquido.BackColor = &H80000005
        txtFatorFaturamentoLiquido.Enabled = True
        CboPcr.BoundText = 0
        CboPcr.Text = ""
        MskPcr.PromptInclude = False
        MskPcr.Text = ""
        MskPcr.PromptInclude = True
        
        
        
        ChkPrevisto.Value = 0
        ChkCompromissado.Value = 0
        ChkRealizado.Value = 1
        
        ChkPrevisto.Enabled = False
        ChkCompromissado.Enabled = False
        ChkRealizado.Enabled = False
        
    Else
        optCaixa.Enabled = True
        optComp.Enabled = True
        txtFatorFaturamentoLiquido.BackColor = &H8000000F
        txtFatorFaturamentoLiquido.Enabled = False
        
        
        ChkPrevisto.Enabled = False
        ChkCompromissado.Enabled = False
        ChkRealizado.Enabled = False
    End If
End Sub


Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub cmdGrafico_Click()
  XFI_GRAFICO = funEscolherGrafico(0, 1)
  lblGrafico.Caption = funNomeGrafico(XFI_GRAFICO)
End Sub

Private Sub CmdImprimir_Click()
 
 If ChkFaturamentoForaCompetencia.Value = 1 Then
    If FunObrigatorioDTP(dtpInicio, "Campo obrigatório") Then Exit Sub
    If FunObrigatorioDTP(dtpFim, "Campo obrigatório") Then Exit Sub
    AcompanhamentoLucratividadeComFaturamentoForaCompetencia
 Else
    AcompanhamentoLucratividade
 End If
End Sub

Private Sub CmdLimpaPcr_Click()
  CboPcr.BoundText = 0
  CboPcr.Text = ""
  MskPcr.PromptInclude = False
  MskPcr.Text = ""
  MskPcr.PromptInclude = True
  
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

Private Sub optCaixa_Click()
  fraPeriodo.Caption = " Período (Venc./Pagto.): "
    
    If Me.optCaixa.Value = True Then
        Me.FraStatus.Enabled = True
        Me.CboPcr.Enabled = True
        Me.MskPcr.Enabled = True
        ChkFaturamentoForaCompetencia.Enabled = True
        txtFatorFaturamentoLiquido.Enabled = True
        ChkPrevisto.Value = 0
        ChkCompromissado.Value = 0
        ChkRealizado.Value = 1
    End If
    
End Sub


Private Sub optComp_Click()
  fraPeriodo.Caption = " Período (Entrada): "
    
    If Me.optComp.Value = True Then
        Me.FraStatus.Enabled = True
        Me.CboPcr.Enabled = True
        Me.MskPcr.Enabled = True
        ChkFaturamentoForaCompetencia.Enabled = False
        txtFatorFaturamentoLiquido.Enabled = False
        ChkPrevisto.Value = 0
        ChkCompromissado.Value = 1
        ChkRealizado.Value = 1
    End If
    
End Sub

Private Sub txtFatorFaturamentoLiquido_KeyPress(KeyAscii As Integer)
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtFatorFaturamentoLiquido_LostFocus()
    If IsNumeric(txtFatorFaturamentoLiquido.Text) Then
        txtFatorFaturamentoLiquido.Text = Format$(txtFatorFaturamentoLiquido.Text, "0.00")
    Else
        txtFatorFaturamentoLiquido.Text = ""
    End If
End Sub
