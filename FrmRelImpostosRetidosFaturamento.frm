VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelImpostosRetidosFaturamento 
   Caption         =   "Impostos Retidos sobre o Faturamento"
   ClientHeight    =   7080
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7905
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7080
   ScaleWidth      =   7905
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   6540
      TabIndex        =   13
      Top             =   6600
      Width           =   1275
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   5160
      TabIndex        =   12
      Top             =   6600
      Width           =   1275
   End
   Begin VB.Frame Frame1 
      Height          =   6495
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   7695
      Begin VB.Frame fraEmpresa 
         Caption         =   "Empresas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1695
         Left            =   120
         TabIndex        =   23
         Top             =   2800
         Width           =   7455
         Begin VB.CheckBox ChkSelecionarEmpresas 
            Caption         =   "Selecionar todas"
            Height          =   255
            Left            =   160
            TabIndex        =   25
            Top             =   240
            Width           =   2415
         End
         Begin VB.ListBox lsbEmpresas 
            Height          =   960
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   24
            Top             =   550
            Width           =   7245
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Fatumento"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   120
         TabIndex        =   18
         Top             =   195
         Width           =   7455
         Begin VB.OptionButton OptEmissao 
            Caption         =   "Emissão"
            Height          =   255
            Left            =   3240
            TabIndex        =   21
            Top             =   360
            Width           =   1095
         End
         Begin VB.OptionButton OptCaixa 
            Caption         =   "Pagamento"
            Height          =   255
            Left            =   5520
            TabIndex        =   20
            Top             =   360
            Width           =   1335
         End
         Begin VB.OptionButton OptCompetencia 
            Caption         =   "Competência"
            Height          =   255
            Left            =   600
            TabIndex        =   19
            Top             =   360
            Value           =   -1  'True
            Width           =   1935
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Filial"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   120
         TabIndex        =   14
         Top             =   4605
         Width           =   7455
         Begin MSDataListLib.DataCombo CboFilial 
            Bindings        =   "FrmRelImpostosRetidosFaturamento.frx":0000
            DataSource      =   "DatFilial"
            Height          =   315
            Left            =   960
            TabIndex        =   15
            Top             =   375
            Width           =   5775
            _ExtentX        =   10186
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "fili_tx_descricao"
            BoundColumn     =   "fili_cd_filial"
            Text            =   ""
         End
         Begin Threed.SSCommand CmdLimparFilial 
            Height          =   330
            Left            =   6840
            TabIndex        =   16
            Top             =   360
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmRelImpostosRetidosFaturamento.frx":0018
            Picture         =   "FrmRelImpostosRetidosFaturamento.frx":046A
         End
         Begin VB.Label Label1 
            Caption         =   "Nome:"
            Height          =   210
            Left            =   380
            TabIndex        =   17
            Top             =   450
            Width           =   525
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Status"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   120
         TabIndex        =   9
         Top             =   5565
         Width           =   7455
         Begin VB.CheckBox ChkCancelado 
            Caption         =   "Cancelado"
            Height          =   375
            Left            =   5520
            TabIndex        =   22
            Top             =   240
            Value           =   1  'Checked
            Width           =   1095
         End
         Begin VB.CheckBox ChkRealizado 
            Caption         =   "Realizado"
            Height          =   375
            Left            =   3240
            TabIndex        =   11
            Top             =   240
            Value           =   1  'Checked
            Width           =   1215
         End
         Begin VB.CheckBox ChkCompromissado 
            Caption         =   "Compromissado"
            Height          =   375
            Left            =   600
            TabIndex        =   10
            Top             =   240
            Value           =   1  'Checked
            Width           =   1455
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Cliente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   120
         TabIndex        =   6
         Top             =   1840
         Width           =   7455
         Begin MSMask.MaskEdBox TxtCnpj 
            Height          =   315
            Left            =   960
            TabIndex        =   7
            Top             =   300
            Width           =   2295
            _ExtentX        =   4048
            _ExtentY        =   556
            _Version        =   393216
            MaxLength       =   18
            Mask            =   "##.###.###/####-##"
            PromptChar      =   "_"
         End
         Begin VB.Label LblCNPJ 
            Caption         =   "CNPJ:"
            Height          =   210
            Left            =   360
            TabIndex        =   8
            Top             =   360
            Width           =   525
         End
      End
      Begin VB.Frame FrmPeriodo 
         Caption         =   "Entrada"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   120
         TabIndex        =   1
         Top             =   1020
         Width           =   7455
         Begin MSComCtl2.DTPicker dtPFim 
            Height          =   315
            Left            =   4800
            TabIndex        =   2
            Top             =   240
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   82116609
            CurrentDate     =   37459
         End
         Begin MSComCtl2.DTPicker dtPInicio 
            Height          =   315
            Left            =   1920
            TabIndex        =   3
            Top             =   240
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   82116609
            CurrentDate     =   37459
         End
         Begin VB.Label LblDtFim 
            Caption         =   "Fim:"
            Height          =   255
            Left            =   4320
            TabIndex        =   5
            Top             =   240
            Width           =   615
         End
         Begin VB.Label LblDtInicio 
            Caption         =   "Início:"
            Height          =   255
            Left            =   1320
            TabIndex        =   4
            Top             =   240
            Width           =   615
         End
      End
   End
   Begin MSAdodcLib.Adodc DatFilial 
      Height          =   375
      Left            =   1440
      Top             =   6600
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   661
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
      Caption         =   "Adodc2"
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
Attribute VB_Name = "FrmRelImpostosRetidosFaturamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XLT_FILTROEMPRESA As String

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
    Dim FiltroCR As String
    Dim FiltroStatus As String  'Armazenar filtro do status p/ relatório
    Dim FiltroPeriodo As String
    Dim XLT_FILTROCNPJ As String
    Dim XLT_FILTRO As String
    Dim XLT_STATUS As String
    Dim XLT_EMPRESASSELECIONADAS As String
    Dim XLO_SUBRELATORIO As ADODB.Recordset

    FrmRelImpostosRetidosFaturamento.MousePointer = vbHourglass
    XGT_CONJUNCAO = ""
    XGT_SELECAO = ""
    XGT_SELECAO = "focl_tx_Classe = 'C' AND ConsFATSFaturamento.tido_tx_sigla = 'NFFS' "
          
    'Período
    If optCompetencia.Value = True Then
        If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamento.nofi_dt_entrada >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
             " AND ConsFATSFaturamento.nofi_dt_entrada <= " & FunNuloData(dtpFim.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Entrada: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
        ElseIf (Not IsNull(dtpInicio.Value) And IsNull(dtpFim.Value)) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamento.nofi_dt_entrada >= " & FunNuloData(dtpInicio.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Entrada: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
        ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamento.nofi_dt_entrada <= " & FunNuloData(dtpFim.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Entrada: Até " & Format$(dtpFim.Value, "dd/mm/yy")
        Else
            FiltroPeriodo = "Entrada: Geral"
        End If
    
    ElseIf optCaixa.Value = True Then
        If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamento.dupl_dt_PagRec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
             " AND ConsFATSFaturamento.dupl_dt_PagRec <= " & FunNuloData(dtpFim.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Pagto.: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
        ElseIf (Not IsNull(dtpInicio.Value) And IsNull(dtpFim.Value)) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamento.dupl_dt_PagRec >= " & FunNuloData(dtpInicio.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Pagto.: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
        ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamento.dupl_dt_PagRec <= " & FunNuloData(dtpFim.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Pagto.: Até " & Format$(dtpFim.Value, "dd/mm/yy")
        Else
            FiltroPeriodo = "Pagto.: Geral"
        End If
    Else
        If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamento.nofi_dt_emissao >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
             " AND ConsFATSFaturamento.nofi_dt_emissao <= " & FunNuloData(dtpFim.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Emissão: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
        ElseIf (Not IsNull(dtpInicio.Value) And IsNull(dtpFim.Value)) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamento.nofi_dt_emissao >= " & FunNuloData(dtpInicio.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Emissão.: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
        ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
             XGT_CONJUNCAO = " AND "
             XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
              "ConsFATSFaturamento.nofi_dt_emissao <= " & FunNuloData(dtpFim.Value, NomeSgbd)
             XGT_CONJUNCAO = " AND "
             FiltroPeriodo = "Emissão: Até " & Format$(dtpFim.Value, "dd/mm/yy")
        Else
             FiltroPeriodo = "Emissão: Geral"
        End If
    
    End If
    'Filipe Roger: Correções 01/03/2016
    'Status
    If (ChkCompromissado.Value = 1 And ChkRealizado.Value = 1 And ChkCancelado.Value = 1) Or (ChkCompromissado.Value = 0 And ChkRealizado.Value = 0 And ChkCancelado.Value = 0) Then
        XLT_FILTRO = "'R','C', 'X', 'X4', 'X5', 'Z', 'X8'"
        FiltroStatus = "Status: Compromissado, Realizado e Cancelado"
        
    ElseIf ChkCompromissado.Value = 1 And ChkRealizado = 1 And ChkCancelado = 0 Then
        XLT_FILTRO = "'C', 'R'"
        FiltroStatus = "Status: Compromissado e Realizado"
        
    ElseIf ChkCompromissado.Value = 1 And ChkCancelado.Value = 1 And ChkRealizado.Value = 0 Then
        XLT_FILTRO = "'C','X', 'X4', 'X5', 'Z', 'X8'"
        FiltroStatus = "Status: Compromissado e Cancelado"
        
    ElseIf ChkRealizado.Value = 1 And ChkCancelado.Value = 1 And ChkCompromissado.Value = 0 Then
        XLT_FILTRO = "'R','X', 'X4', 'X5', 'Z', 'X8'"
        FiltroStatus = "Status: Realizado e Cancelado"
        
    ElseIf ChkCompromissado.Value = 1 And ChkRealizado = 0 And ChkCancelado = 0 Then
        XLT_FILTRO = "'C'"
        FiltroStatus = "Status: Compromissado"
        
    ElseIf ChkRealizado = 1 And ChkCompromissado.Value = 0 And ChkCancelado = 0 Then
        XLT_FILTRO = "'R'"
        FiltroStatus = "Status: Realizado"
        
    'Filipe Roger: Inclusão do Checkbox Cancelado 25/02/16
    ElseIf ChkCancelado.Value = 1 And ChkCompromissado.Value = 0 And ChkRealizado = 0 Then
        XLT_FILTRO = "'X', 'X4', 'X5', 'Z', 'X8'"
        FiltroStatus = "Status: Cancelado"
    End If
            
    XGT_CONJUNCAO = " AND "
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATSFaturamento.nofi_tx_status in (" & XLT_FILTRO & ")"
    
    'CNPJ
    If Len(Trim(Replace(Replace(Replace(Replace(TxtCnpj.Text, ".", ""), "/", ""), "-", ""), "_", ""))) > 0 Then
        
        XGT_CONJUNCAO = " AND "
        
        If Len(Trim(Replace(Replace(Replace(Replace(TxtCnpj.Text, ".", ""), "/", ""), "-", ""), "_", ""))) = 14 Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATSFaturamento.focl_tx_CgcCpf like '%" & TxtCnpj.Text & "%'"
             XLT_FILTROCNPJ = "CNPJ: " & TxtCnpj.Text
        Else
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATSFaturamento.focl_tx_CgcCpf like '%" & Mid(TxtCnpj.Text, 1, InStr(1, TxtCnpj.Text, "_") - 1) & "%'"
             XLT_FILTROCNPJ = "CNPJ: " & Mid(TxtCnpj.Text, 1, InStr(1, TxtCnpj.Text, "_") - 1) & "..."
        End If
    Else
        XLT_FILTROCNPJ = "CNPJ: Geral"
    End If
    
    If Trim$(CboFilial.Text) <> "" Then
        XGT_CONJUNCAO = " AND "
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "  fili_cd_filial = '" & Trim$(CboFilial.BoundText) & "'"
    End If
    
    'Filtra a empresa Ativa
    '----------Alteração: 29/08/2016 - Filipe Roger----------
    XLT_EMPRESASSELECIONADAS = BuscaEmpresasSelecionadas
    XGT_CONJUNCAO = " AND "
    XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFATSFaturamento.empr_cd_empresa IN (" & XLT_EMPRESASSELECIONADAS & ")"
    '--------------------------------------------------------
    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
    
    'Carrega as informações do subreport
    Set XLO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFATSFaturamentoObservacoes WHERE nofi_cd_notafiscal IN (SELECT nofi_cd_notafiscal FROM ConsFATSFaturamento WHERE " & XGT_SELECAO & ") ORDER BY nofi_nr_documento")

    'Ordenação
    If optCompetencia.Value = True Then
        XGT_SELECAO = XGT_SELECAO + " ORDER BY nofi_dt_entrada, nofi_nr_documento, focl_tx_CgcCpf"
    ElseIf optCaixa.Value = True Then
        XGT_SELECAO = XGT_SELECAO + " ORDER BY dupl_dt_PagRec, nofi_nr_documento, focl_tx_CgcCpf"
    Else
        XGT_SELECAO = XGT_SELECAO + " ORDER BY nofi_dt_emissao, nofi_nr_documento, focl_tx_CgcCpf"
    End If

    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFATSFaturamento WHERE " & XGT_SELECAO)

    If XGO_RSRELATORIO.EOF Then
          MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
          FrmRelImpostosRetidosFaturamento.MousePointer = vbDefault
       Exit Sub
    End If

    'Carrega os relatórios
    FrmVisRelatorios.Caption = "Impostos Retidos sobre o Faturamento"

    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelImpostosRetidosFaturamento.rpt")

    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1

    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields

      .GetItemByName("CodEmpresa").Text = PCodEmpresa
      .GetItemByName("FiltroStatus").Text = Chr(34) & FiltroStatus & Chr(34)
      .GetItemByName("FiltroCNPJ").Text = Chr(34) + XLT_FILTROCNPJ + Chr(34)
      .GetItemByName("FiltroPeriodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
    
    If optCompetencia.Value = True Then
        .GetItemByName("TipoRelatorio").Text = Chr(34) & "1" & Chr(34)
    ElseIf optCaixa.Value = True Then
        .GetItemByName("TipoRelatorio").Text = Chr(34) & "0" & Chr(34)
    Else
        .GetItemByName("TipoRelatorio").Text = Chr(34) & "2" & Chr(34)
    End If
      
    If CboFilial.Text <> "" Then
        .GetItemByName("FiltroFilial").Text = Chr(34) & "Filial: " & CboFilial.Text & Chr(34)
    Else
        .GetItemByName("FiltroFilial").Text = Chr(34) & "Filial: Geral" & Chr(34)
    End If
    
    '----------Alteração: 29/08/2016 - Filipe Roger----------
    .GetItemByName("FiltroEmpresa").Text = Chr(34) & "Empresas: " & XLT_FILTROEMPRESA & Chr(34)
    '--------------------------------------------------------

    End With

    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_SUBRELATORIO, "ado"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    Me.MousePointer = vbDefault
End Sub

Private Sub Form_Load()
       
'----------Alteração: 29/08/2016 - Filipe Roger----------
'subConectarControleDadosNV DatFilial, "SELECT * FROM Filiais WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & "  ORDER BY fili_tx_descricao", Estatico
 CarregaListaEmpresas
 CarregaFiltros (PCodEmpresa)
'--------------------------------------------------------
End Sub

Private Sub CmdLimparFilial_Click()
    CboFilial.BoundText = 0
    CboFilial.Text = ""
End Sub

Private Sub optCaixa_Click()
    If optCaixa.Value = True Then
        FrmPeriodo.Caption = "Pagamento"
    End If
End Sub

Private Sub optCompetencia_Click()
    If optCompetencia.Value = True Then
        FrmPeriodo.Caption = "Entrada"
    End If
End Sub

Private Sub OptEmissao_Click()
    If OptEmissao.Value = True Then
        FrmPeriodo.Caption = "Emissão"
    End If
End Sub

Private Sub CarregaListaEmpresas()
    Dim XLO_EMPRESA As ADODB.Recordset
    Dim XLT_SQL As String
    Dim XLI_INDICEEMPRESAATUAL As Integer
    Dim XLI_I As Integer
    
    XLT_SQL = "SELECT Empresas.empr_cd_Empresa, empr_tx_Fantasia, empr_tx_RazaoSocial, empr_tx_CGC " & _
               "FROM Empresas INNER JOIN FuncionarioEmpresa ON FuncionarioEmpresa.empr_cd_empresa = Empresas.empr_cd_empresa " & _
               "WHERE FuncionarioEmpresa.func_cd_operador = " & func_cd_operador & " " & _
               "ORDER BY empr_tx_Fantasia "
  
    SubQOpenRecordset XLO_EMPRESA, XLT_SQL, Estatico
    
    If Not XLO_EMPRESA.EOF Then
       XLI_INDICEEMPRESAATUAL = 0
        XLO_EMPRESA.MoveFirst
        While Not XLO_EMPRESA.EOF
          
          'Adiciona a empresa à lista
          lsbEmpresas.AddItem (XLO_EMPRESA.Fields("empr_cd_Empresa").Value & " - " & XLO_EMPRESA.Fields("empr_tx_Fantasia").Value & " (" & XLO_EMPRESA.Fields("empr_tx_CGC").Value & ")")
          
          'Guarda o indice da empresa atual que foi adiciona na lista
          If XLO_EMPRESA.Fields("empr_cd_Empresa").Value = PCodEmpresa Then
              XLI_INDICEEMPRESAATUAL = XLI_I
          End If
        
          XLI_I = XLI_I + 1
          XLO_EMPRESA.MoveNext
          
        Wend
        
        'Seleciona a empresa atual na lista
        lsbEmpresas.Selected(XLI_INDICEEMPRESAATUAL) = True
        
    End If

  XLO_EMPRESA.Close
  Set XLO_EMPRESA = Nothing
End Sub

Public Function BuscaEmpresasSelecionadas() As String
    Dim XLT_CODEMPRESAS As String
    Dim XLI_I As Integer
    
    XLT_CODEMPRESAS = ""
    XLT_FILTROEMPRESA = ""

    For XLI_I = 0 To lsbEmpresas.ListCount - 1
        If lsbEmpresas.Selected(XLI_I) Then
              XLT_CODEMPRESAS = XLT_CODEMPRESAS & RTrim(LTrim(Split(lsbEmpresas.List(XLI_I), "-")(0))) & ", "
              XLT_FILTROEMPRESA = XLT_FILTROEMPRESA & RTrim(Split(lsbEmpresas.List(XLI_I), "(")(0)) & ", "
        End If
            
    Next XLI_I
    
    If XLT_CODEMPRESAS = "" Then
        XLT_CODEMPRESAS = "0"
    Else
        XLT_CODEMPRESAS = Mid(XLT_CODEMPRESAS, 1, Len(XLT_CODEMPRESAS) - 2)
        XLT_FILTROEMPRESA = Mid(XLT_FILTROEMPRESA, 1, Len(XLT_FILTROEMPRESA) - 2)
    End If
    
    BuscaEmpresasSelecionadas = XLT_CODEMPRESAS
End Function

Private Sub lsbEmpresas_Click()

    CarregaFiltros (BuscaEmpresasSelecionadas)
End Sub

Private Sub CarregaFiltros(XLT_EMPRESAS As String)
     Dim XLI_I As Integer
     Dim XLI_COUNT As Integer
 
     For XLI_I = 0 To lsbEmpresas.ListCount - 1
         If lsbEmpresas.Selected(XLI_I) Then
            XLI_COUNT = XLI_COUNT + 1
         End If
     Next XLI_I
     
     If XLI_COUNT = 1 Then
        CboFilial.Enabled = True
        subConectarControleDadosNV DatFilial, "SELECT * FROM Filiais WHERE empr_cd_empresa IN (" & XLT_EMPRESAS & ")  ORDER BY fili_tx_descricao", Estatico
    Else
        CboFilial.Enabled = False
    End If
End Sub

Private Sub ChkSelecionarEmpresas_Click()
    
    Dim XLI_I As Integer
    For XLI_I = 0 To lsbEmpresas.ListCount - 1
        lsbEmpresas.Selected(XLI_I) = ChkSelecionarEmpresas.Value
    Next XLI_I
    
    If ChkSelecionarEmpresas.Value = 1 Then
        ChkSelecionarEmpresas.Caption = "Remover seleção"
    Else
        ChkSelecionarEmpresas.Caption = "Selecionar todas"
    End If
    
    CboFilial.Enabled = False
End Sub

