VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelCCFornecSaldo 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Relatório Saldo de Adiantamento a Fornecedores"
   ClientHeight    =   3105
   ClientLeft      =   3465
   ClientTop       =   3210
   ClientWidth     =   5625
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelCCFornecSaldo.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3105
   ScaleWidth      =   5625
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame3 
      Caption         =   "Tipo"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   120
      TabIndex        =   9
      Top             =   960
      Width           =   5380
      Begin VB.OptionButton OptAnalitico 
         Caption         =   "Analítico"
         Height          =   255
         Left            =   1200
         TabIndex        =   11
         Top             =   240
         Width           =   1215
      End
      Begin VB.OptionButton OptSintetico 
         Caption         =   "Sintético"
         Height          =   255
         Left            =   3360
         TabIndex        =   10
         Top             =   240
         Value           =   -1  'True
         Width           =   1215
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Fornecedor"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   800
      Left            =   120
      TabIndex        =   6
      Top             =   1665
      Width           =   5380
      Begin MSDataListLib.DataCombo CboFornecedor 
         Bindings        =   "FrmRelCCFornecSaldo.frx":2AFA
         Height          =   315
         Left            =   200
         TabIndex        =   7
         Top             =   300
         Width           =   4450
         _ExtentX        =   7858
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
         Left            =   4800
         TabIndex        =   8
         Top             =   300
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
         MouseIcon       =   "FrmRelCCFornecSaldo.frx":2B16
         Picture         =   "FrmRelCCFornecSaldo.frx":2F68
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Cálculo do Saldo"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   800
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   5380
      Begin MSComCtl2.DTPicker dtpFimPeriodo 
         Height          =   315
         Left            =   720
         TabIndex        =   4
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
         Format          =   130482177
         CurrentDate     =   37455
      End
      Begin VB.Label Label1 
         Caption         =   "Até:"
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   300
         Width           =   375
      End
   End
   Begin VB.CheckBox ChkApenasComSaldo 
      Caption         =   "Apenas fornecedores com saldo"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   2520
      Width           =   2655
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   4470
      TabIndex        =   1
      Top             =   2640
      Width           =   1035
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   3360
      TabIndex        =   0
      Top             =   2640
      Width           =   1035
   End
   Begin MSAdodcLib.Adodc DatFornecedor 
      Height          =   330
      Left            =   480
      Top             =   3120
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
End
Attribute VB_Name = "FrmRelCCFornecSaldo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CmdLimpar_Click()
   CboFornecedor.BoundText = 0
   CboFornecedor.Text = ""
End Sub

Private Sub Form_Load()

subManutencaoJanelasAtivas "I", "FrmRelCCFornecSaldo"
subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'F' ORDER BY focl_tx_razaosocial", Estatico

End Sub

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub cmdImprimir_Click()
    Dim FiltroPeriodo As String
    Dim FiltroFornecedor As String
    Dim FiltroSaldoAnt As String
    Dim XLT_SQL As String
    Dim xsaldo As Single
    Dim XData As String
    Dim XLT_SQLSALDOANT As String
    Dim XLO_RSSALDOANT As ADODB.Recordset

    FrmRelCCFornecSaldo.MousePointer = vbHourglass
    
    If OptSintetico.Value Then
        If Not IsNull(dtpFimPeriodo.Value) Then
          FiltroPeriodo = "Período: Até " & Format(dtpFimPeriodo.Value, "dd/mm/yyyy")
        Else
          FiltroPeriodo = "Período: Geral"
        End If
        
        If CboFornecedor.Text <> "" Then
          FiltroFornecedor = "Fornecedor: " & CboFornecedor.Text
        Else
          FiltroFornecedor = "Fornecedor: Geral"
        End If
        
        XLT_SQL = "exec spFINAdiantamento @idEmpresa = " & PCodEmpresa & ", @idFornecedor  = " & IIf(CboFornecedor.Text <> "", CboFornecedor.BoundText, "Null") & ", @dataSaldo  = " & IIf(Not IsNull(dtpFimPeriodo.Value), "'" & Format(dtpFimPeriodo.Value, "MM/DD/YYYY") & "'", "Null")
        
        'Executa a procedure e guarda o resultado no objeto rs
        Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(XLT_SQL)
    Else
        XGT_CONJUNCAO = ""
        XGT_SELECAO = ""
        XLT_SQLSALDOANT = ""
    
        'Fornecedor
        If Trim$(CboFornecedor.Text) <> "" Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "focl_cd_forncli = " & CboFornecedor.BoundText
            XGT_CONJUNCAO = " AND "
            FiltroFornecedor = "Fornecedor: " & Trim$(CboFornecedor.Text)
        Else
            FiltroFornecedor = "Fornecedor: Geral"
        End If
  
        XLT_SQLSALDOANT = XGT_SELECAO
  
        'Período
        If Not IsNull(dtpFimPeriodo.Value) Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "dupl_dt_pagrec <= " & FunNuloData(dtpFimPeriodo.Value, NomeSgbd) & ""
                XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Período: Até " & Format$(dtpFimPeriodo.Value, "dd/mm/yyyy")
        Else
            FiltroPeriodo = "Período: Geral"
        End If
          
        'Filtra a empresa Ativa
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa = " & CStr(PCodEmpresa)
  
        'Abre os recordsets e verifica se eles possuem dados
        Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelFornecedor WHERE " & XGT_SELECAO)
      
        'Calculo do Saldo Anterior
        FiltroSaldoAnt = ""
        xsaldo = 0
        
        If (Not IsNull(dtpFimPeriodo.Value)) Then
            XData = dtpFimPeriodo.Value
            If CboFornecedor.Text <> "" Then
                FiltroSaldoAnt = " AND dupl_dt_pagrec < '" & Format$(dtpFimPeriodo.Value, "mm/dd/yyyy") & "' AND focl_cd_forncli = '" & CboFornecedor.BoundText & "'"
            Else
                FiltroSaldoAnt = " AND dupl_dt_pagrec < '" & Format$(dtpFimPeriodo.Value, "mm/dd/yyyy") & "'"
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
    
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        FrmRelCCFornecSaldo.MousePointer = vbDefault
        Exit Sub
    End If
    
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
 
    FrmVisRelatorios.Caption = "Demonstrativo de Saldo de Fornecedores"
    
    If OptSintetico.Value Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelSaldoAdiantamentoFornec.rpt")
    Else
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelSaldoAdiantamentoFornecAnalitico.rpt")
    End If
      
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
    
    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields

        If OptAnalitico.Value Then
            .GetItemByName("SaldoAnterior").Text = Chr(34) + Format$(xsaldo, "Standard") + Chr(34)
            .GetItemByName("Data").Text = Chr(34) + XData + Chr(34)
        End If
        .GetItemByName("FiltroPeriodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
        .GetItemByName("FiltroFornComSaldo").Text = Chr(34) & IIf(ChkApenasComSaldo.Value, 1, 0) & Chr(34)
        .GetItemByName("FiltroFornecedor").Text = Chr(34) & FiltroFornecedor & Chr(34)
    End With
    
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    Me.MousePointer = vbDefault
      
End Sub
