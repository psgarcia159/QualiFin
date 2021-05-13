VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelBancario 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Saldo Bancário"
   ClientHeight    =   2535
   ClientLeft      =   3075
   ClientTop       =   3615
   ClientWidth     =   6690
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelDuplicatas.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2535
   ScaleWidth      =   6690
   StartUpPosition =   1  'CenterOwner
   Begin Threed.SSPanel PanPagamento 
      Height          =   375
      Left            =   135
      TabIndex        =   17
      Top             =   2100
      Visible         =   0   'False
      Width           =   3750
      _Version        =   65536
      _ExtentX        =   6615
      _ExtentY        =   661
      _StockProps     =   15
      BackColor       =   14215660
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.24
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.CheckBox ChkPagamento 
         Caption         =   "Filtrar apenas pela data de pagamento"
         ForeColor       =   &H00800000&
         Height          =   210
         Left            =   180
         TabIndex        =   18
         Top             =   85
         Width           =   3405
      End
   End
   Begin VB.TextBox TxtCCorrente 
      Height          =   330
      Left            =   675
      MaxLength       =   4
      TabIndex        =   6
      Top             =   1650
      Width           =   450
   End
   Begin MSComCtl2.DTPicker dtpInicio 
      Height          =   315
      Left            =   1740
      TabIndex        =   0
      Top             =   360
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   556
      _Version        =   393216
      CheckBox        =   -1  'True
      DateIsNull      =   -1  'True
      Format          =   20447233
      CurrentDate     =   37456
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   5580
      TabIndex        =   9
      Top             =   2100
      Width           =   1035
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir..."
      Height          =   375
      Left            =   4440
      TabIndex        =   8
      Top             =   2100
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
      Left            =   780
      TabIndex        =   10
      Top             =   60
      Width           =   5070
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3180
         TabIndex        =   1
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   20447233
         CurrentDate     =   37456
      End
      Begin VB.Label Lblfim 
         Alignment       =   2  'Center
         Caption         =   "Fim:"
         Height          =   255
         Left            =   2820
         TabIndex        =   14
         Top             =   345
         Width           =   375
      End
      Begin VB.Label Lblinicio 
         Alignment       =   2  'Center
         Caption         =   "Início:"
         Height          =   255
         Left            =   300
         TabIndex        =   13
         Top             =   345
         Width           =   735
      End
   End
   Begin Threed.SSFrame FraStatus 
      Height          =   645
      Left            =   120
      TabIndex        =   11
      Top             =   900
      Width           =   3405
      _Version        =   65536
      _ExtentX        =   6006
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
      Begin VB.CheckBox ChkCompromissado 
         Caption         =   "Compromissado"
         Height          =   210
         Left            =   1770
         TabIndex        =   3
         Top             =   285
         Width           =   1470
      End
      Begin VB.CheckBox ChkPrevisto 
         Caption         =   "Previsto"
         Height          =   225
         Left            =   420
         TabIndex        =   2
         Top             =   270
         Width           =   1395
      End
   End
   Begin MSAdodcLib.Adodc DatBanco 
      Height          =   330
      Left            =   -675
      Top             =   30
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
   Begin MSDataListLib.DataCombo CboCCorrente2 
      Bindings        =   "FrmRelDuplicatas.frx":2AFA
      Height          =   330
      Left            =   1155
      TabIndex        =   7
      Top             =   1650
      Width           =   5115
      _ExtentX        =   9022
      _ExtentY        =   582
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "desccombo"
      BoundColumn     =   "coco_cd_codigo"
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
   Begin Threed.SSFrame FraConciliacao 
      Height          =   645
      Left            =   3600
      TabIndex        =   12
      Top             =   900
      Width           =   3015
      _Version        =   65536
      _ExtentX        =   5318
      _ExtentY        =   1138
      _StockProps     =   14
      Caption         =   "Conciliação"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.CheckBox ChkConciliado 
         Caption         =   "Conciliado"
         Height          =   225
         Left            =   315
         TabIndex        =   4
         Top             =   285
         Value           =   1  'Checked
         Width           =   1065
      End
      Begin VB.CheckBox ChkNaoConciliado 
         Caption         =   "Não Conciliado"
         Height          =   210
         Left            =   1545
         TabIndex        =   5
         Top             =   285
         Value           =   1  'Checked
         Width           =   1425
      End
   End
   Begin Threed.SSCommand CmdLimparHistorico 
      Height          =   330
      Left            =   6285
      TabIndex        =   16
      Top             =   1650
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
      MouseIcon       =   "FrmRelDuplicatas.frx":2B11
      Picture         =   "FrmRelDuplicatas.frx":2F63
   End
   Begin VB.Label LblBanco 
      Alignment       =   1  'Right Justify
      Caption         =   "Banco:"
      Height          =   255
      Left            =   120
      TabIndex        =   15
      Top             =   1680
      Width           =   540
   End
End
Attribute VB_Name = "FrmRelBancario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim XBanco As String
Dim XAgencia As String, XConta As String

Private Sub CboCCorrente2_Change()
    If CboCCorrente2.Text <> "" Then
        DatBanco.Recordset.Bookmark = CboCCorrente2.SelectedItem
        TxtCCorrente.Text = CboCCorrente2.BoundText
    End If
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdImprimir_Click()
  Dim FiltroStatus As String, FiltroPeriodo As String
  Dim FiltroBanco As String, FiltroConcilia As String
  Dim XLT_SELECAOSALDO As String, XLT_CONJSALDO As String
  Dim XStatus As String, XStatus2 As String, XLT_SALDO As String
  Dim XLO_RSSALDOANT As ADODB.Recordset
  Dim XLO_RSCCORRENTE As ADODB.Recordset
  Dim XLO_RSEMPRESA As ADODB.Recordset ' Declaração em 11/08/08 - Patrícia.
  
  
  FrmRelBancario.MousePointer = vbHourglass
  XStatus2 = ""
  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""
  
  XGT_SELECAO = "ConsFINRazaoConsolidado.tido_tx_bancario = '1'"
  XLT_SELECAOSALDO = "ConsFINRazaoConsolidado.tido_tx_bancario = '1'"
  XGT_CONJUNCAO = " AND "
  XLT_CONJSALDO = " AND "
  
  'Período
  If XFormulario = "RelSaldoBancario" Then
    If ChkPagamento.Value = 1 Then 'Filtrar pela data de pagamento
        If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
          XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "(ConsFINRazaoConsolidado.dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
            " AND ConsFINRazaoConsolidado.dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
          FiltroPeriodo = "Período (Data Pagamento): " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
          XGT_CONJUNCAO = " AND "
        ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
          XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "(ConsFINRazaoConsolidado.dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ")"
          FiltroPeriodo = "Período (Data Pagamento): A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
          XGT_CONJUNCAO = " AND "
        ElseIf IsNull(dtpInicio.Value) And (Not IsNull(dtpFim.Value)) Then
          XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "(ConsFINRazaoConsolidado.dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
          FiltroPeriodo = "Período (Data Pagamento): Até " & Format$(dtpFim.Value, "dd/mm/yy")
          XGT_CONJUNCAO = " AND "
        Else
          FiltroPeriodo = "Período: Geral"
        End If
    Else
        If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
          XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "((ConsFINRazaoConsolidado.dupl_dt_vencimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
            " AND ConsFINRazaoConsolidado.dupl_dt_vencimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & _
            " AND ConsFINRazaoConsolidado.dupl_tx_status <> 'R')" & _
            " OR (ConsFINRazaoConsolidado.dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
            " AND ConsFINRazaoConsolidado.dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & "" & _
            " AND ConsFINRazaoConsolidado.dupl_dt_concilia IS NULL)" & _
            " OR (ConsFINRazaoConsolidado.dupl_dt_concilia >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
            " AND ConsFINRazaoConsolidado.dupl_dt_concilia <= " & FunNuloData(dtpFim.Value, NomeSgbd) & "" & _
            " AND ConsFINRazaoConsolidado.dupl_dt_concilia IS NOT NULL))"
          FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
          XGT_CONJUNCAO = " AND "
        ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
          XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "((ConsFINRazaoConsolidado.dupl_dt_vencimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
            " AND ConsFINRazaoConsolidado.dupl_tx_status <> 'R')" & _
            " OR (ConsFINRazaoConsolidado.dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & _
            " AND ConsFINRazaoConsolidado.dupl_dt_concilia IS NULL)" & _
            " OR (ConsFINRazaoConsolidado.dupl_dt_concilia >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & _
            " AND ConsFINRazaoConsolidado.dupl_dt_concilia IS NOT NULL))"
          FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
          XGT_CONJUNCAO = " AND "
        ElseIf IsNull(dtpInicio.Value) And (Not IsNull(dtpFim.Value)) Then
          XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "((ConsFINRazaoConsolidado.dupl_dt_vencimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & _
            " AND ConsFINRazaoConsolidado.dupl_tx_status <> 'R')" & _
            " OR (ConsFINRazaoConsolidado.dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & "" & _
            " AND ConsFINRazaoConsolidado.dupl_dt_concilia IS NULL)" & _
            " OR (ConsFINRazaoConsolidado.dupl_dt_concilia <= " & FunNuloData(dtpFim.Value, NomeSgbd) & "" & _
            " AND ConsFINRazaoConsolidado.dupl_dt_concilia IS NOT NULL))"
          FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "dd/mm/yy")
          XGT_CONJUNCAO = " AND "
        Else
          FiltroPeriodo = "Período: Geral"
        End If
    End If
  Else
    If ChkPagamento.Value = 1 Then 'Filtrar pela data de pagamento
        If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
          XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "(ConsFINRazaoConsolidado.dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
            " AND ConsFINRazaoConsolidado.dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
          FiltroPeriodo = "Período (Data Pagamento): " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
          XGT_CONJUNCAO = " AND "
        ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
          XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "(ConsFINRazaoConsolidado.dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ")"
          FiltroPeriodo = "Período (Data Pagamento): A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
          XGT_CONJUNCAO = " AND "
        ElseIf IsNull(dtpInicio.Value) And (Not IsNull(dtpFim.Value)) Then
          XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "(ConsFINRazaoConsolidado.dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
          FiltroPeriodo = "Período (Data Pagamento): Até " & Format$(dtpFim.Value, "dd/mm/yy")
          XGT_CONJUNCAO = " AND "
        Else
          FiltroPeriodo = "Período: Geral"
        End If
        
        'FILTRO PARA O SALDO ANTERIOR
        If (Not IsNull(dtpInicio.Value)) Then
          XLT_SELECAOSALDO = XLT_SELECAOSALDO & XLT_CONJSALDO & _
            "(ConsFINRazaoConsolidado.dupl_dt_pagrec < " & FunNuloData(dtpInicio.Value, NomeSgbd) & ")"
            XLT_CONJSALDO = " AND "
        End If
    Else
        If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
          XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "((ConsFINRazaoConsolidado.dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
            " AND ConsFINRazaoConsolidado.dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & _
            " AND ConsFINRazaoConsolidado.dupl_dt_concilia IS NULL)" & _
            " OR (ConsFINRazaoConsolidado.dupl_dt_concilia >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
            " AND ConsFINRazaoConsolidado.dupl_dt_concilia <= " & FunNuloData(dtpFim.Value, NomeSgbd) & "" & _
            " AND ConsFINRazaoConsolidado.dupl_dt_concilia IS NOT NULL))"
          FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
          XGT_CONJUNCAO = " AND "
        ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
          XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "((ConsFINRazaoConsolidado.dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
            " AND ConsFINRazaoConsolidado.dupl_dt_concilia IS NULL)" & _
            " OR (ConsFINRazaoConsolidado.dupl_dt_concilia >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & _
            " AND ConsFINRazaoConsolidado.dupl_dt_concilia IS NOT NULL))"
          FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
          XGT_CONJUNCAO = " AND "
        ElseIf IsNull(dtpInicio.Value) And (Not IsNull(dtpFim.Value)) Then
          XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "((ConsFINRazaoConsolidado.dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & _
            " AND ConsFINRazaoConsolidado.dupl_dt_concilia IS NULL)" & _
            " OR (ConsFINRazaoConsolidado.dupl_dt_concilia <= " & FunNuloData(dtpFim.Value, NomeSgbd) & "" & _
            " AND ConsFINRazaoConsolidado.dupl_dt_concilia IS NOT NULL))"
          FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "dd/mm/yy")
          XGT_CONJUNCAO = " AND "
        Else
          FiltroPeriodo = "Período: Geral"
        End If
        
        'FILTRO PARA O SALDO ANTERIOR
        If (Not IsNull(dtpInicio.Value)) Then
          XLT_SELECAOSALDO = XLT_SELECAOSALDO & XLT_CONJSALDO & _
            "((ConsFINRazaoConsolidado.dupl_dt_pagrec < " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
            " AND ConsFINRazaoConsolidado.dupl_dt_concilia IS NULL)" & _
            " OR (ConsFINRazaoConsolidado.dupl_dt_concilia < " & FunNuloData(dtpInicio.Value, NomeSgbd) & ")" & _
            " AND ConsFINRazaoConsolidado.dupl_dt_concilia IS NOT NULL)"
            XLT_CONJSALDO = " AND "
        End If
    End If
  End If
  
  'Status
  If XFormulario = "RelSaldoBancario" Then
    If (ChkPrevisto.Value = ChkCompromissado.Value) And ChkPrevisto.Value <> 0 Then
      FiltroStatus = "Status: Geral"
      XStatus = "T" 'Todos
      
      'garantir que notas canceladas não entrem nos relatórios
      XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
          "(ConsFINRazaoConsolidado.dupl_tx_status = 'P' " & _
          " OR ConsFINRazaoConsolidado.dupl_tx_status = 'C' " & _
          " OR ConsFINRazaoConsolidado.dupl_tx_status = 'R') "
      XGT_CONJUNCAO = " AND "
        
      'FILTRO PARA O SALDO ANTERIOR
      XLT_SELECAOSALDO = XLT_SELECAOSALDO + XLT_CONJSALDO + _
          "(ConsFINRazaoConsolidado.dupl_tx_status = 'P' " & _
          " OR ConsFINRazaoConsolidado.dupl_tx_status = 'C' " & _
          " OR ConsFINRazaoConsolidado.dupl_tx_status = 'R')"
      XLT_CONJSALDO = " AND "
    Else
      If ChkPrevisto.Value = 1 Then 'Previsto e Realizado
        XStatus = "P"
        XStatus2 = "R"
        FiltroStatus = "Status: Previsto e Realizado"
      ElseIf ChkCompromissado.Value = 1 Then 'Compromissado e Realizado
        XStatus = "C"
        XStatus2 = "R"
        FiltroStatus = "Status: Compromissado e Realizado"
      Else 'Realizado
        XStatus = "R"
        FiltroStatus = "Status: Realizado"
      End If
      If XStatus2 <> "" Then 'Existe mais um status além de Realizado
        XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
          "(ConsFINRazaoConsolidado.dupl_tx_status = '" & XStatus & _
          "' OR ConsFINRazaoConsolidado.dupl_tx_status = '" & XStatus2 & "')"
        XGT_CONJUNCAO = " AND "
        
        'FILTRO PARA O SALDO ANTERIOR
        XLT_SELECAOSALDO = XLT_SELECAOSALDO + XLT_CONJSALDO + _
          "(ConsFINRazaoConsolidado.dupl_tx_status = '" & XStatus & _
          "' OR ConsFINRazaoConsolidado.dupl_tx_status = '" & XStatus2 & "')"
        XLT_CONJSALDO = " AND "
      Else
        XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINRazaoConsolidado.dupl_tx_status = '" & XStatus & "'"
        XGT_CONJUNCAO = " AND "
        
        'FILTRO PARA O SALDO ANTERIOR
        XLT_SELECAOSALDO = XLT_SELECAOSALDO + XLT_CONJSALDO + "ConsFINRazaoConsolidado.dupl_tx_status = '" & XStatus & "'"
        XLT_CONJSALDO = " AND "
      End If
    End If
  Else
    XStatus = "R"
    XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINRazaoConsolidado.dupl_tx_status = '" & XStatus & "'"
    XGT_CONJUNCAO = " AND "
    
    'FILTRO PARA O SALDO ANTERIOR
    XLT_SELECAOSALDO = XLT_SELECAOSALDO + XLT_CONJSALDO + "ConsFINRazaoConsolidado.dupl_tx_status = '" & XStatus & "'"
    XLT_CONJSALDO = " AND "
  End If
                  
  'Conciliação
  If ChkConciliado.Value = ChkNaoConciliado.Value Then
    FiltroConcilia = "Conciliado e Não Conciliado"
  Else
    If ChkConciliado.Value = 1 Then
      FiltroConcilia = "Conciliado"
      XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINRazaoConsolidado.dupl_dt_concilia IS NOT NULL"
      XGT_CONJUNCAO = " AND "
      
      'FILTRO PARA O SALDO ANTERIOR
      XLT_SELECAOSALDO = XLT_SELECAOSALDO + XLT_CONJSALDO + "ConsFINRazaoConsolidado.dupl_dt_concilia IS NOT NULL"
      XLT_CONJSALDO = " AND "
    ElseIf ChkNaoConciliado.Value = 1 Then
      FiltroConcilia = "Não Conciliado"
      XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINRazaoConsolidado.dupl_dt_concilia IS NULL"
      XGT_CONJUNCAO = " AND "
      
      'FILTRO PARA O SALDO ANTERIOR
      XLT_SELECAOSALDO = XLT_SELECAOSALDO + XLT_CONJSALDO + "ConsFINRazaoConsolidado.dupl_dt_concilia IS NULL"
      XLT_CONJSALDO = " AND "
    End If
  End If
          
  'Banco
  If Trim$(CboCCorrente2.Text) <> "" Then
    DatBanco.Recordset.Bookmark = CboCCorrente2.SelectedItem
    XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINRazaoConsolidado.coco_cd_codigo = " + _
      CStr(CboCCorrente2.BoundText)
    FiltroBanco = "Banco: " & Trim$(DatBanco.Recordset.Fields("banc_tx_descricao")) & _
      " Agência: " & Trim$(DatBanco.Recordset.Fields("coco_nm_agencia")) & _
      " Conta: " & Trim$(DatBanco.Recordset.Fields("coco_tx_conta")) & ""
    XGT_CONJUNCAO = " AND "
    
    'FILTRO PARA O SALDO ANTERIOR
    XLT_SELECAOSALDO = XLT_SELECAOSALDO + XLT_CONJSALDO + "ConsFINRazaoConsolidado.coco_cd_codigo = " + _
      CStr(CboCCorrente2.BoundText)
    XLT_CONJSALDO = " AND "
  Else
    FiltroBanco = "Banco, Agência e Conta: Geral"
  End If
           
  'Filtra a empresa Ativa
  XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINRazaoConsolidado.empr_cd_empresa = " + CStr(PCodEmpresa)
  
  'Abre os recordsets e verifica se eles possuem dados
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRazaoConsolidado WHERE " & XGT_SELECAO)
  If XGO_RSRELATORIO.EOF Then
    MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
    FrmRelBancario.MousePointer = vbDefault
    Exit Sub
  End If
  
  'FILTRO PARA O SALDO ANTERIOR
  XLT_SELECAOSALDO = XLT_SELECAOSALDO + XLT_CONJSALDO + "ConsFINRazaoConsolidado.empr_cd_empresa = " + CStr(PCodEmpresa)
  Set XLO_RSSALDOANT = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRazaoConsolidado WHERE " & XLT_SELECAOSALDO)
    
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
    
  'Abre os relatórios
  If XFormulario = "RelSaldoBancario" Then
    FrmVisRelatorios.Caption = "Relação de Saldo Bancário"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelSaldoBanco.rpt")
  ElseIf XFormulario = "RelRazaoBancario" Then
    FrmVisRelatorios.Caption = "Relação de Razão Bancário"
    SubQOpenRecordset XLO_RSEMPRESA, "SELECT empr_tx_cliente FROM Empresas", "Estatico"
    If Not (XLO_RSEMPRESA.EOF) Then ' If inserido em 11/08/08 - Patrícia. Anteriormente não havia a verificação se o cliente fosse APAE, dessa forma, independente do cliente, o arquivo era sempre RazaoBancario.rpt
        If Trim(XLO_RSEMPRESA!empr_tx_cliente) = "APAE" Then
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RazaoBancarioAPAE.rpt")
        Else
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RazaoBancario.rpt")
        End If
    End If
    XLO_RSEMPRESA.Close
    
  ElseIf XFormulario = "RelResumoBancario" Then
    FrmVisRelatorios.Caption = "Relação de Resumo Bancário"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\ResumoBancario.rpt")
  End If
  
  'Passa o recordset para o relatório
  If XFormulario = "RelResumoBancario" Then
    Set XLO_RSCCORRENTE = ConexaoRelatorio.Execute("SELECT * FROM ConsFINContaCorrente WHERE empr_cd_empresa = " & PCodEmpresa & " ")
    'XGR_RELATORIO.Database.SetDataSource XLO_RSSALDOANT, 3, 1
    XGR_RELATORIO.Database.SetDataSource XLO_RSCCORRENTE, 3, 1
  Else
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  End If
  
  If Not IsDate(dtpInicio.Value) Then
    XLT_SALDO = "N"
  Else
   XLT_SALDO = "S"
  End If
  
  'Ativa os Relatórios
  
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("Periodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
    If XFormulario <> "RelResumoBancario" Then
      .GetItemByName("Banco").Text = Chr(34) & FiltroBanco & Chr(34)
    End If
    .GetItemByName("Concilia").Text = Chr(34) & FiltroConcilia & Chr(34)
    If XFormulario = "RelSaldoBancario" Then
      .GetItemByName("Status").Text = Chr(34) & FiltroStatus & Chr(34)
    Else
      .GetItemByName("CalculaSaldo").Text = Chr(34) & XLT_SALDO & Chr(34)
    End If
    .GetItemByName("CodEmpresa").Text = Chr(34) & CStr(PCodEmpresa) & Chr(34)
  End With
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  If XFormulario = "RelResumoBancario" Then
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSRELATORIO, "ConsFluxoCaixa"
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_RSSALDOANT, "ConsFluxoCaixaSA"
  Else
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_RSSALDOANT, "ConsFluxoCaixa"
  End If
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
  FrmRelBancario.MousePointer = vbDefault
End Sub

Private Sub CmdLimparHistorico_Click()
    CboCCorrente2.BoundText = 0
    CboCCorrente2.Text = ""
End Sub

Sub SubRelResumoBancario()
  FrmRelBancario.Caption = "Resumo Bancário"
  FraStatus.Visible = False
  'CboCCorrente2.Width = 5820
  'CmdLimparHistorico.Visible = False
  FraConciliacao.Left = (FrmRelBancario.Width - FraConciliacao.Width) / 2
End Sub

Sub SubRelRazaoBancario()
  FrmRelBancario.Caption = "Razão Bancário"
  FraStatus.Visible = False
  PanPagamento.Visible = True
  'CboCCorrente2.Width = 5820
  'CmdLimparHistorico.Visible = False
  FraConciliacao.Left = (FrmRelBancario.Width - FraConciliacao.Width) / 2
End Sub

Sub SubRelSasdoBancario()
  FraPeriodo.Caption = "Cálculo do Saldo"
  PanPagamento.Visible = True
  FraPeriodo.Width = 3450
  FraPeriodo.Left = (FrmRelBancario.Width - FraPeriodo.Width) / 2
  LblInicio.Visible = False
  dtpInicio.Visible = False
  LblFim.Caption = "Até:"
  LblFim.Left = 1080
  dtpFim.Left = 1500
End Sub

Private Sub Form_Load()
  subManutencaoJanelasAtivas "I", "FrmRelBancario"
  subConectarControleDadosNV DatBanco, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
  
  Set Formulario = FrmRelBancario
  If XFormulario = "RelSaldoBancario" Then
    SubRelSasdoBancario
  ElseIf XFormulario = "RelRazaoBancario" Then
    SubRelRazaoBancario
  Else
    SubRelResumoBancario
  End If
End Sub

Private Sub TxtCCorrente_GotFocus()
    Call subSelecionaTXT(TxtCCorrente)
End Sub


Private Sub TxtCCorrente_LostFocus()
    If TxtCCorrente.Text <> "" Then
        CboCCorrente2.BoundText = TxtCCorrente.Text
        If CboCCorrente2.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            TxtCCorrente.SetFocus
        End If
    End If
End Sub


