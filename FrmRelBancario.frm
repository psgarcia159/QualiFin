VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelBancario 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Saldo Bancário"
   ClientHeight    =   7830
   ClientLeft      =   3075
   ClientTop       =   3615
   ClientWidth     =   7500
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelBancario.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7830
   ScaleWidth      =   7500
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Caption         =   "Contas Correntes"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3240
      Left            =   120
      TabIndex        =   20
      Top             =   3500
      Width           =   7250
      Begin VB.CheckBox ChkSelecionarTodasCC 
         Caption         =   "Selecionar todas"
         Height          =   255
         Left            =   160
         TabIndex        =   24
         Top             =   240
         Width           =   2415
      End
      Begin VB.ListBox lsbContas 
         Height          =   2535
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   21
         Top             =   540
         Width           =   7000
      End
   End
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
      Height          =   1860
      Left            =   120
      TabIndex        =   17
      Top             =   1600
      Width           =   7250
      Begin VB.CheckBox ChkSelecionarEmpresas 
         Caption         =   "Selecionar todas"
         Height          =   255
         Left            =   160
         TabIndex        =   19
         Top             =   240
         Width           =   2415
      End
      Begin VB.ListBox lsbEmpresas 
         Height          =   1185
         ItemData        =   "FrmRelBancario.frx":2AFA
         Left            =   120
         List            =   "FrmRelBancario.frx":2AFC
         Style           =   1  'Checkbox
         TabIndex        =   18
         Top             =   550
         Width           =   7000
      End
   End
   Begin Threed.SSPanel PanPagamento 
      Height          =   375
      Left            =   120
      TabIndex        =   12
      Top             =   6840
      Width           =   7250
      _Version        =   65536
      _ExtentX        =   12788
      _ExtentY        =   661
      _StockProps     =   15
      BackColor       =   14215660
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.CheckBox ChkFiltroSaldo 
         BackColor       =   &H00D8E9EC&
         Caption         =   "Mostrar apenas contas com saldo"
         ForeColor       =   &H00800000&
         Height          =   210
         Left            =   3800
         MaskColor       =   &H00D8E9EC&
         TabIndex        =   23
         Top             =   85
         Width           =   3045
      End
      Begin VB.CheckBox ChkPagamento 
         BackColor       =   &H00D8E9EC&
         Caption         =   "Filtrar apenas pela data de pagamento"
         ForeColor       =   &H00800000&
         Height          =   210
         Left            =   180
         TabIndex        =   13
         Top             =   85
         Width           =   3165
      End
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   6330
      TabIndex        =   6
      Top             =   7320
      Width           =   1035
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir..."
      Height          =   375
      Left            =   5200
      TabIndex        =   5
      Top             =   7320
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
      Height          =   700
      Left            =   120
      TabIndex        =   7
      Top             =   60
      Width           =   4250
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   2600
         TabIndex        =   0
         Top             =   250
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   114098177
         CurrentDate     =   37456
      End
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   600
         TabIndex        =   22
         Top             =   250
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   114098177
         CurrentDate     =   37456
      End
      Begin VB.Label Lblfim 
         Alignment       =   2  'Center
         Caption         =   "Fim:"
         Height          =   255
         Left            =   2200
         TabIndex        =   11
         Top             =   300
         Width           =   375
      End
      Begin VB.Label Lblinicio 
         Alignment       =   2  'Center
         Caption         =   "Início:"
         Height          =   255
         Left            =   20
         TabIndex        =   10
         Top             =   300
         Width           =   675
      End
   End
   Begin Threed.SSFrame FraStatus 
      Height          =   700
      Left            =   4440
      TabIndex        =   8
      Top             =   60
      Width           =   2925
      _Version        =   65536
      _ExtentX        =   5159
      _ExtentY        =   1235
      _StockProps     =   14
      Caption         =   "Incluir Status"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.19
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.CheckBox ChkCompromissado 
         Caption         =   "Compromissado"
         Height          =   210
         Left            =   1300
         TabIndex        =   2
         Top             =   300
         Width           =   1470
      End
      Begin VB.CheckBox ChkPrevisto 
         Caption         =   "Previsto"
         Height          =   225
         Left            =   180
         TabIndex        =   1
         Top             =   300
         Width           =   1395
      End
   End
   Begin MSAdodcLib.Adodc DatBanco 
      Height          =   330
      Left            =   120
      Top             =   360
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
   Begin Threed.SSFrame FraConciliacao 
      Height          =   780
      Left            =   120
      TabIndex        =   9
      Top             =   800
      Width           =   4250
      _Version        =   65536
      _ExtentX        =   7497
      _ExtentY        =   1376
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
         TabIndex        =   3
         Top             =   285
         Value           =   1  'Checked
         Width           =   1065
      End
      Begin VB.CheckBox ChkNaoConciliado 
         Caption         =   "Não Conciliado"
         Height          =   210
         Left            =   1545
         TabIndex        =   4
         Top             =   285
         Value           =   1  'Checked
         Width           =   1425
      End
   End
   Begin Threed.SSFrame FraOrdenar 
      Height          =   780
      Left            =   4440
      TabIndex        =   14
      Top             =   800
      Width           =   2925
      _Version        =   65536
      _ExtentX        =   5159
      _ExtentY        =   1376
      _StockProps     =   14
      Caption         =   "Ordenar Data"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.OptionButton OptConciliacao 
         Caption         =   "Conciliação"
         Height          =   375
         Left            =   1600
         TabIndex        =   16
         Top             =   300
         Width           =   1200
      End
      Begin VB.OptionButton OptPagamento 
         Caption         =   "Pagamento"
         Height          =   195
         Left            =   240
         TabIndex        =   15
         Top             =   360
         Width           =   1215
      End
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
Dim XLT_FILTROEMPRESA As String

Private Sub Adodc1_WillMove(ByVal adReason As ADODB.EventReasonEnum, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)

End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
  Dim FiltroStatus As String, FiltroPeriodo As String
  Dim FiltroBanco As String, FiltroConcilia As String
  Dim XLT_SELECAOSALDO As String, XLT_CONJSALDO As String
  Dim XStatus As String, XStatus2 As String, XLT_SALDO As String
  Dim XLO_RSSALDOANT As ADODB.Recordset
  Dim XLO_RSCCORRENTE As ADODB.Recordset
  Dim XLO_RSEMPRESA As ADODB.Recordset ' Declaração em 11/08/08 - Patrícia.
  Dim XLO_XLTSALDOZERO As String '27/04/10
  Dim XLT_EMPRESASSELECIONADAS As String
  Dim XLT_CGCEMPRESASSELECIONADAS As String
  
  If ChkFiltroSaldo.Value = 1 Then
    XLO_XLTSALDOZERO = "1"
  Else
    XLO_XLTSALDOZERO = "0"
  End If
  
  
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
   
  DatBanco.Recordset.MoveFirst
    
    Dim XLT_CONTAS As String
    Dim XLI_I As Integer
    For XLI_I = 0 To lsbContas.ListCount - 1
        If lsbContas.Selected(XLI_I) Then
              XLT_CONTAS = XLT_CONTAS & RTrim(LTrim(Split(lsbContas.List(XLI_I), "-")(0))) & ", "
              
              If lsbContas.SelCount = 1 Then
                 DatBanco.Recordset.Move (XLI_I)
              End If
        End If
            
    Next XLI_I
 
    If (XLT_CONTAS <> "") Then
        XLT_CONTAS = Mid(XLT_CONTAS, 1, Len(XLT_CONTAS) - 2)
        XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINRazaoConsolidado.coco_cd_codigo IN ( " & XLT_CONTAS & " ) "
    End If
  
  
  If lsbContas.SelCount = 1 Then
    FiltroBanco = "C/C: " & Trim$(DatBanco.Recordset.Fields("banc_tx_descricao")) & _
      " Agência: " & Trim$(DatBanco.Recordset.Fields("coco_nm_agencia")) & _
      " Conta: " & Trim$(DatBanco.Recordset.Fields("coco_tx_conta")) & ""
    XGT_CONJUNCAO = " AND "
    
    'FILTRO PARA O SALDO ANTERIOR
    XLT_SELECAOSALDO = XLT_SELECAOSALDO + XLT_CONJSALDO + "ConsFINRazaoConsolidado.coco_cd_codigo = " & CStr(XLT_CONTAS)
    XLT_CONJSALDO = " AND "
  Else
    FiltroBanco = "Banco, Agência e Conta: Geral"
  End If
           
  'Filtra a empresa Ativa
  'XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + " ConsFINRazaoConsolidado.empr_cd_empresa = " + CStr(PCodEmpresa)
  XLT_EMPRESASSELECIONADAS = BuscaEmpresasSelecionadas
  XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + " ConsFINRazaoConsolidado.empr_cd_empresa IN (" & XLT_EMPRESASSELECIONADAS & ")"
  
  
  If XFormulario <> "RelSaldoBancario" Then
    If (OptPagamento.Value) Then
        XGT_SELECAO = XGT_SELECAO & " ORDER BY dupl_dt_PagRec, dupl_dt_concilia"
    Else
        XGT_SELECAO = XGT_SELECAO & " ORDER BY dupl_dt_concilia, dupl_dt_PagRec"
    End If
  End If
  
  
  
  'Abre os recordsets e verifica se eles possuem dados
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRazaoConsolidado WHERE " & XGT_SELECAO)
  If XGO_RSRELATORIO.EOF Then
    MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
    FrmRelBancario.MousePointer = vbDefault
    Exit Sub
  End If
  
  'FILTRO PARA O SALDO ANTERIOR
  'XLT_SELECAOSALDO = XLT_SELECAOSALDO + XLT_CONJSALDO + "ConsFINRazaoConsolidado.empr_cd_empresa = " + CStr(PCodEmpresa)
  XLT_SELECAOSALDO = XLT_SELECAOSALDO + XLT_CONJSALDO + "ConsFINRazaoConsolidado.empr_cd_empresa IN (" & XLT_EMPRESASSELECIONADAS & ")"
  Set XLO_RSSALDOANT = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRazaoConsolidado WHERE " & XLT_SELECAOSALDO)
    
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
    
  'Abre os relatórios
  If XFormulario = "RelSaldoBancario" Then
    FrmVisRelatorios.Caption = "Relação de Saldo Bancário"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelSaldoBanco.rpt")
  ElseIf XFormulario = "RelRazaoBancario" Then
    FrmVisRelatorios.Caption = "Relação de Razão Bancário"
    SubQOpenRecordset XLO_RSEMPRESA, "SELECT empr_tx_cliente FROM Empresas", "Estatico"
    If Not (XLO_RSEMPRESA.EOF) Then ' If inserido em 11/08/08 - Patrícia. Anteriormente não havia a verificação se o cliente fosse APAE, dessa forma, independente do cliente, o arquivo era sempre RazaoBancario.rpt
        If Trim(XLO_RSEMPRESA!empr_tx_cliente) = "APAE" Then
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RazaoBancarioAPAE.rpt")
        Else
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RazaoBancario.rpt")
        End If
    End If
    XLO_RSEMPRESA.Close
    
  ElseIf XFormulario = "RelResumoBancario" Then
    FrmVisRelatorios.Caption = "Relação de Resumo Bancário"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\ResumoBancario.rpt")
  End If
  
  'Passa o recordset para o relatório
  If XFormulario = "RelResumoBancario" Then
    XLT_CGCEMPRESASSELECIONADAS = BuscaCGCEmpresasSelecionadas
    
    'Alteração filtro CC por CGC Raiz - Samuel 27/09/18
    If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
        Set XLO_RSCCORRENTE = ConexaoRelatorio.Execute("SELECT * FROM ConsFINContaCorrente WHERE coco_tx_CGCRaiz IN (" & XLT_CGCEMPRESASSELECIONADAS & ")")
    Else
        Set XLO_RSCCORRENTE = ConexaoRelatorio.Execute("SELECT * FROM ConsFINContaCorrente WHERE empr_cd_empresa = " & PCodEmpresa & " ")
    End If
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
  
  XLT_FILTROEMPRESA = "Empresas: " & XLT_FILTROEMPRESA
  
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("Periodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
    If XFormulario <> "RelResumoBancario" Then
      .GetItemByName("Banco").Text = Chr(34) & FiltroBanco & Chr(34)
    Else
        If IsNull(dtpInicio.Value) Then
            .GetItemByName("SemSaldoAnterior").Text = Chr(34) & "S" & Chr(34)
        Else
            .GetItemByName("SemSaldoAnterior").Text = Chr(34) & "N" & Chr(34)
        End If
    End If
        .GetItemByName("Concilia").Text = Chr(34) & FiltroConcilia & Chr(34)
    If XFormulario = "RelSaldoBancario" Then
      .GetItemByName("Status").Text = Chr(34) & FiltroStatus & Chr(34)
      .GetItemByName("SaldoZero").Text = Chr(34) & XLO_XLTSALDOZERO & Chr(34) '27/04/10
    Else
      .GetItemByName("CalculaSaldo").Text = Chr(34) & XLT_SALDO & Chr(34)
    End If
    .GetItemByName("CodEmpresa").Text = Chr(34) & CStr(PCodEmpresa) & Chr(34)
    If PCliente <> "APAE" Then
        .GetItemByName("FiltroEmpresa").Text = Chr(34) & XLT_FILTROEMPRESA & Chr(34)
    End If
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


Sub SubRelResumoBancario()
  FrmRelBancario.Caption = "Resumo Bancário"
  'FraStatus.Visible = False
  FraStatus.Enabled = False
  'CboCCorrente2.Width = 5820
  'CmdLimparHistorico.Visible = False
'  FraConciliacao.Left = (FrmRelBancario.Width - FraConciliacao.Width) / 2
'  FraOrdenar.Left = (FrmRelBancario.Width - FraOrdenar.Width) / 2
  ChkFiltroSaldo.Visible = False
End Sub

Sub SubRelRazaoBancario()
  FrmRelBancario.Caption = "Razão Bancário"
'  FraStatus.Visible = False
'  PanPagamento.Visible = True
  FraStatus.Enabled = False
  PanPagamento.Enabled = True
  'CboCCorrente2.Width = 5820
  'CmdLimparHistorico.Visible = False
'  FraConciliacao.Left = (FrmRelBancario.Width - FraConciliacao.Width) / 2
'  FraOrdenar.Left = (FrmRelBancario.Width - FraOrdenar.Width) / 2
  ChkFiltroSaldo.Visible = False
End Sub

Sub SubRelSaldoBancario()
  FraPeriodo.Caption = "Cálculo do Saldo"
'  PanPagamento.Visible = True
'  FraOrdenar.Visible = False
  PanPagamento.Enabled = True
  FraOrdenar.Enabled = False
'  FraPeriodo.Width = 3450
'  FraPeriodo.Left = (FrmRelBancario.Width - FraPeriodo.Width) / 2
  Lblinicio.Visible = False
  dtpInicio.Visible = False
  Lblfim.Caption = "Até:"
  Lblfim.Left = 1080
  dtpFim.Left = 1500
  ChkFiltroSaldo.Visible = True
End Sub

Private Sub CmdLimparTodos_Click()
    Dim XLI_I As Integer
    
    For XLI_I = 0 To lsbContas.ListCount - 1
        lsbContas.Selected(XLI_I) = False
    Next XLI_I

End Sub

Private Sub CmdMarcarTodos_Click()
    Dim XLI_I As Integer
    
    For XLI_I = 0 To lsbContas.ListCount - 1
        lsbContas.Selected(XLI_I) = True
    Next XLI_I
    
End Sub

Private Sub Form_Load()
  
  subManutencaoJanelasAtivas "I", "FrmRelBancario"
  'subConectarControleDadosNV DatBanco, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " AND coco_tx_status = 'A' ORDER BY coco_tx_Descricao", Estatico
  
  Set Formulario = FrmRelBancario
  If XFormulario = "RelSaldoBancario" Then
    SubRelSaldoBancario
  ElseIf XFormulario = "RelRazaoBancario" Then
    SubRelRazaoBancario
  Else
    SubRelResumoBancario
  End If
'
    
'    If Not DatBanco.Recordset.EOF Then
'
'        DatBanco.Recordset.MoveFirst
'        While Not DatBanco.Recordset.EOF
'
'          lsbContas.AddItem (DatBanco.Recordset("coco_cd_codigo") & " - " & DatBanco.Recordset("DESCCOMBO"))
'
'          DatBanco.Recordset.MoveNext
'        Wend
'    End If

    'Popula a lista de empresas a serem filtradas no relatório
    CarregaListaEmpresas
    
    'Popula a lista de contas correntes para as empresas selecionadas
    If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
        CarregaListaContasCorrentes (BuscaCGCEmpresasSelecionadas)
    Else
        CarregaListaContasCorrentes (BuscaEmpresasSelecionadas)
    End If
  
End Sub

Private Sub CarregaListaContasCorrentes(XLT_EMPRESA As String)
    Dim XLT_SQL As String
    Dim XLI_I As Integer
    
    'Alteração filtro CC por CGC Raiz - Samuel 27/09/18
    If XLT_EMPRESA <> "" And XLT_EMPRESA <> "0" Then
        If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
            XLT_SQL = "SELECT * FROM ConsGENCCcombo WHERE coco_tx_CGCRaiz IN (" & XLT_EMPRESA & ") AND coco_tx_status = 'A' ORDER BY coco_tx_Descricao"
        Else
            XLT_SQL = "SELECT * FROM ConsGENCCcombo WHERE empr_cd_empresa IN (" & XLT_EMPRESA & ") AND coco_tx_status = 'A' ORDER BY coco_tx_Descricao"
        End If
    Else
        XLT_SQL = "SELECT * FROM ConsGENCCcombo WHERE coco_tx_status = 'A' ORDER BY coco_tx_Descricao"
    End If
    
    subConectarControleDadosNV DatBanco, XLT_SQL, Estatico
    
    lsbContas.Clear
    
    If Not DatBanco.Recordset.EOF Then
        XLI_I = 0
        DatBanco.Recordset.MoveFirst
        While Not DatBanco.Recordset.EOF
          
          lsbContas.AddItem (DatBanco.Recordset("coco_cd_codigo") & " - " & DatBanco.Recordset("DESCCOMBO"))
          lsbContas.Selected(XLI_I) = ChkSelecionarTodasCC.Value
        
          XLI_I = XLI_I + 1
          DatBanco.Recordset.MoveNext
        Wend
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
              XLT_CODEMPRESAS = XLT_CODEMPRESAS & (LTrim(Split(lsbEmpresas.List(XLI_I), "-")(0))) & ", "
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

Public Function BuscaCGCEmpresasSelecionadas() As String
    Dim XLT_CGCEMPRESA As String
    Dim XLI_I As Integer

    For XLI_I = 0 To lsbEmpresas.ListCount - 1
        If lsbEmpresas.Selected(XLI_I) Then
              XLT_CGCEMPRESA = XLT_CGCEMPRESA & "'" & Left((LTrim(Split(lsbEmpresas.List(XLI_I), "(")(1))), 10) & "', "
        End If
            
    Next XLI_I
    
    If XLT_CGCEMPRESA = "" Then
        XLT_CGCEMPRESA = ""
    Else
        XLT_CGCEMPRESA = Mid(XLT_CGCEMPRESA, 1, Len(XLT_CGCEMPRESA) - 2)
    End If
    
    BuscaCGCEmpresasSelecionadas = XLT_CGCEMPRESA

End Function
Private Sub lsbEmpresas_Click()

    'Popula a lista de contas correntes para as empresas selecionadas
    If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
        CarregaListaContasCorrentes (BuscaCGCEmpresasSelecionadas)
    Else
        CarregaListaContasCorrentes (BuscaEmpresasSelecionadas)
    End If
    
End Sub

Private Sub ChkSelecionarEmpresas_Click()
    
    Dim XLI_I As Integer
    For XLI_I = 0 To lsbEmpresas.ListCount - 1
        lsbEmpresas.Selected(XLI_I) = ChkSelecionarEmpresas.Value
    Next XLI_I
    
    If ChkSelecionarEmpresas.Value = 1 Then
        ChkSelecionarEmpresas.Caption = "Remover seleção"
        'Popula a lista de contas correntes para as empresas selecionadas
        If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
            CarregaListaContasCorrentes (BuscaCGCEmpresasSelecionadas)
        Else
            CarregaListaContasCorrentes (BuscaEmpresasSelecionadas)
        End If
    Else
        ChkSelecionarEmpresas.Caption = "Selecionar todas"
        CarregaListaContasCorrentes ("0")
    End If
    
End Sub

Private Sub ChkSelecionarTodasCC_Click()
    Dim XLI_I As Integer
    
    For XLI_I = 0 To lsbContas.ListCount - 1
        lsbContas.Selected(XLI_I) = ChkSelecionarTodasCC.Value
    Next XLI_I
    
    If ChkSelecionarTodasCC.Value = 1 Then
        ChkSelecionarTodasCC.Caption = "Remover seleção"
    Else
        ChkSelecionarTodasCC.Caption = "Selecionar todas"
    End If

End Sub
   


