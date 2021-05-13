VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelFluxoCaixa 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Fluxo de Caixa"
   ClientHeight    =   2610
   ClientLeft      =   2520
   ClientTop       =   3435
   ClientWidth     =   6705
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelFluxoCaixa.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2610
   ScaleWidth      =   6705
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox TxtCCorrente 
      Height          =   330
      Left            =   600
      MaxLength       =   4
      TabIndex        =   5
      Top             =   1710
      Width           =   450
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   375
      Left            =   4440
      TabIndex        =   7
      Top             =   2160
      Width           =   1035
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   5580
      TabIndex        =   8
      Top             =   2160
      Width           =   1035
   End
   Begin VB.Frame FraPeriodo 
      Caption         =   " Período: "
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
      Left            =   810
      TabIndex        =   9
      Top             =   60
      Width           =   5070
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1080
         TabIndex        =   0
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   100597761
         CurrentDate     =   37455
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3120
         TabIndex        =   1
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   100597761
         CurrentDate     =   37455
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         Caption         =   "Fim:"
         Height          =   255
         Left            =   2745
         TabIndex        =   12
         Top             =   345
         Width           =   375
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         Caption         =   "Início:"
         Height          =   255
         Left            =   420
         TabIndex        =   11
         Top             =   345
         Width           =   735
      End
   End
   Begin Threed.SSFrame FraStatus 
      Height          =   645
      Left            =   810
      TabIndex        =   10
      Top             =   900
      Width           =   5070
      _Version        =   65536
      _ExtentX        =   8943
      _ExtentY        =   1138
      _StockProps     =   14
      Caption         =   " Status: "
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
         Height          =   255
         Left            =   3750
         TabIndex        =   4
         Top             =   270
         Value           =   1  'Checked
         Width           =   1170
      End
      Begin VB.CheckBox ChkCompromissado 
         Caption         =   "Compromissado"
         Height          =   210
         Left            =   1905
         TabIndex        =   3
         Top             =   270
         Value           =   1  'Checked
         Width           =   1470
      End
      Begin VB.CheckBox ChkPrevisto 
         Caption         =   "Previsto"
         Height          =   225
         Left            =   555
         TabIndex        =   2
         Top             =   270
         Value           =   1  'Checked
         Width           =   1395
      End
   End
   Begin MSAdodcLib.Adodc DatBanco 
      Height          =   330
      Left            =   180
      Top             =   2160
      Visible         =   0   'False
      Width           =   2325
      _ExtentX        =   4101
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
      Bindings        =   "FrmRelFluxoCaixa.frx":2AFA
      Height          =   330
      Left            =   1080
      TabIndex        =   6
      Top             =   1710
      Width           =   5175
      _ExtentX        =   9128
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
   Begin Threed.SSCommand CmdLimparHistorico 
      Height          =   330
      Left            =   6270
      TabIndex        =   14
      Top             =   1710
      Visible         =   0   'False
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
      MouseIcon       =   "FrmRelFluxoCaixa.frx":2B11
      Picture         =   "FrmRelFluxoCaixa.frx":2F63
   End
   Begin VB.Label LblBanco 
      Alignment       =   1  'Right Justify
      Caption         =   "C/C:"
      Height          =   255
      Left            =   90
      TabIndex        =   13
      Top             =   1755
      Width           =   495
   End
End
Attribute VB_Name = "FrmRelFluxoCaixa"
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

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
  Dim FiltroStatus As String, FiltroPeriodo As String, FiltroSaldoAnt As String, FiltroBanco As String
  Dim FiltroAgencia As String, FiltroConta As String
  Dim XStatus As String, XStatus2 As String
  Dim xsaldo As Currency
    
  'Verificações
  If (XFormulario = "RelFluxoCaixaBanco") And (Trim$(CboCCorrente2.Text) = "") Then
    MsgBox "O campo 'Banco' é obrigatório!", vbCritical, "ATENÇÃO!"
    CboCCorrente2.SetFocus
    FrmRelFluxoCaixa.MousePointer = vbDefault
    Exit Sub
  End If
  
  FrmRelFluxoCaixa.MousePointer = vbHourglass
  XStatus2 = ""
  XGT_CONJUNCAO = ""
  XGT_SELECAO = ""
          
  'Tipo de Documento
  XGT_SELECAO = "(ConsFINFluxoCaixa.tido_tx_financeiro = '1')"
  XGT_CONJUNCAO = " AND "
  
  'Período
  If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "((ConsFINFluxoCaixa.dupl_dt_vencimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
      " AND ConsFINFluxoCaixa.dupl_dt_vencimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & _
      " AND ConsFINFluxoCaixa.dupl_tx_status <> 'R')" & _
      " OR (ConsFINFluxoCaixa.dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
      " AND ConsFINFluxoCaixa.dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & _
      " AND ConsFINFluxoCaixa.dupl_tx_status = 'R'))"
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
  ElseIf (Not IsNull(dtpInicio.Value) And IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "((ConsFINFluxoCaixa.dupl_dt_vencimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
      " AND ConsFINFluxoCaixa.dupl_tx_status <> 'R')" & _
      " OR (ConsFINFluxoCaixa.dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
      " AND ConsFINFluxoCaixa.dupl_tx_status = 'R'))"
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
  ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "((ConsFINFluxoCaixa.dupl_dt_vencimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & _
      " AND ConsFINFluxoCaixa.dupl_tx_status <> 'R')" & _
      " OR (ConsFINFluxoCaixa.dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & _
      " AND ConsFINFluxoCaixa.dupl_tx_status = 'R'))"
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "dd/mm/yy")
  Else
    FiltroPeriodo = "Período: Geral"
  End If
  
  'Status
  If ChkPrevisto.Value = ChkCompromissado.Value And ChkPrevisto.Value = ChkRealizado.Value Then
    FiltroStatus = "Status: Geral"
    XStatus = "T" 'Todos
            
    'garantir que notas canceladas não entrem nos relatórios
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "(ConsFINFluxoCaixa.dupl_tx_status = 'P' " & _
                " OR ConsFINFluxoCaixa.dupl_tx_status = 'C' OR ConsFINFluxoCaixa.dupl_tx_status = 'R')"
  Else
    If ChkPrevisto.Value = 1 Then
      If ChkCompromissado.Value = 1 Then  'Previsto e Compromissado
        XStatus = "P"
        XStatus2 = "C"
        FiltroStatus = "Status: Previsto e Compromissado"
      ElseIf ChkRealizado.Value = 1 Then  'Previsto e Realizado
        XStatus = "P"
        XStatus2 = "R"
        FiltroStatus = "Status: Previsto e Realizado"
      Else
        XStatus = "P" 'Previsto
        FiltroStatus = "Status: Previsto"
      End If
    ElseIf ChkCompromissado.Value = 1 Then
      If ChkRealizado.Value = 1 Then   'Compromissado e Realizado
        XStatus = "C"
        XStatus2 = "R"
        FiltroStatus = "Status: Compromissado e Realizado"
      Else
        XStatus = "C" 'Compromissado
        FiltroStatus = "Status: Compromissado"
      End If
    ElseIf ChkRealizado.Value = 1 Then
      XStatus = "R" 'Realizado
      FiltroStatus = "Status: Realizado"
    End If
    If XStatus2 <> "" Then 'Foi escolhido dois status
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "(ConsFINFluxoCaixa.dupl_tx_status = '" & XStatus & _
        "' OR ConsFINFluxoCaixa.dupl_tx_status = '" & XStatus2 & "')"
    Else
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINFluxoCaixa.dupl_tx_status = '" & XStatus & "'"
    End If
  End If
                  
  'Banco
  If Trim$(CboCCorrente2.Text) <> "" Then
    DatBanco.Recordset.Bookmark = CboCCorrente2.SelectedItem
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINFluxoCaixa.coco_cd_codigo = " + CStr(CboCCorrente2.BoundText)
    FiltroBanco = "C/C: " & Trim$(DatBanco.Recordset.Fields("banc_tx_descricao")) & " Agência: " & _
      Trim$(DatBanco.Recordset.Fields("coco_nm_agencia")) & " Conta: " & _
      Trim$(DatBanco.Recordset.Fields("coco_tx_conta")) & ""
    FiltroConta = CboCCorrente2.BoundText
  Else
    FiltroBanco = ""
    XGT_SELECAO = XGT_SELECAO & " AND (ConsFINFluxoCaixa.dupl_tx_NaoRelFinanceiro IS NULL OR " & _
            "ConsFINFluxoCaixa.dupl_tx_NaoRelFinanceiro <> 'X')"
  End If
          
  'Filtra a empresa Ativa
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINFluxoCaixa.empr_cd_empresa = " + CStr(PCodEmpresa) + ""
  
  'Abre os recordsets e verifica se eles possuem dados
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINFluxoCaixa WHERE " & XGT_SELECAO)
  If XGO_RSRELATORIO.EOF Then
    MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
    FrmRelFluxoCaixa.MousePointer = vbDefault
    Exit Sub
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  '********** Calculo do Saldo Anterior
  FiltroSaldoAnt = ""
  xsaldo = 0
  Dim ResTotal As Object
  If IsDate(dtpInicio.Value) Then
    FiltroSaldoAnt = " AND tido_tx_bancario = '1' and tido_tx_financeiro = '1' and empr_cd_empresa= " & PCodEmpresa & ""
    If CboCCorrente2.Text <> "" Then
      FiltroSaldoAnt = FiltroSaldoAnt + " AND coco_cd_codigo = " & CStr(CboCCorrente2.BoundText) & ""
    End If
    'FAZER RECORDSET PARA CÁLCULO DO SALDO ANTERIOR
    If XStatus = "T" Then
      SubQOpenRecordset ResTotal, "SELECT sum(dupl_vl_valor) as Credito, sum(desconto)as descontos, sum(acrescimo)as acrescimos FROM ConsFINFluxoCaixa WHERE (dupl_tx_status = 'P' OR dupl_tx_status = 'C') and dupl_tx_debcred = 'C' AND dupl_dt_vencimento < " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & FiltroSaldoAnt, Estatico
      xsaldo = FunNuloVal(ResTotal!Credito)
      xsaldo = xsaldo + FunNuloVal(ResTotal!Descontos)
      xsaldo = xsaldo + FunNuloVal(ResTotal!acrescimos)
      SubQOpenRecordset ResTotal, "SELECT sum(dupl_vl_valor) as Credito, sum(desconto)as descontos, sum(acrescimo)as acrescimos FROM ConsFINFluxoCaixa WHERE dupl_tx_status='R' and dupl_tx_debcred = 'C' AND dupl_dt_pagrec < " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & FiltroSaldoAnt, Estatico
      xsaldo = xsaldo + FunNuloVal(ResTotal!Credito)
      xsaldo = xsaldo + FunNuloVal(ResTotal!Descontos)
      xsaldo = xsaldo + FunNuloVal(ResTotal!acrescimos)
      SubQOpenRecordset ResTotal, "SELECT sum(dupl_vl_valor) as Debito, sum(desconto)as descontos, sum(acrescimo)as acrescimos FROM ConsFINFluxoCaixa WHERE (dupl_tx_status = 'P' OR dupl_tx_status = 'C') and dupl_tx_debcred = 'D' AND dupl_dt_vencimento < " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & FiltroSaldoAnt, Estatico
      xsaldo = xsaldo - FunNuloVal(ResTotal!Debito)
      xsaldo = xsaldo - FunNuloVal(ResTotal!Descontos)
      xsaldo = xsaldo - FunNuloVal(ResTotal!acrescimos)
      SubQOpenRecordset ResTotal, "SELECT sum(dupl_vl_valor) as Debito, sum(desconto)as descontos, sum(acrescimo)as acrescimos FROM ConsFINFluxoCaixa WHERE dupl_tx_status='R' and dupl_tx_debcred = 'D' AND dupl_dt_pagrec < " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & FiltroSaldoAnt, Estatico
      xsaldo = xsaldo - FunNuloVal(ResTotal!Debito)
      xsaldo = xsaldo - FunNuloVal(ResTotal!Descontos)
      xsaldo = xsaldo - FunNuloVal(ResTotal!acrescimos)
    ElseIf XStatus2 <> "" Then
      If XStatus2 = "R" Then
        SubQOpenRecordset ResTotal, "SELECT sum(dupl_vl_valor) as Credito, sum(desconto)as descontos, sum(acrescimo)as acrescimos FROM ConsFINFluxoCaixa WHERE dupl_tx_status= '" & XStatus & "' and dupl_tx_debcred = 'C' AND dupl_dt_vencimento < " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & FiltroSaldoAnt, Estatico
        xsaldo = FunNuloVal(ResTotal!Credito)
        xsaldo = xsaldo + FunNuloVal(ResTotal!Descontos)
        xsaldo = xsaldo + FunNuloVal(ResTotal!acrescimos)
        SubQOpenRecordset ResTotal, "SELECT sum(dupl_vl_valor) as Credito, sum(desconto)as descontos, sum(acrescimo)as acrescimos FROM ConsFINFluxoCaixa WHERE dupl_tx_status= '" & XStatus2 & "' and dupl_tx_debcred = 'C' AND dupl_dt_pagrec < " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & FiltroSaldoAnt, Estatico
        xsaldo = xsaldo + FunNuloVal(ResTotal!Credito)
        xsaldo = xsaldo + FunNuloVal(ResTotal!Descontos)
        xsaldo = xsaldo + FunNuloVal(ResTotal!acrescimos)
        SubQOpenRecordset ResTotal, "SELECT sum(dupl_vl_valor) as Debito, sum(desconto)as descontos, sum(acrescimo)as acrescimos FROM ConsFINFluxoCaixa WHERE dupl_tx_status= '" & XStatus & "' and dupl_tx_debcred = 'D' AND dupl_dt_vencimento < " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & FiltroSaldoAnt, Estatico
        xsaldo = xsaldo - FunNuloVal(ResTotal!Debito)
        xsaldo = xsaldo - FunNuloVal(ResTotal!Descontos)
        xsaldo = xsaldo - FunNuloVal(ResTotal!acrescimos)
        SubQOpenRecordset ResTotal, "SELECT sum(dupl_vl_valor) as Debito, sum(desconto)as descontos, sum(acrescimo)as acrescimos FROM ConsFINFluxoCaixa WHERE dupl_tx_status= '" & XStatus2 & "' and dupl_tx_debcred = 'D' AND dupl_dt_pagrec < " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & FiltroSaldoAnt, Estatico
        xsaldo = xsaldo - FunNuloVal(ResTotal!Debito)
        xsaldo = xsaldo - FunNuloVal(ResTotal!Descontos)
        xsaldo = xsaldo - FunNuloVal(ResTotal!acrescimos)
      Else 'xstatus e xstatus2 <> "R"
        SubQOpenRecordset ResTotal, "SELECT sum(dupl_vl_valor) as Credito, sum(desconto)as descontos, sum(acrescimo)as acrescimos FROM ConsFINFluxoCaixa WHERE (dupl_tx_status = '" & XStatus & "' or dupl_tx_status = '" & XStatus2 & "') AND dupl_tx_debcred = 'C'  AND dupl_dt_vencimento < " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & FiltroSaldoAnt, Estatico
        xsaldo = FunNuloVal(ResTotal!Credito)
        xsaldo = xsaldo + FunNuloVal(ResTotal!Descontos)
        xsaldo = xsaldo + FunNuloVal(ResTotal!acrescimos)
        SubQOpenRecordset ResTotal, "SELECT sum(dupl_vl_valor) as Debito, sum(desconto)as descontos, sum(acrescimo)as acrescimos FROM ConsFINFluxoCaixa WHERE (dupl_tx_status = '" & XStatus & "' or dupl_tx_status = '" & XStatus2 & "') AND dupl_tx_debcred = 'D'  AND dupl_dt_vencimento < " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & FiltroSaldoAnt, Estatico
        xsaldo = xsaldo - FunNuloVal(ResTotal!Debito)
        xsaldo = xsaldo - FunNuloVal(ResTotal!Descontos)
        xsaldo = xsaldo - FunNuloVal(ResTotal!acrescimos)
      End If
    Else
      If XStatus <> "R" Then
        SubQOpenRecordset ResTotal, "SELECT sum(dupl_vl_valor) as Credito, sum(desconto)as descontos, sum(acrescimo)as acrescimos FROM ConsFINFluxoCaixa WHERE dupl_tx_status='" & XStatus & "' and dupl_tx_debcred = 'C' AND dupl_dt_vencimento < " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & FiltroSaldoAnt, Estatico
        xsaldo = FunNuloVal(ResTotal!Credito)
        xsaldo = xsaldo + FunNuloVal(ResTotal!Descontos)
        xsaldo = xsaldo + FunNuloVal(ResTotal!acrescimos)
        SubQOpenRecordset ResTotal, "SELECT sum(dupl_vl_valor) as Debito, sum(desconto)as descontos, sum(acrescimo)as acrescimos FROM ConsFINFluxoCaixa WHERE dupl_tx_status='" & XStatus & "' and dupl_tx_debcred = 'D' AND dupl_dt_vencimento < " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & FiltroSaldoAnt, Estatico
        xsaldo = xsaldo - FunNuloVal(ResTotal!Debito)
        xsaldo = xsaldo - FunNuloVal(ResTotal!Descontos)
        xsaldo = xsaldo - FunNuloVal(ResTotal!acrescimos)
      Else
        SubQOpenRecordset ResTotal, "SELECT sum(dupl_vl_valor) as Credito, sum(desconto)as descontos, sum(acrescimo)as acrescimos FROM ConsFINFluxoCaixa WHERE dupl_tx_status='R' and dupl_tx_debcred = 'C' AND dupl_dt_pagrec < " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & FiltroSaldoAnt, Estatico
        xsaldo = xsaldo + FunNuloVal(ResTotal!Credito)
        xsaldo = xsaldo + FunNuloVal(ResTotal!Descontos)
        xsaldo = xsaldo + FunNuloVal(ResTotal!acrescimos)
        SubQOpenRecordset ResTotal, "SELECT sum(dupl_vl_valor) as Debito, sum(desconto)as descontos, sum(acrescimo)as acrescimos FROM ConsFINFluxoCaixa WHERE dupl_tx_status='R' and dupl_tx_debcred = 'D' AND dupl_dt_pagrec < " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & FiltroSaldoAnt, Estatico
        xsaldo = xsaldo - FunNuloVal(ResTotal!Debito)
        xsaldo = xsaldo - FunNuloVal(ResTotal!Descontos)
        xsaldo = xsaldo - FunNuloVal(ResTotal!acrescimos)
      End If
    End If
    ResTotal.Close
  End If

  'Abre os relatórios
  If XFormulario = "RelFluxoCaixaSintetico" Then
    FrmVisRelatorios.Caption = "Fluxo de Caixa - Sintético"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelFluxoCaixaSintetico.rpt")
  ElseIf XFormulario = "RelFluxoCaixaGeral" Then
  FrmVisRelatorios.Caption = "Fluxo de Caixa - Geral"
    If (UCase(PCliente) = "APAE") Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelFluxoCaixaGeral_APAE.rpt")
    Else
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelFluxoCaixaGeral.rpt")
    End If
  ElseIf XFormulario = "RelFluxoCaixaBanco" Then
    FrmVisRelatorios.Caption = "Fluxo de Caixa - Por Banco"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelFluxoCaixaBanco.rpt")
  End If
    
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  '********** Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("FiltroPeriodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
    .GetItemByName("FiltroStatus").Text = Chr(34) & FiltroStatus & Chr(34)
    .GetItemByName("SaldoAnterior").Text = Chr(34) & Format(xsaldo, "standard") & Chr(34)
    If XFormulario <> "RelFluxoCaixaGeral" Then
      .GetItemByName("Banco").Text = Chr(34) & FiltroBanco & Chr(34)
      If XFormulario = "RelFluxoCaixaBanco" Then
        .GetItemByName("Conta").Text = Chr(34) & FiltroConta & Chr(34)
      End If
    End If
    .GetItemByName("CodEmpresa").Text = Chr(34) & CStr(PCodEmpresa) & Chr(34)
  End With
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
  FrmRelFluxoCaixa.MousePointer = vbDefault
End Sub

Private Sub CmdLimparHistorico_Click()
    CboCCorrente2.BoundText = 0
    CboCCorrente2.Text = ""
End Sub

Private Sub Form_Load()
  Dim Diferencial As Integer
  
  subManutencaoJanelasAtivas "I", "FrmRelFluxoCaixa"
  'Alteração filtro CC por CGC Raiz - Samuel 27/09/18
  If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
    subConectarControleDadosNV DatBanco, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
  Else
    subConectarControleDadosNV DatBanco, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
  End If
  Set Formulario = FrmRelFluxoCaixa
    
  Diferencial = CmdImprimir.Top - CboCCorrente2.Top
  If XFormulario = "RelFluxoCaixaBanco" Then
    FrmRelFluxoCaixa.Caption = "Fluxo de Caixa - Por C/C"
    CboCCorrente2.Width = CboCCorrente2.Width + CmdLimparHistorico.Width
  ElseIf XFormulario = "RelFluxoCaixaSintetico" Then
    FrmRelFluxoCaixa.Caption = "Fluxo de Caixa - Sintético"
    CmdLimparHistorico.Visible = True
  ElseIf XFormulario = "RelFluxoCaixaGeral" Then
    FrmRelFluxoCaixa.Caption = "Fluxo de Caixa - Geral"
    LblBanco.Visible = False
    CboCCorrente2.Visible = False
    CmdLimparHistorico.Visible = False
    TxtCCorrente.Visible = False
    CmdImprimir.Top = CmdImprimir.Top - Diferencial
    CmdCancelar.Top = CmdCancelar.Top - Diferencial
    FrmRelFluxoCaixa.Height = FrmRelFluxoCaixa.Height - Diferencial
  End If
  
  If (XGT_MESTRABALHO <> "00:00:00") Then
    dtpInicio.CheckBox = True
    dtpFim.CheckBox = True
    
    dtpInicio.Value = XGT_MESTRABALHO
    dtpFim.Value = DateAdd("d", -1, DateAdd("m", 1, XGT_MESTRABALHO))
    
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

