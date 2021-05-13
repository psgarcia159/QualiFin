VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelCapitalGiro 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Capital de Giro"
   ClientHeight    =   8355
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6735
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8355
   ScaleWidth      =   6735
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox TxtCodTipoDoc 
      Height          =   315
      Left            =   2040
      MaxLength       =   4
      TabIndex        =   19
      Top             =   1560
      Width           =   495
   End
   Begin VB.CommandButton CmdLimparTodos 
      Caption         =   "Limpar Todos"
      Height          =   375
      Left            =   1440
      TabIndex        =   11
      Top             =   7800
      Width           =   1275
   End
   Begin VB.CommandButton CmdMarcarTodos 
      Caption         =   "Marcar Todos"
      Height          =   375
      Left            =   120
      TabIndex        =   10
      Top             =   7800
      Width           =   1275
   End
   Begin VB.Frame Frame1 
      Caption         =   "Período de Pagamento"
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
      Left            =   720
      TabIndex        =   3
      Top             =   0
      Width           =   5175
      Begin MSComCtl2.DTPicker dtpInicioPagamento 
         Height          =   315
         Left            =   1080
         TabIndex        =   0
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yyyy"
         Format          =   95420419
         CurrentDate     =   40714.6569328704
      End
      Begin MSComCtl2.DTPicker dtpFimPagamento 
         Height          =   315
         Left            =   3100
         TabIndex        =   1
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yyyy"
         Format          =   95420419
         CurrentDate     =   40714.6569328704
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         Caption         =   "a"
         Height          =   255
         Left            =   2640
         TabIndex        =   18
         Top             =   360
         Width           =   375
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   "De:"
         Height          =   255
         Left            =   360
         TabIndex        =   17
         Top             =   360
         Width           =   735
      End
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir..."
      Height          =   375
      Left            =   4320
      TabIndex        =   12
      Top             =   7800
      Width           =   1035
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   5520
      TabIndex        =   13
      Top             =   7800
      Width           =   1035
   End
   Begin VB.ListBox lsbContas 
      Height          =   4560
      Left            =   120
      Style           =   1  'Checkbox
      TabIndex        =   8
      Top             =   2280
      Width           =   6375
   End
   Begin Threed.SSPanel SSPanel 
      Height          =   375
      Left            =   120
      TabIndex        =   7
      Top             =   7320
      Width           =   6375
      _Version        =   65536
      _ExtentX        =   11245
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
         Left            =   180
         TabIndex        =   9
         Top             =   120
         Width           =   3045
      End
   End
   Begin Threed.SSFrame FraStatus 
      Height          =   645
      Left            =   120
      TabIndex        =   14
      Top             =   840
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
      Begin VB.CheckBox ChkPrevisto 
         Caption         =   "Previsto"
         Height          =   225
         Left            =   300
         TabIndex        =   2
         Top             =   270
         Width           =   1155
      End
      Begin VB.CheckBox ChkCompromissado 
         Caption         =   "Compromissado"
         Height          =   210
         Left            =   1770
         TabIndex        =   4
         Top             =   285
         Width           =   1470
      End
   End
   Begin MSAdodcLib.Adodc DatBanco 
      Height          =   330
      Left            =   120
      Top             =   600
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
      Height          =   645
      Left            =   3600
      TabIndex        =   15
      Top             =   840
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
      Begin VB.CheckBox ChkNaoConciliado 
         Caption         =   "Não Conciliado"
         Height          =   210
         Left            =   1545
         TabIndex        =   6
         Top             =   285
         Value           =   1  'Checked
         Width           =   1425
      End
      Begin VB.CheckBox ChkConciliado 
         Caption         =   "Conciliado"
         Height          =   225
         Left            =   315
         TabIndex        =   5
         Top             =   285
         Value           =   1  'Checked
         Width           =   1065
      End
   End
   Begin MSAdodcLib.Adodc DatTipoDoc 
      Height          =   330
      Left            =   3105
      Top             =   1560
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
      Caption         =   "DatTipoDoc"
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
   Begin MSDataListLib.DataCombo CboTipoDoc 
      Bindings        =   "FrmRelCapitalGiro.frx":0000
      Height          =   315
      Left            =   2640
      TabIndex        =   20
      Top             =   1560
      Width           =   3855
      _ExtentX        =   6800
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      ListField       =   "tido_tx_descricao"
      BoundColumn     =   "tido_cd_tipodoc"
      Text            =   "CboTipoDoc"
   End
   Begin VB.Label LblTipoDoc 
      Caption         =   "Tipo Doc. Distribuição:"
      Height          =   315
      Left            =   120
      TabIndex        =   21
      Top             =   1605
      Width           =   1755
   End
   Begin VB.Label LblBanco 
      Caption         =   "Conta(s) Correntes(s):"
      Height          =   255
      Left            =   120
      TabIndex        =   16
      Top             =   2040
      Width           =   6420
   End
End
Attribute VB_Name = "FrmRelCapitalGiro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim XBanco As String
Dim XAgencia As String, XConta As String

Private Sub TxtCodTipoDoc_GotFocus()
    Call subSelecionaTXT(TxtCodTipoDoc)
End Sub

Private Sub TxtCodTipoDoc_LostFocus()
    If TxtCodTipoDoc.Text <> "" Then
        CboTipoDoc.BoundText = TxtCodTipoDoc.Text
        If CboTipoDoc.Text = "" Then
            MsgBox "Não existe Tipo de Documento com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            TxtCodTipoDoc.SetFocus
        End If
    End If
End Sub

Private Sub CboTipoDoc_Change()
    If CboTipoDoc.Text <> "" Then
        DatTipoDoc.Recordset.bookmark = CboTipoDoc.SelectedItem
        TxtCodTipoDoc.Text = CboTipoDoc.BoundText
    End If
End Sub

Private Sub CboTipoDoc_LostFocus()
    If Not IsNull(CboTipoDoc.SelectedItem) Then
        DatTipoDoc.Recordset.bookmark = CboTipoDoc.SelectedItem
    End If
End Sub



Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
On Error GoTo TrataErro

    Dim FiltroStatus As String, FiltroPeriodo As String
    Dim FiltroBanco As String, FiltroConcilia As String
    Dim XStatus As String
    Dim XLO_RSSALDOANT As ADODB.Recordset
    Dim XLO_RSCCORRENTE As ADODB.Recordset
    Dim XLO_RSEMPRESA As ADODB.Recordset ' Declaração em 11/08/08 - Patrícia.
  
    Dim XLD_INICIOPAGAMENTO As Date
    Dim XLD_FIMPAGAMENTO As Date
    
    Me.MousePointer = vbHourglass
    
    XGT_SELECAO = ""
  
    XGT_SELECAO = "EXEC pr_sel_CapitalGiro @empresa = " & CStr(PCodEmpresa) & ", "
    
    
    XLD_INICIOPAGAMENTO = dtpInicioPagamento.Value
    XLD_FIMPAGAMENTO = dtpFimPagamento.Value
    
    XGT_SELECAO = XGT_SELECAO & "@iniciopagamento = " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & ", @fimpagamento = " & FunNuloData(XLD_FIMPAGAMENTO, NomeSgbd) & ", "
    FiltroPeriodo = "Pag.: " & Format$(XLD_INICIOPAGAMENTO, "dd/mm/yy") & " a " & Format$(XLD_FIMPAGAMENTO, "dd/mm/yy")

    
    'Status
    XStatus = "R;"
    If (ChkPrevisto.Value = 1) Then
        XStatus = XStatus & "P;"
    End If
    
    If (ChkCompromissado.Value = 1) Then
        XStatus = XStatus & "C;"
    End If
    XGT_SELECAO = XGT_SELECAO & "@status = '" & XStatus & "',"
    
    If (ChkPrevisto.Value = ChkCompromissado.Value) And ChkPrevisto.Value <> 0 Then
        FiltroStatus = "Status: Geral"
    Else
        If ChkPrevisto.Value = 1 Then 'Previsto e Realizado
            FiltroStatus = "Status: Previsto e Realizado"
        ElseIf ChkCompromissado.Value = 1 Then 'Compromissado e Realizado
            FiltroStatus = "Status: Compromissado e Realizado"
        Else 'Realizado
            FiltroStatus = "Status: Realizado"
        End If
    End If
 
    'Conciliação
    XGT_SELECAO = XGT_SELECAO & "@conciliado = " & CStr(ChkConciliado.Value) & ", "
    XGT_SELECAO = XGT_SELECAO & "@naoconciliado = " & CStr(ChkNaoConciliado.Value) & ", "
    If ChkConciliado.Value = ChkNaoConciliado.Value Then
        FiltroConcilia = "Conciliado e Não Conciliado"
    Else
        If ChkConciliado.Value = 1 Then
            FiltroConcilia = "Conciliado"
        ElseIf ChkNaoConciliado.Value = 1 Then
            FiltroConcilia = "Não Conciliado"
        End If
    End If
    
    DatBanco.Recordset.MoveFirst
   
    Dim XLT_CONTAS As String
    Dim XLI_I As Integer
    XLT_CONTAS = ""
    For XLI_I = 0 To lsbContas.ListCount - 1
        If lsbContas.Selected(XLI_I) Then
              XLT_CONTAS = XLT_CONTAS & RTrim(LTrim(Split(lsbContas.List(XLI_I), "-")(0))) & ";"
              
              If lsbContas.SelCount = 1 Then
                 DatBanco.Recordset.Move (XLI_I)
              End If
        End If
    Next XLI_I
    
    
  
    XGT_SELECAO = XGT_SELECAO & "@contas = '" & XLT_CONTAS & "', "
  
    If lsbContas.SelCount = 1 Then
        FiltroBanco = "C/C: " & Trim$(DatBanco.Recordset.Fields("banc_tx_descricao")) & " Agência: " & Trim$(DatBanco.Recordset.Fields("coco_nm_agencia")) & " Conta: " & Trim$(DatBanco.Recordset.Fields("coco_tx_conta")) & ""
    Else
        FiltroBanco = "Banco, Agência e Conta: Diversos"
    End If
    
    
    XGT_SELECAO = XGT_SELECAO & "@apenassaldo = " & CStr(ChkFiltroSaldo.Value) & ", "
    
    XGT_SELECAO = XGT_SELECAO & "@apenascontascorrentes = 1, "
    XGT_SELECAO = XGT_SELECAO & "@apenascontasprovisao = 1, "
    
    XGT_SELECAO = XGT_SELECAO & "@emissaoretencao = " & FunNuloData(XLD_INICIOPAGAMENTO, NomeSgbd) & ", "
    
    
    XGT_SELECAO = XGT_SELECAO & "@tipodocDistribuicao = " & DatTipoDoc.Recordset("tido_cd_tipodoc").Value
    
    
    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(XGT_SELECAO)
    If XGO_RSRELATORIO.EOF Then
      MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
      Me.MousePointer = vbDefault
      Exit Sub
    End If
    
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & CStr(PCodEmpresa))
    
    'Abre os relatórios
  
    FrmVisRelatorios.Caption = "Relação de Saldo Bancário"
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
  
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    Me.MousePointer = vbDefault

Exit Sub

TrataErro:
    Me.MousePointer = vbDefault
    funTrataErros (ComMensagem)
    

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
    Set Formulario = Me
    
    subManutencaoJanelasAtivas "I", "FrmRelCapitalGiro"
    
    'Alteração filtro CC por CGC Raiz - Samuel 27/09/18
    If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
        subConectarControleDadosNV DatBanco, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
    Else
        subConectarControleDadosNV DatBanco, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    End If
    subConectarControleDadosNV DatTipoDoc, "SELECT * FROM Tipodocumentos WHERE tido_bl_ativo = 1 ORDER BY tido_tx_descricao", Estatico
  
    If (XGT_MESTRABALHO = "00:00:00") Then
        dtpInicioPagamento.Value = DateAdd("d", -7, DateAdd("d", (-1) * DOW(Now), Now))
        dtpFimPagamento.Value = DateAdd("d", -7, DateAdd("d", Abs(6 - DOW(Now)), Now))
    Else
        dtpInicioPagamento.Value = XGT_MESTRABALHO
        dtpFimPagamento.Value = DateAdd("d", -1, DateAdd("m", 1, XGT_MESTRABALHO))
    End If
  
    DatBanco.Recordset.MoveFirst
    While Not DatBanco.Recordset.EOF
      
      lsbContas.AddItem (DatBanco.Recordset("coco_cd_codigo") & " - " & DatBanco.Recordset("DESCCOMBO"))
    
      DatBanco.Recordset.MoveNext
    Wend
  
End Sub


Public Function DOW(ByVal GregDate As Date) As String
' Return values:
' 0 = Sunday
' 1 = Monday
' 2 = Tuesday
' 3 = Wednesday
' 4 = Thursday
' 5 = Friday
' 6 = Saturday
    Dim Y As Integer
    Dim m As Integer
    Dim d As Integer
    
    ' monthdays:
    ' This is a "template" for a year. Each number
    ' stands for a day of the week. The general idea
    ' is that, in a standard year, if Jan 1 is on a
    ' Friday, then Feb 1 will be a Monday, Mar 1
    ' will be a Monday, April 1 will be a Thursday,
    ' May 1 will be Saturday, etc..
    Dim mcode As String
    Dim monthdays() As String
    monthdays = Split("5 1 1 4 6 2 4 0 3 5 1 3")
    
    ' Grab our date info
    Y = Val(Format(GregDate, "yyyy"))
    m = Val(Format(GregDate, "mm"))
    d = Val(Format(GregDate, "dd"))
    
    ' Snatch the corresponding month code
    mcode = Val(monthdays(m - 1))
    
    ' Multiplying by 1.25 takes care of leap years,
    ' but not completely. Jan and Feb of a leap year
    ' will end up a day extra.
    ' The 'mod 7' gives us our day.
    DOW = ((Int(Y * 1.25) + mcode + d) Mod 7)
    
    ' This takes care of leap year Jan and Feb days.
    If Y Mod 4 = 0 And m < 3 Then DOW = (DOW + 6) Mod 7
End Function

