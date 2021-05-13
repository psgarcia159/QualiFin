VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelFluxoCaixaAgrupado 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Fluxo de Caixa"
   ClientHeight    =   5460
   ClientLeft      =   2520
   ClientTop       =   3435
   ClientWidth     =   10410
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelFluxoCaixaAgrupado.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5460
   ScaleWidth      =   10410
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame3 
      Caption         =   "Ordem"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   615
      Left            =   210
      TabIndex        =   24
      Top             =   4035
      Width           =   3735
      Begin VB.OptionButton optCodigoEstruturado 
         Caption         =   "Código Estruturado"
         Height          =   255
         Left            =   120
         TabIndex        =   26
         Top             =   240
         Value           =   -1  'True
         Width           =   1695
      End
      Begin VB.OptionButton optDescricaoConta 
         Caption         =   "Descrição da Conta"
         Height          =   255
         Left            =   1920
         TabIndex        =   25
         Top             =   240
         Width           =   1695
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Agrupamento"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2895
      Left            =   240
      TabIndex        =   15
      Top             =   960
      Width           =   9900
      Begin VB.Frame FraTipoPlano 
         Caption         =   "Tipo de Plano:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   750
         Left            =   180
         TabIndex        =   21
         Top             =   960
         Width           =   9555
         Begin VB.OptionButton OptAlternativo 
            Caption         =   "Plano Alternativo :"
            Height          =   285
            Left            =   1560
            TabIndex        =   23
            Top             =   300
            Width           =   1635
         End
         Begin VB.OptionButton OptContabil 
            Caption         =   "Plano Contábil"
            Height          =   285
            Left            =   120
            TabIndex        =   22
            Top             =   300
            Value           =   -1  'True
            Width           =   1605
         End
         Begin MSDataListLib.DataCombo CboPAlternativo 
            Bindings        =   "FrmRelFluxoCaixaAgrupado.frx":2AFA
            Height          =   330
            Left            =   3360
            TabIndex        =   29
            Top             =   240
            Width           =   5295
            _ExtentX        =   9340
            _ExtentY        =   582
            _Version        =   393216
            Enabled         =   0   'False
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "pldi_tx_descricao"
            BoundColumn     =   "pldi_cd_codigo"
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
      End
      Begin VB.Frame Frame2 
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
         ForeColor       =   &H00800000&
         Height          =   615
         Left            =   5040
         TabIndex        =   18
         Top             =   240
         Width           =   4695
         Begin VB.OptionButton OptSintetico 
            Caption         =   "Sintético"
            Height          =   255
            Left            =   2880
            TabIndex        =   20
            Top             =   240
            Value           =   -1  'True
            Width           =   1215
         End
         Begin VB.OptionButton OptAnalitico 
            Caption         =   "Analítico"
            Enabled         =   0   'False
            Height          =   255
            Left            =   720
            TabIndex        =   19
            Top             =   240
            Width           =   1215
         End
      End
      Begin VB.OptionButton OptDiario 
         Caption         =   "Diário"
         Enabled         =   0   'False
         Height          =   255
         Left            =   1800
         TabIndex        =   17
         Top             =   480
         Width           =   1215
      End
      Begin VB.OptionButton OptMensal 
         Caption         =   "Mensal"
         Height          =   255
         Left            =   360
         TabIndex        =   16
         Top             =   480
         Value           =   -1  'True
         Width           =   1215
      End
      Begin MSDataListLib.DataCombo cboContaContabil 
         Bindings        =   "FrmRelFluxoCaixaAgrupado.frx":2B0E
         Height          =   330
         Left            =   3600
         TabIndex        =   28
         Top             =   2160
         Width           =   5175
         _ExtentX        =   9128
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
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
      Begin VB.Label lblContaContabil 
         Caption         =   "Conta Contabil:"
         Height          =   255
         Left            =   2160
         TabIndex        =   27
         Top             =   2280
         Width           =   1215
      End
   End
   Begin VB.TextBox TxtCCorrente 
      Height          =   330
      Left            =   4560
      MaxLength       =   4
      TabIndex        =   5
      Top             =   4230
      Width           =   450
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   375
      Left            =   7920
      TabIndex        =   7
      Top             =   4920
      Width           =   1035
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   9060
      TabIndex        =   8
      Top             =   4920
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
      Left            =   210
      TabIndex        =   9
      Top             =   60
      Width           =   4830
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
         Format          =   88473601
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
         Format          =   88473601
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
      Height          =   780
      Left            =   5160
      TabIndex        =   10
      Top             =   60
      Width           =   4950
      _Version        =   65536
      _ExtentX        =   8731
      _ExtentY        =   1376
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
         Top             =   300
         Value           =   1  'Checked
         Width           =   1170
      End
      Begin VB.CheckBox ChkCompromissado 
         Caption         =   "Compromissado"
         Height          =   210
         Left            =   1905
         TabIndex        =   3
         Top             =   300
         Value           =   1  'Checked
         Width           =   1470
      End
      Begin VB.CheckBox ChkPrevisto 
         Caption         =   "Previsto"
         Height          =   225
         Left            =   360
         TabIndex        =   2
         Top             =   300
         Value           =   1  'Checked
         Width           =   1395
      End
   End
   Begin MSAdodcLib.Adodc DatBanco 
      Height          =   330
      Left            =   240
      Top             =   4920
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
   Begin MSDataListLib.DataCombo cboContaCorrente 
      Bindings        =   "FrmRelFluxoCaixaAgrupado.frx":2B2C
      Height          =   330
      Left            =   5040
      TabIndex        =   6
      Top             =   4230
      Width           =   4695
      _ExtentX        =   8281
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
      Left            =   9720
      TabIndex        =   14
      Top             =   4215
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
      MouseIcon       =   "FrmRelFluxoCaixaAgrupado.frx":2B43
      Picture         =   "FrmRelFluxoCaixaAgrupado.frx":2F95
   End
   Begin MSAdodcLib.Adodc DatPA 
      Height          =   345
      Left            =   4800
      Top             =   4920
      Visible         =   0   'False
      Width           =   1875
      _ExtentX        =   3307
      _ExtentY        =   609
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
      Caption         =   "DatPA"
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
   Begin MSAdodcLib.Adodc DatConta 
      Height          =   330
      Left            =   2640
      Top             =   4920
      Visible         =   0   'False
      Width           =   2115
      _ExtentX        =   3731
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
      Caption         =   "DatConta"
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
   Begin MSAdodcLib.Adodc DatContCantabil 
      Height          =   330
      Left            =   6480
      Top             =   4920
      Visible         =   0   'False
      Width           =   2115
      _ExtentX        =   3731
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
      Caption         =   "DatConta"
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
   Begin VB.Label LblBanco 
      Alignment       =   1  'Right Justify
      Caption         =   "C/C:"
      Height          =   255
      Left            =   4050
      TabIndex        =   13
      Top             =   4275
      Width           =   495
   End
End
Attribute VB_Name = "FrmRelFluxoCaixaAgrupado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Form_Load()
    Dim Diferencial As Integer
    
     subConectarControleDadosNV DatContCantabil, "SELECT * FROM ConsGENPCcombo where empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
  
    subManutencaoJanelasAtivas "I", "FrmRelFluxoCaixaAgrupado"
    'Alteração filtro CC por CGC Raiz - Samuel 27/09/18
    If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
        subConectarControleDadosNV DatBanco, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
    Else
        subConectarControleDadosNV DatBanco, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    End If
    subConectarControleDadosNV DatPA, "SELECT * FROM PlanosDiversos WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY pldi_tx_descricao", Estatico
    Set Formulario = FrmRelFluxoCaixaAgrupado
    
    Diferencial = CmdImprimir.Top - cboContaCorrente.Top
    If XFormulario = "RelFluxoCaixaBanco" Then
        FrmRelFluxoCaixaAgrupado.Caption = "Fluxo de Caixa - Por Banco"
        cboContaCorrente.Width = cboContaCorrente.Width + CmdLimparHistorico.Width
    ElseIf XFormulario = "RelFluxoCaixaSintetico" Then
        FrmRelFluxoCaixaAgrupado.Caption = "Fluxo de Caixa - Sintético"
        CmdLimparHistorico.Visible = True
    ElseIf XFormulario = "RelFluxoCaixaGeral" Then
        FrmRelFluxoCaixaAgrupado.Caption = "Fluxo de Caixa - Geral"
        LblBanco.Visible = False
        cboContaCorrente.Visible = False
        CmdLimparHistorico.Visible = False
        TxtCCorrente.Visible = False
        CmdImprimir.Top = CmdImprimir.Top - Diferencial
        CmdCancelar.Top = CmdCancelar.Top - Diferencial
        FrmRelFluxoCaixaAgrupado.Height = FrmRelFluxoCaixaAgrupado.Height - Diferencial
    End If
    
    If (XGT_MESTRABALHO <> "00:00:00") Then
      dtpInicio.CheckBox = True
      dtpFim.CheckBox = True
      
      dtpInicio.Value = XGT_MESTRABALHO
      dtpFim.Value = DateAdd("d", -1, DateAdd("m", 1, XGT_MESTRABALHO))
      
    Else
    
        dtpInicio.Value = CDate("01/" & Format(Now, "mm/yyyy"))
        dtpFim.Value = DateAdd("d", -1, DateAdd("m", 1, Now))
    End If
End Sub

Private Sub CboContaCorrente_Change()
    If cboContaCorrente.Text <> "" Then
        DatBanco.Recordset.Bookmark = cboContaCorrente.SelectedItem
        TxtCCorrente.Text = cboContaCorrente.BoundText
    End If
End Sub

Private Sub OptAlternativo_Click()
    CboPAlternativo.Enabled = True
    CboPAlternativo_Click 0
End Sub

Private Sub OptContabil_Click()
    CboPAlternativo.Enabled = False
End Sub

Private Sub CboPAlternativo_Click(Area As Integer)
 If CboPAlternativo.Text <> "" Then
        subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcomboPA_CodEst WHERE pldi_cd_codigo = " & CboPAlternativo.BoundText, Estatico
    End If
End Sub


       
  
    

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
    Dim FiltroStatus As String, FiltroPeriodo As String, FiltroSaldoAnt As String, FiltroBanco As String, FiltroPA As String
    Dim FiltroAgencia As String, FiltroConta As String
    Dim XStatus As String, XStatus2 As String
    Dim xsaldo As Currency
    
    XGT_CONJUNCAO = ""
    XGT_SELECAO = ""
    
    If OptDiario.Value Then
        If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
            If DateDiff("m", dtpInicio.Value, dtpFim.Value) > 0 Then
                MsgBox "Para fluxo de caixa diário o período não pode ser superior a 1 mês!", vbCritical, "ATENÇÃO!"
                dtpInicio.SetFocus
                FrmRelFluxoCaixaAgrupado.MousePointer = vbDefault
                Exit Sub
            End If
        End If
    End If
    
    If OptMensal.Value Then
        If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
            If DateDiff("d", dtpInicio.Value, dtpFim.Value) > 366 Then
                MsgBox "Para fluxo de caixa mensal o período não pode ser superior a 12 meses!", vbCritical, "ATENÇÃO!"
                dtpInicio.SetFocus
                FrmRelFluxoCaixaAgrupado.MousePointer = vbDefault
                Exit Sub
            ElseIf DateDiff("d", dtpInicio.Value, dtpFim.Value) < 365 Then
                MsgBox "Para fluxo de caixa mensal o período não pode ser inferior a 12 meses!", vbCritical, "ATENÇÃO!"
                dtpInicio.SetFocus
                FrmRelFluxoCaixaAgrupado.MousePointer = vbDefault
                Exit Sub
            
            End If
            
        End If
    End If

    If OptAlternativo.Value Then
        If FunObrigatorioCBO(CboPAlternativo, "O plano alternativo é obrigatório") Then Exit Sub
    End If
    
    FrmRelFluxoCaixaAgrupado.MousePointer = vbHourglass
    XStatus2 = ""
    
    XGT_SELECAO = "SELECT DISTINCT " & vbCrLf
    If OptContabil.Value Then
        XGT_SELECAO = XGT_SELECAO & "   pl.plco_cd_estruturado Estruturado, " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "   pl.plco_tx_desccontabil Conta, " & vbCrLf
    Else
        XGT_SELECAO = XGT_SELECAO & "   id.itpd_cd_estruturado Estruturado, " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "   id.itpd_tx_descricao Conta, " & vbCrLf
    End If
    XGT_SELECAO = XGT_SELECAO & "   banc_tx_descricao Banco, " & vbCrLf

    If OptDiario.Value Then
        
        XGT_SELECAO = XGT_SELECAO & "   RIGHT('0' + RTRIM(MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento))),2) + SUBSTRING(UPPER(DATENAME(MONTH, CONVERT(DATETIME,'01/' + RIGHT('0' + RTRIM(MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento))),2)  + '/' + CONVERT(VARCHAR, YEAR(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)))))), 1, 3) AS Data, " & vbCrLf
        
        If optSintetico.Value Then
            XGT_SELECAO = XGT_SELECAO & "   SUM(CASE " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "       WHEN dupl_tx_debcred = 'C' THEN " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "           CONVERT(DECIMAL(18,2), (dupl_vl_valor + ISNULL(Acrescimo, 0) + ISNULL(Desconto, 0)) * (dist_vl_valor / n.nofi_vl_valor)) " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "       ELSE " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "           0 " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "   END) AS Credito, " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "   SUM(CASE " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "       WHEN dupl_tx_debcred = 'D' THEN " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "           CONVERT(DECIMAL(18,2), (dupl_vl_valor + ISNULL(Acrescimo, 0) + ISNULL(Desconto, 0)) * (dist_vl_valor / n.nofi_vl_valor)) " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "       ELSE " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "           0 " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "   END) AS Debito " & vbCrLf
        Else
            XGT_SELECAO = XGT_SELECAO & "   focl_tx_fantasia Fantasia, " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "   historico Historico, " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "   NumDocumento Documento, " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "   CASE " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "       WHEN dupl_tx_debcred = 'C' THEN " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "           CONVERT(DECIMAL(18,2), (dupl_vl_valor + ISNULL(Acrescimo, 0) + ISNULL(Desconto, 0)) * (dist_vl_valor / n.nofi_vl_valor)) " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "       ELSE " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "           0 " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "   END AS Credito, " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "   CASE " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "       WHEN dupl_tx_debcred = 'D' THEN " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "           CONVERT(DECIMAL(18,2), (dupl_vl_valor + ISNULL(Acrescimo, 0) + ISNULL(Desconto, 0)) * (dist_vl_valor / n.nofi_vl_valor)) " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "       ELSE " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "           0 " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "   END AS Debito, " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "   dupl_tx_status [Status] " & vbCrLf
        End If
    Else
        XGT_SELECAO = XGT_SELECAO & "   CASE " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 1 THEN '01JAN' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 2 THEN '02FEV' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 3 THEN '03MAR' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 4 THEN '04ABR' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 5 THEN '05MAI' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 6 THEN '06JUN' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 7 THEN '07JUL' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 8 THEN '08AGO' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 9 THEN '09SET' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 10 THEN '10OUT' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 11 THEN '11NOV' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 12 THEN '12DEZ' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "   END AS Data, " & vbCrLf
        
        If optAnalitico.Value Then
            XGT_SELECAO = XGT_SELECAO & "   focl_tx_fantasia Fantasia, " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "   historico Historico, " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "   NumDocumento Documento, " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "   dupl_tx_status [Status], " & vbCrLf
        End If
        XGT_SELECAO = XGT_SELECAO & "   SUM(CASE " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN dupl_tx_debcred = 'C' THEN " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "           CONVERT(DECIMAL(18,2), (dupl_vl_valor + ISNULL(Acrescimo, 0) + ISNULL(Desconto, 0)) * (dist_vl_valor / n.nofi_vl_valor)) " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       ELSE " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "           0 " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "   END) AS Credito, " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "   SUM(CASE " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN dupl_tx_debcred = 'D' THEN " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "           CONVERT(DECIMAL(18,2), (dupl_vl_valor + ISNULL(Acrescimo, 0) + ISNULL(Desconto, 0)) * (dist_vl_valor / n.nofi_vl_valor)) " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       ELSE " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "           0 " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "   END) AS Debito " & vbCrLf
    End If
    
    XGT_SELECAO = XGT_SELECAO & "INTO ##TEMP " & vbCrLf
    XGT_SELECAO = XGT_SELECAO & "FROM " & vbCrLf
    XGT_SELECAO = XGT_SELECAO & "ConsFINFluxoCaixa " & vbCrLf
    XGT_SELECAO = XGT_SELECAO & "INNER JOIN NotasFiscais n ON ConsFINFluxoCaixa.dupl_nr_fatura = n.nofi_nr_fatura " & vbCrLf
    XGT_SELECAO = XGT_SELECAO & "INNER JOIN Distribuicao di ON di.nofi_cd_notafiscal = n.nofi_cd_notafiscal " & vbCrLf
    XGT_SELECAO = XGT_SELECAO & "INNER JOIN PlanoContas pl ON pl.plco_cd_conta = di.plco_cd_conta " & vbCrLf
    
    If OptAlternativo.Value Then
        XGT_SELECAO = XGT_SELECAO & "INNER JOIN RelacaoPlanos rp ON rp.plco_cd_Conta = pl.plco_cd_conta " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "INNER JOIN ItensPDiversos id ON id.itpd_cd_item = rp.itpd_cd_item " & vbCrLf
    End If
    
    XGT_SELECAO = XGT_SELECAO & "WHERE (ConsFINFluxoCaixa.tido_tx_financeiro = '1')" & vbCrLf
    XGT_CONJUNCAO = " AND "
  
    'Placo Conta
    If Trim$(cboContaContabil.Text) <> "" Then
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & " di.plco_cd_conta = '" & DatContCantabil.Recordset.Fields("plco_cd_conta") & "'"
       XGT_CONJUNCAO = " AND "
      'DatConta.Recordset.Bookmark = CboConta.SelectedItem
    End If
       
    
  
    'Período
    If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "((ConsFINFluxoCaixa.dupl_dt_vencimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " AND ConsFINFluxoCaixa.dupl_dt_vencimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " AND ConsFINFluxoCaixa.dupl_tx_status <> 'R') OR (ConsFINFluxoCaixa.dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " AND ConsFINFluxoCaixa.dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " AND ConsFINFluxoCaixa.dupl_tx_status = 'R'))" & vbCrLf
        XGT_CONJUNCAO = " AND "
        FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
    ElseIf (Not IsNull(dtpInicio.Value) And IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "((ConsFINFluxoCaixa.dupl_dt_vencimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " AND ConsFINFluxoCaixa.dupl_tx_status <> 'R') OR (ConsFINFluxoCaixa.dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " AND ConsFINFluxoCaixa.dupl_tx_status = 'R'))" & vbCrLf
        XGT_CONJUNCAO = " AND "
        FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
    ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "((ConsFINFluxoCaixa.dupl_dt_vencimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " AND ConsFINFluxoCaixa.dupl_tx_status <> 'R') OR (ConsFINFluxoCaixa.dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " AND ConsFINFluxoCaixa.dupl_tx_status = 'R'))" & vbCrLf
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
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "(ConsFINFluxoCaixa.dupl_tx_status = 'P' OR ConsFINFluxoCaixa.dupl_tx_status = 'C' OR ConsFINFluxoCaixa.dupl_tx_status = 'R')" & vbCrLf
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
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "(ConsFINFluxoCaixa.dupl_tx_status = '" & XStatus & "' OR ConsFINFluxoCaixa.dupl_tx_status = '" & XStatus2 & "')" & vbCrLf
        Else
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINFluxoCaixa.dupl_tx_status = '" & XStatus & "'" & vbCrLf
        End If
    End If
                  
    'Banco
    If Trim$(cboContaCorrente.Text) <> "" Then
        DatBanco.Recordset.Bookmark = cboContaCorrente.SelectedItem
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINFluxoCaixa.coco_cd_codigo = " + CStr(cboContaCorrente.BoundText) & vbCrLf
        FiltroBanco = "C/C: " & Trim$(DatBanco.Recordset.Fields("banc_tx_descricao")) & " Agência: " & _
        Trim$(DatBanco.Recordset.Fields("coco_nm_agencia")) & " Conta: " & _
        Trim$(DatBanco.Recordset.Fields("coco_tx_conta")) & ""
        FiltroConta = cboContaCorrente.BoundText
    Else
        FiltroBanco = ""
        XGT_SELECAO = XGT_SELECAO & " AND (ConsFINFluxoCaixa.dupl_tx_NaoRelFinanceiro IS NULL OR ConsFINFluxoCaixa.dupl_tx_NaoRelFinanceiro <> 'X')" & vbCrLf
    End If
    
    
   
    If OptAlternativo.Value Then
        DatPA.Recordset.Bookmark = CboPAlternativo.SelectedItem
        XGT_SELECAO = XGT_SELECAO & " AND rp.pldi_cd_codigo = " & DatPA.Recordset.Fields("pldi_cd_codigo").Value & " AND id.pldi_cd_codigo = " & DatPA.Recordset.Fields("pldi_cd_codigo").Value
        FiltroPA = DatPA.Recordset.Fields("pldi_tx_descricao").Value
    End If
    
    
        
    'Filtra a empresa Ativa
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINFluxoCaixa.empr_cd_empresa = " + CStr(PCodEmpresa) + "" & vbCrLf
    
    
    If (OptMensal.Value) Or (OptDiario.Value And optSintetico.Value) Then
        XGT_SELECAO = XGT_SELECAO & " GROUP BY " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "   banc_tx_descricao, " & vbCrLf
        
        If OptMensal.Value Then
            XGT_SELECAO = XGT_SELECAO & "   CASE " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 1 THEN '01JAN' " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 2 THEN '02FEV' " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 3 THEN '03MAR' " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 4 THEN '04ABR' " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 5 THEN '05MAI' " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 6 THEN '06JUN' " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 7 THEN '07JUL' " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 8 THEN '08AGO' " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 9 THEN '09SET' " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 10 THEN '10OUT' " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 11 THEN '11NOV' " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 12 THEN '12DEZ' " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "   END, " & vbCrLf
            If optAnalitico.Value Then
                XGT_SELECAO = XGT_SELECAO & "   focl_tx_fantasia, " & vbCrLf
                XGT_SELECAO = XGT_SELECAO & "   historico, " & vbCrLf
                XGT_SELECAO = XGT_SELECAO & "   NumDocumento, " & vbCrLf
                XGT_SELECAO = XGT_SELECAO & "   dupl_tx_status, " & vbCrLf
            End If
        Else
            XGT_SELECAO = XGT_SELECAO & "   RIGHT('0' + RTRIM(MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento))),2) + SUBSTRING(UPPER(DATENAME(MONTH, CONVERT(DATETIME,'01/' + RIGHT('0' + RTRIM(MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento))),2)  + '/' + CONVERT(VARCHAR, YEAR(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)))))), 1, 3), " & vbCrLf
        End If
        
        If OptContabil.Value Then
            XGT_SELECAO = XGT_SELECAO & "   pl.plco_cd_estruturado, " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "   pl.plco_tx_desccontabil " & vbCrLf
        Else
            XGT_SELECAO = XGT_SELECAO & "   id.itpd_cd_estruturado, " & vbCrLf
            XGT_SELECAO = XGT_SELECAO & "   id.itpd_tx_descricao "
        End If
    End If
    
    XGT_SELECAO = XGT_SELECAO & "ORDER BY " & vbCrLf
   
    If OptDiario.Value Then
        XGT_SELECAO = XGT_SELECAO & "   RIGHT('0' + RTRIM(MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento))),2) + SUBSTRING(UPPER(DATENAME(MONTH, CONVERT(DATETIME,'01/' + RIGHT('0' + RTRIM(MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento))),2)  + '/' + CONVERT(VARCHAR, YEAR(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)))))), 1, 3), " & vbCrLf
    Else
        XGT_SELECAO = XGT_SELECAO & "   CASE " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 1 THEN '01JAN' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 2 THEN '02FEV' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 3 THEN '03MAR' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 4 THEN '04ABR' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 5 THEN '05MAI' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 6 THEN '06JUN' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 7 THEN '07JUL' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 8 THEN '08AGO' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 9 THEN '09SET' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 10 THEN '10OUT' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 11 THEN '11NOV' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "       WHEN MONTH(ISNULL (dupl_dt_PagRec, dupl_dt_vencimento)) = 12 THEN '12DEZ' " & vbCrLf
        XGT_SELECAO = XGT_SELECAO & "   END, " & vbCrLf
    End If
    
    If OptContabil.Value Then
        XGT_SELECAO = XGT_SELECAO & "   pl.plco_cd_estruturado " & vbCrLf
    Else
        XGT_SELECAO = XGT_SELECAO & "   id.itpd_cd_estruturado " & vbCrLf
    End If
     
    ConexaoRelatorio.Execute (XGT_SELECAO)
     
    XGT_SELECAO = "EXEC [sys_CrossTab] " & vbCrLf
    XGT_SELECAO = XGT_SELECAO & "@SQLSource          = '##TEMP', " & vbCrLf
    XGT_SELECAO = XGT_SELECAO & "@ColFieldID         = 'Data', " & vbCrLf
    XGT_SELECAO = XGT_SELECAO & "@ColFieldName       = 'Data', " & vbCrLf
    XGT_SELECAO = XGT_SELECAO & "@ColFieldOrder      = 'Data', " & vbCrLf
    XGT_SELECAO = XGT_SELECAO & "@CalcFieldName      = 'Credito - Debito', " & vbCrLf
    If (optAnalitico.Value) Then
        XGT_SELECAO = XGT_SELECAO & "@RowFieldNames      = 'Estruturado, Conta, Fantasia, Banco, Historico, Documento, Status', " & vbCrLf
    Else
        XGT_SELECAO = XGT_SELECAO & "@RowFieldNames      = 'Estruturado, Conta, Banco', " & vbCrLf
    End If
    XGT_SELECAO = XGT_SELECAO & "@TempTableName      = NULL, " & vbCrLf
    XGT_SELECAO = XGT_SELECAO & "@CalcOperation      = 'SUM', " & vbCrLf
    XGT_SELECAO = XGT_SELECAO & "@Debug              = 0, " & vbCrLf
    XGT_SELECAO = XGT_SELECAO & "@SourceFilter       = null, " & vbCrLf
    XGT_SELECAO = XGT_SELECAO & "@NumColOrdering     = 0, " & vbCrLf
    XGT_SELECAO = XGT_SELECAO & "@RowTotals          = null, " & vbCrLf
    XGT_SELECAO = XGT_SELECAO & "@ColTotals          = null, " & vbCrLf
    If optCodigoEstruturado.Value Then
        XGT_SELECAO = XGT_SELECAO & "@OrderBy            = 'Estruturado', " & vbCrLf
    Else
        XGT_SELECAO = XGT_SELECAO & "@OrderBy            = 'Conta', " & vbCrLf
    End If
    XGT_SELECAO = XGT_SELECAO & "@DestinyTempTable      = NULL " & vbCrLf
    
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(XGT_SELECAO)
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        FrmRelFluxoCaixaAgrupado.MousePointer = vbDefault
        ConexaoRelatorio.Execute ("DROP TABLE ##TEMP")
        Exit Sub
    End If
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & CStr(PCodEmpresa))
    
    ConexaoRelatorio.Execute ("DROP TABLE ##TEMP")
    
    'Abre os relatórios
    'If XFormulario = "RelFluxoCaixaSintetico" Then
        FrmVisRelatorios.Caption = "Fluxo de Caixa - Sintético"
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelFluxoCaixaAgrupadoSinteticoMensal_Apae.rpt")
    'End If
    
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
    '********** Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("FiltroPeriodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
        .GetItemByName("FiltroStatus").Text = Chr(34) & FiltroStatus & Chr(34)
'        .GetItemByName("SaldoAnterior").Text = Chr(34) & Format(xsaldo, "standard") & Chr(34)
'        If XFormulario <> "RelFluxoCaixaGeral" Then
'            .GetItemByName("Banco").Text = Chr(34) & FiltroBanco & Chr(34)
'            If XFormulario = "RelFluxoCaixaBanco" Then
'                .GetItemByName("Conta").Text = Chr(34) & FiltroConta & Chr(34)
'            End If
'        End If
        .GetItemByName("CodEmpresa").Text = Chr(34) & CStr(PCodEmpresa) & Chr(34)
    End With
    
    Dim i As Integer
    For i = 3 To XGO_RSRELATORIO.Fields.Count - 1
        XGR_RELATORIO.ParameterFields.item(i - 2).AddCurrentValue (XGO_RSRELATORIO.Fields(i).Name)
    Next
    
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    FrmRelFluxoCaixaAgrupado.MousePointer = vbDefault
    
     
End Sub

Private Sub CmdLimparHistorico_Click()
    cboContaCorrente.BoundText = 0
    cboContaCorrente.Text = ""
End Sub


Private Sub TxtCCorrente_GotFocus()
    Call subSelecionaTXT(TxtCCorrente)
End Sub


Private Sub TxtCCorrente_LostFocus()
    If TxtCCorrente.Text <> "" Then
        cboContaCorrente.BoundText = TxtCCorrente.Text
        If cboContaCorrente.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            TxtCCorrente.SetFocus
        End If
    End If
End Sub

