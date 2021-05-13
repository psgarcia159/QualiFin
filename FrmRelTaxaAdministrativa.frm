VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelTaxaAdministrativa 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Demonstrativo de Custos - Taxa de Administração"
   ClientHeight    =   6210
   ClientLeft      =   690
   ClientTop       =   2010
   ClientWidth     =   8970
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelTaxaAdministrativa.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6210
   ScaleWidth      =   8970
   Begin VB.ListBox LstCRSelecionados 
      Height          =   2400
      Left            =   5400
      MultiSelect     =   2  'Extended
      Sorted          =   -1  'True
      TabIndex        =   21
      Top             =   1920
      Width           =   3015
   End
   Begin VB.ListBox LstCRNaoSelecionados 
      Height          =   2400
      Left            =   1440
      MultiSelect     =   2  'Extended
      Sorted          =   -1  'True
      TabIndex        =   18
      Top             =   1920
      Width           =   3015
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   345
      Left            =   7680
      TabIndex        =   32
      Top             =   5835
      Width           =   1215
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir..."
      Height          =   345
      Left            =   6360
      TabIndex        =   31
      Top             =   5835
      Width           =   1215
   End
   Begin VB.Frame FraPeriodo 
      Caption         =   "Período (Vencimento/Pagamento):"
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
      Left            =   60
      TabIndex        =   0
      Top             =   15
      Width           =   5070
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   945
         TabIndex        =   2
         Top             =   315
         Width           =   1455
         _ExtentX        =   2566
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
         Format          =   104071169
         CurrentDate     =   37460
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3180
         TabIndex        =   4
         Top             =   315
         Width           =   1455
         _ExtentX        =   2566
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
         Format          =   104071169
         CurrentDate     =   37460
      End
      Begin VB.Label LblFim 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         Height          =   255
         Left            =   2775
         TabIndex        =   3
         Top             =   360
         Width           =   375
      End
      Begin VB.Label LblInicio 
         Alignment       =   1  'Right Justify
         Caption         =   "Início:"
         Height          =   255
         Left            =   345
         TabIndex        =   1
         Top             =   360
         Width           =   540
      End
   End
   Begin VB.Frame FraEscopo 
      Caption         =   "Escopo:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5040
      Left            =   60
      TabIndex        =   8
      Top             =   740
      Width           =   8850
      Begin VB.CheckBox ChkCRAcumula 
         Caption         =   "Acumula pelo Centro de Custo selecionado ou Geral"
         Height          =   210
         Left            =   2280
         TabIndex        =   22
         Top             =   3840
         Value           =   1  'Checked
         Width           =   4215
      End
      Begin Threed.SSFrame FraMoeda 
         Height          =   675
         Left            =   4395
         TabIndex        =   27
         Top             =   4200
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   1191
         _StockProps     =   14
         Caption         =   "Valores em:"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.CheckBox ChkReal 
            Caption         =   "Real"
            Height          =   225
            Left            =   105
            TabIndex        =   28
            Top             =   315
            Value           =   1  'Checked
            Width           =   615
         End
         Begin MSDataListLib.DataCombo CboMoedas 
            Bindings        =   "FrmRelTaxaAdministrativa.frx":2AFA
            Height          =   315
            Left            =   1710
            TabIndex        =   30
            Top             =   255
            Width           =   2610
            _ExtentX        =   4604
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "moed_tx_descricao"
            BoundColumn     =   "moed_cd_codmoeda"
            Text            =   ""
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
         Begin VB.Label LblMoeda 
            Caption         =   "Indexador:"
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   870
            TabIndex        =   29
            Top             =   315
            Width           =   900
         End
      End
      Begin MSMask.MaskEdBox MskContaInicial 
         Height          =   330
         Left            =   1350
         TabIndex        =   10
         Top             =   315
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo CboPlanoContasInicial 
         Bindings        =   "FrmRelTaxaAdministrativa.frx":2B12
         Height          =   330
         Left            =   2235
         TabIndex        =   11
         Top             =   315
         Width           =   6165
         _ExtentX        =   10874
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
      Begin Threed.SSCommand cmdLimparContaInicial 
         Height          =   330
         Left            =   8430
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   315
         Width           =   330
         _Version        =   65536
         _ExtentX        =   582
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
         MouseIcon       =   "FrmRelTaxaAdministrativa.frx":2B29
         Picture         =   "FrmRelTaxaAdministrativa.frx":2F7B
      End
      Begin Threed.SSFrame FraStatus 
         Height          =   675
         Left            =   120
         TabIndex        =   23
         Top             =   4200
         Width           =   4200
         _Version        =   65536
         _ExtentX        =   7408
         _ExtentY        =   1191
         _StockProps     =   14
         Caption         =   "Status:"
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
            Height          =   240
            Left            =   3060
            TabIndex        =   26
            Top             =   300
            Value           =   1  'Checked
            Width           =   1065
         End
         Begin VB.CheckBox ChkCompromissado 
            Caption         =   "Compromissado"
            Height          =   210
            Left            =   1365
            TabIndex        =   25
            Top             =   300
            Width           =   1470
         End
         Begin VB.CheckBox ChkPrevisto 
            Caption         =   "Previsto"
            Height          =   225
            Left            =   210
            TabIndex        =   24
            Top             =   300
            Width           =   945
         End
      End
      Begin MSMask.MaskEdBox MskContaFinal 
         Height          =   330
         Left            =   1350
         TabIndex        =   14
         Top             =   720
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo CboPlanoContasFinal 
         Bindings        =   "FrmRelTaxaAdministrativa.frx":308D
         Height          =   330
         Left            =   2235
         TabIndex        =   15
         Top             =   720
         Width           =   6165
         _ExtentX        =   10874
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
      Begin Threed.SSCommand cmdLimparContaFinal 
         Height          =   330
         Left            =   8430
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   720
         Width           =   330
         _Version        =   65536
         _ExtentX        =   582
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
         MouseIcon       =   "FrmRelTaxaAdministrativa.frx":30A4
         Picture         =   "FrmRelTaxaAdministrativa.frx":34F6
      End
      Begin Threed.SSCommand CmdIncluiCR 
         Height          =   480
         Left            =   4560
         TabIndex        =   19
         Top             =   1800
         Width           =   600
         _Version        =   65536
         _ExtentX        =   1058
         _ExtentY        =   847
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmRelTaxaAdministrativa.frx":3608
      End
      Begin Threed.SSCommand CmdExcluiCR 
         Height          =   480
         Left            =   4560
         TabIndex        =   20
         Top             =   2400
         Width           =   600
         _Version        =   65536
         _ExtentX        =   1058
         _ExtentY        =   847
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmRelTaxaAdministrativa.frx":3EE2
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Centro Custo:"
         Height          =   255
         Left            =   240
         TabIndex        =   17
         Top             =   1200
         Width           =   1095
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Final:"
         Height          =   195
         Left            =   150
         TabIndex        =   13
         Top             =   780
         Width           =   1170
      End
      Begin VB.Label LblConta 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Inicial:"
         Height          =   195
         Left            =   150
         TabIndex        =   9
         Top             =   375
         Width           =   1170
      End
   End
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   4080
      Top             =   5880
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
   Begin MSAdodcLib.Adodc DatConta 
      Height          =   330
      Left            =   0
      Top             =   5880
      Visible         =   0   'False
      Width           =   2085
      _ExtentX        =   3678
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
   Begin MSAdodcLib.Adodc DatMoedas 
      Height          =   330
      Left            =   2040
      Top             =   5880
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
      Caption         =   "DatMoedas"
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
   Begin Threed.SSPanel PanTaxa 
      Height          =   675
      Left            =   5220
      TabIndex        =   5
      Top             =   105
      Width           =   3675
      _Version        =   65536
      _ExtentX        =   6482
      _ExtentY        =   1191
      _StockProps     =   15
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.TextBox TxtTaxa 
         Height          =   330
         Left            =   2595
         MaxLength       =   8
         TabIndex        =   7
         Top             =   180
         Width           =   870
      End
      Begin VB.Label LblTaxa 
         BackStyle       =   0  'Transparent
         Caption         =   "Taxa de Administração(%):"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   300
         TabIndex        =   6
         Top             =   225
         Width           =   2280
      End
   End
End
Attribute VB_Name = "FrmRelTaxaAdministrativa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim XFO_SUBRELATORIO As ADODB.Recordset
Dim XFT_SELECAOACUM As String, XFT_CONJACUM As String
Dim FiltroStatus As String, FiltroPeriodo As String, FiltroMoeda As String, FiltroCCusto As String, FiltroEmissao As String, FiltroIdentificador As String, FiltroTitulo As String, FiltroAcumulado As String, FiltroPA As String
Dim ConRelDem As StructRelDem

Dim XLO_ListaCR As ADODB.Recordset 'Variavel utilizada para armazenar os centros de custo

Private Sub CmdExcluiCR_Click()
    Dim primeiroSelecionado, selecionados, i As Integer
    
    'Se a lista não estiver vazia
    If LstCRSelecionados.SelCount > 0 Then
        primeiroSelecionado = 0
        selecionados = LstCRSelecionados.SelCount
        
        While (LstCRSelecionados.Selected(primeiroSelecionado) = False)
            primeiroSelecionado = primeiroSelecionado + 1
        Wend
    
        For i = primeiroSelecionado To primeiroSelecionado + selecionados - 1
            LstCRNaoSelecionados.AddItem LstCRSelecionados.List(i)
        Next
        
        For i = primeiroSelecionado + selecionados - 1 To primeiroSelecionado Step -1
            LstCRSelecionados.RemoveItem i
        Next
        
    End If
    
End Sub

Private Sub CmdIncluiCR_Click()
    Dim primeiroSelecionado, selecionados, i As Integer
    
    'Se a lista não estiver vazia
    If LstCRNaoSelecionados.SelCount > 0 Then
        primeiroSelecionado = 0
        selecionados = LstCRNaoSelecionados.SelCount
        
        While (LstCRNaoSelecionados.Selected(primeiroSelecionado) = False)
            primeiroSelecionado = primeiroSelecionado + 1
        Wend
    
        For i = primeiroSelecionado To primeiroSelecionado + selecionados - 1
            LstCRSelecionados.AddItem LstCRNaoSelecionados.List(i)
        Next
        
        For i = primeiroSelecionado + selecionados - 1 To primeiroSelecionado Step -1
            LstCRNaoSelecionados.RemoveItem i
        Next
        
    End If
    
End Sub

Private Sub Form_Load()
    Set Formulario = Me
    subManutencaoJanelasAtivas "I", "FrmRelCustos"
    
    'Carrega os recordsets utilizados
    subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo_CodEst where empr_cd_empresa = " & PCodEmpresa & " AND plco_tx_TaxaAdm = 'S' ORDER BY plco_cd_estruturado", Estatico
    subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
    subConectarControleDadosNV DatMoedas, "SELECT * FROM Moedas", Estatico
    
    'Limpa as duas listas:
    LstCRNaoSelecionados.Clear
    LstCRSelecionados.Clear
    
    'Preenche a lista de CR não selecionados
    XGT_SQL = "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado"
    SubQOpenRecordset XLO_ListaCR, XGT_SQL, Estatico
        
    If XLO_ListaCR.RecordCount > 0 Then
        XLO_ListaCR.MoveFirst

        Do While Not XLO_ListaCR.EOF
            LstCRNaoSelecionados.AddItem XLO_ListaCR!cere_cd_EstrutSM & " - " & XLO_ListaCR!cere_tx_descricao
            XLO_ListaCR.MoveNext
        Loop
    End If
    
    If (XGT_MESTRABALHO <> "00:00:00") Then
      dtpInicio.CheckBox = True
      dtpFim.CheckBox = True
      
      dtpInicio.Value = XGT_MESTRABALHO
      dtpFim.Value = DateAdd("d", -1, DateAdd("m", 1, XGT_MESTRABALHO))
      
    End If
        
End Sub

Private Sub CboPlanoContasInicial_Change()
    If CboPlanoContasInicial.Text <> "" Then
        DatConta.Recordset.Bookmark = CboPlanoContasInicial.SelectedItem
        MskContaInicial.Text = CboPlanoContasInicial.BoundText
    End If
End Sub

Private Sub CboPlanoContasFinal_Change()
    If CboPlanoContasFinal.Text <> "" Then
        DatConta.Recordset.Bookmark = CboPlanoContasFinal.SelectedItem
        MskContaFinal.Text = CboPlanoContasFinal.BoundText
    End If
End Sub

Private Sub ChkReal_Click()
    If ChkReal.Value = 1 Then
        CboMoedas.Enabled = False
    Else
        CboMoedas.Enabled = True
    End If
End Sub

Private Sub cmdLimparContaInicial_Click()
    CboPlanoContasInicial.Text = ""
    MskContaInicial.Text = ""
End Sub

Private Sub cmdLimparContaFinal_Click()
    CboPlanoContasFinal.Text = ""
    MskContaFinal.Text = ""
End Sub

Private Sub MskContaInicial_LostFocus()
    MskContaInicial.PromptInclude = False
    
    If MskContaInicial.Text <> "" Then
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            MskContaInicial.Text = Format(MskContaInicial.Text, XGT_MSKCODREDUZIDO)
        End If
        
        MskContaInicial.PromptInclude = True
        CboPlanoContasInicial.BoundText = MskContaInicial.Text
        
        If CboPlanoContasInicial.Text = "" Then
            MsgBox "Não existe item do Plano de Contas / Alternativo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            If MskContaInicial.Enabled = True Then MskContaInicial.SetFocus
        End If
    End If
    
    MskContaInicial.PromptInclude = True
End Sub

Private Sub MskContaFinal_LostFocus()
    MskContaFinal.PromptInclude = False
    
    If MskContaFinal.Text <> "" Then
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            MskContaFinal.Text = Format(MskContaFinal.Text, XGT_MSKCODREDUZIDO)
        End If
        
        MskContaFinal.PromptInclude = True
        CboPlanoContasFinal.BoundText = MskContaFinal.Text
        
        If CboPlanoContasFinal.Text = "" Then
            MsgBox "Não existe item do Plano de Contas / Alternativo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            If MskContaFinal.Enabled = True Then MskContaFinal.SetFocus
        End If
    End If
    
    MskContaFinal.PromptInclude = True
End Sub

Private Sub CmdCancelar_Click()
    XLO_ListaCR.Close
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
    Dim XLO_QUADROACUM As ADODB.Recordset
    
    If TxtTaxa.Text = "" Then
        MsgBox "É preciso informar a taxa de administração que será aplicada!", vbCritical, "Atenção!"
        Exit Sub
    End If
    
    Me.MousePointer = vbHourglass
    
    FiltroStatus = "Status: Geral"
    FiltroPeriodo = "Período: Geral"
    FiltroMoeda = "Moeda: Real"
    FiltroCCusto = "Centro de Custo: Geral"
    FiltroEmissao = "Emissão: Geral"
    FiltroIdentificador = "Identificador: Geral"
    
    XGT_SELECAO = "empr_cd_empresa = " & PCodEmpresa
    XGT_CONJUNCAO = " AND "
    
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & PCodEmpresa)
        
    FiltroTitulo = "Demonstrativo de Custo Líquido - Taxa de Administração"
    
    If Not FunImprimirDemonstrativo("ConsFINDemFinCaixa", "CR", "PC", "S") Then
        Exit Sub
    End If
         
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
    With FrmVisRelatorios
        'Define o título do formulário
        .Caption = FiltroTitulo
        'Altera o recordset do cabeçalho
        .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
        'Exibe o relatório
        .SubVerRelatorio XGR_RELATORIO, ""
    End With
    
    Me.MousePointer = vbDefault
End Sub

Private Function FunImprimirDemonstrativo(XLT_CONSULTA As String, _
                                          XLT_TIPOGRUPO As String, _
                                          XLT_TIPOPLANO As String, _
                                          XLT_TIPOREL As String) As Boolean
  
    Dim XLT_SQL As String
    
    XGT_SELECAO = XLT_CONSULTA & ".empr_cd_empresa = " & PCodEmpresa
    XGT_CONJUNCAO = " AND "
    
    'Filtros
    XGT_SELECAO = XGT_SELECAO & FunFiltrarPeriodo()
    XGT_SELECAO = XGT_SELECAO & FunFiltrarStatus
    XGT_SELECAO = XGT_SELECAO & FunFiltrarConta(XLT_TIPOPLANO, XLT_CONSULTA)
    If XLT_TIPOGRUPO = "CR" And LstCRSelecionados.ListCount > 0 Then XGT_SELECAO = XGT_SELECAO & FunFiltrarCentroCusto
  
    'Preenche a estrutura que será passada por parametro para criar a consulta
    With ConRelDem
        .TipoPlano = XLT_TIPOPLANO
        .TipoRel = "S"
        .Agrupamento = XLT_TIPOGRUPO
        .ConsultaBase = XLT_CONSULTA
        .Selecao = XGT_SELECAO
        
        'Verifica se tem indexador e grava os dados necessários
        If ChkReal.Value = 0 Then
            If Not IsNull(CboMoedas.SelectedItem) Then
                DatMoedas.Recordset.Bookmark = CboMoedas.SelectedItem
                FiltroMoeda = "Moeda: " & DatMoedas.Recordset("moed_tx_descricao").Value
                .CodMoeda = DatMoedas.Recordset("moed_cd_codmoeda").Value
                .TipoIndexador = DatMoedas.Recordset("moed_tx_indexacao").Value
                .TemIndexador = True
            Else
                .TemIndexador = False
            End If
        Else
            .TemIndexador = False
        End If
    End With
  
    'Abre o recordset do relatório. Parte sintética:
    XLT_SQL = funSQLRelDemCustos(ConRelDem)
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(XLT_SQL)
    
    'Verifica se o recordset possui registros
    If XGO_RSRELATORIO.EOF Then
        MsgBox "Não existem registros para serem impressos.", vbInformation, "Relatório sem dados"
        Me.MousePointer = vbDefault
        FunImprimirDemonstrativo = False
        Exit Function
    End If
  
    'Abre o recordset do relatório. Parte analítica:
    If XLT_TIPOREL = "A" Then
        ConRelDem.TipoRel = "A"
        Set XFO_SUBRELATORIO = ConexaoRelatorio.Execute(funSQLRelDemCustos(ConRelDem))
    End If
  
    'Abre o relatório
    If XLT_TIPOGRUPO = "PC" Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelDemCustoPC.rpt")
    Else
        If ChkCRAcumula.Value = 1 Then
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelDemCustoTaxaAdm_AcumCR.rpt")
        Else
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelDemCustoTaxaAdm.rpt")
        End If
    End If
  
    'Passa os parâmetros e filtros
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("CodEmpresa").Text = PCodEmpresa
        .GetItemByName("Titulo").Text = Chr(34) & FiltroTitulo & Chr(34)
        .GetItemByName("FiltroEmissao").Text = Chr(34) + FiltroEmissao + Chr(34)
        .GetItemByName("FiltroIdentificador").Text = Chr(34) + FiltroIdentificador + Chr(34)
        .GetItemByName("FiltroMoeda").Text = Chr(34) + FiltroMoeda + Chr(34)
        .GetItemByName("FiltroPeriodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
        .GetItemByName("FiltroStatus").Text = Chr(34) + FiltroStatus + Chr(34)
        
        If XLT_TIPOPLANO = "PA" Then .GetItemByName("FiltroPA").Text = Chr(34) + FiltroPA + Chr(34)
        If ChkCRAcumula.Value = 0 Then .GetItemByName("FiltroCentroCusto").Text = Chr(34) + FiltroCCusto + Chr(34)
        
        .GetItemByName("FTipoPlano").Text = Chr(34) + XLT_TIPOPLANO + Chr(34)
        .GetItemByName("FTipoRel").Text = Chr(34) + XLT_TIPOREL + Chr(34)
        .GetItemByName("FNivel").Text = Chr(34) + "ANALITICO" + Chr(34)
        .GetItemByName("TemIndexador").Text = ConRelDem.TemIndexador
        .GetItemByName("TaxaAdm").Text = Chr(34) + TxtTaxa.Text + Chr(34)
    End With
    
    If XLT_TIPOREL = "A" Then
        FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XFO_SUBRELATORIO, "Analitico"
    End If
    
    FunImprimirDemonstrativo = True
End Function

Private Function FunFiltrarIdentificador() As String
    Dim XLT_FILTRO As String
    
    FunFiltrarIdentificador = XLT_FILTRO
End Function

Private Function FunFiltrarPeriodo() As String
    Dim XLT_FILTRO As String
    Dim XLT_MESACUMULADO As Date, XLT_MES As Date
    
    'Período
    If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        XLT_FILTRO = " AND DATA >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
        " AND DATA <= " & FunNuloData(dtpFim.Value, NomeSgbd)
        FiltroPeriodo = "Período: De " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & _
          Format$(dtpFim.Value, "dd/mm/yy")
    ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
        XLT_FILTRO = " AND DATA >= " & FunNuloData(dtpInicio.Value, NomeSgbd)
        FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
    ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        XLT_FILTRO = " AND DATA <= " & FunNuloData(dtpFim.Value, NomeSgbd)
        FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "dd/mm/yy")
    Else
        FiltroPeriodo = "Período: Geral"
    End If
  
    FunFiltrarPeriodo = XLT_FILTRO
End Function

Private Function FunFiltrarStatus() As String
  Dim XLT_FILTRO As String
    Dim Status As Integer
    Dim XStatus As String, XStatus2 As String
    
    'Status
    If ChkRealizado.Value = 1 Then Status = Status + 1
    If ChkCompromissado.Value = 1 Then Status = Status + 2
    If ChkPrevisto.Value = 1 Then Status = Status + 4
    
    Select Case Status
    Case 1
        FiltroStatus = "Status: Realizado"
        XStatus = "R"
    Case 2
        FiltroStatus = "Status: Compromissado"
        XStatus = "C"
    Case 3
        FiltroStatus = "Status: Compromissado e Realizado"
        XStatus = "C"
        XStatus2 = "R"
    Case 4
        FiltroStatus = "Status: Previsto"
        XStatus = "P"
    Case 5
        FiltroStatus = "Status: Previsto e Realizado"
        XStatus = "P"
        XStatus2 = "R"
    Case 6
        FiltroStatus = "Status: Previsto e Compromissado"
        XStatus = "P"
        XStatus2 = "C"
    Case 7
        FiltroStatus = "Status: Geral"
        XStatus = "T" 'Todos
    End Select
    
    If XStatus2 <> "" Then 'Foi escolhido dois status
        XLT_FILTRO = " AND (STATUS = '" & XStatus & "' or STATUS = '" & XStatus2 & "')"
        XGT_CONJUNCAO = " AND "
    ElseIf XStatus <> "T" Then
        XLT_FILTRO = " AND STATUS = '" & XStatus & "'"
        XGT_CONJUNCAO = " AND "
    End If
    
    FunFiltrarStatus = XLT_FILTRO
End Function

Private Function FunFiltrarConta(XLT_PLANO As String, XLT_CONSULTA As String) As String
    Dim XLT_FILTRO As String
    
    'Conta Contábil
    If CboPlanoContasInicial.Text <> "" And CboPlanoContasFinal.Text <> "" Then
        DatConta.Recordset.Bookmark = CboPlanoContasInicial.SelectedItem
        XLT_FILTRO = " AND PlanoContas.plco_cd_estruturado >= '" & DatConta.Recordset.Fields("plco_cd_estruturado") & "'"
        
        DatConta.Recordset.Bookmark = CboPlanoContasFinal.SelectedItem
        XLT_FILTRO = XLT_FILTRO & " AND PlanoContas.plco_cd_estruturado <= '" & DatConta.Recordset.Fields("plco_cd_estruturado") & "'"
      
    ElseIf CboPlanoContasInicial.Text <> "" And CboPlanoContasFinal.Text = "" Then
        DatConta.Recordset.Bookmark = CboPlanoContasInicial.SelectedItem
        XLT_FILTRO = " AND PlanoContas.plco_cd_EstrutSM LIKE '" & DatConta.Recordset.Fields("plco_cd_EstrutSM") & "%'"
      
    ElseIf CboPlanoContasInicial.Text = "" And CboPlanoContasFinal.Text <> "" Then
        DatConta.Recordset.Bookmark = CboPlanoContasFinal.SelectedItem
        XLT_FILTRO = " AND PlanoContas.plco_cd_EstrutSM LIKE '" & DatConta.Recordset.Fields("plco_cd_EstrutSM") & "%'"
      
    End If
      
    FunFiltrarConta = XLT_FILTRO & " AND PlanoContas.plco_tx_TaxaAdm = 'S' "
End Function

Private Function FunFiltrarCentroCusto() As String
    Dim XLI_Indice As Integer
    Dim XLT_FILTRO As String
    Dim achei As Boolean
    
    XLT_FILTRO = ""
    achei = False
    
    For XLI_Indice = 0 To LstCRSelecionados.ListCount - 1
        LstCRSelecionados.ListIndex = XLI_Indice
        
        XLO_ListaCR.MoveFirst
        
        Do While Not XLO_ListaCR.EOF
            If Mid(LstCRSelecionados.Text, 1, 6) = XLO_ListaCR!cere_cd_EstrutSM Then
                If XLT_FILTRO = "" Then
                    XLT_FILTRO = XLT_FILTRO + " AND (CentroResultados.cere_cd_EstrutSM LIKE '" & XLO_ListaCR!cere_cd_EstrutSM & "%'"
                Else
                    XLT_FILTRO = XLT_FILTRO + " OR CentroResultados.cere_cd_EstrutSM LIKE '" & XLO_ListaCR!cere_cd_EstrutSM & "%'"
                End If
                                
                If (XLI_Indice = 0) Then
                    FiltroCCusto = XLO_ListaCR!cere_cd_estruturado + " - " + XLO_ListaCR!cere_tx_descricao
                ElseIf (XLI_Indice = LstCRSelecionados.ListCount - 1) Then
                    FiltroCCusto = FiltroCCusto + "  A  " + XLO_ListaCR!cere_cd_estruturado + " - " + XLO_ListaCR!cere_tx_descricao
                End If
                                
                Exit Do
            End If
            XLO_ListaCR.MoveNext
        Loop
    Next
    
    XLT_FILTRO = XLT_FILTRO + ")"
        
    FunFiltrarCentroCusto = XLT_FILTRO
End Function

Private Function FunFiltrarIndexador(XLT_CONSULTA As String) As Boolean
    If ChkReal.Value = 0 Then
        If Not IsNull(CboMoedas.SelectedItem) Then
            DatMoedas.Recordset.Bookmark = CboMoedas.SelectedItem
            XLT_CONSULTA = XLT_CONSULTA & _
            " AND (moed_cd_codmoeda = " & DatMoedas.Recordset("moed_cd_codmoeda").Value & " OR moed_cd_codmoeda IS NULL)"
            FiltroMoeda = "Moeda: " & DatMoedas.Recordset("moed_tx_descricao").Value
            FunFiltrarIndexador = True
        Else
            FunFiltrarIndexador = False
        End If
    Else
        FunFiltrarIndexador = False
    End If
End Function

Private Sub TxtTaxa_KeyPress(KeyAscii As Integer)
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub TxtTaxa_LostFocus()
    If TxtTaxa.Text <> "" Then
        TxtTaxa.Text = Format(TxtTaxa.Text, "###.0000")
    End If
End Sub
