VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelCustos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Demonstrativo de Custo por Conta (Base Competência)"
   ClientHeight    =   4665
   ClientLeft      =   1335
   ClientTop       =   2820
   ClientWidth     =   8730
   Icon            =   "FrmRelCustos.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4665
   ScaleWidth      =   8730
   Begin MSAdodcLib.Adodc DatIdentificador 
      Height          =   330
      Left            =   3120
      Top             =   4185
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
      Caption         =   "DatIdentificador"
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
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   2040
      Top             =   4185
      Visible         =   0   'False
      Width           =   2415
      _ExtentX        =   4260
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
      Left            =   1080
      Top             =   4185
      Visible         =   0   'False
      Width           =   2415
      _ExtentX        =   4260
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
   Begin VB.Frame FraEscopo 
      Caption         =   "Escopo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2925
      Left            =   105
      TabIndex        =   30
      Top             =   1155
      Width           =   8550
      Begin Threed.SSFrame FraMoeda 
         Height          =   930
         Left            =   5175
         TabIndex        =   31
         Top             =   1875
         Width           =   3300
         _Version        =   65536
         _ExtentX        =   5821
         _ExtentY        =   1640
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
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Left            =   225
            TabIndex        =   15
            Top             =   285
            Value           =   1  'Checked
            Width           =   615
         End
         Begin MSDataListLib.DataCombo CboMoedas 
            Bindings        =   "FrmRelCustos.frx":2AFA
            Height          =   315
            Left            =   1080
            TabIndex        =   16
            Top             =   525
            Width           =   2130
            _ExtentX        =   3757
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "moed_tx_descricao"
            BoundColumn     =   "moed_cd_codmoeda"
            Text            =   ""
         End
         Begin VB.Label LblMoeda 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Indexador:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   225
            TabIndex        =   32
            Top             =   570
            Width           =   900
         End
      End
      Begin Threed.SSCommand CmdLimpar 
         Height          =   330
         Left            =   8130
         TabIndex        =   8
         Top             =   1125
         Width           =   345
         _Version        =   65536
         _ExtentX        =   609
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelCustos.frx":2B12
         Picture         =   "FrmRelCustos.frx":2F64
      End
      Begin MSMask.MaskEdBox Mskconta 
         Height          =   330
         Left            =   1215
         TabIndex        =   6
         Top             =   1125
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo CboPlanoContas 
         Bindings        =   "FrmRelCustos.frx":3076
         Height          =   330
         Left            =   2100
         TabIndex        =   7
         Top             =   1125
         Width           =   6000
         _ExtentX        =   10583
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
      Begin MSMask.MaskEdBox MskPcr 
         Height          =   330
         Left            =   1215
         TabIndex        =   9
         Top             =   1500
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPcr 
         Bindings        =   "FrmRelCustos.frx":308D
         Height          =   330
         Left            =   2100
         TabIndex        =   10
         Top             =   1500
         Width           =   6000
         _ExtentX        =   10583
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
      Begin Threed.SSCommand CmdLimpar2 
         Height          =   330
         Left            =   8115
         TabIndex        =   11
         Top             =   1500
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelCustos.frx":30A2
         Picture         =   "FrmRelCustos.frx":34F4
      End
      Begin Threed.SSFrame FraStatus 
         Height          =   555
         Left            =   120
         TabIndex        =   33
         Top             =   1875
         Width           =   4980
         _Version        =   65536
         _ExtentX        =   8784
         _ExtentY        =   979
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
         Begin VB.CheckBox ChkPrevisto 
            Caption         =   "Previsto"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Left            =   345
            TabIndex        =   12
            Top             =   240
            Value           =   1  'Checked
            Width           =   945
         End
         Begin VB.CheckBox ChkCompromissado 
            Caption         =   "Compromissado"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   1650
            TabIndex        =   13
            Top             =   240
            Value           =   1  'Checked
            Width           =   1470
         End
         Begin VB.CheckBox ChkRealizado 
            Caption         =   "Realizado"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   3525
            TabIndex        =   14
            Top             =   240
            Value           =   1  'Checked
            Width           =   1065
         End
      End
      Begin MSDataListLib.DataCombo CboIdentificador 
         Bindings        =   "FrmRelCustos.frx":3606
         Height          =   315
         Left            =   1305
         TabIndex        =   42
         Top             =   2490
         Width           =   3405
         _ExtentX        =   6006
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         ListField       =   "iden_tx_descricao"
         BoundColumn     =   "iden_cd_Projeto"
         Text            =   ""
      End
      Begin Threed.SSCommand CmdLimparIdentif 
         Height          =   315
         Left            =   4740
         TabIndex        =   43
         Top             =   2490
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelCustos.frx":3625
         Picture         =   "FrmRelCustos.frx":3A77
      End
      Begin VB.Frame FraEmiMesAno 
         Caption         =   "Emissão:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   795
         Left            =   2280
         TabIndex        =   36
         Top             =   195
         Visible         =   0   'False
         Width           =   4230
         Begin MSComCtl2.DTPicker dtpEmiMesAno 
            Height          =   315
            Left            =   2325
            TabIndex        =   37
            Top             =   300
            Width           =   1260
            _ExtentX        =   2223
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "MM/yyyy"
            DateIsNull      =   -1  'True
            Format          =   48889859
            CurrentDate     =   37460
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            Caption         =   "Mês/Ano (ex.10/2001):"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   315
            TabIndex        =   38
            Top             =   345
            Width           =   1950
         End
      End
      Begin VB.Frame FraEmissao 
         Caption         =   "Emissão"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   795
         Left            =   1860
         TabIndex        =   39
         Top             =   195
         Width           =   5085
         Begin MSComCtl2.DTPicker dtpIniEmissao 
            Height          =   315
            Left            =   855
            TabIndex        =   4
            Top             =   300
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   48889857
            CurrentDate     =   37460
         End
         Begin MSComCtl2.DTPicker dtpFimEmissao 
            Height          =   315
            Left            =   3060
            TabIndex        =   5
            Top             =   300
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   48889857
            CurrentDate     =   37460
         End
         Begin VB.Label Lbliniemissao 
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
            Height          =   255
            Left            =   345
            TabIndex        =   41
            Top             =   345
            Width           =   465
         End
         Begin VB.Label Lblfimemissao 
            Alignment       =   1  'Right Justify
            Caption         =   "Fim:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   2610
            TabIndex        =   40
            Top             =   360
            Width           =   375
         End
      End
      Begin VB.Label LblIdentificador2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Identificador:"
         DataField       =   "c"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   90
         TabIndex        =   44
         Top             =   2535
         Width           =   1185
      End
      Begin VB.Label LblConta 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Contábil:"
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
         Left            =   90
         TabIndex        =   35
         Top             =   1170
         Width           =   1125
      End
      Begin VB.Label LblPcr 
         Alignment       =   1  'Right Justify
         Caption         =   "Centro Custo:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   90
         TabIndex        =   34
         Top             =   1545
         Width           =   1125
      End
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   7440
      TabIndex        =   28
      Top             =   4200
      Width           =   1215
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir..."
      Height          =   375
      Left            =   6060
      TabIndex        =   17
      Top             =   4200
      Width           =   1215
   End
   Begin Threed.SSPanel SSPanel1 
      Align           =   1  'Align Top
      Height          =   1110
      Left            =   0
      TabIndex        =   18
      Top             =   0
      Width           =   8730
      _Version        =   65536
      _ExtentX        =   15399
      _ExtentY        =   1958
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.Frame FraMesAno 
         Caption         =   "Período (Competência):"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   930
         Left            =   2820
         TabIndex        =   19
         Top             =   75
         Visible         =   0   'False
         Width           =   2805
         Begin MSComCtl2.DTPicker dtpMesAno 
            Height          =   315
            Left            =   1320
            TabIndex        =   27
            Top             =   360
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "MM/yyyy"
            DateIsNull      =   -1  'True
            Format          =   48889859
            CurrentDate     =   37460
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            Caption         =   "Mês/Ano       (ex.10/2001):"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   405
            Left            =   210
            TabIndex        =   20
            Top             =   330
            Width           =   1035
         End
      End
      Begin VB.Frame FraAcumulado 
         Caption         =   "Acumulado desde:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   930
         Left            =   5700
         TabIndex        =   21
         Top             =   75
         Visible         =   0   'False
         Width           =   2865
         Begin MSComCtl2.DTPicker dtpMesAnoAcum 
            Height          =   315
            Left            =   1320
            TabIndex        =   26
            Top             =   360
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "MM/yyyy"
            DateIsNull      =   -1  'True
            Format          =   48889859
            CurrentDate     =   37654
         End
         Begin VB.Label Label1 
            Caption         =   "Mês/Ano  (ex.01/2001):"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   465
            Left            =   270
            TabIndex        =   22
            Top             =   330
            Width           =   1005
         End
      End
      Begin Threed.SSFrame FraTipo 
         Height          =   915
         Left            =   120
         TabIndex        =   29
         Top             =   60
         Width           =   2580
         _Version        =   65536
         _ExtentX        =   4551
         _ExtentY        =   1614
         _StockProps     =   14
         Caption         =   "Tipo:"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.OptionButton OptComp 
            Caption         =   "Base Competência"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   0
            Left            =   420
            TabIndex        =   0
            Top             =   300
            Width           =   1650
         End
         Begin VB.OptionButton OptCaixa 
            Caption         =   "Base Caixa"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   1
            Left            =   420
            TabIndex        =   1
            Top             =   555
            Value           =   -1  'True
            Width           =   1305
         End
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
         Height          =   930
         Left            =   2820
         TabIndex        =   23
         Top             =   75
         Width           =   5760
         Begin MSComCtl2.DTPicker dtpInicio 
            Height          =   315
            Left            =   1155
            TabIndex        =   2
            Top             =   420
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   48889857
            CurrentDate     =   37460
         End
         Begin MSComCtl2.DTPicker dtpFim 
            Height          =   315
            Left            =   3570
            TabIndex        =   3
            Top             =   420
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   48889857
            CurrentDate     =   37460
         End
         Begin VB.Label LblFim 
            Alignment       =   1  'Right Justify
            Caption         =   "Fim:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   3165
            TabIndex        =   25
            Top             =   465
            Width           =   375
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
            Height          =   255
            Left            =   555
            TabIndex        =   24
            Top             =   465
            Width           =   540
         End
      End
   End
   Begin MSAdodcLib.Adodc DatMoedas 
      Height          =   330
      Left            =   120
      Top             =   4185
      Visible         =   0   'False
      Width           =   2070
      _ExtentX        =   3651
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
End
Attribute VB_Name = "FrmRelCustos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim XControle, XBanco, XAgencia, XConta As String

Private Sub ChkReal_Click()
    If ChkReal.Value = 0 Then
        CboMoedas.Enabled = True
    Else
        CboMoedas.Enabled = False
    End If
End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
      Dim FiltroStatus, FiltroPeriodo, FiltroMoeda, FiltroAgencia, FiltroCCusto, _
        FiltroEmissao As String
      Dim Sql As String, FiltroTitulo As String, XLT_FILTROIDENTIFIC As String
      Dim XStatus, XStatus2, XTipoMoeda, XCodMoeda As String
      Dim Status As Integer
      Dim xsaldo As Single
      Dim Mes, Ano, DesdeMes, DesdeAno, MesEmissao, AnoEmissao As Integer
      Dim TemCondicao As Boolean
      Dim ResCotacao As Object
      Dim XLO_SUBRELATORIO As ADODB.Recordset
      Dim XLT_SELECAOACUM As String, XLT_CONJACUM As String, XLT_CONTROLEACUM As String
      Dim XLO_DESCACRESC As Object
      Dim ResCustos As Object, ResDescImp As Object
      Dim XFatura, xcod As Integer
      Dim XDtVenc, XDtPagto, XDtEmissao, XPlDesc, Xdocumento, Xtipomov As String
      Dim Xhistorico As String
      Dim XTipoDoc, XParcela, XPlConta, Condicao, XPcr, XPcrEstrut As String
      Dim XPcrDesc, XLT_CONTAESTRUT As String
      Dim Xvalor As String
      Dim ExisteReg, DescImp As Boolean
    
      FrmRelCustos.MousePointer = vbHourglass
      'Relatorio utilizando indexador
      If CboMoedas.Text <> "" Then SubUtilizarIndexador (FiltroMoeda)
      If ((XFormulario = "RelQuadroCustosConta" Or XFormulario = "RelQuadroCustosCCustos") And IsNull(dtpMesAno.Value)) Then
            MsgBox "O período é obrigatório!", vbCritical + vbOKOnly, "ATENÇÃO"
            dtpMesAno.SetFocus
            FrmRelCustos.MousePointer = vbDefault
            Exit Sub
      End If
      XGT_SELECAO = ""
      XGT_CONJUNCAO = ""
      XStatus2 = ""
    
    '******************************************************************************************
      'Base Competência
      If OptComp(0).Value = True Then
        'Período
        If XFormulario <> "RelQuadroCustosConta" And XFormulario <> "RelQuadroCustosCCustos" Then
            If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
                XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "nofi_dt_entrada >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
                " AND nofi_dt_entrada <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ""
                XGT_CONJUNCAO = " AND "
                FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & _
                Format$(dtpFim, "dd/mm/yy")
            ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
                XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                  "nofi_dt_entrada >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ""
                XGT_CONJUNCAO = " AND "
                FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
            ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
                XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                  "nofi_dt_entrada <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ""
                XGT_CONJUNCAO = " AND "
                FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "dd/mm/yy")
            Else
                FiltroPeriodo = "Período: Geral"
            End If
            If (Not IsNull(dtpIniEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
                XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                  "nofi_dt_emissao >= " & FunNuloData(dtpIniEmissao.Value, NomeSgbd) & _
                  " AND nofi_dt_emissao <= " & FunNuloData(dtpFimEmissao.Value, NomeSgbd) & ""
                XGT_CONJUNCAO = " AND "
                FiltroEmissao = "Emissão: " & Format$(dtpIniEmissao.Value, "dd/mm/yy") & " a " & _
                Format$(dtpFimEmissao.Value, "dd/mm/yy")
            ElseIf (Not IsNull(dtpIniEmissao.Value)) And (IsNull(dtpFimEmissao.Value)) Then
                XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                  "nofi_dt_emissao >= " & FunNuloData(dtpIniEmissao.Value, NomeSgbd) & ""
                XGT_CONJUNCAO = " AND "
                FiltroEmissao = "Emissão: A partir de " & Format$(dtpIniEmissao.Value, "dd/mm/yy")
            ElseIf (IsNull(dtpIniEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
                XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                  "nofi_dt_emissao <= " & FunNuloData(dtpFimEmissao.Value, NomeSgbd) & ""
                XGT_CONJUNCAO = " AND "
                FiltroEmissao = "Emissão: Até " & Format$(dtpFimEmissao.Value, "dd/mm/yy")
            Else
                FiltroEmissao = "Emissão: Geral"
            End If
        Else
            Mes = CInt(Format(dtpMesAno.Value, "mm"))
            Ano = CInt(Format(dtpMesAno.Value, "yyyy"))
            If Not IsNull(dtpMesAnoAcum.Value) Then
                DesdeMes = CInt(Format(dtpMesAnoAcum.Value, "mm"))
                DesdeAno = CInt(Format(dtpMesAnoAcum.Value, "yyyy"))
            Else
                DesdeMes = 0
            End If
            'Seleção do Acumulado
            If Not IsNull(dtpMesAnoAcum.Value) Then
                XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
                "((month(nofi_dt_entrada) >= " & DesdeMes & _
                ") and (Year(nofi_dt_entrada) >= " & DesdeAno & "))" & _
                "and ((month(nofi_dt_entrada) < " & Mes & _
                ") and (Year(nofi_dt_entrada) <= " & Ano & "))"
                XLT_CONJACUM = " AND "
            Else
                XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
                "((month(nofi_dt_entrada) < " & Mes & ") and (Year(nofi_dt_entrada) <= " & Ano & "))"
                XLT_CONJACUM = " AND "
            End If
            'Seleção do mês atual
            If Not IsNull(dtpMesAno.Value) Then
                XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                  "((month(nofi_dt_entrada) = " & Mes & ") AND (Year(nofi_dt_entrada) = " & Ano & "))"
                XGT_CONJUNCAO = " AND "
                FiltroPeriodo = "Mês: " & dtpMesAno.Value
            End If
            If Not IsNull(dtpEmiMesAno.Value) Then
                MesEmissao = CInt(Format(dtpEmiMesAno.Value, "mm"))
                AnoEmissao = CInt(Format(dtpEmiMesAno.Value, "yyyy"))
            Else
                MesEmissao = 0
            End If
        End If
        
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
            XStatus = "R"
        Case 6
            FiltroStatus = "Status: Previsto e Compromissado"
            XStatus = "P"
            XStatus = "C"
        Case 7
            FiltroStatus = "Status: Geral"
            XStatus = "T" 'Todos
        End Select
        
        If XStatus2 <> "" Then 'Foi escolhido dois status
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "(nofi_tx_status LIKE '" & XStatus & _
            "' OR nofi_tx_status LIKE '" & XStatus2 & "')"
            XGT_CONJUNCAO = " AND "
            
            'Seleção do Acumulado
            XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
            "(nofi_tx_status LIKE '" & XStatus & _
            "' OR nofi_tx_status LIKE '" & XStatus2 & "')"
            XLT_CONJACUM = " AND "
        ElseIf XStatus <> "T" Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "nofi_tx_status LIKE '" & XStatus & "'"
            XGT_CONJUNCAO = " AND "
            
            'Seleção do Acumulado
            XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
            "nofi_tx_status LIKE '" & XStatus & "'"
            XLT_CONJACUM = " AND "
        End If
        
        'Conta Contábil
        If CboPlanoContas.Text <> "" Then
            DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "(plco_cd_conta = '" & DatConta.Recordset.Fields("plco_cd_conta") & "')"
            XGT_CONJUNCAO = " AND "
            
            'Seleção do Acumulado
            XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
            "plco_cd_conta = '" & DatConta.Recordset.Fields("plco_cd_conta") & "'"
            XLT_CONJACUM = " AND "
        End If
      
        'Centro Custos
        If CboPcr.Text <> "" Then
            DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "(cere_cd_pcr = '" & DatPcr.Recordset.Fields("cere_cd_pcr") & "')"
            FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
            " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
            XGT_CONJUNCAO = " AND "
            
            'Seleção do Acumulado
            XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
            "cere_cd_pcr = '" & DatPcr.Recordset.Fields("cere_cd_pcr") & "'"
            XLT_CONJACUM = " AND "
        End If
        
        'Identificador
        If CboIdentificador.Text <> "" Then
            DatIdentificador.Recordset.Bookmark = CboIdentificador.SelectedItem
            XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
            "(iden_cd_Projeto = " & DatIdentificador.Recordset.Fields("iden_cd_Projeto") & ")"
            XLT_FILTROIDENTIFIC = "Identificador: " + DatIdentificador.Recordset.Fields("iden_tx_Descricao")
            XGT_CONJUNCAO = " AND "
            
            'Seleção do Acumulado
            XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
            "iden_cd_Projeto = " & DatIdentificador.Recordset.Fields("iden_cd_Projeto") & ""
            XLT_CONJACUM = " AND "
        End If
        
        '********** Teste para saldo do quadro ****************
        If XFormulario = "RelQuadroCustosConta" Or XFormulario = "RelQuadroCustosCCustos" Then
            'Preparação do Arquivo de Impressão
            If XLT_CONTROLEACUM <> "" Then
                Sql = "DELETE FROM Custos_Temp WHERE cute_cd_Controle = '" & XLT_CONTROLEACUM & "'"
                Conexao.Execute Sql
            End If
            XLT_CONTROLEACUM = Trim(CStr(func_cd_operador)) + CStr(Date) + CStr(Time())
            
            'Inserção dos Registros de Duplicatas
            If XLT_CONJACUM <> "" Then
                Sql = "SELECT * FROM ConsFINCustosCompetencia WHERE empr_cd_empresa = " & PCodEmpresa & _
                " and tido_tx_custo = '1'" & XLT_CONJACUM & XLT_SELECAOACUM
            Else
                Sql = "SELECT * FROM ConsFINCustosCompetencia WHERE empr_cd_empresa = " & PCodEmpresa & _
                " and tido_tx_custo = '1'"
            End If
            SubQOpenRecordset ResCustos, Sql, Estatico
            Do While Not ResCustos.EOF
                XPlConta = ResCustos!plco_cd_codreduzido
                XFatura = ResCustos!nofi_nr_fatura
                If Not IsNull(ResCustos!nofi_dt_emissao) Then
                    XDtEmissao = ResCustos!nofi_dt_emissao
                Else
                    XDtEmissao = ""
                End If
                Xdocumento = ResCustos!nofi_nr_documento
                XDtVenc = ResCustos!nofi_dt_entrada
                XStatus = ResCustos!nofi_tx_status
                XPlDesc = ResCustos!plco_tx_desccontabil
                XLT_CONTAESTRUT = ResCustos!plco_cd_estruturado
                Xhistorico = ResCustos!nofi_tx_historico
                Xtipomov = ResCustos!nofi_tx_tipomov
                XTipoDoc = ResCustos!tido_tx_custo
                'XParcela = ResCustos!nofi_tx_serie
                xcod = ResCustos!nofi_cd_notafiscal
                XPcr = ResCustos!cere_cd_pcr
                XPcrEstrut = ResCustos!cere_cd_estruturado
                XPcrDesc = ResCustos!cere_tx_descricao
                XDtPagto = ""
                Xvalor = ResCustos!nofi_vl_valor
                Sql = "INSERT INTO Custos_Temp (cute_cd_Controle, plco_cd_Conta, nofi_nr_fatura,nofi_nr_documento,nofi_dt_emissao, dupl_dt_vencimento, dupl_dt_pagto, dupl_tx_status, plco_tx_DescContabil, cute_tx_Historico, nofi_tx_TipoMov,cute_tx_Parcela, cute_cd_codDuplicata,cute_vl_valor,cere_cd_pcr,cere_cd_estruturado,cere_tx_descricao,plco_cd_estruturado) " _
                    & "Values('" & XLT_CONTROLEACUM & "','" & XPlConta & "'," & XFatura & ",'" & Xdocumento & "'," & FunNuloData(XDtEmissao, NomeSgbd) & ", " & FunNuloData(XDtVenc, NomeSgbd) & "," & FunNuloData(XDtPagto, NomeSgbd) & ", '" & XStatus & "', '" & XPlDesc & "', '" & TrataString(Xhistorico) & "', '" & Xtipomov & "', '" & XParcela & "', " & xcod & ", " & FunTrataFloat(Xvalor) & ",'" & XPcr & "','" & XPcrEstrut & "','" & XPcrDesc & "','" & XLT_CONTAESTRUT & "')"
                Conexao.Execute Sql
              
              ResCustos.MoveNext
            Loop
            ResCustos.Close
        End If
        '******************************************************
            
        'Preparação do Arquivo de Impressão
        If XControle <> "" Then
            Sql = "DELETE FROM Custos_Temp WHERE cute_cd_Controle = '" & XControle & "'"
            Conexao.Execute Sql
        End If
        XControle = Trim(CStr(func_cd_operador)) + CStr(Date) + CStr(Time())
        ExisteReg = False
            
        'Inserção dos Registros de Duplicatas
        If XGT_CONJUNCAO <> "" Then
            Sql = "SELECT * FROM ConsFINCustosCompetencia WHERE empr_cd_empresa = " & PCodEmpresa & _
            " and tido_tx_custo = '1'" & XGT_CONJUNCAO & XGT_SELECAO
        Else
            Sql = "SELECT * FROM ConsFINCustosCompetencia WHERE empr_cd_empresa = " & PCodEmpresa & _
            " and tido_tx_custo = '1'"
        End If
        SubQOpenRecordset ResCustos, Sql, Estatico
        If Not ResCustos.EOF Then
            ResCustos.MoveFirst
            ExisteReg = True
        Else
            MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
            Me.MousePointer = vbDefault
            Exit Sub
        End If
        Do While Not ResCustos.EOF
            XPlConta = ResCustos!plco_cd_codreduzido
            XFatura = ResCustos!nofi_nr_fatura
            If Not IsNull(ResCustos!nofi_dt_emissao) Then
                XDtEmissao = ResCustos!nofi_dt_emissao
            Else
                XDtEmissao = ""
            End If
            Xdocumento = ResCustos!nofi_nr_documento
            XDtVenc = ResCustos!nofi_dt_entrada
            XStatus = ResCustos!nofi_tx_status
            XPlDesc = ResCustos!plco_tx_desccontabil
            XLT_CONTAESTRUT = ResCustos!plco_cd_estruturado
            Xhistorico = ResCustos!nofi_tx_historico
            Xtipomov = ResCustos!nofi_tx_tipomov
            XTipoDoc = ResCustos!tido_tx_custo
            'XParcela = ResCustos!nofi_tx_serie
            xcod = ResCustos!nofi_cd_notafiscal
            XPcr = ResCustos!cere_cd_pcr
            XPcrEstrut = ResCustos!cere_cd_estruturado
            XPcrDesc = ResCustos!cere_tx_descricao
            XDtPagto = ""
            Xvalor = ResCustos!nofi_vl_valor
            Sql = "INSERT INTO Custos_Temp (cute_cd_Controle, plco_cd_Conta, nofi_nr_fatura,nofi_nr_documento,nofi_dt_emissao, dupl_dt_vencimento, dupl_dt_pagto, dupl_tx_status, plco_tx_DescContabil, cute_tx_Historico, nofi_tx_TipoMov,cute_tx_Parcela, cute_cd_codDuplicata,cute_vl_valor,cere_cd_pcr,cere_cd_estruturado,cere_tx_descricao,plco_cd_estruturado) " _
                & "Values('" & XControle & "','" & XPlConta & "'," & XFatura & ",'" & Xdocumento & "'," & FunNuloData(XDtEmissao, NomeSgbd) & ", " & FunNuloData(XDtVenc, NomeSgbd) & "," & FunNuloData(XDtPagto, NomeSgbd) & ", '" & XStatus & "', '" & XPlDesc & "', '" & TrataString(Xhistorico) & "', '" & Xtipomov & "', '" & XParcela & "', " & xcod & ", " & FunTrataFloat(Xvalor) & ",'" & XPcr & "','" & XPcrEstrut & "','" & XPcrDesc & "','" & XLT_CONTAESTRUT & "')"
            Conexao.Execute Sql
          
          ResCustos.MoveNext
        Loop
        ResCustos.Close
            
        'Código de Controle
        'XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "cute_cd_controle = '" & XControle & "'"
        'Seleção do Acumulado
        'XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & "cute_cd_controle = '" & XControle & "'"
        'Abre os recordsets e verificar se eles possuem dados
    '    Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM Custos_Temp WHERE Cute_cd_controle = '" & _
          XControle & "'")
          '& XGT_CONJUNCAO & XGT_SELECAO)
    '    If XGO_RSRELATORIO.EOF Then
    '      MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
    '      FrmRelCustos.MousePointer = vbDefault
    '      Exit Sub
    '    End If
        Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
           
        'Abre os relatórios
        If XFormulario = "RelDemCustoConta" Then
            Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustos WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
            Set XLO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosAnalitico WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
            FrmVisRelatorios.Caption = "Demonstrativo de Custo por Conta (Base Competência) - Analítico"
            FiltroTitulo = "Demonstrativo de Custo por Conta (Base Competência)"
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoContaBCaixa.rpt")
        ElseIf XFormulario = "RelDemCustoContaSintetico" Then
            Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustos WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
            FrmVisRelatorios.Caption = "Demonstrativo de Custo por Conta (Base Competência) - Sintético"
            FiltroTitulo = "Demonstrativo de Custo por Conta (Base Competência)"
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoContaBCaixaSintetico.rpt")
        ElseIf XFormulario = "RelDemCustoCCustos" Then
            Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosporCR WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
            Set XLO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosAnalitico WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
            FrmVisRelatorios.Caption = "Demonstrativo de Custo por Centro de Custo (Base Competência) - Analítico"
            FiltroTitulo = "Demonstrativo de Custo por Centro de Custo (Base Competência)"
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoCCustoBCaixa.rpt")
        ElseIf XFormulario = "RelDemCustoCCustosSintetico" Then
            Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosporCR WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
            FrmVisRelatorios.Caption = "Demonstrativo de Custo por Centro de Custo (Base Competência) - Sintético"
            FiltroTitulo = "Demonstrativo de Custo por Centro de Custo (Base Competência)"
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoCCustoBCaixaSintetico.rpt")
        ElseIf XFormulario = "RelQuadroCustosConta" Then
            Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosPorCR WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
            Set XLO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosPorCR WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XLT_CONTROLEACUM & "'")
            FrmVisRelatorios.Caption = "Quadro de Custo Total por Centro de Custo e Conta (Base Competência)"
            FiltroTitulo = "Quadro de Custo Total por Centro de Custo e Conta (Base Competência)"
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelQuadroCustoCRContaCaixa.rpt")
        ElseIf XFormulario = "RelQuadroCustosCCustos" Then
            Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelQuadroCR WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
            Set XLO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelQuadroCR WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XLT_CONTROLEACUM & "'")
            FrmVisRelatorios.Caption = "Quadro de Custo Total por Centro de Custo (Base Competência)"
            FiltroTitulo = "Quadro de Custo Total por Centro de Custo (Base Competência)"
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelQuadroCustoCRPA.rpt")
        End If
        
        'Passa o recordset para o relatório
        XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
    '******************************************************************************************
      'Base Caixa
      Else
        'Período
        If XFormulario <> "RelQuadroCustosConta" And XFormulario <> "RelQuadroCustosCCustos" Then
            If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
                XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
                "((dupl_dt_vencimento >= (" & FunNuloData(dtpInicio.Value, NomeSgbd) & _
                ") AND dupl_dt_vencimento <= (" & FunNuloData(dtpFim.Value, NomeSgbd) & _
                ") and dupl_tx_status <> 'R') OR (dupl_dt_pagrec >= (" & _
                FunNuloData(dtpInicio.Value, NomeSgbd) & ") AND dupl_dt_pagrec <= (" & _
                FunNuloData(dtpFim.Value, NomeSgbd) & ") and dupl_tx_status = 'R'))"
                FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & _
                Format$(dtpFim.Value, "dd/mm/yy")
                XGT_CONJUNCAO = " AND "
            ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
                XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
                "((dupl_dt_vencimento >= (" & FunNuloData(dtpInicio.Value, NomeSgbd) & _
                ") and dupl_tx_status <> 'R') OR (dupl_dt_pagrec >= (" & _
                FunNuloData(dtpInicio.Value, NomeSgbd) & ") and dupl_tx_status = 'R'))"
                FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
                XGT_CONJUNCAO = " AND "
            ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
                XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
                "((dupl_dt_vencimento <= (" & FunNuloData(dtpFim.Value, NomeSgbd) & _
                ") and dupl_tx_status <> 'R') OR (dupl_dt_pagrec <= (" & _
                FunNuloData(dtpFim.Value, NomeSgbd) & ") and dupl_tx_status = 'R'))"
                FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "dd/mm/yy")
                XGT_CONJUNCAO = " AND "
            Else
                FiltroPeriodo = "Período: Geral"
            End If
            If (Not IsNull(dtpIniEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
                XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
                "(nofi_dt_emissao >= (" & FunNuloData(dtpIniEmissao.Value, NomeSgbd) & _
                ") AND nofi_dt_emissao <= (" & FunNuloData(dtpFimEmissao.Value, NomeSgbd) & "))"
                XGT_CONJUNCAO = " AND "
                FiltroEmissao = "Emissão: " & Format$(dtpIniEmissao.Value, "dd/mm/yy") & " a " _
                & Format$(dtpFimEmissao.Value, "dd/mm/yy")
            ElseIf (Not IsNull(dtpIniEmissao.Value)) And (IsNull(dtpFimEmissao.Value)) Then
                XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
                "(nofi_dt_emissao >= (" & FunNuloData(dtpIniEmissao.Value, NomeSgbd) & "))"
                XGT_CONJUNCAO = " AND "
                FiltroEmissao = "Emissão: A partir de " & Format$(dtpIniEmissao.Value, "dd/mm/yy")
            ElseIf (IsNull(dtpIniEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
                XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
                "(nofi_dt_emissao <= (" & FunNuloData(dtpFimEmissao.Value, NomeSgbd) & "))"
                XGT_CONJUNCAO = " AND "
                FiltroEmissao = "Emissão: Até " & Format$(dtpFimEmissao.Value, "dd/mm/yy")
            Else
                FiltroEmissao = "Emissão: Geral"
            End If
        Else
            Mes = CInt(Format(dtpMesAno.Value, "mm"))
            Ano = CInt(Format(dtpMesAno.Value, "yyyy"))
            If Not IsNull(dtpMesAnoAcum.Value) Then
                DesdeMes = CInt(Format(dtpMesAnoAcum.Value, "mm"))
                DesdeAno = CInt(Format(dtpMesAnoAcum.Value, "yyyy"))
            Else
                DesdeMes = 0
            End If
            'Seleção do Acumulado
            If Not IsNull(dtpMesAnoAcum.Value) Then
                XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
                "(((month(dupl_dt_Vencimento) >= " & DesdeMes & ") and (Year(dupl_dt_Vencimento) >= " & DesdeAno & ") " & _
                "and dupl_tx_Status <> 'R') OR ((month(dupl_dt_Pagrec) >= " & DesdeMes & ") " & _
                "and (Year(dupl_dt_Pagrec) >= " & DesdeAno & ") and dupl_tx_Status='R'))" & _
                "and (((month(dupl_dt_Vencimento) < " & Mes & ") and (Year(dupl_dt_Vencimento) <= " & Ano & ") " & _
                "and dupl_tx_Status <> 'R') OR ((month(dupl_dt_Pagrec) < " & Mes & ") " & _
                "and (Year(dupl_dt_Pagrec) <= " & Ano & ") and dupl_tx_Status='R'))"
                XLT_CONJACUM = " AND "
            Else
                XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
                "(((month(dupl_dt_Vencimento) < " & Mes & ") and (Year(dupl_dt_Vencimento) <= " & Ano & ") " & _
                "and dupl_tx_Status <> 'R') OR ((month(dupl_dt_Pagrec) < " & Mes & ") " & _
                "and (Year(dupl_dt_Pagrec) <= " & Ano & ") and dupl_tx_Status='R'))"
                XLT_CONJACUM = " AND "
            End If
            'Seleção do mês atual
            XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
            "(((month(dupl_dt_Vencimento) = " & Mes & ") and (Year(dupl_dt_Vencimento) = " & _
            Ano & ") and dupl_tx_Status <> 'R') or (month(dupl_dt_Pagrec) = " & Mes & _
            ") and (Year(dupl_dt_Pagrec) = " & Ano & ") and dupl_tx_Status = 'R')"
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Mês: " & dtpMesAno.Value
            If Not IsNull(dtpEmiMesAno.Value) Then
                MesEmissao = CInt(Format(dtpEmiMesAno.Value, "mm"))
                AnoEmissao = CInt(Format(dtpEmiMesAno.Value, "yyyy"))
            Else
                MesEmissao = 0
            End If
        End If
        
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
            XStatus = "R"
        Case 6
            FiltroStatus = "Status: Previsto e Compromissado"
            XStatus = "P"
            XStatus = "C"
        Case 7
            FiltroStatus = "Status: Geral"
            XStatus = "T" 'Todos
        End Select
        
        If XStatus2 <> "" Then 'Foi escolhido dois status
            XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
            "(dupl_tx_status LIKE '" & XStatus & _
            "' or dupl_tx_status LIKE '" & XStatus2 & "')"
            XGT_CONJUNCAO = " AND "
            
            'Seleção do Acumulado
            XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
            "(dupl_tx_status LIKE '" & XStatus & _
            "' OR dupl_tx_status LIKE '" & XStatus2 & "')"
            XLT_CONJACUM = " AND "
        ElseIf XStatus <> "T" Then
            XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
            "dupl_tx_status LIKE '" & XStatus & "'"
            XGT_CONJUNCAO = " AND "
            
            'Seleção do Acumulado
            XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
            "dupl_tx_status LIKE '" & XStatus & "'"
            XLT_CONJACUM = " AND "
        End If
        
        'Conta Contábil
        If CboPlanoContas.Text <> "" Then
            DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
            XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
            "(plco_cd_conta = '" & DatConta.Recordset.Fields("plco_cd_conta") & "')"
            XGT_CONJUNCAO = " AND "
            
            'Seleção do Acumulado
            XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
            "plco_cd_conta = '" & DatConta.Recordset.Fields("plco_cd_conta") & "'"
            XLT_CONJACUM = " AND "
        End If
        
      
        'Centro Custos
        If CboPcr.Text <> "" Then
            DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
            XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
            "(cere_cd_pcr = '" & DatPcr.Recordset.Fields("cere_cd_pcr") & "')"
            FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
            " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
            XGT_CONJUNCAO = " AND "
            
            'Seleção do Acumulado
            XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
            "cere_cd_pcr = '" & DatPcr.Recordset.Fields("cere_cd_pcr") & "'"
            XLT_CONJACUM = " AND "
        End If
            
        'Identificador
        If CboIdentificador.Text <> "" Then
            If IsNull(CboIdentificador.SelectedItem) Then
                XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
                "(iden_tx_Descricao LIKE '" & CboIdentificador.Text & "')"
                XLT_FILTROIDENTIFIC = "Identificador: " + CboIdentificador.Text
                XGT_CONJUNCAO = " AND "
                
                'Seleção do Acumulado
                XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
                "iden_tx_Descricao LIKE '" & CboIdentificador.Text & "'"
                XLT_CONJACUM = " AND "
            Else
                DatIdentificador.Recordset.Bookmark = CboIdentificador.SelectedItem
                XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
                "(iden_cd_Projeto = " & DatIdentificador.Recordset.Fields("iden_cd_Projeto") & ")"
                XLT_FILTROIDENTIFIC = "Identificador: " + DatIdentificador.Recordset.Fields("iden_tx_Descricao")
                XGT_CONJUNCAO = " AND "
                
                'Seleção do Acumulado
                XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
                "iden_cd_Projeto = " & DatIdentificador.Recordset.Fields("iden_cd_Projeto") & ""
                XLT_CONJACUM = " AND "
            End If
        End If
            
        '************** TESTE PARA SALDO ANTERIOR DO QUADRO *****************
        If XFormulario = "RelQuadroCustosConta" Or XFormulario = "RelQuadroCustosCCustos" Then
            'Preparação do Arquivo de Impressão
            If XLT_CONTROLEACUM <> "" Then
                Sql = "DELETE FROM Custos_Temp WHERE cute_cd_Controle = '" & XLT_CONTROLEACUM & "'"
                Conexao.Execute Sql
            End If
            XLT_CONTROLEACUM = Trim(CStr(func_cd_operador)) + CStr(Date) + CStr(Time())
                
            'Inserção dos Registros de Duplicatas
            If XLT_CONJACUM <> "" Then
                Sql = "SELECT * FROM ConsFINCustosBCaixa WHERE empr_cd_empresa = " & PCodEmpresa & _
                " and tido_tx_custo = '1'" & XLT_CONJACUM & XLT_SELECAOACUM
            Else
                Sql = "SELECT * FROM ConsFINCustosBCaixa WHERE empr_cd_empresa = " & PCodEmpresa & _
                " and tido_tx_custo = '1'"
            End If
            SubQOpenRecordset ResCustos, Sql, Estatico
            
            Do While Not ResCustos.EOF
            'Sendo o DARF contabilizado no momento do recolhimento ( Conta do Imposto e C.Custos da Nota origem)
            'parece não ser necessário o IF abaixo. Fazer mais teste antes de apagar
'                If ResCustos!tido_tx_sigla = "DARF" _
'                    Or ResCustos!tido_tx_sigla = "DAM" Or _
'                    ResCustos!tido_tx_sigla = "INSS" Then
'                    SubQOpenRecordset ResDescImp, "SELECT * from ConsFINDescontosNFCont where nofi_cd_notafiscal= " & ResCustos!nofi_cd_notafiscal & "", Estatico
'                    Do While Not ResDescImp.EOF
'                        XPlConta = ResDescImp!plco_cd_codreduzido
'                        XFatura = ResDescImp!deen_nr_fatura
'                        If Not IsNull(ResCustos!nofi_dt_emissao) Then
'                            XDtEmissao = ResCustos!nofi_dt_emissao
'                        Else
'                            XDtEmissao = ""
'                        End If
'                        Xdocumento = ResDescImp!nofi_nr_documento
'                        XDtVenc = ResCustos!dupl_dt_vencimento
'                        XStatus = ResCustos!dupl_tx_status
'                        XPlDesc = ResDescImp!plco_tx_desccontabil
'                        XLT_CONTAESTRUT = ResCustos!plco_cd_estruturado
'                        Xhistorico = ResCustos!nofi_tx_historico
'                        Xtipomov = ResCustos!nofi_tx_tipomov
'                        XTipoDoc = ResCustos!tido_tx_custo
'                        XParcela = ResCustos!dupl_nr_duplicata
'                        xcod = ResCustos!dupl_cd_duplicata
'                        XPcr = ResDescImp!cere_cd_pcr
'                        XPcrEstrut = ResDescImp!cere_cd_estruturado
'                        XPcrDesc = ResDescImp!cere_tx_descricao
'                        If Not IsNull(ResCustos!dupl_dt_pagrec) Then
'                            XDtPagto = ResCustos!dupl_dt_pagrec
'                        Else
'                            XDtPagto = ""
'                        End If
'                        Xvalor = ((((ResCustos!Acrescimo + ResCustos!Desconto) / ResCustos!dupl_vl_valor) * ResDescImp!Valor) + ResDescImp!Valor)
'                        Sql = "INSERT INTO Custos_Temp (cute_cd_Controle, plco_cd_Conta, nofi_nr_fatura,nofi_nr_documento,nofi_dt_emissao, dupl_dt_vencimento, dupl_dt_pagto, dupl_tx_status, plco_tx_DescContabil, cute_tx_Historico, nofi_tx_TipoMov,cute_tx_Parcela, cute_cd_codDuplicata,cute_vl_valor,cere_cd_pcr,cere_cd_estruturado,cere_tx_descricao,plco_cd_estruturado) " _
'                            & "Values('" & XLT_CONTROLEACUM & "','" & XPlConta & "',  " & XFatura & ",'" & Xdocumento & "'," & FunNuloData(XDtEmissao, NomeSgbd) & "," & FunNuloData(XDtVenc, NomeSgbd) & "," & FunNuloData(XDtPagto, NomeSgbd) & ", '" & XStatus & "', '" & XPlDesc & "', '" & Xhistorico & "', '" & Xtipomov & "', '" & XParcela & "', " & xcod & ", " & FunTrataFloat(Xvalor) & ",'" & XPcr & "','" & XPcrEstrut & "','" & XPcrDesc & "','" & XLT_CONTAESTRUT & "')"
'                        Conexao.Execute Sql
'                        ResDescImp.MoveNext
'                    Loop
'                    ResDescImp.Close
'                Else
                    XPlConta = ResCustos!plco_cd_codreduzido
                    XFatura = ResCustos!nofi_nr_fatura
                    If Not IsNull(ResCustos!nofi_dt_emissao) Then
                        XDtEmissao = ResCustos!nofi_dt_emissao
                    Else
                        XDtEmissao = ""
                    End If
                    Xdocumento = ResCustos!nofi_nr_documento
                    XDtVenc = ResCustos!dupl_dt_vencimento
                    XStatus = ResCustos!dupl_tx_status
                    XPlDesc = ResCustos!plco_tx_desccontabil
                    XLT_CONTAESTRUT = ResCustos!plco_cd_estruturado
                    Xhistorico = ResCustos!nofi_tx_historico
                    Xtipomov = ResCustos!nofi_tx_tipomov
                    XTipoDoc = ResCustos!tido_tx_custo
                    XParcela = ResCustos!dupl_nr_duplicata
                    xcod = ResCustos!dupl_cd_duplicata
                    XPcr = ResCustos!cere_cd_pcr
                    XPcrEstrut = ResCustos!cere_cd_estruturado
                    XPcrDesc = ResCustos!cere_tx_descricao
                    If Not IsNull(ResCustos!dupl_dt_pagrec) Then
                        XDtPagto = ResCustos!dupl_dt_pagrec
                    Else
                        XDtPagto = ""
                    End If
                    Xvalor = ResCustos!Valor
                    Sql = "INSERT INTO Custos_Temp (cute_cd_Controle, plco_cd_Conta, nofi_nr_fatura,nofi_nr_documento,nofi_dt_emissao, dupl_dt_vencimento, dupl_dt_pagto, dupl_tx_status, plco_tx_DescContabil, cute_tx_Historico, nofi_tx_TipoMov,cute_tx_Parcela, cute_cd_codDuplicata,cute_vl_valor,cere_cd_pcr,cere_cd_estruturado,cere_tx_descricao,plco_cd_estruturado) " _
                        & "Values('" & XLT_CONTROLEACUM & "','" & XPlConta & "'," & XFatura & ",'" & Xdocumento & "'," & FunNuloData(XDtEmissao, NomeSgbd) & ", " & FunNuloData(XDtVenc, NomeSgbd) & "," & FunNuloData(XDtPagto, NomeSgbd) & ", '" & XStatus & "', '" & XPlDesc & "', '" & TrataString(Xhistorico) & "', '" & Xtipomov & "', '" & XParcela & "', " & xcod & ", " & FunTrataFloat(Xvalor) & ",'" & XPcr & "','" & XPcrEstrut & "','" & XPcrDesc & "','" & XLT_CONTAESTRUT & "')"
                    Conexao.Execute Sql
                'End If
              ResCustos.MoveNext
            Loop
            ResCustos.Close
        End If
        '********************************************************************
        
        'Preparação do Arquivo de Impressão
        If XControle <> "" Then
            Sql = "DELETE FROM Custos_Temp WHERE cute_cd_Controle = '" & XControle & "'"
            Conexao.Execute Sql
        End If
        XControle = Trim(CStr(func_cd_operador)) + CStr(Date) + CStr(Time())
        ExisteReg = False
        
        'Inserção dos Registros de Duplicatas
        If XGT_CONJUNCAO <> "" Then
            Sql = "SELECT * FROM ConsFINCustosBCaixa WHERE empr_cd_empresa = " & PCodEmpresa & _
            " and tido_tx_custo = '1'" & XGT_CONJUNCAO & XGT_SELECAO
        Else
            Sql = "SELECT * FROM ConsFINCustosBCaixa WHERE empr_cd_empresa = " & PCodEmpresa & _
            " and tido_tx_custo = '1'"
        End If
        SubQOpenRecordset ResCustos, Sql, Estatico
        If Not ResCustos.EOF Then
            ResCustos.MoveFirst
            ExisteReg = True
        Else
            MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
            Me.MousePointer = vbDefault
            Exit Sub
        End If
        
        Do While Not ResCustos.EOF
        'Sendo o DARF contabilizado no momento do recolhimento ( Conta do Imposto e C.Custos da Nota origem)
        'parece não ser necessário o IF abaixo. Fazer mais teste antes de apagar
'            If ResCustos!tido_tx_sigla = "DARF" _
'                Or ResCustos!tido_tx_sigla = "DAM" Or _
'                ResCustos!tido_tx_sigla = "INSS" Then
'                SubQOpenRecordset ResDescImp, "SELECT * from ConsFINDescontosNFCont where nofi_cd_notafiscal= " & ResCustos!nofi_cd_notafiscal & "", Estatico
'                Do While Not ResDescImp.EOF
'                    XPlConta = ResDescImp!plco_cd_codreduzido
'                    XFatura = ResDescImp!deen_nr_fatura
'                    If Not IsNull(ResCustos!nofi_dt_emissao) Then
'                        XDtEmissao = ResCustos!nofi_dt_emissao
'                    Else
'                        XDtEmissao = ""
'                    End If
'                    Xdocumento = ResDescImp!nofi_nr_documento
'                    XDtVenc = ResCustos!dupl_dt_vencimento
'                    XStatus = ResCustos!dupl_tx_status
'                    XPlDesc = ResDescImp!plco_tx_desccontabil
'                    XLT_CONTAESTRUT = ResCustos!plco_cd_estruturado
'                    Xhistorico = ResCustos!nofi_tx_historico
'                    Xtipomov = ResCustos!nofi_tx_tipomov
'                    XTipoDoc = ResCustos!tido_tx_custo
'                    XParcela = ResCustos!dupl_nr_duplicata
'                    xcod = ResCustos!dupl_cd_duplicata
'                    XPcr = ResDescImp!cere_cd_pcr
'                    XPcrEstrut = ResDescImp!cere_cd_estruturado
'                    XPcrDesc = ResDescImp!cere_tx_descricao
'                    If Not IsNull(ResCustos!dupl_dt_pagrec) Then
'                        XDtPagto = ResCustos!dupl_dt_pagrec
'                    Else
'                        XDtPagto = ""
'                    End If
'                    Xvalor = ((((ResCustos!Acrescimo + ResCustos!Desconto) / ResCustos!dupl_vl_valor) * ResDescImp!Valor) + ResDescImp!Valor)
'                    Sql = "INSERT INTO Custos_Temp (cute_cd_Controle, plco_cd_Conta, nofi_nr_fatura,nofi_nr_documento,nofi_dt_emissao, dupl_dt_vencimento, dupl_dt_pagto, dupl_tx_status, plco_tx_DescContabil, cute_tx_Historico, nofi_tx_TipoMov,cute_tx_Parcela, cute_cd_codDuplicata,cute_vl_valor,cere_cd_pcr,cere_cd_estruturado,cere_tx_descricao,plco_cd_estruturado) " _
'                        & "Values('" & XControle & "','" & XPlConta & "',  " & XFatura & ",'" & Xdocumento & "'," & FunNuloData(XDtEmissao, NomeSgbd) & "," & FunNuloData(XDtVenc, NomeSgbd) & "," & FunNuloData(XDtPagto, NomeSgbd) & ", '" & XStatus & "', '" & XPlDesc & "', '" & Xhistorico & "', '" & Xtipomov & "', '" & XParcela & "', " & xcod & ", " & FunTrataFloat(Xvalor) & ",'" & XPcr & "','" & XPcrEstrut & "','" & XPcrDesc & "','" & XLT_CONTAESTRUT & "')"
'                    Conexao.Execute Sql
'                    ResDescImp.MoveNext
'                Loop
'                ResDescImp.Close
'            Else
                XPlConta = ResCustos!plco_cd_codreduzido
                XFatura = ResCustos!nofi_nr_fatura
                If Not IsNull(ResCustos!nofi_dt_emissao) Then
                    XDtEmissao = ResCustos!nofi_dt_emissao
                Else
                    XDtEmissao = ""
                End If
                Xdocumento = ResCustos!nofi_nr_documento
                XDtVenc = ResCustos!dupl_dt_vencimento
                XStatus = ResCustos!dupl_tx_status
                XPlDesc = ResCustos!plco_tx_desccontabil
                XLT_CONTAESTRUT = ResCustos!plco_cd_estruturado
                Xhistorico = ResCustos!nofi_tx_historico
                Xtipomov = ResCustos!nofi_tx_tipomov
                XTipoDoc = ResCustos!tido_tx_custo
                XParcela = ResCustos!dupl_nr_duplicata
                xcod = ResCustos!dupl_cd_duplicata
                XPcr = ResCustos!cere_cd_pcr
                XPcrEstrut = ResCustos!cere_cd_estruturado
                XPcrDesc = ResCustos!cere_tx_descricao
                If Not IsNull(ResCustos!dupl_dt_pagrec) Then
                    XDtPagto = ResCustos!dupl_dt_pagrec
                Else
                    XDtPagto = ""
                End If
                Xvalor = ResCustos!Valor
                Sql = "INSERT INTO Custos_Temp (cute_cd_Controle, plco_cd_Conta, nofi_nr_fatura,nofi_nr_documento,nofi_dt_emissao, dupl_dt_vencimento, dupl_dt_pagto, dupl_tx_status, plco_tx_DescContabil, cute_tx_Historico, nofi_tx_TipoMov,cute_tx_Parcela, cute_cd_codDuplicata,cute_vl_valor,cere_cd_pcr,cere_cd_estruturado,cere_tx_descricao,plco_cd_estruturado) " _
                    & "Values('" & XControle & "','" & XPlConta & "'," & XFatura & ",'" & Xdocumento & "'," & FunNuloData(XDtEmissao, NomeSgbd) & ", " & FunNuloData(XDtVenc, NomeSgbd) & "," & FunNuloData(XDtPagto, NomeSgbd) & ", '" & XStatus & "', '" & XPlDesc & "', '" & TrataString(Xhistorico) & "', '" & Xtipomov & "', '" & XParcela & "', " & xcod & ", " & FunTrataFloat(Xvalor) & ",'" & XPcr & "','" & XPcrEstrut & "','" & XPcrDesc & "','" & XLT_CONTAESTRUT & "')"
                Conexao.Execute Sql
                
                'Verificar se a duplicata possui descontos/acréscimos e se possuir distribuir
                'para os c. custos da duplicta e c. contábil do desconto/acréscimo
                SubQOpenRecordset XLO_DESCACRESC, "SELECT * FROM ConsFINCChequeDescAcresc WHERE dupl_cd_duplicata = " & xcod, Estatico
                If Not XLO_DESCACRESC.EOF Then
                    If XLO_DESCACRESC!deac_tx_descricao <> "" Then
                        XPlConta = XLO_DESCACRESC!plco_cd_codreduzido
                        XPlDesc = XLO_DESCACRESC!plco_tx_desccontabil
                        XLT_CONTAESTRUT = XLO_DESCACRESC!plco_cd_estruturado
                        Xhistorico = XLO_DESCACRESC!deac_tx_descricao
                        XPcrDesc = XLO_DESCACRESC!cere_tx_descricao
                        If XLO_DESCACRESC!Desconto <> 0 Then
                            Xvalor = (XLO_DESCACRESC!Desconto / ResCustos!dupl_vl_valor) * ResCustos!Valor
                        ElseIf XLO_DESCACRESC!Acrescimo <> 0 Then
                            Xvalor = (XLO_DESCACRESC!Acrescimo / ResCustos!dupl_vl_valor) * ResCustos!Valor
                        End If
                        Sql = "INSERT INTO Custos_Temp (cute_cd_Controle, plco_cd_Conta, nofi_nr_fatura, " & _
                                "nofi_nr_documento,nofi_dt_emissao, dupl_dt_vencimento, dupl_dt_pagto, " & _
                                "dupl_tx_status, plco_tx_DescContabil, cute_tx_Historico, nofi_tx_TipoMov, " & _
                                "cute_tx_Parcela, cute_cd_codDuplicata,cute_vl_valor,cere_cd_pcr, " & _
                                "cere_cd_estruturado,cere_tx_descricao,plco_cd_estruturado) " & _
                                " Values('" & XControle & "','" & XPlConta & "'," & XFatura & ",'" & Xdocumento & "', " & _
                                "" & FunNuloData(XDtEmissao, NomeSgbd) & ", " & FunNuloData(XDtVenc, NomeSgbd) & ", " & _
                                "" & FunNuloData(XDtPagto, NomeSgbd) & ", '" & XStatus & "', '" & XPlDesc & "', " & _
                                "'" & TrataString(Xhistorico) & "', '" & Xtipomov & "', '" & XParcela & "', " & xcod & ", " & _
                                "" & FunTrataFloat(Xvalor) & ",'" & XPcr & "','" & XPcrEstrut & "','" & XPcrDesc & "','" & XLT_CONTAESTRUT & "')"
                        Conexao.Execute Sql
                    End If
                End If
                XLO_DESCACRESC.Close
            'End If
            ResCustos.MoveNext
        Loop
        ResCustos.Close
        
        'Abre os recordsets e verificar se eles possuem dados
        'Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM Custos_Temp WHERE Cute_cd_controle = '" & _
        '  XControle & "'")
          '& XGT_CONJUNCAO & XGT_SELECAO)
        'If XGO_RSRELATORIO.EOF Then
        '  MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        '  FrmRelCustos.MousePointer = vbDefault
        '  Exit Sub
        'End If
        Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
        
        'Abre os relatórios
        If XFormulario = "RelDemCustoConta" Then
            Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustos WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
            Set XLO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosAnalitico WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
            FrmVisRelatorios.Caption = "Demonstrativo de Custo por Conta (Base Caixa) - Analítico"
            FiltroTitulo = "Demonstrativo de Custo por Conta (Base Caixa)"
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoContaBCaixa.rpt")
        ElseIf XFormulario = "RelDemCustoContaSintetico" Then
            Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustos WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
            FrmVisRelatorios.Caption = "Demonstrativo de Custo por Conta (Base Caixa) - Sintético"
            FiltroTitulo = "Demonstrativo de Custo por Conta (Base Caixa)"
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoContaBCaixaSintetico.rpt")
        ElseIf XFormulario = "RelDemCustoCCustos" Then
            Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosporCR WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
            Set XLO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosAnalitico WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
            FrmVisRelatorios.Caption = "Demonstrativo de Custo por Centro de Custo (Base Caixa) - Analítico"
            FiltroTitulo = "Demonstrativo de Custo por Centro de Custo (Base Caixa)"
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoCCustoBcaixa.rpt")
        ElseIf XFormulario = "RelDemCustoCCustosSintetico" Then
            Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosporCR WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
            FrmVisRelatorios.Caption = "Demonstrativo de Custo por Centro de Custo (Base Caixa) - Sintético"
            FiltroTitulo = "Demonstrativo de Custo por Centro de Custo (Base Caixa)"
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoCCustoBCaixaSintetico.rpt")
        ElseIf XFormulario = "RelQuadroCustosConta" Then
            Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosPorCR WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
            Set XLO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosPorCR WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XLT_CONTROLEACUM & "'")
            FrmVisRelatorios.Caption = "Quadro de Custo Total por Centro de Custo e Conta (Base Caixa)"
            FiltroTitulo = "Quadro de Custo Total por Centro de Custo e Conta (Base Caixa)"
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelQuadroCustoCRContaCaixa.rpt")
        ElseIf XFormulario = "RelQuadroCustosCCustos" Then
            Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelQuadroCR WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
            Set XLO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelQuadroCR WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XLT_CONTROLEACUM & "'")
            FrmVisRelatorios.Caption = "Quadro de Custo Total por Centro de Custo (Base Caixa)"
            FiltroTitulo = "Quadro de Custo Total por Centro de Custo (Base Caixa)"
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelQuadroCustoCRPA.rpt")
        End If
        
        'Passa o recordset para o relatório
        XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
      End If
    '******************************************************************************************
      'Ativa os Relatórios
      With XGR_RELATORIO.FormulaFields
            .GetItemByName("Periodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
            .GetItemByName("Status").Text = Chr(34) + FiltroStatus + Chr(34)
            .GetItemByName("Titulo").Text = Chr(34) + FiltroTitulo + Chr(34)
            .GetItemByName("FiltroIdentificador").Text = Chr(34) + XLT_FILTROIDENTIFIC + Chr(34)
            If XFormulario <> "RelQuadroCustosConta" And XFormulario <> "RelQuadroCustosCCustos" Then
              .GetItemByName("Emissao").Text = Chr(34) + FiltroEmissao + Chr(34)
            End If
            If XFormulario = "RelDemCustoCCustosSintetico" Then
              .GetItemByName("CCusto").Text = Chr(34) + FiltroCCusto + Chr(34)
            ElseIf XFormulario = "RelQuadroCustosConta" Or XFormulario = "RelQuadroCustosCCustos" Then
              .GetItemByName("Mes").Text = Chr(34) + Format(CStr(Mes), "00") + Chr(34)
              .GetItemByName("Ano").Text = Chr(34) + CStr(Ano) + Chr(34)
              .GetItemByName("DesdeMes").Text = Chr(34) + Format(CStr(DesdeMes), "00") + Chr(34)
              .GetItemByName("DesdeAno").Text = Chr(34) + CStr(DesdeAno) + Chr(34)
              .GetItemByName("MesEmissao").Text = Chr(34) + Format(CStr(MesEmissao), "00") + Chr(34)
              .GetItemByName("AnoEmissao").Text = Chr(34) + CStr(AnoEmissao) + Chr(34)
            End If
            .GetItemByName("CodEmpresa").Text = Chr(34) + CStr(PCodEmpresa) + Chr(34)
      End With
      With FrmVisRelatorios
            .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
            'If OptComp(0).Value = True Then
            '  .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSRELATORIO, "ConsCustosCompetencia"
            'Else
            '  .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSRELATORIO, "Custos_Temp"
            'End If
            'If XFormulario = "RelQuadroCustosConta" Then
            '   .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_SUBRELATORIO, "ConsFINRelCustosporCR"
            'ElseIf XFormulario = "RelQuadroCustosCCustos" Then
            '  .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_SUBRELATORIO, "ConsFINRelQuadroCR"
            If XFormulario = "RelQuadroCustosConta" Or XFormulario = "RelQuadroCustosCCustos" Then
                .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_SUBRELATORIO, "SaldoAnterior"
            ElseIf XFormulario = "RelDemCustoConta" Or XFormulario = "RelDemCustoCCustos" Then
              .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_SUBRELATORIO, "ConsFINRelCustosAnalitico"
            End If
            .SubVerRelatorio XGR_RELATORIO, ""
      End With
      FrmRelCustos.MousePointer = vbDefault
End Sub

Public Sub SubUtilizarIndexador(ByVal FiltroMoeda As String)
  Dim Sql As String
  Dim ResCotacao As Object
  Dim XTipoMoeda, XCodMoeda As String
  
  'Checar se existe cotação para o período
  DatMoedas.Recordset.Bookmark = CboMoedas.SelectedItem
  If DatMoedas.Recordset.Fields("moed_tx_indexacao") = "M" Then
    Sql = "SELECT Cotacoes.cota_dt_datacotacao FROM cotacoes where ((month(Cotacoes.cota_dt_datacotacao)>= " _
      & Format(dtpInicio.Value, "mm") & "and Year(Cotacoes.cota_dt_datacotacao)= " _
      & Format(dtpInicio.Value, "yyyy") & " ) or (month(Cotacoes.cota_dt_datacotacao) <= " _
      & Format(dtpFim.Value, "mm") & " and Year(Cotacoes.cota_dt_datacotacao)= " _
      & Format(dtpInicio.Value, "yyyy") & ")) and moed_cd_codmoeda = 48"
  Else
    If OptCaixa(0).Value = True Then 'Base Caixa
      Sql = "SELECT Cotacoes.cota_dt_datacotacao FROM Cotacoes RIGHT OUTER JOIN " & _
        "ConsFINCustosBCaixa ON (cota_dt_datacotacao = dupl_dt_vencimento AND " & _
        "dupl_tx_status <> 'R') OR (cota_dt_datacotacao = dupl_dt_pagrec AND " & _
        "dupl_tx_status = 'R') WHERE moed_cd_codmoeda = " & CboMoedas.BoundText
    Else 'Base Competência
      Sql = "SELECT Cotacoes.cota_dt_datacotacao FROM Cotacoes RIGHT OUTER JOIN " & _
        "ConsFINCustosCompetencia ON Cotacoes.cota_dt_datacotacao = " & _
        "dbo.ConsFINCustosCompetencia.nofi_dt_entrada WHERE moed_cd_codmoeda = " & CboMoedas.BoundText
      SubQOpenRecordset ResCotacao, Sql, Estatico
    End If
    SubQOpenRecordset ResCotacao, Sql, Estatico
    ResCotacao.MoveFirst
    If Not ResCotacao.EOF Then
      If ResCotacao!cota_dt_datacotacao Then
        MsgBox "Não existe cotacao para o período selecionado!", vbCritical + vbOKOnly, "ATENÇÃO"
        FrmRelCustos.MousePointer = vbDefault
        ResCotacao.Close
        Exit Sub
      End If
    Else
      MsgBox "Não existem registros para o período selecionado!", vbCritical + vbOKOnly, "ATENÇÃO"
      FrmRelCustos.MousePointer = vbDefault
      ResCotacao.Close
      Exit Sub
    End If
  End If
  DatMoedas.Recordset.Bookmark = CboMoedas.SelectedItem
  XTipoMoeda = DatMoedas.Recordset.Fields("moed_tx_indexacao")
  XCodMoeda = CboMoedas.BoundText
  FiltroMoeda = "Indexador: " + CboMoedas.Text
End Sub

Private Sub CmdLimpar_Click()
  CboPlanoContas.BoundText = 0
  CboPlanoContas.Text = ""
  Mskconta = ""
End Sub

Private Sub CmdLimpar2_Click()
    CboPcr.BoundText = 0
    CboPcr.Text = ""
    MskPcr = ""
End Sub

Private Sub CmdLimparIdentif_Click()
    CboIdentificador.BoundText = 0
    CboIdentificador.Text = ""
End Sub

Private Sub Form_Activate()
    Set Formulario = FrmRelCustos
End Sub

Private Sub Form_Load()
    Dim Diferencial As Integer
    
    subManutencaoJanelasAtivas "I", "FrmRelCustos"
    XControle = ""
    subConectarControleDadosNV DatMoedas, "SELECT * FROM Moedas", Estatico
    subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and cere_tx_tipo = 'A' ORDER BY cere_cd_estruturado", Estatico
    subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo where empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
    subConectarControleDadosNV DatIdentificador, "SELECT * FROM Identificadores ORDER BY iden_tx_descricao", Estatico

    Set Formulario = FrmRelCustos
    'Distancia entre Cbo do Centro de Custo para o Fra de Status
    Diferencial = FraStatus.Top - CboPcr.Top
    
    Select Case XFormulario
    Case "RelDemCustoConta"
        FrmRelCustos.Caption = "Demonstrativo de Custo por Conta - Analítico"
        LblPcr.Visible = False
        MskPcr.Visible = False
        CboPcr.Visible = False
        CmdLimpar2.Visible = False
        FraMoeda.Top = CboPcr.Top
        FraStatus.Top = CboPcr.Top
        FraEscopo.Height = 2550
        LblIdentificador2.Top = 2150
        CboIdentificador.Top = 2100
        CmdLimparIdentif.Top = 2100
        'FraTipo.Top = CboPcr.Top
        FrmRelCustos.Height = FrmRelCustos.Height - Diferencial
        CmdImprimir.Top = CmdImprimir.Top - Diferencial
        CmdCancelar.Top = CmdCancelar.Top - Diferencial
    Case "RelDemCustoContaSintetico"
        FrmRelCustos.Caption = "Demonstrativo de Custo por Conta - Sintético"
        LblPcr.Visible = False
        MskPcr.Visible = False
        CboPcr.Visible = False
        CmdLimpar2.Visible = False
        FraMoeda.Top = CboPcr.Top
        FraStatus.Top = CboPcr.Top
        FraEscopo.Height = 2550
        LblIdentificador2.Top = 2150
        CboIdentificador.Top = 2100
        CmdLimparIdentif.Top = 2100
        'FraTipo.Top = CboPcr.Top
        FrmRelCustos.Height = FrmRelCustos.Height - Diferencial
        CmdImprimir.Top = CmdImprimir.Top - Diferencial
        CmdCancelar.Top = CmdCancelar.Top - Diferencial
    Case "RelDemCustoCCustos"
        FrmRelCustos.Caption = "Demonstrativo de Custo por Centro de Custo - Analítico"
    Case "RelDemCustoCCustosSintetico"
        FrmRelCustos.Caption = "Demonstrativo de Custo por Centro de Custo - Sintético"
    Case "RelQuadroCustosConta"
        FrmRelCustos.Caption = "Quadro de Custos Total por Conta"
        FraPeriodo.Visible = False
        FraEmissao.Visible = False
        FraAcumulado.Visible = True
        FraEmiMesAno.Visible = True
        FraMesAno.Visible = True
        dtpMesAno.TabIndex = 2
        dtpMesAnoAcum.TabIndex = 3
        dtpEmiMesAno.TabIndex = 4
        LblPcr.Visible = False
        MskPcr.Visible = False
        CboPcr.Visible = False
        CmdLimpar2.Visible = False
        FraMoeda.Top = CboPcr.Top
        FraStatus.Top = CboPcr.Top
        FraEscopo.Height = 2550
        LblIdentificador2.Top = 2150
        CboIdentificador.Top = 2100
        CmdLimparIdentif.Top = 2100
        'FraTipo.Top = CboPcr.Top
        FrmRelCustos.Height = FrmRelCustos.Height - Diferencial
        CmdImprimir.Top = CmdImprimir.Top - Diferencial
        CmdCancelar.Top = CmdCancelar.Top - Diferencial
    Case "RelQuadroCustosCCustos"
        FrmRelCustos.Caption = "Quadro de Custos Total por Centro de Custo e Conta"
        FraPeriodo.Visible = False
        FraEmissao.Visible = False
        FraAcumulado.Visible = True
        FraEmiMesAno.Visible = True
        FraMesAno.Visible = True
        dtpMesAno.TabIndex = 2
        dtpMesAnoAcum.TabIndex = 3
        dtpEmiMesAno.TabIndex = 4
    End Select
    
    If XFormulario = "RelQuadroCustosCR" Then
        FrmRelCustos.Caption = "Quadro de Custos Total por Centro de Custo e Conta"
        dtpInicio.Visible = False
        dtpMesAno.Visible = True
        LblInicio.Caption = "Mês/Ano (ex. 10/2001):"
        LblInicio.Left = 400
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Dim Sql As String
  
  If XControle <> "" Then
    Sql = "DELETE FROM Custos_Temp WHERE cute_cd_Controle = '" & XControle & "'"
    Conexao.Execute Sql
  End If
End Sub

Private Sub MskConta_LostFocus()
  If Mskconta.Text <> "" Then
    CboPlanoContas.BoundText = Mskconta.Text
    If CboPlanoContas.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
      Mskconta.SetFocus
    End If
  End If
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

Private Sub CboPlanoContas_Change()
  If CboPlanoContas.Text <> "" Then
    DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
    If DatConta.Recordset.Fields("plco_tx_tipo") <> "A" Then
      MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
      CboPlanoContas.BoundText = Mskconta.Text
      CboPlanoContas.SetFocus
      Exit Sub
    End If
    Mskconta.Text = CboPlanoContas.BoundText
  End If
End Sub

Private Sub MskPcr_LostFocus()
    MskPcr.PromptInclude = False
    If MskPcr.Text <> "" Then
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

Private Sub OptCaixa_Click(Index As Integer)
    FraPeriodo.Caption = "Período (Vencimento/Pagamento):"
    FraMesAno.Caption = "Período (Venc./Pagto.):"
End Sub

Private Sub OptComp_Click(Index As Integer)
    FraPeriodo.Caption = "Período (Competência):"
    FraMesAno.Caption = "Período (Competência):"
End Sub


