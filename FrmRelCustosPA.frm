VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelCustosPA 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Demonstrativo de Custo"
   ClientHeight    =   4620
   ClientLeft      =   1140
   ClientTop       =   3270
   ClientWidth     =   8730
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelCustosPA.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4620
   ScaleWidth      =   8730
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir..."
      Height          =   375
      Left            =   6360
      TabIndex        =   0
      Top             =   4215
      Width           =   1095
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   7560
      TabIndex        =   1
      Top             =   4215
      Width           =   1095
   End
   Begin MSAdodcLib.Adodc DatItens 
      Height          =   345
      Left            =   4020
      Top             =   4215
      Visible         =   0   'False
      Width           =   1815
      _ExtentX        =   3201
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
      Caption         =   "DatItens"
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
      Height          =   345
      Left            =   2640
      Top             =   4215
      Visible         =   0   'False
      Width           =   2415
      _ExtentX        =   4260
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
   Begin MSAdodcLib.Adodc DatPA 
      Height          =   345
      Left            =   1320
      Top             =   4215
      Visible         =   0   'False
      Width           =   2355
      _ExtentX        =   4154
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
   Begin MSAdodcLib.Adodc DatMoedas 
      Height          =   345
      Left            =   60
      Top             =   4215
      Visible         =   0   'False
      Width           =   2070
      _ExtentX        =   3651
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
   Begin Threed.SSPanel SSPanel1 
      Height          =   1050
      Left            =   120
      TabIndex        =   2
      Top             =   45
      Width           =   8535
      _Version        =   65536
      _ExtentX        =   15055
      _ExtentY        =   1852
      _StockProps     =   15
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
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
         Height          =   810
         Left            =   5730
         TabIndex        =   11
         Top             =   75
         Visible         =   0   'False
         Width           =   2565
         Begin MSComCtl2.DTPicker dtpMesAnoAcum 
            Height          =   315
            Left            =   1200
            TabIndex        =   12
            Top             =   300
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "MM/yyyy"
            DateIsNull      =   -1  'True
            Format          =   24576003
            CurrentDate     =   37654
         End
         Begin VB.Label Label1 
            Caption         =   "Mês/Ano  (ex.01/2001):"
            Height          =   465
            Left            =   150
            TabIndex        =   13
            Top             =   270
            Width           =   1005
         End
      End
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
         Height          =   810
         Left            =   2895
         TabIndex        =   8
         Top             =   75
         Visible         =   0   'False
         Width           =   2565
         Begin MSComCtl2.DTPicker dtpMesAno 
            Height          =   315
            Left            =   1200
            TabIndex        =   9
            Top             =   300
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "MM/yyyy"
            DateIsNull      =   -1  'True
            Format          =   24576003
            CurrentDate     =   37460
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            Caption         =   "Mês/Ano       (ex.10/2001):"
            Height          =   405
            Left            =   90
            TabIndex        =   10
            Top             =   270
            Width           =   1035
         End
      End
      Begin VB.Frame FraPeriodo 
         Caption         =   "Período (Competência)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   810
         Left            =   2895
         TabIndex        =   3
         Top             =   75
         Width           =   5400
         Begin MSComCtl2.DTPicker dtpInicio 
            Height          =   315
            Left            =   1095
            TabIndex        =   4
            Top             =   300
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   24576001
            CurrentDate     =   37460
         End
         Begin MSComCtl2.DTPicker dtpFim 
            Height          =   315
            Left            =   3330
            TabIndex        =   5
            Top             =   300
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   24576001
            CurrentDate     =   37460
         End
         Begin VB.Label LblInicio 
            Alignment       =   1  'Right Justify
            Caption         =   "Início:"
            Height          =   255
            Left            =   495
            TabIndex        =   7
            Top             =   345
            Width           =   540
         End
         Begin VB.Label LblFim 
            Alignment       =   1  'Right Justify
            Caption         =   "Fim:"
            Height          =   255
            Left            =   2925
            TabIndex        =   6
            Top             =   345
            Width           =   375
         End
      End
      Begin Threed.SSFrame FraTipo 
         Height          =   795
         Left            =   240
         TabIndex        =   14
         Top             =   90
         Width           =   2400
         _Version        =   65536
         _ExtentX        =   4233
         _ExtentY        =   1402
         _StockProps     =   14
         Caption         =   "Tipo"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.OptionButton OptCaixa 
            Caption         =   "Base Caixa"
            Height          =   255
            Index           =   1
            Left            =   360
            TabIndex        =   16
            Top             =   495
            Value           =   -1  'True
            Width           =   1305
         End
         Begin VB.OptionButton OptComp 
            Caption         =   "Base Competência"
            Height          =   255
            Index           =   0
            Left            =   360
            TabIndex        =   15
            Top             =   240
            Width           =   1650
         End
      End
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
      Height          =   3045
      Left            =   120
      TabIndex        =   17
      Top             =   1125
      Width           =   8550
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
         Top             =   135
         Width           =   5085
         Begin MSComCtl2.DTPicker dtpIniEmissao 
            Height          =   315
            Left            =   855
            TabIndex        =   40
            Top             =   300
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   24576001
            CurrentDate     =   37460
         End
         Begin MSComCtl2.DTPicker dtpFimEmissao 
            Height          =   315
            Left            =   3060
            TabIndex        =   41
            Top             =   300
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   24576001
            CurrentDate     =   37460
         End
         Begin VB.Label Lbliniemissao 
            Alignment       =   1  'Right Justify
            Caption         =   "Início:"
            Height          =   255
            Left            =   345
            TabIndex        =   43
            Top             =   345
            Width           =   465
         End
         Begin VB.Label Lblfimemissao 
            Alignment       =   1  'Right Justify
            Caption         =   "Fim:"
            Height          =   255
            Left            =   2610
            TabIndex        =   42
            Top             =   360
            Width           =   375
         End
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
         Top             =   135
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
            Format          =   24576003
            CurrentDate     =   37460
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            Caption         =   "Mês/Ano (ex.10/2001):"
            Height          =   300
            Left            =   315
            TabIndex        =   38
            Top             =   345
            Width           =   1950
         End
      End
      Begin Threed.SSCommand CmdLimpar1 
         Height          =   315
         Left            =   8160
         TabIndex        =   18
         Top             =   1005
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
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
         MouseIcon       =   "FrmRelCustosPA.frx":2AFA
         Picture         =   "FrmRelCustosPA.frx":2F4C
      End
      Begin MSDataListLib.DataCombo CboPA 
         Bindings        =   "FrmRelCustosPA.frx":305E
         DataSource      =   "DatPA"
         Height          =   330
         Left            =   1440
         TabIndex        =   19
         Top             =   1005
         Width           =   6675
         _ExtentX        =   11774
         _ExtentY        =   582
         _Version        =   393216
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
      Begin MSMask.MaskEdBox MskPcr 
         Height          =   315
         Left            =   1440
         TabIndex        =   20
         Top             =   1725
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPcr 
         Bindings        =   "FrmRelCustosPA.frx":3072
         Height          =   330
         Left            =   2340
         TabIndex        =   21
         Top             =   1725
         Width           =   5775
         _ExtentX        =   10186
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
      Begin Threed.SSCommand CmdLimpar3 
         Height          =   315
         Left            =   8160
         TabIndex        =   22
         Top             =   1725
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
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
         MouseIcon       =   "FrmRelCustosPA.frx":3087
         Picture         =   "FrmRelCustosPA.frx":34D9
      End
      Begin Threed.SSCommand CmdLimpar2 
         Height          =   315
         Left            =   8160
         TabIndex        =   23
         Top             =   1365
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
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
         Enabled         =   0   'False
         MouseIcon       =   "FrmRelCustosPA.frx":35EB
         Picture         =   "FrmRelCustosPA.frx":3A3D
      End
      Begin MSDataListLib.DataCombo CboItem 
         Bindings        =   "FrmRelCustosPA.frx":3B4F
         DataSource      =   "DatItens"
         Height          =   330
         Left            =   1440
         TabIndex        =   24
         Top             =   1365
         Width           =   6675
         _ExtentX        =   11774
         _ExtentY        =   582
         _Version        =   393216
         Enabled         =   0   'False
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "itpd_tx_descricao"
         BoundColumn     =   "itpd_cd_item"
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
      Begin Threed.SSFrame FraMoeda 
         Height          =   930
         Left            =   5130
         TabIndex        =   25
         Top             =   2055
         Width           =   3330
         _Version        =   65536
         _ExtentX        =   5874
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
            Height          =   225
            Left            =   225
            TabIndex        =   26
            Top             =   285
            Value           =   1  'Checked
            Width           =   615
         End
         Begin MSDataListLib.DataCombo CboMoedas 
            Bindings        =   "FrmRelCustosPA.frx":3B66
            Height          =   315
            Left            =   1080
            TabIndex        =   27
            Top             =   540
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
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   225
            TabIndex        =   28
            Top             =   585
            Width           =   900
         End
      End
      Begin Threed.SSFrame FraStatus 
         Height          =   555
         Left            =   120
         TabIndex        =   29
         Top             =   2055
         Width           =   4950
         _Version        =   65536
         _ExtentX        =   8731
         _ExtentY        =   979
         _StockProps     =   14
         Caption         =   "Status"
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
            Left            =   360
            TabIndex        =   32
            Top             =   240
            Value           =   1  'Checked
            Width           =   945
         End
         Begin VB.CheckBox ChkCompromissado 
            Caption         =   "Compromissado"
            Height          =   210
            Left            =   1650
            TabIndex        =   31
            Top             =   240
            Value           =   1  'Checked
            Width           =   1455
         End
         Begin VB.CheckBox ChkRealizado 
            Caption         =   "Realizado"
            Height          =   255
            Left            =   3525
            TabIndex        =   30
            Top             =   240
            Value           =   1  'Checked
            Width           =   1050
         End
      End
      Begin MSDataListLib.DataCombo CboIdentificador 
         Bindings        =   "FrmRelCustosPA.frx":3B7E
         Height          =   315
         Left            =   1290
         TabIndex        =   44
         Top             =   2655
         Width           =   3405
         _ExtentX        =   6006
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "iden_tx_descricao"
         BoundColumn     =   "iden_cd_Projeto"
         Text            =   ""
      End
      Begin Threed.SSCommand CmdLimparIdentif 
         Height          =   315
         Left            =   4725
         TabIndex        =   45
         Top             =   2655
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelCustosPA.frx":3B9D
         Picture         =   "FrmRelCustosPA.frx":3FEF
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
         Left            =   75
         TabIndex        =   46
         Top             =   2700
         Width           =   1185
      End
      Begin VB.Label LblPcr 
         Alignment       =   1  'Right Justify
         Caption         =   "Centro Custo:"
         Height          =   195
         Left            =   210
         TabIndex        =   35
         Top             =   1785
         Width           =   1185
      End
      Begin VB.Label LblConta 
         Alignment       =   1  'Right Justify
         Caption         =   "Plano Alternativo:"
         Height          =   195
         Left            =   30
         TabIndex        =   34
         Top             =   1050
         Width           =   1380
      End
      Begin VB.Label LblItem 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Contábil:"
         Enabled         =   0   'False
         Height          =   195
         Left            =   150
         TabIndex        =   33
         Top             =   1425
         Width           =   1245
      End
   End
   Begin MSAdodcLib.Adodc DatIdentificador 
      Height          =   330
      Left            =   4680
      Top             =   4245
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
End
Attribute VB_Name = "FrmRelCustosPA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim XControle, XBanco, XAgencia, XConta As String

Private Sub CboItem_Change()
  If CboItem.Text <> "" Then
    DatItens.Recordset.Bookmark = CboItem.SelectedItem
    If DatItens.Recordset.Fields("itpd_tx_tipo") <> "A" Then
      MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
      'CboPlanoContas.BoundText = MskConta.Text
      CboItem.SetFocus
      Exit Sub
    End If
    'MskConta.Text = CboItem.BoundText
  End If
End Sub

Private Sub CboPA_Change()
  If CboPA.Text <> "" Then
    CmdLimpar1.Enabled = True
    subConectarControleDadosNV DatItens, "SELECT * FROM ItensPDiversos WHERE pldi_cd_codigo = " & CboPA.BoundText & " ORDER BY itpd_tx_descricao", Estatico
    CboItem.Enabled = True
    CmdLimpar2.Enabled = True
    LblItem.Enabled = True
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
  Dim ResCotacao As Object, XLO_SUBRELATORIO As ADODB.Recordset
  'Variáveis referentes aos campos de ConsMapaMaterial
  Dim ResCustos As Object, ResDescImp As Object
  Dim XFatura, xcod As Integer
  Dim XDtVenc As String, XDtPagto As String, XDtEmissao As String, XItemPDDesc As String, _
    Xdocumento As String, Xtipomov As String, Xhistorico As String, XTipoDoc As String, _
    XParcela As String, XItemPD As String, Condicao As String, XPcr As String, _
    XPcrEstrut As String, XPcrDesc As String, Xvalor As String, XRecDesp As String
  Dim ExisteReg, DescImp As Boolean
  'Base Competência ou Caixa
  Dim BaseCompetencia As Boolean
  Dim XLT_SELECAOACUM As String, XLT_CONJACUM As String, XLT_CONTROLEACUM As String
  

  'Verificações
  If CboPA.Text = "" Then
    MsgBox "O Plano Alternativo é obrigatório", vbCritical, "Atenção"
    CboPA.SetFocus
    Exit Sub
  End If
  If ((XFormulario = "RelQuadroCustosContaPA" Or XFormulario = "RelQuadroCustosCCustosPA") _
    And IsNull(dtpMesAno.Value)) Then
    MsgBox "O período é obrigatório!", vbCritical + vbOKOnly, "ATENÇÃO"
    dtpMesAno.SetFocus
    FrmRelCustosPA.MousePointer = vbDefault
    Exit Sub
  End If
  
  'Relatorio utilizando indexador
  'If CboMoedas.Text <> "" Then SubUtilizarIndexador (FiltroMoeda)
  
  FrmRelCustosPA.MousePointer = vbHourglass
  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""
  XStatus2 = ""

  'Diz se o relatório é base caixa ou competência
  If OptComp(0).Value = True Then
    BaseCompetencia = True
  Else
    BaseCompetencia = False
  End If
  
  '****************************************************************************************
  'Base Competência
  If BaseCompetencia = True Then
    'Plano Alternativo
    'XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINCustosCompPA.pldi_cd_codigo = " + CboPA.BoundText
    'XGT_CONJUNCAO = " AND "
    
    'Período
    If XFormulario <> "RelQuadroCustosContaPA" And XFormulario <> "RelQuadroCustosCCustosPA" Then
      If IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
          "(nofi_dt_entrada >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
          " AND nofi_dt_entrada <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
        XGT_CONJUNCAO = " AND "
        FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & _
          Format$(dtpFim.Value, "dd/mm/yy")
      ElseIf IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
          "nofi_dt_entrada >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ""
        XGT_CONJUNCAO = " AND "
        FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
      ElseIf Not IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
          "nofi_dt_entrada <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ""
        XGT_CONJUNCAO = " AND "
        FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "dd/mm/yy")
      Else
        FiltroPeriodo = "Período: Geral"
      End If
      If IsDate(dtpIniEmissao.Value) And IsDate(dtpFimEmissao.Value) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
          "(nofi_dt_emissao >= " & FunNuloData(dtpIniEmissao.Value, NomeSgbd) & _
          " AND nofi_dt_emissao <= " & FunNuloData(dtpFimEmissao.Value, NomeSgbd) & ")"
        XGT_CONJUNCAO = " AND "
        FiltroEmissao = "Emissão: " & Format$(dtpIniEmissao.Value, "dd/mm/yy") & " a " & _
          Format$(dtpFimEmissao.Value, "dd/mm/yy")
      ElseIf IsDate(dtpIniEmissao.Value) And Not IsDate(dtpFimEmissao.Value) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
          "nofi_dt_emissao >= " & FunNuloData(dtpIniEmissao.Value, NomeSgbd) & ""
        XGT_CONJUNCAO = " AND "
        FiltroEmissao = "Emissão: A partir de " & Format$(dtpIniEmissao.Value, "dd/mm/yy")
      ElseIf Not IsDate(dtpIniEmissao.Value) And IsDate(dtpFimEmissao.Value) Then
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
        DesdeAno = 0
      End If
      'Seleção do Acumulado
      If Not IsNull(dtpMesAnoAcum.Value) Then
        XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
          "((month(nofi_dt_entrada) >= " & DesdeMes & _
          ") and (Year(nofi_dt_entrada) >= " & DesdeAno & "))" & _
          "and((month(nofi_dt_entrada) < " & Mes & _
          ") and (Year(nofi_dt_entrada) <= " & Ano & "))"
        XLT_CONJACUM = " AND "
      End If
      'Seleção do mês atual
      If Not IsNull(dtpMesAno.Value) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
          "((month(nofi_dt_entrada) = " & Mes & _
          ") and (Year(nofi_dt_entrada) = " & Ano & "))"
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
        "(uppercase(nofi_tx_status) LIKE '" & XStatus & _
        "' OR uppercase(nofi_tx_status) LIKE '" & XStatus2 & "')"
      XGT_CONJUNCAO = " AND "
    ElseIf XStatus <> "T" Then
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "uppercase(nofi_tx_status) LIKE '" & XStatus & "'"
      XGT_CONJUNCAO = " AND "
    End If
    'Seleção do Acumulado
    If XStatus2 <> "" Then 'Foi escolhido dois status
      XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
        "(uppercase(nofi_tx_status) LIKE '" & XStatus & _
        "' OR uppercase(nofi_tx_status) LIKE '" & XStatus2 & "')"
      XLT_CONJACUM = " AND "
    ElseIf XStatus <> "T" Then
      XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
        "uppercase(nofi_tx_status) LIKE '" & XStatus & "'"
      XLT_CONJACUM = " AND "
    End If
    
    'Conta Contábil
    If CboItem.Text <> "" Then
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "itpd_cd_item = '" & CboItem.BoundText & "'"
      XGT_CONJUNCAO = " AND "
       
      'Seleção do Acumulado
      XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
        "itpd_cd_item = '" & CboItem.BoundText & "'"
      XLT_CONJACUM = " AND "
    End If
  
    'Centro Custos
    If CboPcr.Text <> "" Then
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "cere_cd_pcr = '" & DatPcr.Recordset.Fields("cere_cd_pcr") & "'"
      FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
        " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
      XGT_CONJUNCAO = " AND "
        
      'Seleção do Acumulado
      XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
        "cere_cd_pcr = '" & DatPcr.Recordset.Fields("cere_cd_pcr") & "'"
      FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
        " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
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
    
    '***********Teste para saldo anterior do quadro *************
    If XFormulario = "RelQuadroCustosContaPA" Or XFormulario = "RelQuadroCustosCCustosPA" Then
        'Preparação do Arquivo de Impressão
        If XLT_CONTROLEACUM <> "" Then
          Sql = "DELETE FROM Custos_Temp WHERE cute_cd_Controle = '" & XLT_CONTROLEACUM & "'"
          Conexao.Execute Sql
        End If
        XLT_CONTROLEACUM = Trim(CStr(func_cd_operador)) + CStr(Date) + CStr(Time())
        
        'Verifica Cotação
        If ChkReal.Value = 0 Then
            If DatMoedas.Recordset.Fields("moed_tx_indexacao") = "M" Then
                Sql = "SELECT ConsFINCustosCompPA.*,(ConsFINCustosCompPA.nofi_vl_valor * CotacoesMoedas.cota_vl_Valor) AS Valor " & _
                    "FROM CotacoesMoedas RIGHT OUTER JOIN ConsFINCustosCompPA ON Month(CotacoesMoedas.cota_dt_datacotacao) = Month(ConsFINCustosCompPA.nofi_dt_entrada) " & _
                    "Where CotacoesMoedas.moed_cd_CodMoeda = " & CboMoedas.BoundText & " AND empr_cd_empresa = " & PCodEmpresa & " and tido_tx_custo = '1'" & XLT_CONJACUM & XLT_SELECAOACUM
            Else
                Sql = "SELECT ConsFINCustosCompPA.*,(ConsFINCustosCompPA.nofi_vl_valor * CotacoesMoedas.cota_vl_Valor) AS Valor " & _
                    "FROM CotacoesMoedas RIGHT OUTER JOIN ConsFINCustosCompPA ON CotacoesMoedas.cota_dt_datacotacao = ConsFINCustosCompPA.nofi_dt_entrada " & _
                    "Where CotacoesMoedas.moed_cd_CodMoeda = " & CboMoedas.BoundText & " AND empr_cd_empresa = " & PCodEmpresa & " and tido_tx_custo = '1'" & XLT_CONJACUM & XLT_SELECAOACUM
            End If
        Else
            Sql = "SELECT * FROM ConsFINCustosCompPA WHERE empr_cd_empresa = " & PCodEmpresa & _
              " and tido_tx_custo = '1'" & XLT_CONJACUM & XLT_SELECAOACUM
        End If
        SubQOpenRecordset ResCustos, Sql, Estatico
        If Not ResCustos.EOF Then
          ResCustos.MoveFirst
          ExisteReg = True
        End If
        Do While Not ResCustos.EOF
            XItemPD = ResCustos!itpd_cd_estruturado
            XFatura = ResCustos!nofi_nr_fatura
            If Not IsNull(ResCustos!nofi_dt_emissao) Then
              XDtEmissao = ResCustos!nofi_dt_emissao
            Else
              XDtEmissao = ""
            End If
            XRecDesp = ResCustos!plco_tx_recdesp
            Xdocumento = ResCustos!nofi_nr_documento
            XDtVenc = ResCustos!nofi_dt_entrada
            XStatus = ResCustos!nofi_tx_status
            XItemPDDesc = ResCustos!itpd_tx_descricao
            Xhistorico = ResCustos!nofi_tx_historico
            Xtipomov = ResCustos!nofi_tx_tipomov
            XTipoDoc = ResCustos!tido_tx_custo
            'XParcela = ResCustos!nofi_tx_serie
            xcod = ResCustos!nofi_cd_notafiscal
            XPcr = ResCustos!cere_cd_pcr
            XPcrEstrut = ResCustos!cere_cd_estruturado
            XPcrDesc = ResCustos!cere_tx_descricao
            XDtPagto = ""
            If ChkReal.Value = 0 Then
                Xvalor = ResCustos!Valor
            Else
                Xvalor = ResCustos!nofi_vl_valor
            End If
            
            Sql = "INSERT INTO Custos_Temp (cute_cd_Controle, plco_cd_conta, nofi_nr_fatura," & _
              "nofi_nr_documento,nofi_dt_emissao, dupl_dt_vencimento, dupl_dt_pagto," & _
              " dupl_tx_status, plco_tx_DescContabil, cute_tx_Historico, nofi_tx_TipoMov," & _
              "cute_tx_Parcela, cute_cd_codDuplicata, cute_vl_valor, cere_cd_pcr," & _
              "cere_cd_estruturado,cere_tx_descricao,plco_tx_RecDesp) Values('" & XLT_CONTROLEACUM & "','" & XItemPD & _
              "'," & XFatura & ",'" & Xdocumento & "'," & FunNuloData(XDtEmissao, NomeSgbd) & _
              ", " & FunNuloData(XDtVenc, NomeSgbd) & "," & FunNuloData(XDtPagto, NomeSgbd) & _
              ", '" & XStatus & "', '" & XItemPDDesc & "', '" & TrataString(Xhistorico) & "', '" & Xtipomov & _
              "','" & XParcela & "', " & xcod & ", " & FunTrataFloat(Xvalor) & ",'" & XPcr & _
              "','" & XPcrEstrut & "','" & XPcrDesc & "','" & XRecDesp & "')"
            Conexao.Execute Sql
    
            ResCustos.MoveNext
        Loop
        ResCustos.Close
    End If
'***********************************************************
    
    'Preparação do Arquivo de Impressão
    If XControle <> "" Then
      Sql = "DELETE FROM Custos_Temp WHERE cute_cd_Controle = '" & XControle & "'"
      Conexao.Execute Sql
    End If
    XControle = Trim(CStr(func_cd_operador)) + CStr(Date) + CStr(Time())
    ExisteReg = False
    
    'Inserção dos Registros de Duplicatas
    'Verifica Cotação
    If ChkReal.Value = 0 Then
        If DatMoedas.Recordset.Fields("moed_tx_indexacao") = "M" Then
            Sql = "SELECT ConsFINCustosCompPA.*,(ConsFINCustosCompPA.nofi_vl_valor * CotacoesMoedas.cota_vl_Valor) AS Valor " & _
                "FROM CotacoesMoedas RIGHT OUTER JOIN ConsFINCustosCompPA ON Month(CotacoesMoedas.cota_dt_datacotacao) = Month(ConsFINCustosCompPA.nofi_dt_entrada) " & _
                "Where CotacoesMoedas.moed_cd_CodMoeda = " & CboMoedas.BoundText & " AND empr_cd_empresa = " & PCodEmpresa & " and tido_tx_custo = '1'" & XGT_CONJUNCAO & XGT_SELECAO
        Else
            Sql = "SELECT ConsFINCustosCompPA.*,(ConsFINCustosCompPA.nofi_vl_valor * CotacoesMoedas.cota_vl_Valor) AS Valor " & _
                "FROM CotacoesMoedas RIGHT OUTER JOIN ConsFINCustosCompPA ON CotacoesMoedas.cota_dt_datacotacao = ConsFINCustosCompPA.nofi_dt_entrada " & _
                "Where CotacoesMoedas.moed_cd_CodMoeda = " & CboMoedas.BoundText & " AND empr_cd_empresa = " & PCodEmpresa & " and tido_tx_custo = '1'" & XGT_CONJUNCAO & XGT_SELECAO
        End If
    Else
        Sql = "SELECT * FROM ConsFINCustosCompPA WHERE empr_cd_empresa = " & PCodEmpresa & _
          " and tido_tx_custo = '1'" & XGT_CONJUNCAO & XGT_SELECAO
    End If
    SubQOpenRecordset ResCustos, Sql, Estatico
    If Not ResCustos.EOF Then
      ResCustos.MoveFirst
      ExisteReg = True
    End If
    Do While Not ResCustos.EOF
        XItemPD = ResCustos!itpd_cd_estruturado
        XFatura = ResCustos!nofi_nr_fatura
        If Not IsNull(ResCustos!nofi_dt_emissao) Then
          XDtEmissao = ResCustos!nofi_dt_emissao
        Else
          XDtEmissao = ""
        End If
        XRecDesp = ResCustos!plco_tx_recdesp
        Xdocumento = ResCustos!nofi_nr_documento
        XDtVenc = ResCustos!nofi_dt_entrada
        XStatus = ResCustos!nofi_tx_status
        XItemPDDesc = ResCustos!itpd_tx_descricao
        Xhistorico = ResCustos!nofi_tx_historico
        Xtipomov = ResCustos!nofi_tx_tipomov
        XTipoDoc = ResCustos!tido_tx_custo
        'XParcela = ResCustos!nofi_tx_serie
        xcod = ResCustos!nofi_cd_notafiscal
        XPcr = ResCustos!cere_cd_pcr
        XPcrEstrut = ResCustos!cere_cd_estruturado
        XPcrDesc = ResCustos!cere_tx_descricao
        XDtPagto = ""
        If ChkReal.Value = 0 Then
            Xvalor = ResCustos!Valor
        Else
            Xvalor = ResCustos!nofi_vl_valor
        End If
        
        Sql = "INSERT INTO Custos_Temp (cute_cd_Controle, plco_cd_conta, nofi_nr_fatura," & _
          "nofi_nr_documento,nofi_dt_emissao, dupl_dt_vencimento, dupl_dt_pagto," & _
          " dupl_tx_status, plco_tx_DescContabil, cute_tx_Historico, nofi_tx_TipoMov," & _
          "cute_tx_Parcela, cute_cd_codDuplicata, cute_vl_valor, cere_cd_pcr," & _
          "cere_cd_estruturado,cere_tx_descricao,plco_tx_RecDesp) Values('" & XControle & "','" & XItemPD & _
          "'," & XFatura & ",'" & Xdocumento & "'," & FunNuloData(XDtEmissao, NomeSgbd) & _
          ", " & FunNuloData(XDtVenc, NomeSgbd) & "," & FunNuloData(XDtPagto, NomeSgbd) & _
          ", '" & XStatus & "', '" & XItemPDDesc & "', '" & TrataString(Xhistorico) & "', '" & Xtipomov & _
          "','" & XParcela & "', " & xcod & ", " & FunTrataFloat(Xvalor) & ",'" & XPcr & _
          "','" & XPcrEstrut & "','" & XPcrDesc & "','" & XRecDesp & "')"
        Conexao.Execute Sql

        ResCustos.MoveNext
    Loop
    ResCustos.Close
    
    'Código de Controle
    'XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "cute_cd_controle = '" & XControle & "'"
    'Seleção do Acumulado
    'XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & "cute_cd_controle = '" & XControle & "'"
    'Abre os recordsets e verifica se eles possuem dados
    'A verificação se existe registro foi feita se a tabela estiver vazia
'        Set XGo_RSRELATORIO = Conexao.Execute("SELECT * FROM Custos_Temp WHERE Cute_cd_controle = '" & XControle & "'")
'        'Set XGo_RSRELATORIO = Conexao.Execute("SELECT * FROM Custos_Temp WHERE " & XGT_SELECAO)
'
'        If XGo_RSRELATORIO.EOF Then
'          MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
'          Me.MousePointer = vbDefault
'          Exit Sub
'        End If
    'Set XGO_RSRELATORIO = Conexao.Execute("SELECT ItensPDiversos.*, PlanosDiversos.empr_cd_empresa FROM ItensPDiversos LEFT JOIN PlanosDiversos ON empr_cd_empresa = " & PCodEmpresa & "")
    'Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM ConsFINRelCustosPA WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
    'Set XLO_SUBRELATORIO = Conexao.Execute("SELECT * FROM Custos_Temp WHERE Cute_cd_controle = '" & XControle & "'")
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
    
    'Abre os relatórios
    If XFormulario = "RelDemCustoContaPA" Then
      Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosPA WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
      Set XLO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosAnaliticoPA WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
      FrmVisRelatorios.Caption = "Demonstrativo de Custo por Conta (Base Competência) - Planos Alternativos"
      FiltroTitulo = "Demonstrativo de Custo por Conta (Base Competência)"
      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoContaBCaixaPA.rpt")
    ElseIf XFormulario = "RelDemCustoContaSinteticoPA" Then
      Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosPA WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
      FrmVisRelatorios.Caption = "Demonstrativo de Custo por Conta (Base Competência)"
      FiltroTitulo = "Demonstrativo de Custo por Conta (Base Competência)"
      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoContaBCaixaSinteticoPA.rpt")
    ElseIf XFormulario = "RelDemCustoCCustosPA" Then
      Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosporCRPA WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
      Set XLO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosAnaliticoPA WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
      FrmVisRelatorios.Caption = "Demonstrativo de Custo por Centro de Custo (Base Competência)"
      FiltroTitulo = "Demonstrativo de Custo por Centro de Custo (Base Competência)"
      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoCCustoBCaixa.rpt")
    ElseIf XFormulario = "RelDemCustoCCustosSinteticoPA" Then
      Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosporCRPA WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
      FrmVisRelatorios.Caption = "Demonstrativo de Custo por Centro de Custo (Base Competência)"
      FiltroTitulo = "Demonstrativo de Custo por Centro de Custo (Base Competência)"
      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoCCustoBCaixaSintetico.rpt")
    ElseIf XFormulario = "RelQuadroCustosContaPA" Then
      Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosPorCRPA WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
      Set XLO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosPorCRPA WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XLT_CONTROLEACUM & "'")
      FrmVisRelatorios.Caption = "Quadro de Custo Total por Centro de Custo e Conta (Base Competência)"
      FiltroTitulo = "Quadro de Custo Total por Centro de Custo e Conta (Base Competência)"
      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelQuadroCustoCRContaPA.rpt")
    ElseIf XFormulario = "RelQuadroCustosCCustosPA" Then
      Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelQuadroCR WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
      Set XLO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelQuadroCR WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XLT_CONTROLEACUM & "'")
      FrmVisRelatorios.Caption = "Quadro de Custo Total por Centro de Custo (Base Competência)"
      FiltroTitulo = "Quadro de Custo Total por Centro de Custo (Base Competência)"
      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelQuadroCustoCRPA.rpt")
    End If
       
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  '****************************************************************************************
  'Base Caixa
  Else
    'Período
    If XFormulario <> "RelQuadroCustosContaPA" And XFormulario <> "RelQuadroCustosCCustosPA" Then
      If IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
        XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
          "((dupl_dt_vencimento >= (" & FunNuloData(dtpInicio.Value, NomeSgbd) & _
          ") AND dupl_dt_vencimento <= (" & FunNuloData(dtpFim.Value, NomeSgbd) & _
          ") and dupl_tx_status <> 'R') OR (dupl_dt_pagrec >= (" & _
          FunNuloData(dtpInicio.Value, NomeSgbd) & ") AND dupl_dt_pagrec <= (" & _
          FunNuloData(dtpFim.Value, NomeSgbd) & ") and dupl_tx_status = 'R'))"
        FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & _
          Format$(dtpFim.Value, "dd/mm/yy")
        XGT_CONJUNCAO = " AND "
      ElseIf IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
        XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
          "((dupl_dt_vencimento >= (" & FunNuloData(dtpInicio.Value, NomeSgbd) & _
          ") and dupl_tx_status <> 'R') OR (dupl_dt_pagrec >= (" & _
          FunNuloData(dtpInicio.Value, NomeSgbd) & ") and dupl_tx_status = 'R'))"
        FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
        XGT_CONJUNCAO = " AND "
      ElseIf Not IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
        XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
          "((dupl_dt_vencimento <= (" & FunNuloData(dtpFim.Value, NomeSgbd) & _
          ") and dupl_tx_status <> 'R') OR (dupl_dt_pagrec <= (" & _
          FunNuloData(dtpFim.Value, NomeSgbd) & ") and dupl_tx_status = 'R'))"
        FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "dd/mm/yy")
        XGT_CONJUNCAO = " AND "
      Else
        FiltroPeriodo = "Período: Geral"
      End If
      If IsDate(dtpIniEmissao.Value) And IsDate(dtpFimEmissao.Value) Then
        XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
          "(nofi_dt_emissao >= (" & FunNuloData(dtpIniEmissao.Value, NomeSgbd) & _
          ") AND nofi_dt_emissao <= (" & FunNuloData(dtpFimEmissao.Value, NomeSgbd) & "))"
        XGT_CONJUNCAO = " AND "
        FiltroEmissao = "Emissão: " & Format$(dtpIniEmissao.Value, "dd/mm/yy") & " a " _
          & Format$(dtpFimEmissao.Value, "dd/mm/yy")
      ElseIf IsDate(dtpIniEmissao.Value) And Not IsDate(dtpFimEmissao.Value) Then
        XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
          "(nofi_dt_emissao >= (" & FunNuloData(dtpIniEmissao.Value, NomeSgbd) & "))"
        XGT_CONJUNCAO = " AND "
        FiltroEmissao = "Emissão: A partir de " & Format$(dtpIniEmissao.Value, "dd/mm/yy")
      ElseIf Not IsDate(dtpIniEmissao.Value) And IsDate(dtpFimEmissao.Value) Then
        XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
          "(nofi_dt_emissao <= (" & FunNuloData(dtpFimEmissao.Value, NomeSgbd) & "))"
        XGT_CONJUNCAO = " AND "
        FiltroEmissao = "Emissão: Até " & Format$(dtpFimEmissao.Value, "dd/mm/yy")
      Else
        FiltroEmissao = "Emissão: Geral"
      End If
    
    Else
      Mes = Month(dtpMesAno.Value)
      Ano = Year(dtpMesAno.Value)
      If Not IsNull(dtpMesAnoAcum.Value) Then
        DesdeMes = Month(dtpMesAnoAcum.Value)
        DesdeAno = Year(dtpMesAnoAcum.Value)
      Else
        DesdeMes = 0
      End If
      'Seleção do Acumulado
      If Not IsNull(dtpMesAnoAcum.Value) Then
        XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
          "(((month(dupl_dt_Vencimento) >= " & DesdeMes & ") and (Year(dupl_dt_Vencimento) >= " & DesdeAno & ") " & _
          "and dupl_tx_Status <> 'R') OR ((month(dupl_dt_Pagrec) >= " & DesdeMes & ") " & _
          "and (Year(dupl_dt_Pagrec) >= " & DesdeAno & ") and dupl_tx_Status='R'))" & _
          "and(((month(dupl_dt_Vencimento) < " & Mes & ") and (Year(dupl_dt_Vencimento) <= " & Ano & ") " & _
          "and dupl_tx_Status <> 'R') OR ((month(dupl_dt_Pagrec) < " & Mes & ") " & _
          "and (Year(dupl_dt_Pagrec) <= " & Ano & ") and dupl_tx_Status='R'))"
        XLT_CONJACUM = " AND "
      End If
      'Seleção do mês atual
      XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
        "(((month(dupl_dt_Vencimento) = " & Mes & ") and (Year(dupl_dt_Vencimento) = " & _
        Ano & ") and dupl_tx_Status <> 'R') OR (month(dupl_dt_Pagrec) = " & Mes & _
        ") and (Year(dupl_dt_Pagrec) = " & Ano & ") and dupl_tx_Status='R')"
      XGT_CONJUNCAO = " AND "
      FiltroPeriodo = "Mês: " & dtpMesAno.Value
      If Not IsNull(dtpEmiMesAno.Value) Then
        MesEmissao = CInt(Mid(dtpEmiMesAno.Value, 1, 2))
        AnoEmissao = CInt(Mid(dtpEmiMesAno.Value, 4, 4))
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
        "(uppercase(dupl_tx_status) LIKE '" & XStatus & _
        "' or uppercase(dupl_tx_status) LIKE '" & XStatus2 & "')"
      XGT_CONJUNCAO = " AND "
    ElseIf XStatus <> "T" Then
      XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
        "uppercase(dupl_tx_status) LIKE '" & XStatus & "'"
      XGT_CONJUNCAO = " AND "
    End If
    'Seleção do Acumulado
    If XStatus2 <> "" Then 'Foi escolhido dois status
      XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
        "(uppercase(dupl_tx_status) LIKE '" & XStatus & _
        "' OR uppercase(dupl_tx_status) LIKE '" & XStatus2 & "')"
      XLT_CONJACUM = " AND "
    ElseIf XStatus <> "T" Then
      XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
        "uppercase(dupl_tx_status) LIKE '" & XStatus & "'"
      XLT_CONJACUM = " AND "
    End If

    'Conta Contábil
    If CboItem.Text <> "" Then
      XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
        "(itpd_cd_item = '" & CboItem.BoundText & "')"
      XGT_CONJUNCAO = " AND "
        
        'Seleção do Acumulado
      XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
        "itpd_cd_item = '" & CboItem.BoundText & "'"
      XLT_CONJACUM = " AND "
    End If
    
    'Centro Custos
    If CboPcr.Text <> "" Then
      XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + _
        "(cere_cd_pcr = '" & DatPcr.Recordset.Fields("cere_cd_pcr") & "')"
      FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
        " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
      XGT_CONJUNCAO = " AND "
        
       'Seleção do Acumulado
      XLT_SELECAOACUM = XLT_SELECAOACUM & XLT_CONJACUM & _
        "cere_cd_pcr = '" & DatPcr.Recordset.Fields("cere_cd_pcr") & "'"
      FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
        " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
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
        
'***********Teste para saldo anterior do quadro *************
    If XFormulario = "RelQuadroCustosContaPA" Or XFormulario = "RelQuadroCustosCCustosPA" Then
        'Preparação do Arquivo de Impressão
        If XLT_CONTROLEACUM <> "" Then
          Sql = "DELETE FROM Custos_Temp WHERE cute_cd_Controle = '" & XLT_CONTROLEACUM & "'"
          Conexao.Execute Sql
        End If
        XLT_CONTROLEACUM = Trim(CStr(func_cd_operador)) + CStr(Date) + CStr(Time())
            
        'Inserção dos Registros de Duplicatas
        'Verifica Cotação
        If ChkReal.Value = 0 Then
            If DatMoedas.Recordset.Fields("moed_tx_indexacao") = "M" Then
                Sql = "SELECT ConsFINCustosBCaixaPA.*,(ConsFINCustosBCaixaPA.valor * CotacoesMoedas.cota_vl_Valor) AS ValorCotacao " & _
                    "FROM CotacoesMoedas RIGHT OUTER JOIN ConsFINCustosBCaixaPA ON ((Month(CotacoesMoedas.cota_dt_datacotacao) = Month(ConsFINCustosBCaixaPA.dupl_dt_vencimento)) and dupl_tx_status <>'R') " & _
                    "OR ((Month(CotacoesMoedas.cota_dt_datacotacao) = Month(ConsFINCustosBCaixaPA.dupl_dt_pagrec)) and dupl_tx_status ='R') " & _
                    "Where CotacoesMoedas.moed_cd_CodMoeda = " & CboMoedas.BoundText & " AND empr_cd_empresa = " & PCodEmpresa & " and tido_tx_custo = '1'" & XLT_CONJACUM & XLT_SELECAOACUM
            Else
                Sql = "SELECT ConsFINCustosBCaixaPA.*,(ConsFINCustosBCaixaPA.valor * CotacoesMoedas.cota_vl_Valor) AS ValorCotacao " & _
                    "FROM CotacoesMoedas RIGHT OUTER JOIN ConsFINCustosBCaixaPA ON ((CotacoesMoedas.cota_dt_datacotacao = ConsFINCustosBCaixaPA.dupl_dt_vencimento) and dupl_tx_status <>'R') " & _
                    "OR ((CotacoesMoedas.cota_dt_datacotacao = ConsFINCustosBCaixaPA.dupl_dt_pagrec) and dupl_tx_status ='R') " & _
                    "Where CotacoesMoedas.moed_cd_CodMoeda = " & CboMoedas.BoundText & " AND empr_cd_empresa = " & PCodEmpresa & " and tido_tx_custo = '1'" & XLT_CONJACUM & XLT_SELECAOACUM
            End If
        Else
            Sql = "SELECT * FROM ConsFINCustosBCaixaPA WHERE empr_cd_empresa = " & PCodEmpresa & _
                " and tido_tx_custo = '1'" & XLT_CONJACUM & XLT_SELECAOACUM
        End If
        SubQOpenRecordset ResCustos, Sql, Estatico
        If Not ResCustos.EOF Then
            ResCustos.MoveFirst
            ExisteReg = True
    '    Else
    '        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
    '        Me.MousePointer = vbDefault
    '        Exit Sub
        End If
        Do While Not ResCustos.EOF
        'Sendo o DARF contabilizado no momento do recolhimento ( Conta do Imposto e C.Custos da Nota origem)
        'parece não ser necessário o IF abaixo. Fazer mais teste antes de apagar
'          If ResCustos!tido_tx_sigla = "DARF" _
'            Or ResCustos!tido_tx_sigla = "DAM" Or _
'            ResCustos!tido_tx_sigla = "INSS" Then
'            SubQOpenRecordset ResDescImp, _
'              "SELECT * from ConsFINDescontosNFContPA where nofi_cd_notafiscal= " & _
'              ResCustos!nofi_cd_notafiscal & "", Estatico
'            Do While Not ResDescImp.EOF
'              XItemPD = ResDescImp!itpd_cd_estruturado
'              XFatura = ResDescImp!deen_nr_fatura
'              If Not IsNull(ResCustos!nofi_dt_emissao) Then
'                XDtEmissao = ResCustos!nofi_dt_emissao
'              Else
'                XDtEmissao = ""
'              End If
'              XRecDesp = ResCustos!plco_tx_recdesp
'              Xdocumento = ResDescImp!nofi_nr_documento
'              XDtVenc = ResCustos!dupl_dt_vencimento
'              XStatus = ResCustos!dupl_tx_status
'              XItemPDDesc = ResDescImp!itpd_tx_descricao
'              Xhistorico = ResCustos!nofi_tx_historico
'              Xtipomov = ResCustos!nofi_tx_tipomov
'              XTipoDoc = ResCustos!tido_tx_custo
'              XParcela = ResCustos!dupl_nr_duplicata
'              xcod = ResCustos!dupl_cd_duplicata
'              XPcr = ResDescImp!cere_cd_pcr
'              XPcrEstrut = ResDescImp!cere_cd_estruturado
'              XPcrDesc = ResDescImp!cere_tx_descricao
'              If Not IsNull(ResCustos!dupl_dt_pagrec) Then
'                XDtPagto = ResCustos!dupl_dt_pagrec
'              Else
'                XDtPagto = ""
'              End If
'              Xvalor = ((((ResCustos!Acrescimo + ResCustos!Desconto) / _
'                ResCustos!dupl_vl_valor) * ResDescImp!Valor) + ResDescImp!Valor)
'              Sql = _
'                "INSERT INTO Custos_Temp (cute_cd_Controle, plco_cd_conta, " + _
'                  "nofi_nr_fatura, nofi_nr_documento, nofi_dt_emissao, " + _
'                  "dupl_dt_vencimento, dupl_dt_pagto, dupl_tx_status, " + _
'                  "plco_tx_desccontabil, cute_tx_Historico, nofi_tx_TipoMov, " + _
'                  "cute_tx_Parcela, cute_cd_codDuplicata, cute_vl_valor, " + _
'                  "cere_cd_pcr, cere_cd_estruturado, cere_tx_descricao,plco_tx_RecDesp) " + _
'                "Values('" & XLT_CONTROLEACUM & "','" & XItemPD & "',  " & XFatura & ",'" & _
'                  Xdocumento & "'," & FunNuloData(XDtEmissao, NomeSgbd) & "," & _
'                  FunNuloData(XDtVenc, NomeSgbd) & "," & FunNuloData(XDtPagto, NomeSgbd) & ", '" & _
'                  XStatus & "', '" & XItemPDDesc & "', '" & Xhistorico & "', '" & Xtipomov & "', '" & _
'                  XParcela & "', " & xcod & ", " & FunTrataFloat(Xvalor) & ",'" & XPcr & "','" & _
'                  XPcrEstrut & "','" & XPcrDesc & "','" & XRecDesp & "')"
'              Conexao.Execute Sql
'              ResDescImp.MoveNext
'            Loop
'            ResDescImp.Close
'          Else
            XItemPD = ResCustos!itpd_cd_estruturado
            XFatura = ResCustos!nofi_nr_fatura
            If Not IsNull(ResCustos!nofi_dt_emissao) Then
              XDtEmissao = ResCustos!nofi_dt_emissao
            Else
              XDtEmissao = ""
            End If
            XRecDesp = ResCustos!plco_tx_recdesp
            Xdocumento = ResCustos!nofi_nr_documento
            XDtVenc = ResCustos!dupl_dt_vencimento
            XStatus = ResCustos!dupl_tx_status
            XItemPDDesc = ResCustos!itpd_tx_descricao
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
            If ChkReal.Value = 0 Then
                Xvalor = ResCustos!ValorCotacao
            Else
                Xvalor = ResCustos!Valor
            End If
            
            Sql = "INSERT INTO Custos_Temp (cute_cd_Controle, plco_cd_conta, nofi_nr_fatura," & _
              "nofi_nr_documento,nofi_dt_emissao, dupl_dt_vencimento, dupl_dt_pagto," & _
              " dupl_tx_status, plco_tx_DescContabil, cute_tx_Historico, nofi_tx_TipoMov," & _
              "cute_tx_Parcela, cute_cd_codDuplicata, cute_vl_valor, cere_cd_pcr," & _
              "cere_cd_estruturado,cere_tx_descricao,plco_tx_RecDesp) Values('" & XLT_CONTROLEACUM & "','" & XItemPD & _
              "'," & XFatura & ",'" & Xdocumento & "'," & FunNuloData(XDtEmissao, NomeSgbd) & _
              ", " & FunNuloData(XDtVenc, NomeSgbd) & "," & FunNuloData(XDtPagto, NomeSgbd) & _
              ", '" & XStatus & "', '" & XItemPDDesc & "', '" & TrataString(Xhistorico) & "', '" & Xtipomov & _
              "','" & XParcela & "', " & xcod & ", " & FunTrataFloat(Xvalor) & ",'" & XPcr & _
              "','" & XPcrEstrut & "','" & XPcrDesc & "','" & XRecDesp & "')"
            Conexao.Execute Sql
          'End If
          ResCustos.MoveNext
        Loop
        ResCustos.Close
    End If
'***********************************************************
        
        
    'Preparação do Arquivo de Impressão
    If XControle <> "" Then
      Sql = "DELETE FROM Custos_Temp WHERE cute_cd_Controle = '" & XControle & "'"
      Conexao.Execute Sql
    End If
    XControle = Trim(CStr(func_cd_operador)) + CStr(Date) + CStr(Time())
    ExisteReg = False
    
    'Inserção dos Registros de Duplicatas
    'Verifica Cotação
    If ChkReal.Value = 0 Then
        If DatMoedas.Recordset.Fields("moed_tx_indexacao") = "M" Then
            Sql = "SELECT ConsFINCustosBCaixaPA.*,(ConsFINCustosBCaixaPA.valor * CotacoesMoedas.cota_vl_Valor) AS ValorCotacao " & _
                "FROM CotacoesMoedas RIGHT OUTER JOIN ConsFINCustosBCaixaPA ON ((Month(CotacoesMoedas.cota_dt_datacotacao) = Month(ConsFINCustosBCaixaPA.dupl_dt_vencimento)) and dupl_tx_status <>'R') " & _
                "OR ((Month(CotacoesMoedas.cota_dt_datacotacao) = Month(ConsFINCustosBCaixaPA.dupl_dt_pagrec)) and dupl_tx_status ='R') " & _
                "Where CotacoesMoedas.moed_cd_CodMoeda = " & CboMoedas.BoundText & " AND empr_cd_empresa = " & PCodEmpresa & " and tido_tx_custo = '1'" & XGT_CONJUNCAO & XGT_SELECAO
        Else
            Sql = "SELECT ConsFINCustosBCaixaPA.*,(ConsFINCustosBCaixaPA.valor * CotacoesMoedas.cota_vl_Valor) AS ValorCotacao " & _
                "FROM CotacoesMoedas RIGHT OUTER JOIN ConsFINCustosBCaixaPA ON ((CotacoesMoedas.cota_dt_datacotacao = ConsFINCustosBCaixaPA.dupl_dt_vencimento) and dupl_tx_status <>'R') " & _
                "OR ((CotacoesMoedas.cota_dt_datacotacao = ConsFINCustosBCaixaPA.dupl_dt_pagrec) and dupl_tx_status ='R') " & _
                "Where CotacoesMoedas.moed_cd_CodMoeda = " & CboMoedas.BoundText & " AND empr_cd_empresa = " & PCodEmpresa & " and tido_tx_custo = '1'" & XGT_CONJUNCAO & XGT_SELECAO
        End If
    Else
        Sql = "SELECT * FROM ConsFINCustosBCaixaPA WHERE empr_cd_empresa = " & PCodEmpresa & _
            " and tido_tx_custo = '1'" & XGT_CONJUNCAO & XGT_SELECAO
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
'      If ResCustos!tido_tx_sigla = "DARF" _
'        Or ResCustos!tido_tx_sigla = "DAM" Or _
'        ResCustos!tido_tx_sigla = "INSS" Then
'        SubQOpenRecordset ResDescImp, _
'          "SELECT * from ConsFINDescontosNFContPA where nofi_cd_notafiscal= " & _
'          ResCustos!nofi_cd_notafiscal & "", Estatico
'        Do While Not ResDescImp.EOF
'          XItemPD = ResDescImp!itpd_cd_estruturado
'          XFatura = ResDescImp!deen_nr_fatura
'          If Not IsNull(ResCustos!nofi_dt_emissao) Then
'            XDtEmissao = ResCustos!nofi_dt_emissao
'          Else
'            XDtEmissao = ""
'          End If
'          XRecDesp = ResCustos!plco_tx_recdesp
'          Xdocumento = ResDescImp!nofi_nr_documento
'          XDtVenc = ResCustos!dupl_dt_vencimento
'          XStatus = ResCustos!dupl_tx_status
'          XItemPDDesc = ResDescImp!itpd_tx_descricao
'          Xhistorico = ResCustos!nofi_tx_historico
'          Xtipomov = ResCustos!nofi_tx_tipomov
'          XTipoDoc = ResCustos!tido_tx_custo
'          XParcela = ResCustos!dupl_nr_duplicata
'          xcod = ResCustos!dupl_cd_duplicata
'          XPcr = ResDescImp!cere_cd_pcr
'          XPcrEstrut = ResDescImp!cere_cd_estruturado
'          XPcrDesc = ResDescImp!cere_tx_descricao
'          If Not IsNull(ResCustos!dupl_dt_pagrec) Then
'            XDtPagto = ResCustos!dupl_dt_pagrec
'          Else
'            XDtPagto = ""
'          End If
'          Xvalor = ((((ResCustos!Acrescimo + ResCustos!Desconto) / _
'            ResCustos!dupl_vl_valor) * ResDescImp!Valor) + ResDescImp!Valor)
'          Sql = _
'            "INSERT INTO Custos_Temp (cute_cd_Controle, plco_cd_conta, " + _
'              "nofi_nr_fatura, nofi_nr_documento, nofi_dt_emissao, " + _
'              "dupl_dt_vencimento, dupl_dt_pagto, dupl_tx_status, " + _
'              "plco_tx_desccontabil, cute_tx_Historico, nofi_tx_TipoMov, " + _
'              "cute_tx_Parcela, cute_cd_codDuplicata, cute_vl_valor, " + _
'              "cere_cd_pcr, cere_cd_estruturado, cere_tx_descricao,plco_tx_RecDesp) " + _
'            "Values('" & XControle & "','" & XItemPD & "',  " & XFatura & ",'" & _
'              Xdocumento & "'," & FunNuloData(XDtEmissao, NomeSgbd) & "," & _
'              FunNuloData(XDtVenc, NomeSgbd) & "," & FunNuloData(XDtPagto, NomeSgbd) & ", '" & _
'              XStatus & "', '" & XItemPDDesc & "', '" & Xhistorico & "', '" & Xtipomov & "', '" & _
'              XParcela & "', " & xcod & ", " & FunTrataFloat(Xvalor) & ",'" & XPcr & "','" & _
'              XPcrEstrut & "','" & XPcrDesc & "','" & XRecDesp & "')"
'          Conexao.Execute Sql
'          ResDescImp.MoveNext
'        Loop
'        ResDescImp.Close
'      Else
        XItemPD = ResCustos!itpd_cd_estruturado
        XFatura = ResCustos!nofi_nr_fatura
        If Not IsNull(ResCustos!nofi_dt_emissao) Then
          XDtEmissao = ResCustos!nofi_dt_emissao
        Else
          XDtEmissao = ""
        End If
        XRecDesp = ResCustos!plco_tx_recdesp
        Xdocumento = ResCustos!nofi_nr_documento
        XDtVenc = ResCustos!dupl_dt_vencimento
        XStatus = ResCustos!dupl_tx_status
        XItemPDDesc = ResCustos!itpd_tx_descricao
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
        If ChkReal.Value = 0 Then
            Xvalor = ResCustos!ValorCotacao
        Else
            Xvalor = ResCustos!Valor
        End If
        
        Sql = "INSERT INTO Custos_Temp (cute_cd_Controle, plco_cd_conta, nofi_nr_fatura," & _
          "nofi_nr_documento,nofi_dt_emissao, dupl_dt_vencimento, dupl_dt_pagto," & _
          " dupl_tx_status, plco_tx_DescContabil, cute_tx_Historico, nofi_tx_TipoMov," & _
          "cute_tx_Parcela, cute_cd_codDuplicata, cute_vl_valor, cere_cd_pcr," & _
          "cere_cd_estruturado,cere_tx_descricao,plco_tx_RecDesp) Values('" & XControle & "','" & XItemPD & _
          "'," & XFatura & ",'" & Xdocumento & "'," & FunNuloData(XDtEmissao, NomeSgbd) & _
          ", " & FunNuloData(XDtVenc, NomeSgbd) & "," & FunNuloData(XDtPagto, NomeSgbd) & _
          ", '" & XStatus & "', '" & XItemPDDesc & "', '" & TrataString(Xhistorico) & "', '" & Xtipomov & _
          "','" & XParcela & "', " & xcod & ", " & FunTrataFloat(Xvalor) & ",'" & XPcr & _
          "','" & XPcrEstrut & "','" & XPcrDesc & "','" & XRecDesp & "')"
        Conexao.Execute Sql
      'End If
      ResCustos.MoveNext
    Loop
    ResCustos.Close
    
    'A linha abaixo foi incluída no relatório
    'Código de Controle
    'XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "cute_cd_controle = '" & XControle & "'"
    
    'Abre os recordsets e verifica se eles possuem dados
    'A verificação se existe registro foi feita se a tabela estiver vazia
'        Set XGo_RSRELATORIO = Conexao.Execute("SELECT * FROM Custos_Temp WHERE Cute_cd_controle = '" & XControle & "'")
'        'Set XGo_RSRELATORIO = Conexao.Execute("SELECT * FROM Custos_Temp WHERE " & XGT_SELECAO)
'
'        If XGo_RSRELATORIO.EOF Then
'          MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
'          Me.MousePointer = vbDefault
'          Exit Sub
'        End If
    'Set XGO_RSRELATORIO = Conexao.Execute("SELECT ItensPDiversos.*, PlanosDiversos.empr_cd_empresa FROM ItensPDiversos LEFT JOIN PlanosDiversos ON empr_cd_empresa = " & PCodEmpresa & "")
    'Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM ConsFINRelCustosPA WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
    'Set XLO_SUBRELATORIO = Conexao.Execute("SELECT * FROM Custos_Temp WHERE Cute_cd_controle = '" & XControle & "'")
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
    
    'Abre os relatórios
    If XFormulario = "RelDemCustoContaPA" Then
      Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosPA WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
      Set XLO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosAnaliticoPA WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
      FrmVisRelatorios.Caption = "Demonstrativo de Custo por Conta (Base Caixa)"
      FiltroTitulo = "Demonstrativo de Custo por Conta (Base Caixa)"
      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoContaBCaixaPA.rpt")
    ElseIf XFormulario = "RelDemCustoContaSinteticoPA" Then
      Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosPA WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
      FrmVisRelatorios.Caption = "Demonstrativo de Custo por Conta (Base Caixa)"
      FiltroTitulo = "Demonstrativo de Custo por Conta (Base Caixa)"
      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoContaBCaixaSinteticoPA.rpt")
    ElseIf XFormulario = "RelDemCustoCCustosPA" Then
      Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosporCRPA WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
      Set XLO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosAnaliticoPA WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
      FrmVisRelatorios.Caption = "Demonstrativo de Custo por Centro de Custo (Base Caixa)"
      FiltroTitulo = "Demonstrativo de Custo por Centro de Custo (Base Caixa)"
      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoCCustoBcaixaPA.rpt")
    ElseIf XFormulario = "RelDemCustoCCustosSinteticoPA" Then
      Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosporCRPA WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
      FrmVisRelatorios.Caption = "Demonstrativo de Custo por Centro de Custo (Base Caixa)"
      FiltroTitulo = "Demonstrativo de Custo por Centro de Custo (Base Caixa)"
      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoCCustoBCaixaSinteticoPA.rpt")
    ElseIf XFormulario = "RelQuadroCustosContaPA" Then
      Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosPorCRPA WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
      Set XLO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosPorCRPA WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XLT_CONTROLEACUM & "'")
      FrmVisRelatorios.Caption = "Quadro de Custo Total por Centro de Custo e Conta (Base Caixa)"
      FiltroTitulo = "Demonstrativo de Custo por Centro de Custo (Base Caixa)"
      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelQuadroCustoCRContaPA.rpt")
    ElseIf XFormulario = "RelQuadroCustosCCustosPA" Then
      Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelQuadroCR WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
      Set XLO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelQuadroCR WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XLT_CONTROLEACUM & "'")
      FrmVisRelatorios.Caption = "Quadro de Custo Total por Centro de Custo (Base Caixa)"
      FiltroTitulo = "Quadro de Custo Total por Centro de Custo (Base Caixa)"
      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelQuadroCustoCRPA.rpt")
    End If
    
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  End If
  
  '****************************************************************************************
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("Periodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
    .GetItemByName("Status").Text = Chr(34) + FiltroStatus + Chr(34)
    .GetItemByName("Titulo").Text = Chr(34) + FiltroTitulo + Chr(34)
    .GetItemByName("FiltroIdentificador").Text = Chr(34) + XLT_FILTROIDENTIFIC + Chr(34)
    '.GetItemByName("Controle").Text = Chr(34) + XControle + Chr(34)
    If XFormulario <> "RelQuadroCustosContaPA" And XFormulario <> "RelQuadroCustosCCustosPA" Then
      .GetItemByName("Emissao").Text = Chr(34) + FiltroEmissao + Chr(34)
    End If
    If XFormulario = "RelDemCustoCCustosSinteticoPA" Then
      .GetItemByName("CCusto").Text = Chr(34) + FiltroCCusto + Chr(34)
    ElseIf XFormulario = "RelQuadroCustosContaPA" Or XFormulario = "RelQuadroCustosCCustosPA" Then
      .GetItemByName("Mes").Text = Chr(34) + Format(CStr(Mes), "00") + Chr(34)
      .GetItemByName("Ano").Text = Chr(34) + CStr(Ano) + Chr(34)
      .GetItemByName("DesdeMes").Text = Chr(34) + Format(CStr(DesdeMes), "00") + Chr(34)
      .GetItemByName("DesdeAno").Text = Chr(34) + Format(CStr(DesdeAno), "00") + Chr(34)
      .GetItemByName("MesEmissao").Text = Chr(34) + Format(CStr(MesEmissao), "00") + Chr(34)
      .GetItemByName("AnoEmissao").Text = Chr(34) + CStr(AnoEmissao) + Chr(34)
'      .GetItemByName("XLT_CONTROLEACUM").Text = Chr(34) + XLT_CONTROLEACUM + Chr(34)
    End If
    .GetItemByName("PlanoAlternativo").Text = Chr(34) + CboPA.Text + Chr(34)
    .GetItemByName("CodEmpresa").Text = Chr(34) + CStr(PCodEmpresa) + Chr(34)
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    'If BaseCompetencia Then
    '  .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSRELATORIO, "ConsCustosCompPA"
    'Else
      '.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGo_RSRELATORIO, "Custos_Temp"
      '.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_SUBRELATORIO, "Custos_Temp"
      If XFormulario = "RelQuadroCustosContaPA" Or XFormulario = "RelQuadroCustosCCustosPA" Then
        .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_SUBRELATORIO, "SaldoAnterior"
      ElseIf XFormulario = "RelDemCustoContaPA" Or XFormulario = "RelDemCustoCCustosPA" Then
        .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_SUBRELATORIO, "ConsFINRelCustosAnaliticoPA"
      End If
    'End If
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
  FrmRelCustosPA.MousePointer = vbDefault
End Sub

Private Sub CmdLimpar1_Click()
  CboPA.Text = ""
  CmdLimpar1.Enabled = False
  CboItem.Text = ""
  CboItem.Enabled = False
  CmdLimpar2.Enabled = False
  LblItem.Enabled = False
End Sub

Private Sub CmdLimpar2_Click()
  CboItem.Text = ""
End Sub

Private Sub CmdLimparIdentif_Click()
    CboIdentificador.BoundText = 0
    CboIdentificador.Text = ""
End Sub

Private Sub Form_Activate()
    Set Formulario = FrmRelCustosPA
End Sub

Private Sub Form_Load()
    Dim Diferencial As Integer
    
    subManutencaoJanelasAtivas "I", "FrmRelCustosPA"
    XControle = ""
    subConectarControleDadosNV DatPA, "SELECT * FROM PlanosDiversos WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY pldi_tx_descricao", Estatico
    If Not DatPA.Recordset.EOF Then CboPA.BoundText = DatPA.Recordset.Fields("pldi_cd_Codigo")
    subConectarControleDadosNV DatMoedas, "SELECT * FROM Moedas", Estatico
    subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and cere_tx_tipo = 'A' ORDER BY cere_cd_estruturado", Estatico
    subConectarControleDadosNV DatIdentificador, "SELECT * FROM Identificadores ORDER BY iden_tx_descricao", Estatico
    Set Formulario = FrmRelCustosPA
    'Distancia entre Cbo do Centro de Custo para o Fra de Status
    Diferencial = FraStatus.Top - CboPcr.Top
    
    Select Case XFormulario
    Case "RelDemCustoContaPA"
        FrmRelCustosPA.Caption = "Demonstrativo de Custo por Conta - Analítico"
        LblPcr.Visible = False
        MskPcr.Visible = False
        CboPcr.Visible = False
        CmdLimpar3.Visible = False
        FraMoeda.Top = CboPcr.Top
        FraStatus.Top = CboPcr.Top
        'FraTipo.Top = CboPcr.Top
        FraEscopo.Height = 2700
        LblIdentificador2.Top = 2350
        CboIdentificador.Top = 2320
        CmdLimparIdentif.Top = 2320
        FrmRelCustosPA.Height = FrmRelCustosPA.Height - Diferencial
        CmdImprimir.Top = CmdImprimir.Top - Diferencial
        CmdCancelar.Top = CmdCancelar.Top - Diferencial
    Case "RelDemCustoContaSinteticoPA"
        FrmRelCustosPA.Caption = "Demonstrativo de Custo por Conta - Sintético"
        LblPcr.Visible = False
        MskPcr.Visible = False
        CboPcr.Visible = False
        CmdLimpar3.Visible = False
        FraMoeda.Top = CboPcr.Top
        FraStatus.Top = CboPcr.Top
        FraEscopo.Height = 2700
        LblIdentificador2.Top = 2350
        CboIdentificador.Top = 2320
        CmdLimparIdentif.Top = 2320
        'FraTipo.Top = CboPcr.Top
        FrmRelCustosPA.Height = FrmRelCustosPA.Height - Diferencial
        CmdImprimir.Top = CmdImprimir.Top - Diferencial
        CmdCancelar.Top = CmdCancelar.Top - Diferencial
    Case "RelDemCustoCCustosPA"
        FrmRelCustosPA.Caption = "Demonstrativo de Custo por Centro de Custo - Analítico"
    Case "RelDemCustoCCustosSinteticoPA"
        FrmRelCustosPA.Caption = "Demonstrativo de Custo por Centro de Custo - Sintético"
    Case "RelQuadroCustosContaPA"
        FrmRelCustosPA.Caption = "Quadro de Custos Total por Conta"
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
        CmdLimpar3.Visible = False
        FraMoeda.Top = CboPcr.Top
        FraStatus.Top = CboPcr.Top
       ' FraTipo.Top = CboPcr.Top
        FraEscopo.Height = 2700
        LblIdentificador2.Top = 2350
        CboIdentificador.Top = 2320
        CmdLimparIdentif.Top = 2320
        FrmRelCustosPA.Height = FrmRelCustosPA.Height - Diferencial
        CmdImprimir.Top = CmdImprimir.Top - Diferencial
        CmdCancelar.Top = CmdCancelar.Top - Diferencial
    Case "RelQuadroCustosCCustosPA"
        FrmRelCustosPA.Caption = "Quadro de Custos Total por Centro de Custo e Conta"
        FraPeriodo.Visible = False
        FraEmissao.Visible = False
        FraAcumulado.Visible = True
        FraEmiMesAno.Visible = True
        FraMesAno.Visible = True
        dtpMesAno.TabIndex = 2
        dtpMesAnoAcum.TabIndex = 3
        dtpEmiMesAno.TabIndex = 4
    End Select
End Sub

Public Sub SubUtilizarIndexador(ByVal FiltroMoeda As String)
  Dim Sql As String
  Dim ResCotacao As Object
  Dim XTipoMoeda, XCodMoeda As String
  
  'Checar se existe cotação para o período
  DatMoedas.Recordset.Bookmark = CboMoedas.SelectedItem
  If DatMoedas.Recordset.Fields("moed_tx_indexacao") = "M" Then
    Sql = "SELECT Cotacoes.cota_dt_datacotacao FROM cotacoes where ((month(Cotacoes.cota_dt_datacotacao)>= " _
      & Mid(dtpInicio.Value, 3, 2) & "and Year(Cotacoes.cota_dt_datacotacao)= " _
      & Mid(dtpInicio.Value, 7, 4) & " ) or (month(Cotacoes.cota_dt_datacotacao) <= " _
      & Mid(dtpFim.Value, 3, 2) & " and Year(Cotacoes.cota_dt_datacotacao)= " _
      & Mid(dtpInicio.Value, 7, 4) & ")) and moed_cd_codmoeda = 48"
  Else
    If OptCaixa(1).Value = True Then 'Base Caixa
      Sql = "SELECT Cotacoes.cota_dt_datacotacao FROM Cotacoes RIGHT OUTER JOIN " & _
        "ConsCustosBCaixa ON (cota_dt_datacotacao = dupl_dt_vencimento AND " & _
        "dupl_tx_status <> 'R') OR (cota_dt_datacotacao = dupl_dt_pagrec AND " & _
        "dupl_tx_status = 'R') WHERE moed_cd_codmoeda = " & CboMoedas.BoundText
    Else 'Base Competência
      Sql = "SELECT Cotacoes.cota_dt_datacotacao FROM Cotacoes RIGHT OUTER JOIN " & _
        "ConsFINCustosCompPA ON Cotacoes.cota_dt_datacotacao = " & _
        "dbo.ConsFINCustosCompPA.nofi_dt_entrada WHERE moed_cd_codmoeda = " & CboMoedas.BoundText
      SubQOpenRecordset ResCotacao, Sql, Estatico
    End If
    SubQOpenRecordset ResCotacao, Sql, Estatico
    If Not ResCotacao.EOF Then
      If ResCotacao!cota_dt_datacotacao Then
        MsgBox "Não existe cotacao para o período selecionado!", vbCritical + vbOKOnly, "ATENÇÃO"
        FrmRelCustosPA.MousePointer = vbDefault
        ResCotacao.Close
        Exit Sub
      End If
    Else
      MsgBox "Não existem registros para o período selecionado!", vbCritical + vbOKOnly, "ATENÇÃO"
      FrmRelCustosPA.MousePointer = vbDefault
      ResCotacao.Close
      Exit Sub
    End If
  End If
  DatMoedas.Recordset.Bookmark = CboMoedas.SelectedItem
  XTipoMoeda = DatMoedas.Recordset.Fields("moed_tx_indexacao")
  XCodMoeda = CboMoedas.BoundText
  FiltroMoeda = "Indexador: " + CboMoedas.Text
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Dim Sql As String
  
  If XControle <> "" Then
    Sql = "DELETE FROM Custos_Temp WHERE cute_cd_Controle = '" & XControle & "'"
    Conexao.Execute Sql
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


