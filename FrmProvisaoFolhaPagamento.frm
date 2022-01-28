VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmProvisaoFolhaPagamento 
   Caption         =   "Provisão da Folha de Pagamento"
   ClientHeight    =   10200
   ClientLeft      =   5100
   ClientTop       =   3075
   ClientWidth     =   12975
   LinkTopic       =   "Form1"
   ScaleHeight     =   10200
   ScaleWidth      =   12975
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtINSS 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   315
      Left            =   6600
      TabIndex        =   42
      Top             =   9120
      Width           =   855
   End
   Begin VB.OptionButton optConsideraContaSalario 
      Caption         =   "Considerar Conta Salário"
      Height          =   195
      Left            =   120
      TabIndex        =   39
      Top             =   8880
      Width           =   2535
   End
   Begin VB.OptionButton optConsiderarProvisoes 
      Caption         =   "Considerar Provisões"
      Height          =   195
      Left            =   120
      TabIndex        =   37
      Top             =   8400
      Value           =   -1  'True
      Width           =   1815
   End
   Begin VB.OptionButton optConsiderarProventos 
      Caption         =   "Considerar Proventos"
      Height          =   195
      Left            =   120
      TabIndex        =   38
      Top             =   8640
      Width           =   1815
   End
   Begin VB.CommandButton cmdSair 
      Caption         =   "Sair"
      Height          =   495
      Left            =   11760
      TabIndex        =   45
      Top             =   9600
      Width           =   1095
   End
   Begin VB.CommandButton cmdGravar 
      Caption         =   "Gravar"
      Height          =   495
      Left            =   10560
      TabIndex        =   44
      Top             =   9600
      Width           =   1095
   End
   Begin VB.CommandButton cmdImportarDados 
      Caption         =   "Importar Dados"
      Height          =   495
      Left            =   9360
      TabIndex        =   43
      Top             =   9600
      Width           =   1095
   End
   Begin TabDlg.SSTab sstTab 
      Height          =   8295
      Left            =   120
      TabIndex        =   47
      Top             =   0
      Width           =   12735
      _ExtentX        =   22463
      _ExtentY        =   14631
      _Version        =   393216
      TabHeight       =   520
      TabCaption(0)   =   "Doc. Pagto.:"
      TabPicture(0)   =   "FrmProvisaoFolhaPagamento.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "lblData"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "dtpProvisao"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "frmProvisao"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "frmINSS13"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Frame2"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Frame3"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Frame4"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Frame5"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Frame6"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "fraNumeroProvisao"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Frame1"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Frame7"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Frame8"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "fraRegime"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).ControlCount=   14
      TabCaption(1)   =   "Base Salários"
      TabPicture(1)   =   "FrmProvisaoFolhaPagamento.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "cmdExport"
      Tab(1).Control(1)=   "tdbgDistribuicao"
      Tab(1).Control(2)=   "adoBaseSalarios"
      Tab(1).ControlCount=   3
      TabCaption(2)   =   "INSS sobre Faturamento"
      TabPicture(2)   =   "FrmProvisaoFolhaPagamento.frx":0038
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "CmdExportarINSSSobreFaturamento"
      Tab(2).Control(1)=   "adoINSSFaturamento"
      Tab(2).Control(2)=   "tdbgINSSFaturamento"
      Tab(2).ControlCount=   3
      Begin VB.Frame fraRegime 
         Caption         =   "Regime"
         Height          =   580
         Left            =   240
         TabIndex        =   91
         Top             =   360
         Width           =   3135
         Begin VB.OptionButton optCompetencia 
            Caption         =   "Competência"
            Height          =   195
            Left            =   1440
            TabIndex        =   93
            Top             =   240
            Width           =   1455
         End
         Begin VB.OptionButton optCaixa 
            Caption         =   "Caixa"
            Height          =   195
            Left            =   240
            TabIndex        =   92
            Top             =   240
            Value           =   -1  'True
            Width           =   975
         End
      End
      Begin VB.CommandButton CmdExportarINSSSobreFaturamento 
         Height          =   330
         Left            =   -74880
         Picture         =   "FrmProvisaoFolhaPagamento.frx":0054
         Style           =   1  'Graphical
         TabIndex        =   89
         Top             =   7620
         Width           =   375
      End
      Begin VB.Frame Frame8 
         Caption         =   "INSS sobre Faturamento"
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
         Left            =   240
         TabIndex        =   82
         Top             =   7440
         Width           =   12135
         Begin VB.TextBox txtCCProvisaoINSSSalariosDestino 
            Height          =   315
            Left            =   7080
            MaxLength       =   7
            TabIndex        =   84
            Top             =   300
            Width           =   555
         End
         Begin VB.TextBox txtCCProvisaoINSSSalariosOrigem 
            Height          =   315
            Left            =   1080
            MaxLength       =   7
            TabIndex        =   83
            Top             =   300
            Width           =   555
         End
         Begin MSDataListLib.DataCombo cboCCProvisaoINSSSalariosOrigem 
            Bindings        =   "FrmProvisaoFolhaPagamento.frx":0203
            Height          =   315
            Left            =   1680
            TabIndex        =   85
            Top             =   300
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo cboCCProvisaoINSSSalariosDestino 
            Bindings        =   "FrmProvisaoFolhaPagamento.frx":0231
            Height          =   315
            Left            =   7680
            TabIndex        =   86
            Top             =   300
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin MSAdodcLib.Adodc datCCProvisaoINSSSalariosOrigem 
            Height          =   330
            Left            =   11040
            Top             =   480
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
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
            Caption         =   ""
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
         Begin MSAdodcLib.Adodc datCCProvisaoINSSSalariosDestino 
            Height          =   330
            Left            =   11040
            Top             =   240
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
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
            Caption         =   ""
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
         Begin VB.Label Label20 
            Caption         =   "C/C Origem:"
            Height          =   255
            Left            =   120
            TabIndex        =   88
            Top             =   360
            Width           =   975
         End
         Begin VB.Label Label19 
            Caption         =   "C/C Destino:"
            Height          =   255
            Left            =   6000
            TabIndex        =   87
            Top             =   360
            Width           =   975
         End
      End
      Begin VB.CommandButton cmdExport 
         Height          =   330
         Left            =   -74880
         Picture         =   "FrmProvisaoFolhaPagamento.frx":0260
         Style           =   1  'Graphical
         TabIndex        =   81
         Top             =   7620
         Width           =   375
      End
      Begin VB.Frame Frame7 
         Caption         =   "Multa FGTS sobre Férias"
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
         Left            =   240
         TabIndex        =   77
         Top             =   6000
         Width           =   12135
         Begin VB.TextBox txtCCProvisaoMultaFGTSFeriasOrigem 
            Height          =   315
            Left            =   1080
            MaxLength       =   7
            TabIndex        =   29
            Top             =   300
            Width           =   555
         End
         Begin VB.TextBox txtCCProvisaoMultaFGTSFeriasDestino 
            Height          =   315
            Left            =   7080
            MaxLength       =   7
            TabIndex        =   31
            Top             =   300
            Width           =   555
         End
         Begin MSDataListLib.DataCombo cboCCProvisaoMultaFGTSFeriasOrigem 
            Bindings        =   "FrmProvisaoFolhaPagamento.frx":040F
            Height          =   315
            Left            =   1680
            TabIndex        =   30
            Top             =   300
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo cboCCProvisaoMultaFGTSFeriasDestino 
            Bindings        =   "FrmProvisaoFolhaPagamento.frx":043B
            Height          =   315
            Left            =   7680
            TabIndex        =   32
            Top             =   300
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin MSAdodcLib.Adodc datCCProvisaoMultaFGTSFeriasOrigem 
            Height          =   330
            Left            =   11040
            Top             =   480
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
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
            Caption         =   ""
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
         Begin MSAdodcLib.Adodc datCCProvisaoMultaFGTSFeriasDestino 
            Height          =   330
            Left            =   11040
            Top             =   240
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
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
            Caption         =   ""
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
         Begin VB.Label Label18 
            Caption         =   "C/C Destino:"
            Height          =   255
            Left            =   6000
            TabIndex        =   79
            Top             =   360
            Width           =   975
         End
         Begin VB.Label Label17 
            Caption         =   "C/C Origem:"
            Height          =   255
            Left            =   120
            TabIndex        =   78
            Top             =   360
            Width           =   975
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Multa FGTS 13º"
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
         Left            =   240
         TabIndex        =   74
         Top             =   3120
         Width           =   12135
         Begin VB.TextBox txtCCProvisaoMultaFGTS13Destino 
            Height          =   315
            Left            =   7080
            MaxLength       =   7
            TabIndex        =   15
            Top             =   300
            Width           =   555
         End
         Begin VB.TextBox txtCCProvisaoMultaFGTS13Origem 
            Height          =   315
            Left            =   1080
            MaxLength       =   7
            TabIndex        =   13
            Top             =   300
            Width           =   555
         End
         Begin MSDataListLib.DataCombo cboCCProvisaoMultaFGTS13Origem 
            Bindings        =   "FrmProvisaoFolhaPagamento.frx":0468
            Height          =   315
            Left            =   1680
            TabIndex        =   14
            Top             =   300
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo cboCCProvisaoMultaFGTS13Destino 
            Bindings        =   "FrmProvisaoFolhaPagamento.frx":0495
            Height          =   315
            Left            =   7680
            TabIndex        =   16
            Top             =   300
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin MSAdodcLib.Adodc datCCProvisaoMultaFGTS13Origem 
            Height          =   330
            Left            =   11040
            Top             =   240
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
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
            Caption         =   ""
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
         Begin MSAdodcLib.Adodc datCCProvisaoMultaFGTS13Destino 
            Height          =   330
            Left            =   11040
            Top             =   480
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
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
            Caption         =   ""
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
         Begin VB.Label Label4 
            Caption         =   "C/C Origem:"
            Height          =   255
            Left            =   120
            TabIndex        =   76
            Top             =   360
            Width           =   975
         End
         Begin VB.Label Label2 
            Caption         =   "C/C Destino:"
            Height          =   255
            Left            =   6000
            TabIndex        =   75
            Top             =   360
            Width           =   975
         End
      End
      Begin VB.Frame fraNumeroProvisao 
         Caption         =   "Número da Provisão"
         Height          =   520
         Left            =   9600
         TabIndex        =   72
         Top             =   420
         Width           =   2655
         Begin VB.Label lblNumeroProvisao 
            Caption         =   "0"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   240
            TabIndex        =   73
            Top             =   240
            Width           =   2175
         End
      End
      Begin VB.Frame Frame6 
         Caption         =   "Multa sobre FGTS"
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
         Left            =   240
         TabIndex        =   67
         Top             =   6720
         Width           =   12135
         Begin VB.TextBox txtCCProvisaoMultaFGTSOrigem 
            Height          =   315
            Left            =   1080
            MaxLength       =   7
            TabIndex        =   33
            Top             =   300
            Width           =   555
         End
         Begin VB.TextBox txtCCProvisaoMultaFGTSDestino 
            Height          =   315
            Left            =   7080
            MaxLength       =   7
            TabIndex        =   35
            Top             =   300
            Width           =   555
         End
         Begin MSDataListLib.DataCombo cboCCProvisaoMultaFGTSOrigem 
            Bindings        =   "FrmProvisaoFolhaPagamento.frx":04C3
            Height          =   315
            Left            =   1680
            TabIndex        =   34
            Top             =   300
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo cboCCProvisaoMultaFGTSDestino 
            Bindings        =   "FrmProvisaoFolhaPagamento.frx":04EE
            Height          =   315
            Left            =   7680
            TabIndex        =   36
            Top             =   300
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin MSAdodcLib.Adodc datCCProvisaoMultaFGTSOrigem 
            Height          =   330
            Left            =   11040
            Top             =   480
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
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
            Caption         =   ""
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
         Begin MSAdodcLib.Adodc datCCProvisaoMultaFGTSDestino 
            Height          =   330
            Left            =   11040
            Top             =   240
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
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
            Caption         =   ""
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
         Begin VB.Label Label16 
            Caption         =   "C/C Destino:"
            Height          =   255
            Left            =   6000
            TabIndex        =   69
            Top             =   360
            Width           =   975
         End
         Begin VB.Label Label15 
            Caption         =   "C/C Origem:"
            Height          =   255
            Left            =   120
            TabIndex        =   68
            Top             =   360
            Width           =   975
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "FGTS sobre Férias"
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
         Left            =   240
         TabIndex        =   64
         Top             =   5280
         Width           =   12135
         Begin VB.TextBox txtCCProvisaoFGTSFeriasDestino 
            Height          =   315
            Left            =   7080
            MaxLength       =   7
            TabIndex        =   27
            Top             =   300
            Width           =   555
         End
         Begin VB.TextBox txtCCProvisaoFGTSFeriasOrigem 
            Height          =   315
            Left            =   1080
            MaxLength       =   7
            TabIndex        =   25
            Top             =   300
            Width           =   555
         End
         Begin MSDataListLib.DataCombo cboCCProvisaoFGTSFeriasOrigem 
            Bindings        =   "FrmProvisaoFolhaPagamento.frx":051A
            Height          =   315
            Left            =   1680
            TabIndex        =   26
            Top             =   300
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo cboCCProvisaoFGTSFeriasDestino 
            Bindings        =   "FrmProvisaoFolhaPagamento.frx":054B
            Height          =   315
            Left            =   7680
            TabIndex        =   28
            Top             =   300
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin MSAdodcLib.Adodc datCCProvisaoFGTSFeriasOrigem 
            Height          =   330
            Left            =   11040
            Top             =   480
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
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
            Caption         =   ""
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
         Begin MSAdodcLib.Adodc datCCProvisaoFGTSFeriasDestino 
            Height          =   330
            Left            =   11040
            Top             =   240
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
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
            Caption         =   ""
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
         Begin VB.Label Label14 
            Caption         =   "C/C Origem:"
            Height          =   255
            Left            =   120
            TabIndex        =   66
            Top             =   360
            Width           =   975
         End
         Begin VB.Label Label13 
            Caption         =   "C/C Destino:"
            Height          =   255
            Left            =   6000
            TabIndex        =   65
            Top             =   360
            Width           =   975
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "INSS sobre Férias"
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
         Left            =   240
         TabIndex        =   61
         Top             =   4560
         Width           =   12135
         Begin VB.TextBox txtCCProvisaoINSSFeriasOrigem 
            Height          =   315
            Left            =   1080
            MaxLength       =   7
            TabIndex        =   21
            Top             =   300
            Width           =   555
         End
         Begin VB.TextBox txtCCProvisaoINSSFeriasDestino 
            Height          =   315
            Left            =   7080
            MaxLength       =   7
            TabIndex        =   23
            Top             =   300
            Width           =   555
         End
         Begin MSDataListLib.DataCombo cboCCProvisaoINSSFeriasOrigem 
            Bindings        =   "FrmProvisaoFolhaPagamento.frx":057D
            Height          =   315
            Left            =   1680
            TabIndex        =   22
            Top             =   300
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin MSAdodcLib.Adodc datCCProvisaoINSSFeriasOrigem 
            Height          =   330
            Left            =   11040
            Top             =   480
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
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
            Caption         =   ""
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
         Begin MSAdodcLib.Adodc datCCProvisaoINSSFeriasDestino 
            Height          =   330
            Left            =   11040
            Top             =   240
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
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
            Caption         =   ""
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
         Begin MSDataListLib.DataCombo cboCCProvisaoINSSFeriasDestino 
            Bindings        =   "FrmProvisaoFolhaPagamento.frx":05A9
            Height          =   315
            Left            =   7680
            TabIndex        =   24
            Top             =   300
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin VB.Label Label12 
            Caption         =   "C/C Destino:"
            Height          =   255
            Left            =   6000
            TabIndex        =   63
            Top             =   360
            Width           =   975
         End
         Begin VB.Label Label11 
            Caption         =   "C/C Origem:"
            Height          =   255
            Left            =   120
            TabIndex        =   62
            Top             =   360
            Width           =   975
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Férias"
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
         Left            =   240
         TabIndex        =   58
         Top             =   3840
         Width           =   12135
         Begin VB.TextBox txtCCProvisaoFeriasDestino 
            Height          =   315
            Left            =   7080
            MaxLength       =   7
            TabIndex        =   19
            Top             =   300
            Width           =   555
         End
         Begin VB.TextBox txtCCProvisaoFeriasOrigem 
            Height          =   315
            Left            =   1080
            MaxLength       =   7
            TabIndex        =   17
            Top             =   300
            Width           =   555
         End
         Begin MSDataListLib.DataCombo cboCCProvisaoFeriasOrigem 
            Bindings        =   "FrmProvisaoFolhaPagamento.frx":05D6
            Height          =   315
            Left            =   1680
            TabIndex        =   18
            Top             =   300
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo cboCCProvisaoFeriasDestino 
            Bindings        =   "FrmProvisaoFolhaPagamento.frx":05FE
            Height          =   315
            Left            =   7680
            TabIndex        =   20
            Top             =   300
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin MSAdodcLib.Adodc datCCProvisaoFeriasOrigem 
            Height          =   330
            Left            =   11040
            Top             =   480
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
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
            Caption         =   ""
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
         Begin MSAdodcLib.Adodc datCCProvisaoFeriasDestino 
            Height          =   330
            Left            =   11040
            Top             =   240
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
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
            Caption         =   ""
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
         Begin VB.Label Label10 
            Caption         =   "C/C Origem:"
            Height          =   255
            Left            =   120
            TabIndex        =   60
            Top             =   360
            Width           =   975
         End
         Begin VB.Label Label9 
            Caption         =   "C/C Destino:"
            Height          =   255
            Left            =   6000
            TabIndex        =   59
            Top             =   360
            Width           =   975
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "FGTS 13º"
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
         Left            =   240
         TabIndex        =   55
         Top             =   2400
         Width           =   12135
         Begin VB.TextBox txtCCProvisaoFGTS13Origem 
            Height          =   315
            Left            =   1080
            MaxLength       =   7
            TabIndex        =   9
            Top             =   300
            Width           =   555
         End
         Begin VB.TextBox txtCCProvisaoFGTS13Destino 
            Height          =   315
            Left            =   7080
            MaxLength       =   7
            TabIndex        =   11
            Top             =   300
            Width           =   555
         End
         Begin MSDataListLib.DataCombo cboCCProvisaoFGTS13Origem 
            Bindings        =   "FrmProvisaoFolhaPagamento.frx":0627
            Height          =   315
            Left            =   1680
            TabIndex        =   10
            Top             =   300
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo cboCCProvisaoFGTS13Destino 
            Bindings        =   "FrmProvisaoFolhaPagamento.frx":064F
            Height          =   315
            Left            =   7680
            TabIndex        =   12
            Top             =   300
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin MSAdodcLib.Adodc datCCProvisaoFGTS13Origem 
            Height          =   330
            Left            =   11040
            Top             =   240
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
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
            Caption         =   ""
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
         Begin MSAdodcLib.Adodc datCCProvisaoFGTS13Destino 
            Height          =   330
            Left            =   11040
            Top             =   480
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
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
            Caption         =   ""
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
         Begin VB.Label Label8 
            Caption         =   "C/C Destino:"
            Height          =   255
            Left            =   6000
            TabIndex        =   57
            Top             =   360
            Width           =   975
         End
         Begin VB.Label Label7 
            Caption         =   "C/C Origem:"
            Height          =   255
            Left            =   120
            TabIndex        =   56
            Top             =   360
            Width           =   975
         End
      End
      Begin VB.Frame frmINSS13 
         Caption         =   "INSS 13º"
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
         Left            =   240
         TabIndex        =   52
         Top             =   1680
         Width           =   12135
         Begin VB.TextBox txtCCProvisaoINSS13Destino 
            Height          =   315
            Left            =   7080
            MaxLength       =   7
            TabIndex        =   7
            Top             =   300
            Width           =   555
         End
         Begin VB.TextBox txtCCProvisaoINSS13Origem 
            Height          =   315
            Left            =   1080
            MaxLength       =   7
            TabIndex        =   5
            Top             =   300
            Width           =   555
         End
         Begin MSDataListLib.DataCombo cboCCProvisaoINSS13Origem 
            Bindings        =   "FrmProvisaoFolhaPagamento.frx":0678
            Height          =   315
            Left            =   1680
            TabIndex        =   6
            Top             =   300
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo cboCCProvisaoINSS13Destino 
            Bindings        =   "FrmProvisaoFolhaPagamento.frx":06A0
            Height          =   315
            Left            =   7680
            TabIndex        =   8
            Top             =   300
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin MSAdodcLib.Adodc datCCProvisaoINSS13Origem 
            Height          =   330
            Left            =   11040
            Top             =   240
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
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
            Caption         =   ""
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
         Begin MSAdodcLib.Adodc datCCProvisaoINSS13Destino 
            Height          =   330
            Left            =   11040
            Top             =   480
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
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
            Caption         =   ""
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
         Begin VB.Label Label6 
            Caption         =   "C/C Origem:"
            Height          =   255
            Left            =   120
            TabIndex        =   54
            Top             =   360
            Width           =   975
         End
         Begin VB.Label Label5 
            Caption         =   "C/C Destino:"
            Height          =   255
            Left            =   6000
            TabIndex        =   53
            Top             =   360
            Width           =   975
         End
      End
      Begin VB.Frame frmProvisao 
         Caption         =   "13º"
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
         Left            =   240
         TabIndex        =   49
         Top             =   960
         Width           =   12135
         Begin VB.TextBox txtCCProvisao13Origem 
            Height          =   315
            Left            =   1080
            MaxLength       =   7
            TabIndex        =   1
            Top             =   300
            Width           =   555
         End
         Begin VB.TextBox txtCCProvisao13Destino 
            Height          =   315
            Left            =   7080
            MaxLength       =   7
            TabIndex        =   3
            Top             =   300
            Width           =   555
         End
         Begin MSDataListLib.DataCombo cboCCProvisao13Destino 
            Bindings        =   "FrmProvisaoFolhaPagamento.frx":06C9
            Height          =   315
            Left            =   7680
            TabIndex        =   4
            Top             =   300
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo cboCCProvisao13Origem 
            Bindings        =   "FrmProvisaoFolhaPagamento.frx":06EE
            Height          =   315
            Left            =   1680
            TabIndex        =   2
            Top             =   300
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin MSAdodcLib.Adodc datCCProvisao13Origem 
            Height          =   330
            Left            =   11040
            Top             =   240
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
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
            Caption         =   ""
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
         Begin MSAdodcLib.Adodc datCCProvisao13Destino 
            Height          =   330
            Left            =   11040
            Top             =   480
            Visible         =   0   'False
            Width           =   1200
            _ExtentX        =   2117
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
            Caption         =   ""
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
         Begin VB.Label lblProvisao13Destino 
            Caption         =   "C/C Destino:"
            Height          =   255
            Left            =   6000
            TabIndex        =   51
            Top             =   360
            Width           =   975
         End
         Begin VB.Label lblProvisao13Origem 
            Caption         =   "C/C Origem:"
            Height          =   255
            Left            =   120
            TabIndex        =   50
            Top             =   360
            Width           =   975
         End
      End
      Begin MSComCtl2.DTPicker dtpProvisao 
         Height          =   315
         Left            =   5640
         TabIndex        =   0
         Top             =   540
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MM/yyyy"
         Format          =   153681923
         CurrentDate     =   37460
      End
      Begin TrueOleDBGrid70.TDBGrid tdbgDistribuicao 
         Height          =   7095
         Left            =   -74880
         TabIndex        =   48
         Top             =   420
         Width           =   12495
         _ExtentX        =   22040
         _ExtentY        =   12515
         _LayoutType     =   4
         _RowHeight      =   25
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Centro de Resultado"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Total"
         Columns(1).DataField=   ""
         Columns(1).NumberFormat=   "Standard"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   16
         Columns(2)._MaxComboItems=   5
         Columns(2).ValueItems(0)._DefaultItem=   0
         Columns(2).ValueItems(0).Value=   "1"
         Columns(2).ValueItems(0).Value.vt=   8
         Columns(2).ValueItems(0).DisplayValue=   "Simples"
         Columns(2).ValueItems(0).DisplayValue.vt=   8
         Columns(2).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(2).ValueItems(1)._DefaultItem=   0
         Columns(2).ValueItems(1).Value=   "2"
         Columns(2).ValueItems(1).Value.vt=   8
         Columns(2).ValueItems(1).DisplayValue=   "Simples"
         Columns(2).ValueItems(1).DisplayValue.vt=   8
         Columns(2).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(2).ValueItems(2)._DefaultItem=   0
         Columns(2).ValueItems(2).Value=   "3"
         Columns(2).ValueItems(2).Value.vt=   8
         Columns(2).ValueItems(2).DisplayValue=   "Composta"
         Columns(2).ValueItems(2).DisplayValue.vt=   8
         Columns(2).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
         Columns(2).ValueItems.Count=   3
         Columns(2).Caption=   "Provisão 13º"
         Columns(2).DataField=   ""
         Columns(2).NumberFormat=   "Standard"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "INSS 13º"
         Columns(3).DataField=   ""
         Columns(3).NumberFormat=   "Standard"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "FGTS Mês"
         Columns(4).DataField=   ""
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "FGTS 13º"
         Columns(5).DataField=   ""
         Columns(5).NumberFormat=   "Standard"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Multa FGTS 13º"
         Columns(6).DataField=   ""
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Prov. Férias"
         Columns(7).DataField=   ""
         Columns(7).NumberFormat=   "Standard"
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "INSS Férias"
         Columns(8).DataField=   ""
         Columns(8).NumberFormat=   "Standard"
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "FGTS Férias"
         Columns(9).DataField=   ""
         Columns(9).NumberFormat=   "Standard"
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   0
         Columns(10)._MaxComboItems=   5
         Columns(10).Caption=   "Multa FGTS Férias"
         Columns(10).DataField=   ""
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   0
         Columns(11)._MaxComboItems=   5
         Columns(11).Caption=   "Multa Sobre FGTS"
         Columns(11).DataField=   ""
         Columns(11).NumberFormat=   "Standard"
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(12)._VlistStyle=   0
         Columns(12)._MaxComboItems=   5
         Columns(12).Caption=   "Total CR"
         Columns(12).DataField=   ""
         Columns(12).NumberFormat=   "Standard"
         Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(13)._VlistStyle=   0
         Columns(13)._MaxComboItems=   5
         Columns(13).Caption=   "Código CR"
         Columns(13).DataField=   ""
         Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   14
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).Size  =   2
         Splits(0).Size.vt=   2
         Splits(0).RecordSelectors=   0   'False
         Splits(0).RecordSelectorWidth=   503
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0).ScrollBars=   0
         Splits(0).AllowColMove=   -1  'True
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=14"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=4419"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=4339"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=528"
         Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
         Splits(0)._ColumnProps(7)=   "Column(0).AllowFocus=0"
         Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(9)=   "Column(0)._MinWidth=113"
         Splits(0)._ColumnProps(10)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=20"
         Splits(0)._ColumnProps(15)=   "Column(1).Visible=0"
         Splits(0)._ColumnProps(16)=   "Column(1).WrapText=1"
         Splits(0)._ColumnProps(17)=   "Column(1).AllowFocus=0"
         Splits(0)._ColumnProps(18)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(19)=   "Column(2).Width=2461"
         Splits(0)._ColumnProps(20)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(2)._WidthInPix=2381"
         Splits(0)._ColumnProps(22)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(23)=   "Column(2)._ColStyle=528"
         Splits(0)._ColumnProps(24)=   "Column(2).Visible=0"
         Splits(0)._ColumnProps(25)=   "Column(2).WrapText=1"
         Splits(0)._ColumnProps(26)=   "Column(2).AllowFocus=0"
         Splits(0)._ColumnProps(27)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(28)=   "Column(3).Width=2461"
         Splits(0)._ColumnProps(29)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(30)=   "Column(3)._WidthInPix=2381"
         Splits(0)._ColumnProps(31)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(32)=   "Column(3)._ColStyle=532"
         Splits(0)._ColumnProps(33)=   "Column(3).Visible=0"
         Splits(0)._ColumnProps(34)=   "Column(3).WrapText=1"
         Splits(0)._ColumnProps(35)=   "Column(3).AllowFocus=0"
         Splits(0)._ColumnProps(36)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(37)=   "Column(3)._MinWidth=29"
         Splits(0)._ColumnProps(38)=   "Column(4).Width=2725"
         Splits(0)._ColumnProps(39)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(40)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(41)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(42)=   "Column(4)._ColStyle=20"
         Splits(0)._ColumnProps(43)=   "Column(4).Visible=0"
         Splits(0)._ColumnProps(44)=   "Column(4).WrapText=1"
         Splits(0)._ColumnProps(45)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(46)=   "Column(5).Width=2461"
         Splits(0)._ColumnProps(47)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(48)=   "Column(5)._WidthInPix=2381"
         Splits(0)._ColumnProps(49)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(50)=   "Column(5)._ColStyle=528"
         Splits(0)._ColumnProps(51)=   "Column(5).Visible=0"
         Splits(0)._ColumnProps(52)=   "Column(5).WrapText=1"
         Splits(0)._ColumnProps(53)=   "Column(5).AllowFocus=0"
         Splits(0)._ColumnProps(54)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(55)=   "Column(6).Width=2725"
         Splits(0)._ColumnProps(56)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(57)=   "Column(6)._WidthInPix=2646"
         Splits(0)._ColumnProps(58)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(59)=   "Column(6)._ColStyle=20"
         Splits(0)._ColumnProps(60)=   "Column(6).Visible=0"
         Splits(0)._ColumnProps(61)=   "Column(6).WrapText=1"
         Splits(0)._ColumnProps(62)=   "Column(6).Order=7"
         Splits(0)._ColumnProps(63)=   "Column(6)._MinWidth=123792704"
         Splits(0)._ColumnProps(64)=   "Column(7).Width=2461"
         Splits(0)._ColumnProps(65)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(66)=   "Column(7)._WidthInPix=2381"
         Splits(0)._ColumnProps(67)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(68)=   "Column(7)._ColStyle=20"
         Splits(0)._ColumnProps(69)=   "Column(7).Visible=0"
         Splits(0)._ColumnProps(70)=   "Column(7).WrapText=1"
         Splits(0)._ColumnProps(71)=   "Column(7).Order=8"
         Splits(0)._ColumnProps(72)=   "Column(7)._MinWidth=123792704"
         Splits(0)._ColumnProps(73)=   "Column(8).Width=2461"
         Splits(0)._ColumnProps(74)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(75)=   "Column(8)._WidthInPix=2381"
         Splits(0)._ColumnProps(76)=   "Column(8)._EditAlways=0"
         Splits(0)._ColumnProps(77)=   "Column(8)._ColStyle=20"
         Splits(0)._ColumnProps(78)=   "Column(8).Visible=0"
         Splits(0)._ColumnProps(79)=   "Column(8).WrapText=1"
         Splits(0)._ColumnProps(80)=   "Column(8).Order=9"
         Splits(0)._ColumnProps(81)=   "Column(8)._MinWidth=123789712"
         Splits(0)._ColumnProps(82)=   "Column(9).Width=2461"
         Splits(0)._ColumnProps(83)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(84)=   "Column(9)._WidthInPix=2381"
         Splits(0)._ColumnProps(85)=   "Column(9)._EditAlways=0"
         Splits(0)._ColumnProps(86)=   "Column(9)._ColStyle=20"
         Splits(0)._ColumnProps(87)=   "Column(9).Visible=0"
         Splits(0)._ColumnProps(88)=   "Column(9).WrapText=1"
         Splits(0)._ColumnProps(89)=   "Column(9).Order=10"
         Splits(0)._ColumnProps(90)=   "Column(9)._MinWidth=123791712"
         Splits(0)._ColumnProps(91)=   "Column(10).Width=2725"
         Splits(0)._ColumnProps(92)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(93)=   "Column(10)._WidthInPix=2646"
         Splits(0)._ColumnProps(94)=   "Column(10)._EditAlways=0"
         Splits(0)._ColumnProps(95)=   "Column(10)._ColStyle=20"
         Splits(0)._ColumnProps(96)=   "Column(10).Visible=0"
         Splits(0)._ColumnProps(97)=   "Column(10).WrapText=1"
         Splits(0)._ColumnProps(98)=   "Column(10).Order=11"
         Splits(0)._ColumnProps(99)=   "Column(10)._MinWidth=223344224"
         Splits(0)._ColumnProps(100)=   "Column(11).Width=2461"
         Splits(0)._ColumnProps(101)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(102)=   "Column(11)._WidthInPix=2381"
         Splits(0)._ColumnProps(103)=   "Column(11)._EditAlways=0"
         Splits(0)._ColumnProps(104)=   "Column(11)._ColStyle=530"
         Splits(0)._ColumnProps(105)=   "Column(11).Visible=0"
         Splits(0)._ColumnProps(106)=   "Column(11).WrapText=1"
         Splits(0)._ColumnProps(107)=   "Column(11).AllowFocus=0"
         Splits(0)._ColumnProps(108)=   "Column(11).Order=12"
         Splits(0)._ColumnProps(109)=   "Column(11)._MinWidth=223344224"
         Splits(0)._ColumnProps(110)=   "Column(12).Width=2461"
         Splits(0)._ColumnProps(111)=   "Column(12).DividerColor=0"
         Splits(0)._ColumnProps(112)=   "Column(12)._WidthInPix=2381"
         Splits(0)._ColumnProps(113)=   "Column(12)._EditAlways=0"
         Splits(0)._ColumnProps(114)=   "Column(12)._ColStyle=20"
         Splits(0)._ColumnProps(115)=   "Column(12).Visible=0"
         Splits(0)._ColumnProps(116)=   "Column(12).WrapText=1"
         Splits(0)._ColumnProps(117)=   "Column(12).Order=13"
         Splits(0)._ColumnProps(118)=   "Column(12)._MinWidth=123785488"
         Splits(0)._ColumnProps(119)=   "Column(13).Width=2725"
         Splits(0)._ColumnProps(120)=   "Column(13).DividerColor=0"
         Splits(0)._ColumnProps(121)=   "Column(13)._WidthInPix=2646"
         Splits(0)._ColumnProps(122)=   "Column(13)._EditAlways=0"
         Splits(0)._ColumnProps(123)=   "Column(13)._ColStyle=20"
         Splits(0)._ColumnProps(124)=   "Column(13).Visible=0"
         Splits(0)._ColumnProps(125)=   "Column(13).WrapText=1"
         Splits(0)._ColumnProps(126)=   "Column(13).Order=14"
         Splits(1)._UserFlags=   0
         Splits(1).ExtendRightColumn=   -1  'True
         Splits(1).MarqueeStyle=   3
         Splits(1).Size  =   4
         Splits(1).Size.vt=   2
         Splits(1).RecordSelectors=   0   'False
         Splits(1).RecordSelectorWidth=   503
         Splits(1)._SavedRecordSelectors=   0   'False
         Splits(1).ScrollBars=   1
         Splits(1).AllowColMove=   -1  'True
         Splits(1).DividerStyle=   2
         Splits(1).DividerColor=   12632256
         Splits(1).SpringMode=   0   'False
         Splits(1)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(1)._ColumnProps(0)=   "Columns.Count=14"
         Splits(1)._ColumnProps(1)=   "Column(0).Width=4419"
         Splits(1)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(1)._ColumnProps(3)=   "Column(0)._WidthInPix=4339"
         Splits(1)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(1)._ColumnProps(5)=   "Column(0)._ColStyle=528"
         Splits(1)._ColumnProps(6)=   "Column(0).Visible=0"
         Splits(1)._ColumnProps(7)=   "Column(0).WrapText=1"
         Splits(1)._ColumnProps(8)=   "Column(0).AllowFocus=0"
         Splits(1)._ColumnProps(9)=   "Column(0).Order=1"
         Splits(1)._ColumnProps(10)=   "Column(1).Width=2725"
         Splits(1)._ColumnProps(11)=   "Column(1).DividerColor=0"
         Splits(1)._ColumnProps(12)=   "Column(1)._WidthInPix=2646"
         Splits(1)._ColumnProps(13)=   "Column(1)._EditAlways=0"
         Splits(1)._ColumnProps(14)=   "Column(1)._ColStyle=530"
         Splits(1)._ColumnProps(15)=   "Column(1).WrapText=1"
         Splits(1)._ColumnProps(16)=   "Column(1).AllowFocus=0"
         Splits(1)._ColumnProps(17)=   "Column(1).Order=2"
         Splits(1)._ColumnProps(18)=   "Column(1)._MinWidth=104849504"
         Splits(1)._ColumnProps(19)=   "Column(2).Width=2461"
         Splits(1)._ColumnProps(20)=   "Column(2).DividerColor=0"
         Splits(1)._ColumnProps(21)=   "Column(2)._WidthInPix=2381"
         Splits(1)._ColumnProps(22)=   "Column(2)._EditAlways=0"
         Splits(1)._ColumnProps(23)=   "Column(2)._ColStyle=530"
         Splits(1)._ColumnProps(24)=   "Column(2).WrapText=1"
         Splits(1)._ColumnProps(25)=   "Column(2).AllowFocus=0"
         Splits(1)._ColumnProps(26)=   "Column(2).Order=3"
         Splits(1)._ColumnProps(27)=   "Column(2)._MinWidth=104849504"
         Splits(1)._ColumnProps(28)=   "Column(3).Width=2461"
         Splits(1)._ColumnProps(29)=   "Column(3).DividerColor=0"
         Splits(1)._ColumnProps(30)=   "Column(3)._WidthInPix=2381"
         Splits(1)._ColumnProps(31)=   "Column(3)._EditAlways=0"
         Splits(1)._ColumnProps(32)=   "Column(3)._ColStyle=530"
         Splits(1)._ColumnProps(33)=   "Column(3).WrapText=1"
         Splits(1)._ColumnProps(34)=   "Column(3).AllowFocus=0"
         Splits(1)._ColumnProps(35)=   "Column(3).Order=4"
         Splits(1)._ColumnProps(36)=   "Column(4).Width=2725"
         Splits(1)._ColumnProps(37)=   "Column(4).DividerColor=0"
         Splits(1)._ColumnProps(38)=   "Column(4)._WidthInPix=2646"
         Splits(1)._ColumnProps(39)=   "Column(4)._EditAlways=0"
         Splits(1)._ColumnProps(40)=   "Column(4)._ColStyle=530"
         Splits(1)._ColumnProps(41)=   "Column(4).WrapText=1"
         Splits(1)._ColumnProps(42)=   "Column(4).Order=5"
         Splits(1)._ColumnProps(43)=   "Column(5).Width=2461"
         Splits(1)._ColumnProps(44)=   "Column(5).DividerColor=0"
         Splits(1)._ColumnProps(45)=   "Column(5)._WidthInPix=2381"
         Splits(1)._ColumnProps(46)=   "Column(5)._EditAlways=0"
         Splits(1)._ColumnProps(47)=   "Column(5)._ColStyle=530"
         Splits(1)._ColumnProps(48)=   "Column(5).WrapText=1"
         Splits(1)._ColumnProps(49)=   "Column(5).AllowFocus=0"
         Splits(1)._ColumnProps(50)=   "Column(5).Order=6"
         Splits(1)._ColumnProps(51)=   "Column(6).Width=2725"
         Splits(1)._ColumnProps(52)=   "Column(6).DividerColor=0"
         Splits(1)._ColumnProps(53)=   "Column(6)._WidthInPix=2646"
         Splits(1)._ColumnProps(54)=   "Column(6)._EditAlways=0"
         Splits(1)._ColumnProps(55)=   "Column(6)._ColStyle=18"
         Splits(1)._ColumnProps(56)=   "Column(6).WrapText=1"
         Splits(1)._ColumnProps(57)=   "Column(6).Order=7"
         Splits(1)._ColumnProps(58)=   "Column(7).Width=2461"
         Splits(1)._ColumnProps(59)=   "Column(7).DividerColor=0"
         Splits(1)._ColumnProps(60)=   "Column(7)._WidthInPix=2381"
         Splits(1)._ColumnProps(61)=   "Column(7)._EditAlways=0"
         Splits(1)._ColumnProps(62)=   "Column(7)._ColStyle=18"
         Splits(1)._ColumnProps(63)=   "Column(7).WrapText=1"
         Splits(1)._ColumnProps(64)=   "Column(7).Order=8"
         Splits(1)._ColumnProps(65)=   "Column(8).Width=2461"
         Splits(1)._ColumnProps(66)=   "Column(8).DividerColor=0"
         Splits(1)._ColumnProps(67)=   "Column(8)._WidthInPix=2381"
         Splits(1)._ColumnProps(68)=   "Column(8)._EditAlways=0"
         Splits(1)._ColumnProps(69)=   "Column(8)._ColStyle=18"
         Splits(1)._ColumnProps(70)=   "Column(8).WrapText=1"
         Splits(1)._ColumnProps(71)=   "Column(8).Order=9"
         Splits(1)._ColumnProps(72)=   "Column(9).Width=2461"
         Splits(1)._ColumnProps(73)=   "Column(9).DividerColor=0"
         Splits(1)._ColumnProps(74)=   "Column(9)._WidthInPix=2381"
         Splits(1)._ColumnProps(75)=   "Column(9)._EditAlways=0"
         Splits(1)._ColumnProps(76)=   "Column(9)._ColStyle=18"
         Splits(1)._ColumnProps(77)=   "Column(9).WrapText=1"
         Splits(1)._ColumnProps(78)=   "Column(9).Order=10"
         Splits(1)._ColumnProps(79)=   "Column(10).Width=2725"
         Splits(1)._ColumnProps(80)=   "Column(10).DividerColor=0"
         Splits(1)._ColumnProps(81)=   "Column(10)._WidthInPix=2646"
         Splits(1)._ColumnProps(82)=   "Column(10)._EditAlways=0"
         Splits(1)._ColumnProps(83)=   "Column(10)._ColStyle=18"
         Splits(1)._ColumnProps(84)=   "Column(10).WrapText=1"
         Splits(1)._ColumnProps(85)=   "Column(10).Order=11"
         Splits(1)._ColumnProps(86)=   "Column(11).Width=2461"
         Splits(1)._ColumnProps(87)=   "Column(11).DividerColor=0"
         Splits(1)._ColumnProps(88)=   "Column(11)._WidthInPix=2381"
         Splits(1)._ColumnProps(89)=   "Column(11)._EditAlways=0"
         Splits(1)._ColumnProps(90)=   "Column(11)._ColStyle=530"
         Splits(1)._ColumnProps(91)=   "Column(11).WrapText=1"
         Splits(1)._ColumnProps(92)=   "Column(11).AllowFocus=0"
         Splits(1)._ColumnProps(93)=   "Column(11).Order=12"
         Splits(1)._ColumnProps(94)=   "Column(12).Width=2461"
         Splits(1)._ColumnProps(95)=   "Column(12).DividerColor=0"
         Splits(1)._ColumnProps(96)=   "Column(12)._WidthInPix=2381"
         Splits(1)._ColumnProps(97)=   "Column(12)._EditAlways=0"
         Splits(1)._ColumnProps(98)=   "Column(12)._ColStyle=18"
         Splits(1)._ColumnProps(99)=   "Column(12).Visible=0"
         Splits(1)._ColumnProps(100)=   "Column(12).WrapText=1"
         Splits(1)._ColumnProps(101)=   "Column(12).Order=13"
         Splits(1)._ColumnProps(102)=   "Column(12)._MinWidth=223221360"
         Splits(1)._ColumnProps(103)=   "Column(13).Width=2725"
         Splits(1)._ColumnProps(104)=   "Column(13).DividerColor=0"
         Splits(1)._ColumnProps(105)=   "Column(13)._WidthInPix=2646"
         Splits(1)._ColumnProps(106)=   "Column(13)._EditAlways=0"
         Splits(1)._ColumnProps(107)=   "Column(13)._ColStyle=20"
         Splits(1)._ColumnProps(108)=   "Column(13).Visible=0"
         Splits(1)._ColumnProps(109)=   "Column(13).WrapText=1"
         Splits(1)._ColumnProps(110)=   "Column(13).Order=14"
         Splits(1)._ColumnProps(111)=   "Column(13)._MinWidth=-1"
         Splits(2)._UserFlags=   0
         Splits(2).ExtendRightColumn=   -1  'True
         Splits(2).MarqueeStyle=   3
         Splits(2).RecordSelectors=   0   'False
         Splits(2).RecordSelectorWidth=   503
         Splits(2)._SavedRecordSelectors=   0   'False
         Splits(2).ScrollBars=   2
         Splits(2).AllowColMove=   -1  'True
         Splits(2).FetchRowStyle=   -1  'True
         Splits(2).DividerStyle=   2
         Splits(2).DividerColor=   12632256
         Splits(2).SpringMode=   0   'False
         Splits(2)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(2)._ColumnProps(0)=   "Columns.Count=14"
         Splits(2)._ColumnProps(1)=   "Column(0).Width=4419"
         Splits(2)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(2)._ColumnProps(3)=   "Column(0)._WidthInPix=4339"
         Splits(2)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(2)._ColumnProps(5)=   "Column(0)._ColStyle=528"
         Splits(2)._ColumnProps(6)=   "Column(0).Visible=0"
         Splits(2)._ColumnProps(7)=   "Column(0).WrapText=1"
         Splits(2)._ColumnProps(8)=   "Column(0).AllowFocus=0"
         Splits(2)._ColumnProps(9)=   "Column(0).Order=1"
         Splits(2)._ColumnProps(10)=   "Column(0)._MinWidth=17"
         Splits(2)._ColumnProps(11)=   "Column(1).Width=2725"
         Splits(2)._ColumnProps(12)=   "Column(1).DividerColor=0"
         Splits(2)._ColumnProps(13)=   "Column(1)._WidthInPix=2646"
         Splits(2)._ColumnProps(14)=   "Column(1)._EditAlways=0"
         Splits(2)._ColumnProps(15)=   "Column(1)._ColStyle=20"
         Splits(2)._ColumnProps(16)=   "Column(1).Visible=0"
         Splits(2)._ColumnProps(17)=   "Column(1).WrapText=1"
         Splits(2)._ColumnProps(18)=   "Column(1).AllowFocus=0"
         Splits(2)._ColumnProps(19)=   "Column(1).Order=2"
         Splits(2)._ColumnProps(20)=   "Column(1)._MinWidth=223089776"
         Splits(2)._ColumnProps(21)=   "Column(2).Width=2461"
         Splits(2)._ColumnProps(22)=   "Column(2).DividerColor=0"
         Splits(2)._ColumnProps(23)=   "Column(2)._WidthInPix=2381"
         Splits(2)._ColumnProps(24)=   "Column(2)._EditAlways=0"
         Splits(2)._ColumnProps(25)=   "Column(2)._ColStyle=528"
         Splits(2)._ColumnProps(26)=   "Column(2).Visible=0"
         Splits(2)._ColumnProps(27)=   "Column(2).WrapText=1"
         Splits(2)._ColumnProps(28)=   "Column(2).AllowFocus=0"
         Splits(2)._ColumnProps(29)=   "Column(2).Order=3"
         Splits(2)._ColumnProps(30)=   "Column(2)._MinWidth=223089776"
         Splits(2)._ColumnProps(31)=   "Column(3).Width=2461"
         Splits(2)._ColumnProps(32)=   "Column(3).DividerColor=0"
         Splits(2)._ColumnProps(33)=   "Column(3)._WidthInPix=2381"
         Splits(2)._ColumnProps(34)=   "Column(3)._EditAlways=0"
         Splits(2)._ColumnProps(35)=   "Column(3)._ColStyle=532"
         Splits(2)._ColumnProps(36)=   "Column(3).Visible=0"
         Splits(2)._ColumnProps(37)=   "Column(3).WrapText=1"
         Splits(2)._ColumnProps(38)=   "Column(3).AllowFocus=0"
         Splits(2)._ColumnProps(39)=   "Column(3).Order=4"
         Splits(2)._ColumnProps(40)=   "Column(3)._MinWidth=218103808"
         Splits(2)._ColumnProps(41)=   "Column(4).Width=2725"
         Splits(2)._ColumnProps(42)=   "Column(4).DividerColor=0"
         Splits(2)._ColumnProps(43)=   "Column(4)._WidthInPix=2646"
         Splits(2)._ColumnProps(44)=   "Column(4)._EditAlways=0"
         Splits(2)._ColumnProps(45)=   "Column(4)._ColStyle=20"
         Splits(2)._ColumnProps(46)=   "Column(4).Visible=0"
         Splits(2)._ColumnProps(47)=   "Column(4).WrapText=1"
         Splits(2)._ColumnProps(48)=   "Column(4).Order=5"
         Splits(2)._ColumnProps(49)=   "Column(4)._MinWidth=129"
         Splits(2)._ColumnProps(50)=   "Column(5).Width=2461"
         Splits(2)._ColumnProps(51)=   "Column(5).DividerColor=0"
         Splits(2)._ColumnProps(52)=   "Column(5)._WidthInPix=2381"
         Splits(2)._ColumnProps(53)=   "Column(5)._EditAlways=0"
         Splits(2)._ColumnProps(54)=   "Column(5)._ColStyle=528"
         Splits(2)._ColumnProps(55)=   "Column(5).Visible=0"
         Splits(2)._ColumnProps(56)=   "Column(5).WrapText=1"
         Splits(2)._ColumnProps(57)=   "Column(5).AllowFocus=0"
         Splits(2)._ColumnProps(58)=   "Column(5).Order=6"
         Splits(2)._ColumnProps(59)=   "Column(5)._MinWidth=129"
         Splits(2)._ColumnProps(60)=   "Column(6).Width=2725"
         Splits(2)._ColumnProps(61)=   "Column(6).DividerColor=0"
         Splits(2)._ColumnProps(62)=   "Column(6)._WidthInPix=2646"
         Splits(2)._ColumnProps(63)=   "Column(6)._EditAlways=0"
         Splits(2)._ColumnProps(64)=   "Column(6)._ColStyle=20"
         Splits(2)._ColumnProps(65)=   "Column(6).Visible=0"
         Splits(2)._ColumnProps(66)=   "Column(6).WrapText=1"
         Splits(2)._ColumnProps(67)=   "Column(6).Order=7"
         Splits(2)._ColumnProps(68)=   "Column(6)._MinWidth=223265248"
         Splits(2)._ColumnProps(69)=   "Column(7).Width=2461"
         Splits(2)._ColumnProps(70)=   "Column(7).DividerColor=0"
         Splits(2)._ColumnProps(71)=   "Column(7)._WidthInPix=2381"
         Splits(2)._ColumnProps(72)=   "Column(7)._EditAlways=0"
         Splits(2)._ColumnProps(73)=   "Column(7)._ColStyle=20"
         Splits(2)._ColumnProps(74)=   "Column(7).Visible=0"
         Splits(2)._ColumnProps(75)=   "Column(7).WrapText=1"
         Splits(2)._ColumnProps(76)=   "Column(7).Order=8"
         Splits(2)._ColumnProps(77)=   "Column(7)._MinWidth=223265248"
         Splits(2)._ColumnProps(78)=   "Column(8).Width=2461"
         Splits(2)._ColumnProps(79)=   "Column(8).DividerColor=0"
         Splits(2)._ColumnProps(80)=   "Column(8)._WidthInPix=2381"
         Splits(2)._ColumnProps(81)=   "Column(8)._EditAlways=0"
         Splits(2)._ColumnProps(82)=   "Column(8)._ColStyle=20"
         Splits(2)._ColumnProps(83)=   "Column(8).Visible=0"
         Splits(2)._ColumnProps(84)=   "Column(8).WrapText=1"
         Splits(2)._ColumnProps(85)=   "Column(8).Order=9"
         Splits(2)._ColumnProps(86)=   "Column(8)._MinWidth=223266384"
         Splits(2)._ColumnProps(87)=   "Column(9).Width=2461"
         Splits(2)._ColumnProps(88)=   "Column(9).DividerColor=0"
         Splits(2)._ColumnProps(89)=   "Column(9)._WidthInPix=2381"
         Splits(2)._ColumnProps(90)=   "Column(9)._EditAlways=0"
         Splits(2)._ColumnProps(91)=   "Column(9)._ColStyle=20"
         Splits(2)._ColumnProps(92)=   "Column(9).Visible=0"
         Splits(2)._ColumnProps(93)=   "Column(9).WrapText=1"
         Splits(2)._ColumnProps(94)=   "Column(9).Order=10"
         Splits(2)._ColumnProps(95)=   "Column(9)._MinWidth=223334096"
         Splits(2)._ColumnProps(96)=   "Column(10).Width=2725"
         Splits(2)._ColumnProps(97)=   "Column(10).DividerColor=0"
         Splits(2)._ColumnProps(98)=   "Column(10)._WidthInPix=2646"
         Splits(2)._ColumnProps(99)=   "Column(10)._EditAlways=0"
         Splits(2)._ColumnProps(100)=   "Column(10)._ColStyle=20"
         Splits(2)._ColumnProps(101)=   "Column(10).Visible=0"
         Splits(2)._ColumnProps(102)=   "Column(10).WrapText=1"
         Splits(2)._ColumnProps(103)=   "Column(10).Order=11"
         Splits(2)._ColumnProps(104)=   "Column(10)._MinWidth=223344224"
         Splits(2)._ColumnProps(105)=   "Column(11).Width=2461"
         Splits(2)._ColumnProps(106)=   "Column(11).DividerColor=0"
         Splits(2)._ColumnProps(107)=   "Column(11)._WidthInPix=2381"
         Splits(2)._ColumnProps(108)=   "Column(11)._EditAlways=0"
         Splits(2)._ColumnProps(109)=   "Column(11)._ColStyle=530"
         Splits(2)._ColumnProps(110)=   "Column(11).Visible=0"
         Splits(2)._ColumnProps(111)=   "Column(11).WrapText=1"
         Splits(2)._ColumnProps(112)=   "Column(11).AllowFocus=0"
         Splits(2)._ColumnProps(113)=   "Column(11).Order=12"
         Splits(2)._ColumnProps(114)=   "Column(11)._MinWidth=223344224"
         Splits(2)._ColumnProps(115)=   "Column(12).Width=2461"
         Splits(2)._ColumnProps(116)=   "Column(12).DividerColor=0"
         Splits(2)._ColumnProps(117)=   "Column(12)._WidthInPix=2381"
         Splits(2)._ColumnProps(118)=   "Column(12)._EditAlways=0"
         Splits(2)._ColumnProps(119)=   "Column(12)._ColStyle=18"
         Splits(2)._ColumnProps(120)=   "Column(12).WrapText=1"
         Splits(2)._ColumnProps(121)=   "Column(12).Order=13"
         Splits(2)._ColumnProps(122)=   "Column(12)._MinWidth=223342432"
         Splits(2)._ColumnProps(123)=   "Column(13).Width=2725"
         Splits(2)._ColumnProps(124)=   "Column(13).DividerColor=0"
         Splits(2)._ColumnProps(125)=   "Column(13)._WidthInPix=2646"
         Splits(2)._ColumnProps(126)=   "Column(13)._EditAlways=0"
         Splits(2)._ColumnProps(127)=   "Column(13)._ColStyle=20"
         Splits(2)._ColumnProps(128)=   "Column(13).Visible=0"
         Splits(2)._ColumnProps(129)=   "Column(13).WrapText=1"
         Splits(2)._ColumnProps(130)=   "Column(13).Order=14"
         Splits(2)._ColumnProps(131)=   "Column(13)._MinWidth=-1"
         Splits.Count    =   3
         PrintInfos(0)._StateFlags=   3
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         ColumnFooters   =   -1  'True
         DataMode        =   4
         DefColWidth     =   0
         HeadLines       =   2
         FootLines       =   2
         MultipleLines   =   0
         CellTipsWidth   =   0
         MultiSelect     =   2
         DeadAreaBackColor=   12632256
         RowDividerColor =   12632256
         RowSubDividerColor=   12632256
         DirectionAfterEnter=   1
         MaxRows         =   250000
         ViewColumnCaptionWidth=   0
         ViewColumnWidth =   0
         _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
         _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
         _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
         _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
         _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
         _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=42,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(14)  =   ":id=3,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(15)  =   ":id=3,.fontname=MS Sans Serif"
         _StyleDefs(16)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(17)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
         _StyleDefs(18)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(19)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
         _StyleDefs(20)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
         _StyleDefs(21)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
         _StyleDefs(22)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
         _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
         _StyleDefs(24)  =   "Splits(0).Style:id=29,.parent=1,.valignment=2,.wraptext=-1"
         _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=128,.parent=4"
         _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=30,.parent=2"
         _StyleDefs(27)  =   "Splits(0).FooterStyle:id=31,.parent=3"
         _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=32,.parent=5"
         _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=124,.parent=6"
         _StyleDefs(30)  =   "Splits(0).EditorStyle:id=123,.parent=7"
         _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=125,.parent=8"
         _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=126,.parent=9"
         _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=127,.parent=10"
         _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=129,.parent=11"
         _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=130,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=134,.parent=29,.alignment=0"
         _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=131,.parent=30,.alignment=2"
         _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=132,.parent=31"
         _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=133,.parent=123"
         _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=302,.parent=29"
         _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=299,.parent=30"
         _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=300,.parent=31"
         _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=301,.parent=123"
         _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=138,.parent=29,.alignment=0"
         _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=135,.parent=30,.alignment=2"
         _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=136,.parent=31"
         _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=137,.parent=123"
         _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=142,.parent=29"
         _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=139,.parent=30,.alignment=2"
         _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=140,.parent=31"
         _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=141,.parent=123"
         _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=206,.parent=29"
         _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=203,.parent=30"
         _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=204,.parent=31"
         _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=205,.parent=123"
         _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=146,.parent=29,.alignment=0"
         _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=143,.parent=30,.alignment=2"
         _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=144,.parent=31"
         _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=145,.parent=123"
         _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=182,.parent=29"
         _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=179,.parent=30"
         _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=180,.parent=31"
         _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=181,.parent=123"
         _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=150,.parent=29"
         _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=147,.parent=30"
         _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=148,.parent=31"
         _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=149,.parent=123"
         _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=154,.parent=29"
         _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=151,.parent=30"
         _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=152,.parent=31"
         _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=153,.parent=123"
         _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=158,.parent=29"
         _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=155,.parent=30"
         _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=156,.parent=31"
         _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=157,.parent=123"
         _StyleDefs(76)  =   "Splits(0).Columns(10).Style:id=194,.parent=29"
         _StyleDefs(77)  =   "Splits(0).Columns(10).HeadingStyle:id=191,.parent=30"
         _StyleDefs(78)  =   "Splits(0).Columns(10).FooterStyle:id=192,.parent=31"
         _StyleDefs(79)  =   "Splits(0).Columns(10).EditorStyle:id=193,.parent=123"
         _StyleDefs(80)  =   "Splits(0).Columns(11).Style:id=162,.parent=29,.alignment=1"
         _StyleDefs(81)  =   "Splits(0).Columns(11).HeadingStyle:id=159,.parent=30,.alignment=2"
         _StyleDefs(82)  =   "Splits(0).Columns(11).FooterStyle:id=160,.parent=31"
         _StyleDefs(83)  =   "Splits(0).Columns(11).EditorStyle:id=161,.parent=123"
         _StyleDefs(84)  =   "Splits(0).Columns(12).Style:id=166,.parent=29"
         _StyleDefs(85)  =   "Splits(0).Columns(12).HeadingStyle:id=163,.parent=30"
         _StyleDefs(86)  =   "Splits(0).Columns(12).FooterStyle:id=164,.parent=31"
         _StyleDefs(87)  =   "Splits(0).Columns(12).EditorStyle:id=165,.parent=123"
         _StyleDefs(88)  =   "Splits(0).Columns(13).Style:id=170,.parent=29"
         _StyleDefs(89)  =   "Splits(0).Columns(13).HeadingStyle:id=167,.parent=30"
         _StyleDefs(90)  =   "Splits(0).Columns(13).FooterStyle:id=168,.parent=31"
         _StyleDefs(91)  =   "Splits(0).Columns(13).EditorStyle:id=169,.parent=123"
         _StyleDefs(92)  =   "Splits(1).Style:id=13,.parent=1,.valignment=2,.wraptext=-1"
         _StyleDefs(93)  =   "Splits(1).CaptionStyle:id=22,.parent=4"
         _StyleDefs(94)  =   "Splits(1).HeadingStyle:id=14,.parent=2"
         _StyleDefs(95)  =   "Splits(1).FooterStyle:id=15,.parent=3"
         _StyleDefs(96)  =   "Splits(1).InactiveStyle:id=16,.parent=5"
         _StyleDefs(97)  =   "Splits(1).SelectedStyle:id=18,.parent=6"
         _StyleDefs(98)  =   "Splits(1).EditorStyle:id=17,.parent=7"
         _StyleDefs(99)  =   "Splits(1).HighlightRowStyle:id=19,.parent=8"
         _StyleDefs(100) =   "Splits(1).EvenRowStyle:id=20,.parent=9"
         _StyleDefs(101) =   "Splits(1).OddRowStyle:id=21,.parent=10"
         _StyleDefs(102) =   "Splits(1).RecordSelectorStyle:id=23,.parent=11"
         _StyleDefs(103) =   "Splits(1).FilterBarStyle:id=24,.parent=12"
         _StyleDefs(104) =   "Splits(1).Columns(0).Style:id=28,.parent=13,.alignment=0"
         _StyleDefs(105) =   "Splits(1).Columns(0).HeadingStyle:id=25,.parent=14,.alignment=2"
         _StyleDefs(106) =   "Splits(1).Columns(0).FooterStyle:id=26,.parent=15,.namedParent=35"
         _StyleDefs(107) =   "Splits(1).Columns(0).EditorStyle:id=27,.parent=17"
         _StyleDefs(108) =   "Splits(1).Columns(1).Style:id=306,.parent=13,.alignment=1"
         _StyleDefs(109) =   "Splits(1).Columns(1).HeadingStyle:id=303,.parent=14,.alignment=2"
         _StyleDefs(110) =   "Splits(1).Columns(1).FooterStyle:id=304,.parent=15,.valignment=2,.bold=-1"
         _StyleDefs(111) =   ":id=304,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(112) =   ":id=304,.fontname=MS Sans Serif"
         _StyleDefs(113) =   "Splits(1).Columns(1).EditorStyle:id=305,.parent=17"
         _StyleDefs(114) =   "Splits(1).Columns(2).Style:id=54,.parent=13,.alignment=1"
         _StyleDefs(115) =   "Splits(1).Columns(2).HeadingStyle:id=51,.parent=14,.alignment=2"
         _StyleDefs(116) =   "Splits(1).Columns(2).FooterStyle:id=52,.parent=15,.namedParent=35"
         _StyleDefs(117) =   "Splits(1).Columns(2).EditorStyle:id=53,.parent=17"
         _StyleDefs(118) =   "Splits(1).Columns(3).Style:id=58,.parent=13,.alignment=1"
         _StyleDefs(119) =   "Splits(1).Columns(3).HeadingStyle:id=55,.parent=14,.alignment=2"
         _StyleDefs(120) =   "Splits(1).Columns(3).FooterStyle:id=56,.parent=15,.namedParent=35"
         _StyleDefs(121) =   "Splits(1).Columns(3).EditorStyle:id=57,.parent=17"
         _StyleDefs(122) =   "Splits(1).Columns(4).Style:id=210,.parent=13,.alignment=1"
         _StyleDefs(123) =   "Splits(1).Columns(4).HeadingStyle:id=207,.parent=14,.alignment=2"
         _StyleDefs(124) =   "Splits(1).Columns(4).FooterStyle:id=208,.parent=15,.namedParent=35"
         _StyleDefs(125) =   "Splits(1).Columns(4).EditorStyle:id=209,.parent=17"
         _StyleDefs(126) =   "Splits(1).Columns(5).Style:id=46,.parent=13,.alignment=1"
         _StyleDefs(127) =   "Splits(1).Columns(5).HeadingStyle:id=43,.parent=14,.alignment=2"
         _StyleDefs(128) =   "Splits(1).Columns(5).FooterStyle:id=44,.parent=15,.namedParent=35"
         _StyleDefs(129) =   "Splits(1).Columns(5).EditorStyle:id=45,.parent=17"
         _StyleDefs(130) =   "Splits(1).Columns(6).Style:id=186,.parent=13,.alignment=1"
         _StyleDefs(131) =   "Splits(1).Columns(6).HeadingStyle:id=183,.parent=14"
         _StyleDefs(132) =   "Splits(1).Columns(6).FooterStyle:id=184,.parent=15,.namedParent=35"
         _StyleDefs(133) =   "Splits(1).Columns(6).EditorStyle:id=185,.parent=17"
         _StyleDefs(134) =   "Splits(1).Columns(7).Style:id=62,.parent=13,.alignment=1"
         _StyleDefs(135) =   "Splits(1).Columns(7).HeadingStyle:id=59,.parent=14"
         _StyleDefs(136) =   "Splits(1).Columns(7).FooterStyle:id=60,.parent=15,.namedParent=35"
         _StyleDefs(137) =   "Splits(1).Columns(7).EditorStyle:id=61,.parent=17"
         _StyleDefs(138) =   "Splits(1).Columns(8).Style:id=66,.parent=13,.alignment=1"
         _StyleDefs(139) =   "Splits(1).Columns(8).HeadingStyle:id=63,.parent=14"
         _StyleDefs(140) =   "Splits(1).Columns(8).FooterStyle:id=64,.parent=15,.namedParent=35"
         _StyleDefs(141) =   "Splits(1).Columns(8).EditorStyle:id=65,.parent=17"
         _StyleDefs(142) =   "Splits(1).Columns(9).Style:id=70,.parent=13,.alignment=1"
         _StyleDefs(143) =   "Splits(1).Columns(9).HeadingStyle:id=67,.parent=14"
         _StyleDefs(144) =   "Splits(1).Columns(9).FooterStyle:id=68,.parent=15,.namedParent=35"
         _StyleDefs(145) =   "Splits(1).Columns(9).EditorStyle:id=69,.parent=17"
         _StyleDefs(146) =   "Splits(1).Columns(10).Style:id=198,.parent=13,.alignment=1"
         _StyleDefs(147) =   "Splits(1).Columns(10).HeadingStyle:id=195,.parent=14"
         _StyleDefs(148) =   "Splits(1).Columns(10).FooterStyle:id=196,.parent=15,.namedParent=35"
         _StyleDefs(149) =   "Splits(1).Columns(10).EditorStyle:id=197,.parent=17"
         _StyleDefs(150) =   "Splits(1).Columns(11).Style:id=50,.parent=13,.alignment=1"
         _StyleDefs(151) =   "Splits(1).Columns(11).HeadingStyle:id=47,.parent=14,.alignment=2"
         _StyleDefs(152) =   "Splits(1).Columns(11).FooterStyle:id=48,.parent=15,.namedParent=35"
         _StyleDefs(153) =   "Splits(1).Columns(11).EditorStyle:id=49,.parent=17"
         _StyleDefs(154) =   "Splits(1).Columns(12).Style:id=74,.parent=13,.alignment=1"
         _StyleDefs(155) =   "Splits(1).Columns(12).HeadingStyle:id=71,.parent=14"
         _StyleDefs(156) =   "Splits(1).Columns(12).FooterStyle:id=72,.parent=15,.namedParent=35"
         _StyleDefs(157) =   "Splits(1).Columns(12).EditorStyle:id=73,.parent=17"
         _StyleDefs(158) =   "Splits(1).Columns(13).Style:id=174,.parent=13"
         _StyleDefs(159) =   "Splits(1).Columns(13).HeadingStyle:id=171,.parent=14"
         _StyleDefs(160) =   "Splits(1).Columns(13).FooterStyle:id=172,.parent=15"
         _StyleDefs(161) =   "Splits(1).Columns(13).EditorStyle:id=173,.parent=17"
         _StyleDefs(162) =   "Splits(2).Style:id=75,.parent=1,.valignment=2,.wraptext=-1"
         _StyleDefs(163) =   "Splits(2).CaptionStyle:id=84,.parent=4"
         _StyleDefs(164) =   "Splits(2).HeadingStyle:id=76,.parent=2"
         _StyleDefs(165) =   "Splits(2).FooterStyle:id=77,.parent=3"
         _StyleDefs(166) =   "Splits(2).InactiveStyle:id=78,.parent=5"
         _StyleDefs(167) =   "Splits(2).SelectedStyle:id=80,.parent=6"
         _StyleDefs(168) =   "Splits(2).EditorStyle:id=79,.parent=7"
         _StyleDefs(169) =   "Splits(2).HighlightRowStyle:id=81,.parent=8"
         _StyleDefs(170) =   "Splits(2).EvenRowStyle:id=82,.parent=9"
         _StyleDefs(171) =   "Splits(2).OddRowStyle:id=83,.parent=10"
         _StyleDefs(172) =   "Splits(2).RecordSelectorStyle:id=85,.parent=11"
         _StyleDefs(173) =   "Splits(2).FilterBarStyle:id=86,.parent=12"
         _StyleDefs(174) =   "Splits(2).Columns(0).Style:id=90,.parent=75,.alignment=0"
         _StyleDefs(175) =   "Splits(2).Columns(0).HeadingStyle:id=87,.parent=76,.alignment=2"
         _StyleDefs(176) =   "Splits(2).Columns(0).FooterStyle:id=88,.parent=77"
         _StyleDefs(177) =   "Splits(2).Columns(0).EditorStyle:id=89,.parent=79"
         _StyleDefs(178) =   "Splits(2).Columns(1).Style:id=310,.parent=75"
         _StyleDefs(179) =   "Splits(2).Columns(1).HeadingStyle:id=307,.parent=76"
         _StyleDefs(180) =   "Splits(2).Columns(1).FooterStyle:id=308,.parent=77"
         _StyleDefs(181) =   "Splits(2).Columns(1).EditorStyle:id=309,.parent=79"
         _StyleDefs(182) =   "Splits(2).Columns(2).Style:id=94,.parent=75,.alignment=0"
         _StyleDefs(183) =   "Splits(2).Columns(2).HeadingStyle:id=91,.parent=76,.alignment=2"
         _StyleDefs(184) =   "Splits(2).Columns(2).FooterStyle:id=92,.parent=77"
         _StyleDefs(185) =   "Splits(2).Columns(2).EditorStyle:id=93,.parent=79"
         _StyleDefs(186) =   "Splits(2).Columns(3).Style:id=98,.parent=75"
         _StyleDefs(187) =   "Splits(2).Columns(3).HeadingStyle:id=95,.parent=76,.alignment=2"
         _StyleDefs(188) =   "Splits(2).Columns(3).FooterStyle:id=96,.parent=77"
         _StyleDefs(189) =   "Splits(2).Columns(3).EditorStyle:id=97,.parent=79"
         _StyleDefs(190) =   "Splits(2).Columns(4).Style:id=214,.parent=75"
         _StyleDefs(191) =   "Splits(2).Columns(4).HeadingStyle:id=211,.parent=76"
         _StyleDefs(192) =   "Splits(2).Columns(4).FooterStyle:id=212,.parent=77"
         _StyleDefs(193) =   "Splits(2).Columns(4).EditorStyle:id=213,.parent=79"
         _StyleDefs(194) =   "Splits(2).Columns(5).Style:id=102,.parent=75,.alignment=0"
         _StyleDefs(195) =   "Splits(2).Columns(5).HeadingStyle:id=99,.parent=76,.alignment=2"
         _StyleDefs(196) =   "Splits(2).Columns(5).FooterStyle:id=100,.parent=77"
         _StyleDefs(197) =   "Splits(2).Columns(5).EditorStyle:id=101,.parent=79"
         _StyleDefs(198) =   "Splits(2).Columns(6).Style:id=190,.parent=75"
         _StyleDefs(199) =   "Splits(2).Columns(6).HeadingStyle:id=187,.parent=76"
         _StyleDefs(200) =   "Splits(2).Columns(6).FooterStyle:id=188,.parent=77"
         _StyleDefs(201) =   "Splits(2).Columns(6).EditorStyle:id=189,.parent=79"
         _StyleDefs(202) =   "Splits(2).Columns(7).Style:id=106,.parent=75"
         _StyleDefs(203) =   "Splits(2).Columns(7).HeadingStyle:id=103,.parent=76"
         _StyleDefs(204) =   "Splits(2).Columns(7).FooterStyle:id=104,.parent=77"
         _StyleDefs(205) =   "Splits(2).Columns(7).EditorStyle:id=105,.parent=79"
         _StyleDefs(206) =   "Splits(2).Columns(8).Style:id=110,.parent=75"
         _StyleDefs(207) =   "Splits(2).Columns(8).HeadingStyle:id=107,.parent=76"
         _StyleDefs(208) =   "Splits(2).Columns(8).FooterStyle:id=108,.parent=77"
         _StyleDefs(209) =   "Splits(2).Columns(8).EditorStyle:id=109,.parent=79"
         _StyleDefs(210) =   "Splits(2).Columns(9).Style:id=114,.parent=75"
         _StyleDefs(211) =   "Splits(2).Columns(9).HeadingStyle:id=111,.parent=76"
         _StyleDefs(212) =   "Splits(2).Columns(9).FooterStyle:id=112,.parent=77"
         _StyleDefs(213) =   "Splits(2).Columns(9).EditorStyle:id=113,.parent=79"
         _StyleDefs(214) =   "Splits(2).Columns(10).Style:id=202,.parent=75"
         _StyleDefs(215) =   "Splits(2).Columns(10).HeadingStyle:id=199,.parent=76"
         _StyleDefs(216) =   "Splits(2).Columns(10).FooterStyle:id=200,.parent=77"
         _StyleDefs(217) =   "Splits(2).Columns(10).EditorStyle:id=201,.parent=79"
         _StyleDefs(218) =   "Splits(2).Columns(11).Style:id=118,.parent=75,.alignment=1"
         _StyleDefs(219) =   "Splits(2).Columns(11).HeadingStyle:id=115,.parent=76,.alignment=2"
         _StyleDefs(220) =   "Splits(2).Columns(11).FooterStyle:id=116,.parent=77"
         _StyleDefs(221) =   "Splits(2).Columns(11).EditorStyle:id=117,.parent=79"
         _StyleDefs(222) =   "Splits(2).Columns(12).Style:id=122,.parent=75,.alignment=1,.bold=-1"
         _StyleDefs(223) =   ":id=122,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(224) =   ":id=122,.fontname=MS Sans Serif"
         _StyleDefs(225) =   "Splits(2).Columns(12).HeadingStyle:id=119,.parent=76"
         _StyleDefs(226) =   "Splits(2).Columns(12).FooterStyle:id=120,.parent=77,.namedParent=35"
         _StyleDefs(227) =   "Splits(2).Columns(12).EditorStyle:id=121,.parent=79"
         _StyleDefs(228) =   "Splits(2).Columns(13).Style:id=178,.parent=75"
         _StyleDefs(229) =   "Splits(2).Columns(13).HeadingStyle:id=175,.parent=76"
         _StyleDefs(230) =   "Splits(2).Columns(13).FooterStyle:id=176,.parent=77"
         _StyleDefs(231) =   "Splits(2).Columns(13).EditorStyle:id=177,.parent=79"
         _StyleDefs(232) =   "Named:id=33:Normal"
         _StyleDefs(233) =   ":id=33,.parent=0"
         _StyleDefs(234) =   "Named:id=34:Heading"
         _StyleDefs(235) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(236) =   ":id=34,.wraptext=-1"
         _StyleDefs(237) =   "Named:id=35:Footing"
         _StyleDefs(238) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H80000005&,.fgcolor=&H80000012&"
         _StyleDefs(239) =   ":id=35,.bold=-1,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(240) =   ":id=35,.fontname=MS Sans Serif"
         _StyleDefs(241) =   "Named:id=36:Selected"
         _StyleDefs(242) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(243) =   "Named:id=37:Caption"
         _StyleDefs(244) =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(245) =   "Named:id=38:HighlightRow"
         _StyleDefs(246) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(247) =   "Named:id=39:EvenRow"
         _StyleDefs(248) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(249) =   "Named:id=40:OddRow"
         _StyleDefs(250) =   ":id=40,.parent=33"
         _StyleDefs(251) =   "Named:id=41:RecordSelector"
         _StyleDefs(252) =   ":id=41,.parent=34"
         _StyleDefs(253) =   "Named:id=42:FilterBar"
         _StyleDefs(254) =   ":id=42,.parent=33"
      End
      Begin MSAdodcLib.Adodc adoINSSFaturamento 
         Height          =   375
         Left            =   -74280
         Top             =   7620
         Visible         =   0   'False
         Width           =   3495
         _ExtentX        =   6165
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
         Caption         =   ""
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
      Begin TrueOleDBGrid70.TDBGrid tdbgINSSFaturamento 
         Height          =   7095
         Left            =   -74880
         TabIndex        =   90
         Top             =   420
         Width           =   12495
         _ExtentX        =   22040
         _ExtentY        =   12515
         _LayoutType     =   4
         _RowHeight      =   25
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Centro de Resultado"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Base Salários"
         Columns(1).DataField=   ""
         Columns(1).NumberFormat=   "Standard"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Faturamento"
         Columns(2).DataField=   ""
         Columns(2).NumberFormat=   "Standard"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Valor Retido"
         Columns(3).DataField=   ""
         Columns(3).NumberFormat=   "Standard"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Retenção"
         Columns(4).DataField=   ""
         Columns(4).NumberFormat=   "Standard"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Provisão"
         Columns(5).DataField=   ""
         Columns(5).NumberFormat=   "Standard"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Codigo CR"
         Columns(6).DataField=   ""
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   7
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).Size  =   2
         Splits(0).Size.vt=   2
         Splits(0).RecordSelectors=   0   'False
         Splits(0).RecordSelectorWidth=   503
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0).AllowColMove=   -1  'True
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=7"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=7064"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=6985"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=528"
         Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
         Splits(0)._ColumnProps(7)=   "Column(0).AllowFocus=0"
         Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(9)=   "Column(0)._MinWidth=113"
         Splits(0)._ColumnProps(10)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=18"
         Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
         Splits(0)._ColumnProps(16)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(17)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(18)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(19)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(20)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(21)=   "Column(2)._ColStyle=18"
         Splits(0)._ColumnProps(22)=   "Column(2).WrapText=1"
         Splits(0)._ColumnProps(23)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(24)=   "Column(3).Width=2725"
         Splits(0)._ColumnProps(25)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(26)=   "Column(3)._WidthInPix=2646"
         Splits(0)._ColumnProps(27)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(28)=   "Column(3)._ColStyle=18"
         Splits(0)._ColumnProps(29)=   "Column(3).WrapText=1"
         Splits(0)._ColumnProps(30)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(31)=   "Column(3).AutoDropDown=1"
         Splits(0)._ColumnProps(32)=   "Column(3).ButtonText=1"
         Splits(0)._ColumnProps(33)=   "Column(4).Width=2725"
         Splits(0)._ColumnProps(34)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(35)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(36)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(37)=   "Column(4)._ColStyle=18"
         Splits(0)._ColumnProps(38)=   "Column(4).WrapText=1"
         Splits(0)._ColumnProps(39)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(40)=   "Column(5).Width=2725"
         Splits(0)._ColumnProps(41)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(42)=   "Column(5)._WidthInPix=2646"
         Splits(0)._ColumnProps(43)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(44)=   "Column(5)._ColStyle=18"
         Splits(0)._ColumnProps(45)=   "Column(5).WrapText=1"
         Splits(0)._ColumnProps(46)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(47)=   "Column(6).Width=2725"
         Splits(0)._ColumnProps(48)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(49)=   "Column(6)._WidthInPix=2646"
         Splits(0)._ColumnProps(50)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(51)=   "Column(6)._ColStyle=20"
         Splits(0)._ColumnProps(52)=   "Column(6).Visible=0"
         Splits(0)._ColumnProps(53)=   "Column(6).WrapText=1"
         Splits(0)._ColumnProps(54)=   "Column(6).Order=7"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   3
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         ColumnFooters   =   -1  'True
         DataMode        =   4
         DefColWidth     =   0
         HeadLines       =   2
         FootLines       =   2
         MultipleLines   =   0
         CellTipsWidth   =   0
         MultiSelect     =   2
         DeadAreaBackColor=   12632256
         RowDividerColor =   12632256
         RowSubDividerColor=   12632256
         DirectionAfterEnter=   1
         MaxRows         =   250000
         ViewColumnCaptionWidth=   0
         ViewColumnWidth =   0
         _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
         _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
         _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
         _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
         _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
         _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=42,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(14)  =   ":id=3,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(15)  =   ":id=3,.fontname=MS Sans Serif"
         _StyleDefs(16)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(17)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
         _StyleDefs(18)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(19)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
         _StyleDefs(20)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
         _StyleDefs(21)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
         _StyleDefs(22)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
         _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
         _StyleDefs(24)  =   "Splits(0).Style:id=29,.parent=1,.valignment=2,.wraptext=-1"
         _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=128,.parent=4"
         _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=30,.parent=2"
         _StyleDefs(27)  =   "Splits(0).FooterStyle:id=31,.parent=3"
         _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=32,.parent=5"
         _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=124,.parent=6"
         _StyleDefs(30)  =   "Splits(0).EditorStyle:id=123,.parent=7"
         _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=125,.parent=8"
         _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=126,.parent=9"
         _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=127,.parent=10"
         _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=129,.parent=11"
         _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=130,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=134,.parent=29,.alignment=0"
         _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=131,.parent=30,.alignment=2"
         _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=132,.parent=31,.bold=-1,.fontsize=825"
         _StyleDefs(39)  =   ":id=132,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(40)  =   ":id=132,.fontname=MS Sans Serif"
         _StyleDefs(41)  =   "Splits(0).Columns(0).EditorStyle:id=133,.parent=123"
         _StyleDefs(42)  =   "Splits(0).Columns(1).Style:id=206,.parent=29,.alignment=1"
         _StyleDefs(43)  =   "Splits(0).Columns(1).HeadingStyle:id=203,.parent=30"
         _StyleDefs(44)  =   "Splits(0).Columns(1).FooterStyle:id=204,.parent=31,.bold=-1,.fontsize=825"
         _StyleDefs(45)  =   ":id=204,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(46)  =   ":id=204,.fontname=MS Sans Serif"
         _StyleDefs(47)  =   "Splits(0).Columns(1).EditorStyle:id=205,.parent=123"
         _StyleDefs(48)  =   "Splits(0).Columns(2).Style:id=218,.parent=29,.alignment=1"
         _StyleDefs(49)  =   "Splits(0).Columns(2).HeadingStyle:id=215,.parent=30"
         _StyleDefs(50)  =   "Splits(0).Columns(2).FooterStyle:id=216,.parent=31,.bold=-1,.fontsize=825"
         _StyleDefs(51)  =   ":id=216,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(52)  =   ":id=216,.fontname=MS Sans Serif"
         _StyleDefs(53)  =   "Splits(0).Columns(2).EditorStyle:id=217,.parent=123"
         _StyleDefs(54)  =   "Splits(0).Columns(3).Style:id=230,.parent=29,.alignment=1"
         _StyleDefs(55)  =   "Splits(0).Columns(3).HeadingStyle:id=227,.parent=30"
         _StyleDefs(56)  =   "Splits(0).Columns(3).FooterStyle:id=228,.parent=31,.bold=-1,.fontsize=825"
         _StyleDefs(57)  =   ":id=228,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(58)  =   ":id=228,.fontname=MS Sans Serif"
         _StyleDefs(59)  =   "Splits(0).Columns(3).EditorStyle:id=229,.parent=123"
         _StyleDefs(60)  =   "Splits(0).Columns(4).Style:id=242,.parent=29,.alignment=1"
         _StyleDefs(61)  =   "Splits(0).Columns(4).HeadingStyle:id=239,.parent=30"
         _StyleDefs(62)  =   "Splits(0).Columns(4).FooterStyle:id=240,.parent=31,.bold=-1,.fontsize=825"
         _StyleDefs(63)  =   ":id=240,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(64)  =   ":id=240,.fontname=MS Sans Serif"
         _StyleDefs(65)  =   "Splits(0).Columns(4).EditorStyle:id=241,.parent=123"
         _StyleDefs(66)  =   "Splits(0).Columns(5).Style:id=254,.parent=29,.alignment=1"
         _StyleDefs(67)  =   "Splits(0).Columns(5).HeadingStyle:id=251,.parent=30"
         _StyleDefs(68)  =   "Splits(0).Columns(5).FooterStyle:id=252,.parent=31,.bold=-1,.fontsize=825"
         _StyleDefs(69)  =   ":id=252,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(70)  =   ":id=252,.fontname=MS Sans Serif"
         _StyleDefs(71)  =   "Splits(0).Columns(5).EditorStyle:id=253,.parent=123"
         _StyleDefs(72)  =   "Splits(0).Columns(6).Style:id=266,.parent=29"
         _StyleDefs(73)  =   "Splits(0).Columns(6).HeadingStyle:id=263,.parent=30"
         _StyleDefs(74)  =   "Splits(0).Columns(6).FooterStyle:id=264,.parent=31"
         _StyleDefs(75)  =   "Splits(0).Columns(6).EditorStyle:id=265,.parent=123"
         _StyleDefs(76)  =   "Named:id=33:Normal"
         _StyleDefs(77)  =   ":id=33,.parent=0"
         _StyleDefs(78)  =   "Named:id=34:Heading"
         _StyleDefs(79)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(80)  =   ":id=34,.wraptext=-1"
         _StyleDefs(81)  =   "Named:id=35:Footing"
         _StyleDefs(82)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H80000005&,.fgcolor=&H80000012&"
         _StyleDefs(83)  =   ":id=35,.bold=-1,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(84)  =   ":id=35,.fontname=MS Sans Serif"
         _StyleDefs(85)  =   "Named:id=36:Selected"
         _StyleDefs(86)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(87)  =   "Named:id=37:Caption"
         _StyleDefs(88)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(89)  =   "Named:id=38:HighlightRow"
         _StyleDefs(90)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(91)  =   "Named:id=39:EvenRow"
         _StyleDefs(92)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(93)  =   "Named:id=40:OddRow"
         _StyleDefs(94)  =   ":id=40,.parent=33"
         _StyleDefs(95)  =   "Named:id=41:RecordSelector"
         _StyleDefs(96)  =   ":id=41,.parent=34"
         _StyleDefs(97)  =   "Named:id=42:FilterBar"
         _StyleDefs(98)  =   ":id=42,.parent=33"
      End
      Begin MSAdodcLib.Adodc adoBaseSalarios 
         Height          =   375
         Left            =   -74400
         Top             =   7620
         Visible         =   0   'False
         Width           =   3495
         _ExtentX        =   6165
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
         Caption         =   ""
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
      Begin VB.Label lblData 
         Caption         =   "Mês de Pagamento:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   3600
         TabIndex        =   46
         Top             =   600
         Width           =   2010
      End
   End
   Begin MSComDlg.CommonDialog dlgArquivo 
      Left            =   8640
      Top             =   9600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSMask.MaskEdBox MskContaCusto 
      Height          =   315
      Left            =   6600
      TabIndex        =   40
      Top             =   8400
      Width           =   855
      _ExtentX        =   1508
      _ExtentY        =   556
      _Version        =   393216
      PromptInclude   =   0   'False
      MaxLength       =   7
      PromptChar      =   "_"
   End
   Begin MSDataListLib.DataCombo CboPlanoContasCusto 
      Bindings        =   "FrmProvisaoFolhaPagamento.frx":0712
      Height          =   330
      Left            =   7560
      TabIndex        =   41
      Top             =   8400
      Width           =   5310
      _ExtentX        =   9366
      _ExtentY        =   582
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "desccombo"
      BoundColumn     =   "plco_cd_codreduzido"
      Text            =   "CboPlanoContasCusto"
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
   Begin MSAdodcLib.Adodc DatContaCusto 
      Height          =   330
      Left            =   120
      Top             =   9360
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
      Caption         =   "DatContaCusto"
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
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   8040
      Top             =   9600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSMask.MaskEdBox MskContaDespesa 
      Height          =   315
      Left            =   6600
      TabIndex        =   94
      Top             =   8760
      Width           =   855
      _ExtentX        =   1508
      _ExtentY        =   556
      _Version        =   393216
      PromptInclude   =   0   'False
      MaxLength       =   7
      PromptChar      =   "_"
   End
   Begin MSDataListLib.DataCombo CboPlanoContasDespesa 
      Bindings        =   "FrmProvisaoFolhaPagamento.frx":072E
      Height          =   330
      Left            =   7560
      TabIndex        =   95
      Top             =   8760
      Width           =   5310
      _ExtentX        =   9366
      _ExtentY        =   582
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "desccombo"
      BoundColumn     =   "plco_cd_codreduzido"
      Text            =   "CboPlanoContasDespesa"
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
   Begin MSAdodcLib.Adodc DatContaDespesa 
      Height          =   330
      Left            =   2520
      Top             =   9360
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
      Caption         =   "DatContaDespesa"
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
   Begin VB.Label Label21 
      Caption         =   "Custo:"
      Height          =   255
      Left            =   5760
      TabIndex        =   97
      Top             =   8400
      Width           =   735
   End
   Begin VB.Label Label1 
      Caption         =   "Despesa:"
      Height          =   255
      Left            =   5760
      TabIndex        =   96
      Top             =   8760
      Width           =   735
   End
   Begin VB.Label lblPercentualINSS 
      Caption         =   "% INSS:"
      Height          =   255
      Left            =   5760
      TabIndex        =   80
      Top             =   9180
      Width           =   735
   End
   Begin VB.Label lblTotalGeralProvisao 
      Alignment       =   1  'Right Justify
      Caption         =   "0,00"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   11040
      TabIndex        =   71
      Top             =   9240
      Width           =   1815
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "Total Geral:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   9360
      TabIndex        =   70
      Top             =   9240
      Width           =   1575
   End
End
Attribute VB_Name = "FrmProvisaoFolhaPagamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim XFV_BASESALARIOS As New XArrayDB
Dim XFV_INSSFATURAMENTO As New XArrayDB

Const GRID1_CR As Integer = 0
Const GRID1_TOTALPROVENTOS As Integer = 1
Const GRID1_PROVISAO13 As Integer = 2
Const GRID1_INSS13 As Integer = 3
Const GRID1_FGTSMES  As Integer = 4
Const GRID1_FGTS13  As Integer = 5
Const GRID1_MULTAFGTS13  As Integer = 6
Const GRID1_PROVISAOFERIAS As Integer = 7
Const GRID1_INSSFERIAS As Integer = 8
Const GRID1_FGTSFERIAS  As Integer = 9
Const GRID1_MULTAFGTSFERIAS  As Integer = 10
Const GRID1_MULTAFGTS As Integer = 11
Const GRID1_TOTALCR As Integer = 12
Const GRID1_CODIGOCR As Integer = 13
Const GRID2_CR As Integer = 0

Const GRID2_BASEFOLHA As Integer = 1
Const GRID2_FATURAMENTO As Integer = 2
Const GRID2_VALORRETIDO As Integer = 3
Const GRID2_RETENCAO As Integer = 4
Const GRID2_PROVISAO As Integer = 5
Const GRID2_CODIGOCR As Integer = 6

Const ARQUIVO_CODIGOCR As Integer = 0
Const ARQUIVO_DESCRICAOCR As Integer = 1
Const ARQUIVO_TOTALPROVENTOS As Integer = 2
Const ARQUIVO_PROVISAO13 As Integer = 3
Const ARQUIVO_INSS13 As Integer = 4
Const ARQUIVO_FGTS13  As Integer = 5
Const ARQUIVO_PROVISAOFERIAS As Integer = 6
Const ARQUIVO_INSSFERIAS As Integer = 7
Const ARQUIVO_FGTSFERIAS  As Integer = 8
Const ARQUIVO_MULTAFGTS As Integer = 9

Private Sub ExcluiProvisao(XLI_PROVISAO As Long)
   On Error GoTo ExcluiProvisao_Error

    Dim XLO_RS As ADODB.Recordset
    Dim XLT_DUPLICATAS As String
    Dim XLT_NOTASFISCAIS As String
    
    If MsgBox("Confirma Remoção do Registro ?", vbCritical + vbYesNo, "CUIDADO") = vbYes Then   'Confirma exclusão
       
        Conexao.BeginTrans
       
        SubQOpenRecordset XLO_RS, "SELECT dupl_cd_duplicata FROM NotasFiscais INNER JOIN Duplicatas ON dupl_nr_fatura = nofi_nr_fatura WHERE nofi_nr_provisao = " & XLI_PROVISAO & " AND empr_cd_empresa = " & PCodEmpresa & "", Estatico
        While Not XLO_RS.EOF
            XLT_DUPLICATAS = XLT_DUPLICATAS & XLO_RS!dupl_cd_Duplicata & ", "
            XLO_RS.MoveNext
        Wend
        XLO_RS.Close
        XLT_DUPLICATAS = Mid(XLT_DUPLICATAS, 1, Len(XLT_DUPLICATAS) - 2)
        
        SubQOpenRecordset XLO_RS, "SELECT nofi_cd_notafiscal FROM NotasFiscais WHERE nofi_nr_provisao = " & XLI_PROVISAO & " AND empr_cd_empresa = " & PCodEmpresa & "", Estatico
        While Not XLO_RS.EOF
            XLT_NOTASFISCAIS = XLT_NOTASFISCAIS & XLO_RS!nofi_cd_notafiscal & ", "
            XLO_RS.MoveNext
        Wend
        XLO_RS.Close
        XLT_NOTASFISCAIS = Mid(XLT_NOTASFISCAIS, 1, Len(XLT_NOTASFISCAIS) - 2)
        
        Conexao.Execute "DELETE FROM Lancamentos " & _
                            " WHERE lanc_cd_OrigemFin IN (" & XLT_NOTASFISCAIS & ") " & _
                            " AND lanc_tx_Origem = 'FN'  " & _
                            " AND empr_cd_empresa = " & CStr(PCodEmpresa) & ""
                            
        Conexao.Execute "DELETE FROM Lancamentos " & _
                            " WHERE lanc_cd_OrigemFin IN (" & XLT_DUPLICATAS & ") " & _
                            " AND lanc_tx_Origem = 'FD'  " & _
                            " AND empr_cd_empresa = " & CStr(PCodEmpresa) & ""

        Conexao.Execute "DELETE FROM Distribuicao WHERE nofi_cd_notafiscal IN (" & XLT_NOTASFISCAIS & ")"
        Conexao.Execute "DELETE FROM NotasFiscais WHERE nofi_cd_notafiscal IN (" & XLT_NOTASFISCAIS & ")"
        Conexao.Execute "DELETE FROM Duplicatas WHERE dupl_cd_duplicata IN (" & XLT_DUPLICATAS & ")"
        
        If (XLI_PROVISAO > 0) Then
            Conexao.Execute "DELETE FROM PROVENTOSPROVISAO WHERE nofi_nr_provisao = " & XLI_PROVISAO
            Conexao.Execute "DELETE FROM PROVISAO WHERE nofi_nr_provisao = " & XLI_PROVISAO
        End If

        Conexao.CommitTrans
    End If

   On Error GoTo 0
   Exit Sub

ExcluiProvisao_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure ExcluiProvisao of Formulário TelaNotasFiscais"
End Sub
Private Function LerArquivo() As Double
    Dim XLT_LINHA As String
    Dim XLT_FILE As String
    Dim XLI_FILE As Integer
    Dim XLI_COLUNA As Integer
    Dim XLI_LINHA As Integer
    Dim XLD_TOTALLINHA As Double
    Dim XLD_TOTALPROVENTOS As Double
    Dim XLD_13 As Double
    Dim XLD_INSS13 As Double
    Dim XLD_FGTS13 As Double
    Dim XLD_MULTAFGTS13 As Double
    Dim XLD_FERIAS As Double
    Dim XLD_INSSFERIAS As Double
    Dim XLD_FGTSFERIAS As Double
    Dim XLD_MULTAFGTSFERIAS As Double
    Dim XLD_MULTAFGTS As Double
    Dim XLD_INSSSALARIOS As Double
    Dim XLD_TOTALGERAL As Double
    Dim XLO_RS As ADODB.Recordset
    
    XLD_TOTALPROVENTOS = 0
    XLD_13 = 0
    XLD_INSS13 = 0
    XLD_FGTS13 = 0
    XLD_MULTAFGTS13 = 0
    XLD_FERIAS = 0
    XLD_INSSFERIAS = 0
    XLD_FGTSFERIAS = 0
    XLD_MULTAFGTSFERIAS = 0
    XLD_MULTAFGTS = 0
    XLD_INSSSALARIOS = 0
    XLD_TOTALGERAL = 0
    
    dlgArquivo.CancelError = False
    dlgArquivo.InitDir = "C:\"
    dlgArquivo.Filter = "Arquivo Texto (*.txt)|*.txt"
    dlgArquivo.ShowOpen
    
    If dlgArquivo.FileName = "" Then
        Exit Function
    End If
    
    If dlgArquivo.FileName <> "" Then
        XLT_FILE = dlgArquivo.FileName
    End If
    
    XLI_FILE = FreeFile
  
    Open XLT_FILE For Input Access Read As XLI_FILE
    
    Do Until EOF(XLI_FILE)
        Line Input #XLI_FILE, XLT_LINHA
    
        XLD_TOTALLINHA = 0
        
        If LTrim(RTrim(Split(XLT_LINHA, ";")(0))) <> "Local" And LTrim(RTrim(Split(XLT_LINHA, ";")(0))) <> "TOTAL GERAL:" Then
            If XFV_BASESALARIOS.UpperBound(1) <> 0 Or XFV_BASESALARIOS(0, 0) <> Empty Then
                XFV_BASESALARIOS.Insert 1, XFV_BASESALARIOS.UpperBound(1) + 1
            End If
            
            XLI_LINHA = XFV_BASESALARIOS.UpperBound(1)
            
            For XLI_COLUNA = 0 To ARQUIVO_MULTAFGTS
                If Not IsNull(Split(XLT_LINHA, ";")(XLI_COLUNA)) Then
                    If (XLI_COLUNA = ARQUIVO_DESCRICAOCR) Then
                        XFV_BASESALARIOS(XLI_LINHA, GRID1_CR) = LTrim(RTrim(Split(XLT_LINHA, ";")(ARQUIVO_CODIGOCR))) & " - " & LTrim(RTrim(Split(XLT_LINHA, ";")(ARQUIVO_DESCRICAOCR)))
                    Else
                        If (XLI_COLUNA = ARQUIVO_CODIGOCR) Then
                            SubQOpenRecordset XLO_RS, "SELECT cere_cd_Pcr FROM CentroResultados WHERE cere_cd_Estruturado = '" & LTrim(RTrim(Split(XLT_LINHA, ";")(ARQUIVO_CODIGOCR))) & "' AND empr_cd_empresa = " & PCodEmpresa, Estatico
                            If Not XLO_RS.EOF Then
                               XFV_BASESALARIOS(XLI_LINHA, GRID1_CODIGOCR) = CStr(XLO_RS!cere_cd_Pcr)
                               CmdGravar.Enabled = True
                            Else
                                 MsgBox "Código " & LTrim(RTrim(Split(XLT_LINHA, ";")(ARQUIVO_CODIGOCR))) & " referente a um CR presente no arquivo não existe no cadastro", vbExclamation, "Aviso"
                                 CmdGravar.Enabled = False
                                 Exit Function
                            End If
                            XLO_RS.Close
                            
                        ElseIf (XLI_COLUNA = ARQUIVO_TOTALPROVENTOS) Then
                            XFV_BASESALARIOS(XLI_LINHA, GRID1_TOTALPROVENTOS) = LTrim(RTrim(Split(XLT_LINHA, ";")(XLI_COLUNA)))
                            XLD_TOTALPROVENTOS = XLD_TOTALPROVENTOS + XFV_BASESALARIOS(XLI_LINHA, GRID1_TOTALPROVENTOS)
       
                        ElseIf (XLI_COLUNA = ARQUIVO_PROVISAO13) Then
                        
                            If (optConsiderarProvisoes.Value = True) Then
                                XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAO13) = LTrim(RTrim(Split(XLT_LINHA, ";")(XLI_COLUNA)))
                                XLD_13 = XLD_13 + XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAO13)
                            ElseIf (optConsiderarProventos.Value = True) Then
                                XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAO13) = XFV_BASESALARIOS(XLI_LINHA, GRID1_TOTALPROVENTOS) / 12
                                XLD_13 = XLD_13 + XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAO13)
                            End If
                        
                            XLD_TOTALLINHA = XLD_TOTALLINHA + XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAO13)
                        ElseIf (XLI_COLUNA = ARQUIVO_INSS13) Then
                        
                            If (optConsiderarProvisoes.Value = True) Then
                                XFV_BASESALARIOS(XLI_LINHA, GRID1_INSS13) = LTrim(RTrim(Split(XLT_LINHA, ";")(XLI_COLUNA)))
                                XLD_INSS13 = XLD_INSS13 + XFV_BASESALARIOS(XLI_LINHA, GRID1_INSS13)
                            ElseIf (optConsiderarProventos.Value = True) Then
                                XFV_BASESALARIOS(XLI_LINHA, GRID1_INSS13) = (XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAO13) * (CDbl(txtINSS.Visible) / 100))
                                XLD_INSS13 = XLD_INSS13 + XFV_BASESALARIOS(XLI_LINHA, GRID1_INSS13)
                            End If
                        
                            XLD_TOTALLINHA = XLD_TOTALLINHA + XFV_BASESALARIOS(XLI_LINHA, GRID1_INSS13)
                        ElseIf (XLI_COLUNA = ARQUIVO_FGTS13) Then
                        
                            If (optConsiderarProvisoes.Value = True) Then
                                XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTS13) = LTrim(RTrim(Split(XLT_LINHA, ";")(XLI_COLUNA)))
                                XLD_FGTS13 = XLD_FGTS13 + XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTS13)
                            ElseIf (optConsiderarProventos.Value = True) Then
                                XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTS13) = (XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAO13) * 0.08) + (0.5 * XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAO13) * 0.08)
                                XLD_FGTS13 = XLD_FGTS13 + XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTS13)
                            End If
                            
                            XFV_BASESALARIOS(XLI_LINHA, GRID1_MULTAFGTS13) = Round((XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTS13) / 2), 2)
                            XLD_MULTAFGTS13 = XLD_MULTAFGTS13 + Round((XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTS13) / 2), 2)
                            
                            XLD_TOTALLINHA = XLD_TOTALLINHA + XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTS13)
                            XLD_TOTALLINHA = XLD_TOTALLINHA + Round((XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTS13) / 2), 2)
                        ElseIf (XLI_COLUNA = ARQUIVO_PROVISAOFERIAS) Then
                        
                            If (optConsiderarProvisoes.Value = True) Then
                                XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAOFERIAS) = LTrim(RTrim(Split(XLT_LINHA, ";")(XLI_COLUNA)))
                                XLD_FERIAS = XLD_FERIAS + XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAOFERIAS)
                            ElseIf (optConsiderarProventos.Value = True) Then
                                XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAOFERIAS) = (XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAO13) + (XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAO13) / 3))
                                XLD_FERIAS = XLD_FERIAS + XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAOFERIAS)
                            End If
                        
                            XLD_TOTALLINHA = XLD_TOTALLINHA + XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAOFERIAS)
                        ElseIf (XLI_COLUNA = ARQUIVO_INSSFERIAS) Then
                        
                            If (optConsiderarProvisoes.Value = True) Then
                                XFV_BASESALARIOS(XLI_LINHA, GRID1_INSSFERIAS) = LTrim(RTrim(Split(XLT_LINHA, ";")(XLI_COLUNA)))
                                XLD_INSSFERIAS = XLD_INSSFERIAS + XFV_BASESALARIOS(XLI_LINHA, GRID1_INSSFERIAS)
                            ElseIf (optConsiderarProventos.Value = True) Then
                                XFV_BASESALARIOS(XLI_LINHA, GRID1_INSSFERIAS) = (XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAOFERIAS) * (CDbl(txtINSS.Visible) / 100))
                                XLD_INSSFERIAS = XLD_INSSFERIAS + XFV_BASESALARIOS(XLI_LINHA, GRID1_INSSFERIAS)
                            End If
                            
                            XLD_TOTALLINHA = XLD_TOTALLINHA + XFV_BASESALARIOS(XLI_LINHA, GRID1_INSSFERIAS)
                        ElseIf (XLI_COLUNA = ARQUIVO_FGTSFERIAS) Then
                        
                            If (optConsiderarProvisoes.Value = True) Then
                                XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTSFERIAS) = LTrim(RTrim(Split(XLT_LINHA, ";")(XLI_COLUNA)))
                                XLD_FGTSFERIAS = XLD_FGTSFERIAS + XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTSFERIAS)
                            ElseIf (optConsiderarProventos.Value = True) Then
                                XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTSFERIAS) = (XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAOFERIAS) * 0.08 * 1.5)
                                XLD_FGTSFERIAS = XLD_FGTSFERIAS + XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTSFERIAS)
                            End If
                                                                                    
                            XFV_BASESALARIOS(XLI_LINHA, GRID1_MULTAFGTSFERIAS) = Round((XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTSFERIAS) / 2), 2)
                            XLD_MULTAFGTSFERIAS = XLD_MULTAFGTSFERIAS + Round((XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTSFERIAS) / 2), 2)
                            
                            XLD_TOTALLINHA = XLD_TOTALLINHA + XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTSFERIAS)
                            XLD_TOTALLINHA = XLD_TOTALLINHA + Round((XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTSFERIAS) / 2), 2)
                        
                        ElseIf (XLI_COLUNA = ARQUIVO_MULTAFGTS) Then
                            XFV_BASESALARIOS(XLI_LINHA, GRID1_MULTAFGTS) = Round((LTrim(RTrim(Split(XLT_LINHA, ";")(XLI_COLUNA))) / 2), 2)
                            XLD_MULTAFGTS = XLD_MULTAFGTS + XFV_BASESALARIOS(XLI_LINHA, GRID1_MULTAFGTS)
                            
                            XLD_TOTALLINHA = XLD_TOTALLINHA + XFV_BASESALARIOS(XLI_LINHA, GRID1_MULTAFGTS)
                        End If
                    End If
                End If
            Next
            
            XFV_BASESALARIOS(XLI_LINHA, GRID1_TOTALCR) = XLD_TOTALLINHA

            XLD_TOTALGERAL = XLD_TOTALGERAL + XLD_TOTALLINHA
        ElseIf LTrim(RTrim(Split(XLT_LINHA, ";")(0))) = "TOTAL GERAL:" Then
            
            tdbgDistribuicao.Columns(GRID1_CR).FooterText = "TOTAL"
            tdbgDistribuicao.Columns(GRID1_TOTALPROVENTOS).FooterText = CStr(FormatNumber(XLD_TOTALPROVENTOS, 2, True, True, True))
            tdbgDistribuicao.Columns(GRID1_PROVISAO13).FooterText = CStr(FormatNumber(XLD_13, 2, True, True, True))
            tdbgDistribuicao.Columns(GRID1_INSS13).FooterText = CStr(FormatNumber(XLD_INSS13, 2, True, True, True))
            tdbgDistribuicao.Columns(GRID1_FGTS13).FooterText = CStr(FormatNumber(XLD_FGTS13, 2, True, True, True))
            tdbgDistribuicao.Columns(GRID1_MULTAFGTS13).FooterText = CStr(FormatNumber(XLD_MULTAFGTS13, 2, True, True, True))
            tdbgDistribuicao.Columns(GRID1_PROVISAOFERIAS).FooterText = CStr(FormatNumber(XLD_FERIAS, 2, True, True, True))
            tdbgDistribuicao.Columns(GRID1_INSSFERIAS).FooterText = CStr(FormatNumber(XLD_INSSFERIAS, 2, True, True, True))
            tdbgDistribuicao.Columns(GRID1_FGTSFERIAS).FooterText = CStr(FormatNumber(XLD_FGTSFERIAS, 2, True, True, True))
            tdbgDistribuicao.Columns(GRID1_MULTAFGTSFERIAS).FooterText = CStr(FormatNumber(XLD_MULTAFGTSFERIAS, 2, True, True, True))
            tdbgDistribuicao.Columns(GRID1_MULTAFGTS).FooterText = CStr(FormatNumber(XLD_MULTAFGTS, 2, True, True, True))
            tdbgDistribuicao.Columns(GRID1_TOTALCR).FooterText = CStr(FormatNumber(XLD_TOTALGERAL, 2, True, True, True))
        End If
    Loop
    Close #XLI_FILE
    
    LerArquivo = XLD_TOTALGERAL
End Function

Private Function LerBancoDados() As Double
    Dim XLI_I As Integer
    Dim XLI_COLUNA As Integer
    Dim XLI_LINHA As Integer
    Dim XLD_TOTALLINHA As Double
    Dim XLD_INICIO As Date
    Dim XLD_FIM As Date
    Dim XLD_TOTALPROVENTOS As Double
    Dim XLD_13 As Double
    Dim XLD_INSS13 As Double
    Dim XLD_FGTSMES As Double
    Dim XLD_FGTS13 As Double
    Dim XLD_MULTAFGTS13 As Double
    Dim XLD_FERIAS As Double
    Dim XLD_INSSFERIAS As Double
    Dim XLD_FGTSFERIAS As Double
    Dim XLD_MULTAFGTSFERIAS As Double
    Dim XLD_MULTAFGTS As Double
    Dim XLD_BASEFATURAMENTO As Double
    Dim XLD_FATURAMENTO As Double
    Dim XLD_VALORRETIDO As Double
    Dim XLD_RETENCAO As Double
    Dim XLD_PROVISAO As Double
    Dim XLD_COMPETENCIA As Integer
    Dim XLD_TOTALGERAL As Double
    Dim XLO_FOLHA As ADODB.Recordset
    
    XLD_TOTALPROVENTOS = 0
    XLD_13 = 0
    XLD_INSS13 = 0
    XLD_FGTSMES = 0
    XLD_FGTS13 = 0
    XLD_MULTAFGTS13 = 0
    XLD_FERIAS = 0
    XLD_INSSFERIAS = 0
    XLD_FGTSFERIAS = 0
    XLD_MULTAFGTSFERIAS = 0
    XLD_MULTAFGTS = 0
    XLD_TOTALGERAL = 0
    XLD_BASEFATURAMENTO = 0
    XLD_FATURAMENTO = 0
    XLD_VALORRETIDO = 0
    XLD_PROVISAO = 0
    
    If optCompetencia.Value = True Then
        XLD_COMPETENCIA = 1
    Else
        XLD_COMPETENCIA = 0
    End If
    
    XGT_SQL = "EXEC pr_ProvisaoFolhaPagamento @empresa = " & CStr(PCodEmpresa) & _
    ", @competencia = " & FunNuloData(dtpProvisao.Value, NomeSgbd) & _
    ", @contasalarioCusto = " & DatContaCusto.Recordset("plco_cd_conta") & _
    ", @contasalarioDespesa = " & DatContaDespesa.Recordset("plco_cd_conta") & _
    ", @aliquotaINSS = " & Replace(txtINSS.Text, ",", ".") & _
    ", @comp = " & XLD_COMPETENCIA

    'Usar apois resolver problema com a provisão
    'XGT_SQL = "EXEC pr_ProvisaoFolhaPagamento @empresa = " & CStr(PCodEmpresa) & _
    ", @competencia = " & FunNuloData(dtpProvisao.Value, NomeSgbd) & _
    ", @contasalario = " & DatConta.Recordset("plco_cd_conta") & _
    ", @aliquotaINSS = " & Replace(txtINSS.Text, ",", ".") & _
    ", @comp = " & XLD_COMPETENCIA
    
    SubQOpenRecordset XLO_FOLHA, XGT_SQL, Estatico

    XLI_I = 0
    While Not XLO_FOLHA.EOF
        XLD_TOTALLINHA = 0
   
        If XFV_BASESALARIOS.UpperBound(1) <> 0 Or XFV_BASESALARIOS(0, 0) <> Empty Then
            XFV_BASESALARIOS.Insert 1, XFV_BASESALARIOS.UpperBound(1) + 1
        End If
        
        XLI_LINHA = XFV_BASESALARIOS.UpperBound(1)
        For XLI_COLUNA = 0 To ARQUIVO_MULTAFGTS
           
                If (XLI_COLUNA = ARQUIVO_CODIGOCR) Then
                    XFV_BASESALARIOS(XLI_LINHA, GRID1_CODIGOCR) = CStr(XLO_FOLHA!CRId)
                     
                ElseIf (XLI_COLUNA = ARQUIVO_DESCRICAOCR) Then
                    XFV_BASESALARIOS(XLI_LINHA, GRID1_CR) = XLO_FOLHA!CRCodigo & " - " & XLO_FOLHA!CRDescricao
                    
                ElseIf (XLI_COLUNA = ARQUIVO_TOTALPROVENTOS) Then
                    XFV_BASESALARIOS(XLI_LINHA, GRID1_TOTALPROVENTOS) = CDbl(XLO_FOLHA!Salarios)
                    XLD_TOTALPROVENTOS = XLD_TOTALPROVENTOS + XFV_BASESALARIOS(XLI_LINHA, GRID1_TOTALPROVENTOS)
                
                    'XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTSMES) = Round(CDbl(XLO_FOLHA!Salarios) * 0.08, 2)
                    XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTSMES) = CDbl(XLO_FOLHA!FGTSMes)
                    XLD_FGTSMES = XLD_FGTSMES + XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTSMES)
                    
                    XLD_TOTALLINHA = XLD_TOTALLINHA + XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTSMES)
                ElseIf (XLI_COLUNA = ARQUIVO_PROVISAO13) Then
                
                    'XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAO13) = CDbl(XLO_FOLHA!Salarios) / 12
                    XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAO13) = CDbl(XLO_FOLHA!DecimoTerceiro)
                    XLD_13 = XLD_13 + XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAO13)
                
                    XLD_TOTALLINHA = XLD_TOTALLINHA + XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAO13)
                ElseIf (XLI_COLUNA = ARQUIVO_INSS13) Then
                        
                    If (PEmpresa = "QUALIDADOS C. E SISTEMAS LTDA SALVADOR" Or PEmpresa = "QUALINFO SERVICOS DE INFORMATICA LTDA - EPP") Then
                        'XFV_BASESALARIOS(XLI_LINHA, GRID1_INSS13) = (XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAO13) * (CDbl(txtINSS.Text) / 100))
                        XFV_BASESALARIOS(XLI_LINHA, GRID1_INSS13) = CDbl(XLO_FOLHA!INSSDecimoTerceiro)
                    Else
                        XFV_BASESALARIOS(XLI_LINHA, GRID1_INSS13) = (XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAO13) * (CDbl(XLO_FOLHA!PercentualINSS) / 100))
                    End If
                    XLD_INSS13 = XLD_INSS13 + XFV_BASESALARIOS(XLI_LINHA, GRID1_INSS13)
                    
                    XLD_TOTALLINHA = XLD_TOTALLINHA + XFV_BASESALARIOS(XLI_LINHA, GRID1_INSS13)
                ElseIf (XLI_COLUNA = ARQUIVO_FGTS13) Then
             
                    'XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTS13) = (XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAO13) * 0.08)
                    XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTS13) = CDbl(XLO_FOLHA!FGTSDecimoTerceiro)
                    XLD_FGTS13 = XLD_FGTS13 + XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTS13)
                    
                    'XFV_BASESALARIOS(XLI_LINHA, GRID1_MULTAFGTS13) = Round((XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTS13) / 2), 2)
                    XFV_BASESALARIOS(XLI_LINHA, GRID1_MULTAFGTS13) = CDbl(XLO_FOLHA!MultaFGTSDecimoTerceiro)
                    'XLD_MULTAFGTS13 = XLD_MULTAFGTS13 + Round((XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTS13) / 2), 2)
                    XLD_MULTAFGTS13 = XLD_MULTAFGTS13 + CDbl(XLO_FOLHA!MultaFGTSDecimoTerceiro)
                    
                    XLD_TOTALLINHA = XLD_TOTALLINHA + XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTS13)
                    XLD_TOTALLINHA = XLD_TOTALLINHA + XFV_BASESALARIOS(XLI_LINHA, GRID1_MULTAFGTS13)
                ElseIf (XLI_COLUNA = ARQUIVO_PROVISAOFERIAS) Then
                    
                    'XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAOFERIAS) = (CDbl(XLO_FOLHA!Salarios) / 12) + ((CDbl(XLO_FOLHA!Salarios) / 12) / 3)
                    XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAOFERIAS) = CDbl(XLO_FOLHA!ProvisaoFerias)
                    XLD_FERIAS = XLD_FERIAS + XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAOFERIAS)
                
                    XLD_TOTALLINHA = XLD_TOTALLINHA + XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAOFERIAS)
                ElseIf (XLI_COLUNA = ARQUIVO_INSSFERIAS) Then
               
                    If (PEmpresa = "QUALIDADOS C. E SISTEMAS LTDA SALVADOR" Or PEmpresa = "QUALINFO S. DE INFORMATICA LTDA - EPP SALVADOR") Then
                        'XFV_BASESALARIOS(XLI_LINHA, GRID1_INSSFERIAS) = (XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAOFERIAS) * (CDbl(txtINSS.Text) / 100)) * (XLO_FOLHA!PercentualFeriasPagas / 100)
                        XFV_BASESALARIOS(XLI_LINHA, GRID1_INSSFERIAS) = CDbl(XLO_FOLHA!INSSFerias)
                    Else
                        XFV_BASESALARIOS(XLI_LINHA, GRID1_INSSFERIAS) = (XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAOFERIAS) * (CDbl(XLO_FOLHA!PercentualINSS) / 100)) * (XLO_FOLHA!PercentualFeriasPagas / 100)
                    End If
                    XLD_INSSFERIAS = XLD_INSSFERIAS + XFV_BASESALARIOS(XLI_LINHA, GRID1_INSSFERIAS)
           
                    XLD_TOTALLINHA = XLD_TOTALLINHA + XFV_BASESALARIOS(XLI_LINHA, GRID1_INSSFERIAS)
                ElseIf (XLI_COLUNA = ARQUIVO_FGTSFERIAS) Then
                
                    'XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTSFERIAS) = (XFV_BASESALARIOS(XLI_LINHA, GRID1_PROVISAOFERIAS) * 0.08) * (XLO_FOLHA!PercentualFeriasPagas / 100)
                    XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTSFERIAS) = CDbl(XLO_FOLHA!FGTSFerias)
                    XLD_FGTSFERIAS = XLD_FGTSFERIAS + XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTSFERIAS)
                                                                            
                    'XFV_BASESALARIOS(XLI_LINHA, GRID1_MULTAFGTSFERIAS) = Round((XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTSFERIAS) / 2), 2)
                    XFV_BASESALARIOS(XLI_LINHA, GRID1_MULTAFGTSFERIAS) = CDbl(XLO_FOLHA!MultaFGTSFerias)
                    'XLD_MULTAFGTSFERIAS = XLD_MULTAFGTSFERIAS + Round((XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTSFERIAS) / 2), 2)
                    XLD_MULTAFGTSFERIAS = XLD_MULTAFGTSFERIAS + CDbl(XLO_FOLHA!MultaFGTSFerias)
                    
                    XLD_TOTALLINHA = XLD_TOTALLINHA + XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTSFERIAS)
                    'XLD_TOTALLINHA = XLD_TOTALLINHA + Round((XFV_BASESALARIOS(XLI_LINHA, GRID1_FGTSFERIAS) / 2), 2)
                    XLD_TOTALLINHA = XLD_TOTALLINHA + CDbl(XLO_FOLHA!MultaFGTSFerias)
                ElseIf (XLI_COLUNA = ARQUIVO_MULTAFGTS) Then
                    
                    'XFV_BASESALARIOS(XLI_LINHA, GRID1_MULTAFGTS) = Round(CDbl(XLO_FOLHA!Salarios) * 0.08 * 0.5, 2)
                    XFV_BASESALARIOS(XLI_LINHA, GRID1_MULTAFGTS) = CDbl(XLO_FOLHA!MultaFGTSMes)
                    XLD_MULTAFGTS = XLD_MULTAFGTS + XFV_BASESALARIOS(XLI_LINHA, GRID1_MULTAFGTS)
                    
                    XLD_TOTALLINHA = XLD_TOTALLINHA + XFV_BASESALARIOS(XLI_LINHA, GRID1_MULTAFGTS)
                End If
        Next
        XFV_BASESALARIOS(XLI_LINHA, GRID1_TOTALCR) = XLD_TOTALLINHA
        XLD_TOTALGERAL = XLD_TOTALGERAL + XLD_TOTALLINHA
        XLO_FOLHA.MoveNext
    Wend
    XLO_FOLHA.Close
    
    tdbgDistribuicao.Columns(GRID1_CR).FooterText = "TOTAL"
    tdbgDistribuicao.Columns(GRID1_TOTALPROVENTOS).FooterText = CStr(FormatNumber(XLD_TOTALPROVENTOS, 2, True, True, True))
    tdbgDistribuicao.Columns(GRID1_PROVISAO13).FooterText = CStr(FormatNumber(XLD_13, 2, True, True, True))
    tdbgDistribuicao.Columns(GRID1_INSS13).FooterText = CStr(FormatNumber(XLD_INSS13, 2, True, True, True))
    tdbgDistribuicao.Columns(GRID1_FGTSMES).FooterText = CStr(FormatNumber(XLD_FGTSMES, 2, True, True, True))
    tdbgDistribuicao.Columns(GRID1_FGTS13).FooterText = CStr(FormatNumber(XLD_FGTS13, 2, True, True, True))
    tdbgDistribuicao.Columns(GRID1_MULTAFGTS13).FooterText = CStr(FormatNumber(XLD_MULTAFGTS13, 2, True, True, True))
    tdbgDistribuicao.Columns(GRID1_PROVISAOFERIAS).FooterText = CStr(FormatNumber(XLD_FERIAS, 2, True, True, True))
    tdbgDistribuicao.Columns(GRID1_INSSFERIAS).FooterText = CStr(FormatNumber(XLD_INSSFERIAS, 2, True, True, True))
    tdbgDistribuicao.Columns(GRID1_FGTSFERIAS).FooterText = CStr(FormatNumber(XLD_FGTSFERIAS, 2, True, True, True))
    tdbgDistribuicao.Columns(GRID1_MULTAFGTSFERIAS).FooterText = CStr(FormatNumber(XLD_MULTAFGTSFERIAS, 2, True, True, True))
    tdbgDistribuicao.Columns(GRID1_MULTAFGTS).FooterText = CStr(FormatNumber(XLD_MULTAFGTS, 2, True, True, True))
    tdbgDistribuicao.Columns(GRID1_TOTALCR).FooterText = CStr(FormatNumber(XLD_TOTALGERAL, 2, True, True, True))
    
    If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
        subCarregaDadosNV adoINSSFaturamento, "", "", "", "EXEC sp_ProvisaoInss @empresa = " & CStr(PCodEmpresa) & _
        ", @emissao = " & FunNuloData("01/" & Month(dtpProvisao.Value) & "/" & Year(dtpProvisao.Value), "Sql Server") & _
        ", @aliquotaInss = " & Replace(txtINSS.Text, ",", ".") & _
        ", @contaSalarioCusto = " & DatContaCusto.Recordset("plco_cd_conta") & _
        ", @contaSalarioDespesa = " & DatContaDespesa.Recordset("plco_cd_conta") & _
        ", @NumeroProvisao = null" & _
        ", @comp = " & XLD_COMPETENCIA
        'subConectarControleDadosNV DatContaCorrente, "SELECT * FROM ConsGENCCcombo where coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' AND coco_tx_status = 'A' ORDER BY coco_tx_Descricao", Estatico
    Else
        subCarregaDadosNV adoINSSFaturamento, "", "", "", "EXEC sp_ProvisaoInss @empresa = " & CStr(PCodEmpresa) & _
        ", @emissao = " & FunNuloData("01/" & Month(dtpProvisao.Value) & "/" & Year(dtpProvisao.Value), "Sql Server") & _
        ", @aliquotaInss = null" & _
        ", @contaSalarioCusto = " & DatContaCusto.Recordset("plco_cd_conta") & _
        ", @contaSalarioDespesa = " & DatContaDespesa.Recordset("plco_cd_conta") & _
        ", @NumeroProvisao = null" & _
        ", @comp = " & XLD_COMPETENCIA
        'subConectarControleDadosNV DatContaCorrente, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " AND coco_tx_status = 'A' ORDER BY coco_tx_Descricao", Estatico
    End If
    
    If Not adoINSSFaturamento.Recordset.EOF And Not adoINSSFaturamento.Recordset.BOF Then
        adoINSSFaturamento.Recordset.MoveFirst
    End If
    
    XLD_PROVISAO = 0
    XLI_I = 0
    While Not adoINSSFaturamento.Recordset.EOF
      
        If XFV_INSSFATURAMENTO.UpperBound(1) <> 0 Or XFV_INSSFATURAMENTO(0, 0) <> Empty Then
            XFV_INSSFATURAMENTO.Insert 1, XFV_INSSFATURAMENTO.UpperBound(1) + 1
        End If
        
        XLI_LINHA = XFV_INSSFATURAMENTO.UpperBound(1)
        For XLI_COLUNA = 0 To GRID2_CODIGOCR
           
                If (XLI_COLUNA = GRID2_CODIGOCR) Then
                    XFV_INSSFATURAMENTO(XLI_LINHA, GRID2_CODIGOCR) = CStr(adoINSSFaturamento.Recordset("CRId"))
                ElseIf (XLI_COLUNA = GRID2_CR) Then
                    XFV_INSSFATURAMENTO(XLI_LINHA, GRID2_CR) = adoINSSFaturamento.Recordset("CRCodigo") & " - " & adoINSSFaturamento.Recordset("CRDescricao")
                ElseIf (XLI_COLUNA = GRID2_BASEFOLHA) Then
                    XFV_INSSFATURAMENTO(XLI_LINHA, GRID2_BASEFOLHA) = CDbl(adoINSSFaturamento.Recordset("BaseFolha"))
                    XLD_BASEFATURAMENTO = XLD_BASEFATURAMENTO + XFV_INSSFATURAMENTO(XLI_LINHA, GRID2_BASEFOLHA)
                ElseIf (XLI_COLUNA = GRID2_FATURAMENTO) Then
                    XFV_INSSFATURAMENTO(XLI_LINHA, GRID2_FATURAMENTO) = CDbl(adoINSSFaturamento.Recordset("ValorFaturado"))
                    XLD_FATURAMENTO = XLD_FATURAMENTO + XFV_INSSFATURAMENTO(XLI_LINHA, GRID2_FATURAMENTO)
                ElseIf (XLI_COLUNA = GRID2_VALORRETIDO) Then
                    XFV_INSSFATURAMENTO(XLI_LINHA, GRID2_VALORRETIDO) = CDbl(adoINSSFaturamento.Recordset("ValorRetidoINSS"))
                    XLD_VALORRETIDO = XLD_VALORRETIDO + XFV_INSSFATURAMENTO(XLI_LINHA, GRID2_VALORRETIDO)
                ElseIf (XLI_COLUNA = GRID2_RETENCAO) Then
                    XFV_INSSFATURAMENTO(XLI_LINHA, GRID2_RETENCAO) = CDbl(adoINSSFaturamento.Recordset("RetencaoINSS"))
                ElseIf (XLI_COLUNA = GRID2_PROVISAO) Then
                    XFV_INSSFATURAMENTO(XLI_LINHA, GRID2_PROVISAO) = CDbl(adoINSSFaturamento.Recordset("ValorProvisaoINSS"))
                    XLD_PROVISAO = XLD_PROVISAO + XFV_INSSFATURAMENTO(XLI_LINHA, GRID2_PROVISAO)
                End If
        Next

        adoINSSFaturamento.Recordset.MoveNext
    Wend
    adoINSSFaturamento.Recordset.Close
    
    XLD_TOTALGERAL = XLD_TOTALGERAL + XLD_PROVISAO
    
    tdbgINSSFaturamento.Columns(GRID2_CR).FooterText = "TOTAL"
    tdbgINSSFaturamento.Columns(GRID2_BASEFOLHA).FooterText = CStr(FormatNumber(XLD_BASEFATURAMENTO, 2, True, True, True))
    tdbgINSSFaturamento.Columns(GRID2_FATURAMENTO).FooterText = CStr(FormatNumber(XLD_FATURAMENTO, 2, True, True, True))
    tdbgINSSFaturamento.Columns(GRID2_VALORRETIDO).FooterText = CStr(FormatNumber(XLD_VALORRETIDO, 2, True, True, True))
    tdbgINSSFaturamento.Columns(GRID2_PROVISAO).FooterText = CStr(FormatNumber(XLD_PROVISAO, 2, True, True, True))

    LerBancoDados = XLD_TOTALGERAL
End Function

Private Sub InsereContasReceberProvisao(Imposto As String, NumeroProvisao As Integer, Lote As Integer, ContaCorrente As Integer, ContaContabilDestino_CUSTO As Integer, ContaContabilDestino_DESPESA As Integer, ValorProvisao As Double, TipoDocumentoReceber As Integer, dados As XArrayDB)
        Dim XLI_I As Integer
        Dim XLI_FATURA As Long
        Dim XLI_IDNOTAFISCAL As Long
        Dim XLI_IDDUPLICATA As Long
        Dim XLO_RS As ADODB.Recordset
        Dim XLI_J As Integer
        Dim XLO_CR As ADODB.Recordset
        
        SubQOpenRecordset XLO_RS, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
        XLO_RS.AddNew
    
        XLI_FATURA = FunPegaGuardaUltimo("F")
        XLO_RS!nofi_dt_emissao = Format$(dtpProvisao.Value, "DD/MM/YY")
        XLO_RS!nofi_tx_tipomov = "E"
        XLO_RS!nofi_tx_status = "R"
        XLO_RS!nofi_nr_documento = Format(FunPegaGuardaUltimo("D"), "A000000000")
        XLO_RS!nofi_nr_provisao = NumeroProvisao
        XLO_RS!focl_cd_forncli = Null
        XLO_RS!nofi_tx_serie = "U"
        XLO_RS!tido_cd_TipoDoc = TipoDocumentoReceber
        XLO_RS!nofi_dt_entrada = Format$(dtpProvisao.Value, "DD/MM/YY")
        XLO_RS!nofi_tx_historico = "CRÉDITO RETENÇÕES INSS " & Format$(dtpProvisao.Value, "MM/YYYY")
        XLO_RS!nofi_vl_valor = ValorProvisao
        
        If (dados.UpperBound(1) > 1) Then
            XLO_RS!nofi_tx_distribuir = "S"
        Else
            XLO_RS!nofi_tx_distribuir = "N"
        End If
        
        XLO_RS!nofi_nr_fatura = XLI_FATURA
        XLO_RS!nofi_tx_tipofatura = "1"
        XLO_RS!empr_cd_empresa = PCodEmpresa
        
        XLO_RS.Update
        XLI_IDNOTAFISCAL = XLO_RS!nofi_cd_notafiscal
        XLO_RS.Close
       
        XLI_J = 0
        While XLI_J <= XFV_INSSFATURAMENTO.UpperBound(1)
            If (CDbl(XFV_INSSFATURAMENTO(XLI_J, GRID2_VALORRETIDO)) > 0) Then
            
                SubQOpenRecordset XLO_CR, "SELECT cere_tx_classe FROM CentroResultados WHERE cere_cd_Pcr = '" & dados(XLI_J, GRID2_CODIGOCR) & "' AND empr_cd_Empresa = " & CStr(PCodEmpresa) & "", Dinamico
                    
                Conexao.Execute "INSERT INTO DISTRIBUICAO " & _
                        "(" & _
                        "    plco_cd_Conta, " & _
                        "    cere_cd_Pcr, " & _
                        "    nofi_cd_notafiscal, " & _
                        "    dist_vl_valor, " & _
                        "    dist_vl_GlosaDevolucao, " & _
                        "    iden_cd_Projeto " & _
                        ") " & _
                        "VALUES " & _
                        "( " & _
                        "    " & IIf(XLO_CR!cere_tx_classe = "R", ContaContabilDestino_CUSTO, ContaContabilDestino_DESPESA) & ", " & _
                        "    " & dados(XLI_J, GRID2_CODIGOCR) & ", " & _
                        "    " & XLI_IDNOTAFISCAL & ", " & _
                        "    " & Replace(CDbl(dados(XLI_J, GRID2_VALORRETIDO)), ",", ".") & ", " & _
                        "    0, " & _
                        "    NULL " & _
                        ")"
            End If
            XLI_J = XLI_J + 1
        Wend
        
        SubQOpenRecordset XLO_RS, "SELECT * FROM Duplicatas WHERE dupl_cd_duplicata = -1", Dinamico
        XLO_RS.AddNew
        
        XLO_RS!dupl_nr_duplicata = "U"
        XLO_RS!dupl_dt_vencimento = Format$(dtpProvisao.Value, "DD/MM/YY")
        XLO_RS!dupl_vl_GlosaDevolucao = 0
        XLO_RS!dupl_vl_valor = ValorProvisao
        XLO_RS!dupl_tx_status = "R"
        XLO_RS!dupl_tx_tipopagrec = "4"
        XLO_RS!dupl_tx_docpagrec = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
        XLO_RS!coco_cd_codigo = ContaCorrente
        XLO_RS!bafo_cd_codigo = Null
        XLO_RS!dupl_tx_debcred = "C"
        XLO_RS!dupl_nr_fatura = XLI_FATURA
        XLO_RS!dupl_dt_pagrec = Format$(dtpProvisao.Value, "DD/MM/YY")
        
        XLO_RS.Update
        XLI_IDDUPLICATA = XLO_RS!dupl_cd_Duplicata
        XLO_RS.Close
End Sub

Private Sub InsereProvisao(HistoricoProvisao As String, ColunaProvisao As Integer, NumeroProvisao As Integer, Lote As Integer, ContaCorrenteOrigem As Integer, ContaCorrenteDestino As Integer, ValorProvisao As Double, TipoDocumentoPagar As Integer, TipoDocumentoReceber As Integer)
        Dim XLI_I As Integer
        Dim XLI_J As Integer
        Dim XLI_FATURA As Long
        Dim XLI_IDNOTAFISCAL As Long
        Dim XLI_IDDUPLICATA As Long
        Dim XLI_CONTACONTABILORIGEM As Integer
'        Dim XLI_CONTACONTABILDESTINO As Integer
        Dim XLI_CONTACONTABILDESTINO_CUSTO As Integer
        Dim XLI_CONTACONTABILDESTINO_DESPESA As Integer
        Dim XLO_RS As ADODB.Recordset
        Dim XLI_DISTRIBUIDO As Integer
        Dim XLO_CR As ADODB.Recordset
        
        'Alteração filtro CC por CGC Raiz - Samuel 27/09/18
        If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
            SubQOpenRecordset XLO_RS, "SELECT coco_cd_codigo, plco_cd_Conta, plco_cd_ContaCusto FROM ContasCorrente WHERE coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' AND coco_cd_codigo IN (" & ContaCorrenteOrigem & ", " & ContaCorrenteDestino & ")", Estatico
        Else
            SubQOpenRecordset XLO_RS, "SELECT coco_cd_codigo, plco_cd_Conta, plco_cd_ContaCusto FROM ContasCorrente WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & " AND coco_cd_codigo IN (" & ContaCorrenteOrigem & ", " & ContaCorrenteDestino & ")", Estatico
        End If
        
        While Not XLO_RS.EOF
            If XLO_RS!coco_cd_codigo = ContaCorrenteOrigem Then
                XLI_CONTACONTABILORIGEM = XLO_RS!plco_cd_conta
            ElseIf XLO_RS!coco_cd_codigo = ContaCorrenteDestino Then
                If HistoricoProvisao = "INSS RETIDO FUNCIONÁRIOS" Then
                    XLI_CONTACONTABILDESTINO_CUSTO = DatContaCusto.Recordset("plco_cd_conta")
                Else
                    XLI_CONTACONTABILDESTINO_CUSTO = XLO_RS!plco_cd_ContaCusto
                    XLI_CONTACONTABILDESTINO_DESPESA = XLO_RS!plco_cd_conta
                End If
            End If
            XLO_RS.MoveNext
        Wend
        XLO_RS.Close
  
        For XLI_I = 0 To 1 Step 1
            SubQOpenRecordset XLO_RS, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
            XLO_RS.AddNew
        
            XLI_FATURA = FunPegaGuardaUltimo("F")
            XLO_RS!nofi_dt_emissao = Format$(dtpProvisao.Value, "DD/MM/YY")
            
            If XLI_I = 0 Then
                XLO_RS!nofi_tx_tipomov = "S"
            Else
                XLO_RS!nofi_tx_tipomov = "E"
            End If
            
            XLO_RS!nofi_tx_status = "R"
            XLO_RS!nofi_nr_documento = Format(FunPegaGuardaUltimo("D"), "A000000000")
            XLO_RS!nofi_nr_provisao = NumeroProvisao
            XLO_RS!focl_cd_forncli = Null
            XLO_RS!nofi_tx_serie = "U"
            
            If XLI_I = 0 Then
                XLO_RS!tido_cd_TipoDoc = TipoDocumentoPagar
            Else
                XLO_RS!tido_cd_TipoDoc = TipoDocumentoReceber
            End If
            
            XLO_RS!nofi_dt_entrada = Format$(dtpProvisao.Value, "DD/MM/YY")
            XLO_RS!nofi_tx_historico = "PG PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY")
            XLO_RS!nofi_vl_valor = ValorProvisao
            
            XLI_DISTRIBUIDO = 0
            
            Dim i As Integer
            For i = 0 To XFV_BASESALARIOS.UpperBound(1)
                If CDbl(XFV_BASESALARIOS(i, ColunaProvisao)) > 0 Then
                    XLI_DISTRIBUIDO = XLI_DISTRIBUIDO + 1
                End If
            Next i
            
            If (XLI_DISTRIBUIDO > 1) Then
                XLO_RS!nofi_tx_distribuir = "S"
            Else
                XLO_RS!nofi_tx_distribuir = "N"
            End If
            
            XLO_RS!nofi_nr_fatura = XLI_FATURA
            XLO_RS!nofi_tx_tipofatura = "1"
            XLO_RS!empr_cd_empresa = PCodEmpresa
            
            XLO_RS.Update
            XLI_IDNOTAFISCAL = XLO_RS!nofi_cd_notafiscal
            XLO_RS.Close
           
            XLI_J = 0
            While XLI_J <= XFV_BASESALARIOS.UpperBound(1)
                    If (CDbl(XFV_BASESALARIOS(XLI_J, ColunaProvisao)) <> 0) Then
                    
                        SubQOpenRecordset XLO_CR, "SELECT cere_tx_classe FROM CentroResultados WHERE cere_cd_Pcr = '" & XFV_BASESALARIOS(XLI_J, GRID1_CODIGOCR) & "' AND empr_cd_Empresa = " & CStr(PCodEmpresa) & "", Dinamico

                        Conexao.Execute "INSERT INTO DISTRIBUICAO " & _
                                "(" & _
                                "    plco_cd_Conta, " & _
                                "    cere_cd_Pcr, " & _
                                "    nofi_cd_notafiscal, " & _
                                "    dist_vl_valor, " & _
                                "    dist_vl_GlosaDevolucao, " & _
                                "    iden_cd_Projeto " & _
                                ") " & _
                                "VALUES " & _
                                "( " & _
                                "    " & IIf(XLO_CR!cere_tx_classe = "R", XLI_CONTACONTABILDESTINO_CUSTO, XLI_CONTACONTABILDESTINO_DESPESA) & ", " & _
                                "    " & XFV_BASESALARIOS(XLI_J, GRID1_CODIGOCR) & ", " & _
                                "    " & XLI_IDNOTAFISCAL & ", " & _
                                "    " & Replace(CDbl(XFV_BASESALARIOS(XLI_J, ColunaProvisao)), ",", ".") & ", " & _
                                "    0, " & _
                                "    NULL " & _
                                ")"
                    End If
                    
                XLI_J = XLI_J + 1
            Wend
            
            SubQOpenRecordset XLO_RS, "SELECT * FROM Duplicatas WHERE dupl_cd_duplicata = -1", Dinamico
            XLO_RS.AddNew
            
            XLO_RS!dupl_nr_duplicata = "U"
            XLO_RS!dupl_dt_vencimento = Format$(dtpProvisao.Value, "DD/MM/YY")
            XLO_RS!dupl_vl_GlosaDevolucao = 0
            XLO_RS!dupl_vl_valor = ValorProvisao
            XLO_RS!dupl_tx_status = "R"
            XLO_RS!dupl_tx_tipopagrec = "4"
            XLO_RS!dupl_tx_docpagrec = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
            If (XLI_I = 0) Then
                XLO_RS!coco_cd_codigo = ContaCorrenteOrigem
            Else
                XLO_RS!coco_cd_codigo = ContaCorrenteDestino
            End If
            XLO_RS!bafo_cd_codigo = Null
            If (XLI_I = 0) Then
                XLO_RS!dupl_tx_debcred = "D"
            Else
                XLO_RS!dupl_tx_debcred = "C"
            End If
            XLO_RS!dupl_nr_fatura = XLI_FATURA
            XLO_RS!dupl_dt_pagrec = Format$(dtpProvisao.Value, "DD/MM/YY")
            
            XLO_RS.Update
            XLI_IDDUPLICATA = XLO_RS!dupl_cd_Duplicata
            XLO_RS.Close
            
            If (XLI_I = 1) Then
                XLI_J = 0
                While XLI_J <= XFV_BASESALARIOS.UpperBound(1)
                    If (CDbl(XFV_BASESALARIOS(XLI_J, ColunaProvisao)) <> 0) Then
                        
                        SubQOpenRecordset XLO_CR, "SELECT cere_tx_classe FROM CentroResultados WHERE cere_cd_Pcr = '" & XFV_BASESALARIOS(XLI_J, GRID1_CODIGOCR) & "' AND empr_cd_Empresa = " & CStr(PCodEmpresa) & "", Dinamico
                        
                        XGT_SQL = "INSERT INTO LANCAMENTOS " & _
                                "(" & _
                                    "   lanc_dt_data, " & _
                                    "   lanc_nr_Lote, " & _
                                    "   lanc_cd_Lanc, " & _
                                    "   empr_cd_empresa, " & _
                                    "   plco_cd_Debito, " & _
                                    "   cere_cd_PcrDebitar, " & _
                                    "   plco_cd_Credito, " & _
                                    "   cere_cd_PcrCreditar, " & _
                                    "   lanc_vl_valor, " & _
                                    "   lanc_tx_Historico, " & _
                                    "   lanc_tx_DescCustos, " & _
                                    "   iden_cd_Projeto, " & _
                                    "   lanc_cd_OrigemFin, " & _
                                    "   lanc_tx_Origem, " & _
                                    "   lanc_cd_Estoque, " & _
                                    "   lanc_cd_Patrimonio "
                            XGT_SQL = XGT_SQL & _
                                ") " & _
                                "VALUES " & _
                                "( "
   
                                If CDbl(XFV_BASESALARIOS(XLI_J, ColunaProvisao)) > 0 Then
                                    XGT_SQL = XGT_SQL & _
                                            "   " & FunNuloData(dtpProvisao.Value, NomeSgbd) & ", " & _
                                            "   " & Lote & ", " & _
                                            "   " & funDefinirCodigoLanc(dtpProvisao.Value, Lote) & ", " & _
                                            "   " & CStr(PCodEmpresa) & ", " & _
                                            "   " & IIf(XLO_CR!cere_tx_classe = "R", XLI_CONTACONTABILDESTINO_CUSTO, XLI_CONTACONTABILDESTINO_DESPESA) & ", " & _
                                            "   " & XFV_BASESALARIOS(XLI_J, GRID1_CODIGOCR) & ", " & _
                                            "   NULL, " & _
                                            "   NULL, " & _
                                            "   " & Replace(CDbl(XFV_BASESALARIOS(XLI_J, ColunaProvisao)), ",", ".") & ", " & _
                                            "   'PG PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   'PG PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   NULL, " & _
                                            "   " & XLI_IDDUPLICATA & ", " & _
                                            "   'FD', " & _
                                            "   null, " & _
                                            "   null " & _
                                        ")"
                                ElseIf (CDbl(XFV_BASESALARIOS(XLI_J, ColunaProvisao)) < 0) Then
                                    XGT_SQL = XGT_SQL & _
                                            "   " & FunNuloData(dtpProvisao.Value, NomeSgbd) & ", " & _
                                            "   " & Lote & ", " & _
                                            "   " & funDefinirCodigoLanc(dtpProvisao.Value, Lote) & ", " & _
                                            "   " & CStr(PCodEmpresa) & ", " & _
                                            "   NULL, " & _
                                            "   NULL, " & _
                                            "   " & IIf(XLO_CR!cere_tx_classe = "R", XLI_CONTACONTABILDESTINO_CUSTO, XLI_CONTACONTABILDESTINO_DESPESA) & ", " & _
                                            "   " & XFV_BASESALARIOS(XLI_J, GRID1_CODIGOCR) & ", " & _
                                            "   " & Replace(Abs(CDbl(XFV_BASESALARIOS(XLI_J, ColunaProvisao))), ",", ".") & ", " & _
                                            "   'PG PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   'PG PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   NULL, " & _
                                            "   " & XLI_IDDUPLICATA & ", " & _
                                            "   'FD', " & _
                                            "   null, " & _
                                            "   null " & _
                                        ")"
                                End If
                                
                            Conexao.Execute XGT_SQL
                    End If
                    XLI_J = XLI_J + 1
                Wend
                
                XGT_SQL = "INSERT INTO LANCAMENTOS " & _
                            "(" & _
                                "   lanc_dt_data, " & _
                                "   lanc_nr_Lote, " & _
                                "   lanc_cd_Lanc, " & _
                                "   empr_cd_empresa, " & _
                                "   plco_cd_Debito, " & _
                                "   cere_cd_PcrDebitar, " & _
                                "   plco_cd_Credito, " & _
                                "   cere_cd_PcrCreditar, " & _
                                "   lanc_vl_valor, " & _
                                "   lanc_tx_Historico, " & _
                                "   lanc_tx_DescCustos, " & _
                                "   iden_cd_Projeto, " & _
                                "   lanc_cd_OrigemFin, " & _
                                "   lanc_tx_Origem, " & _
                                "   lanc_cd_Estoque, " & _
                                "   lanc_cd_Patrimonio "
                XGT_SQL = XGT_SQL & _
                                ") " & _
                                "VALUES " & _
                                "( "
                XGT_SQL = XGT_SQL & _
                                "   " & FunNuloData(dtpProvisao.Value, NomeSgbd) & ", " & _
                                "   " & Lote & ", " & _
                                "   " & funDefinirCodigoLanc(dtpProvisao.Value, Lote) & ", " & _
                                "   " & CStr(PCodEmpresa) & ", " & _
                                "   NULL, " & _
                                "   NULL, " & _
                                "   " & XLI_CONTACONTABILORIGEM & ", " & _
                                "   NULL, " & _
                                "   " & Replace(ValorProvisao, ",", ".") & ", " & _
                                "   'PG PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                "   'PG PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                "   NULL, " & _
                                "   " & XLI_IDDUPLICATA & ", " & _
                                "   'FD', " & _
                                "   null, " & _
                                "   null " & _
                            ")"
                                
                            Conexao.Execute XGT_SQL
            End If
        Next XLI_I
End Sub

Private Sub InsereProvisaoINSSFolha(HistoricoProvisao As String, ColunaProvisao As Integer, NumeroProvisao As Integer, Lote As Integer, ContaCorrenteOrigem As Integer, ContaCorrenteDestino As Integer, ValorProvisao As Double, TipoDocumentoPagar As Integer, TipoDocumentoReceber As Integer)
        Dim XLI_I As Integer
        Dim XLI_J As Integer
        Dim XLI_FATURA As Long
        Dim XLI_IDNOTAFISCAL As Long
        Dim XLI_IDDUPLICATA As Long
        Dim XLI_CONTACONTABILORIGEM As Integer
        Dim XLI_CONTACONTABILDESTINO_CUSTO As Integer
        Dim XLI_CONTACONTABILDESTINO_DESPESA As Integer
        Dim XLO_RS As ADODB.Recordset
        Dim XLI_DISTRIBUIDO As Integer
        Dim XLO_CR As ADODB.Recordset
        
        Dim XLD_TOTALRETIDO As Double
          
        SubQOpenRecordset XLO_RS, "SELECT coco_cd_codigo, plco_cd_Conta, plco_cd_ContaCusto FROM ContasCorrente WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & " AND coco_cd_codigo IN (" & ContaCorrenteOrigem & ", " & ContaCorrenteDestino & ")", Estatico
        While Not XLO_RS.EOF
            If XLO_RS!coco_cd_codigo = ContaCorrenteOrigem Then
                XLI_CONTACONTABILORIGEM = XLO_RS!plco_cd_conta
            ElseIf XLO_RS!coco_cd_codigo = ContaCorrenteDestino Then
                XLI_CONTACONTABILDESTINO_CUSTO = XLO_RS!plco_cd_ContaCusto
                XLI_CONTACONTABILDESTINO_DESPESA = XLO_RS!plco_cd_conta
            End If
            XLO_RS.MoveNext
        Wend
        XLO_RS.Close

        'TOTAL RETIDO
        XLI_J = 0
        XLD_TOTALRETIDO = 0
        While XLI_J <= XFV_INSSFATURAMENTO.UpperBound(1)
            If (CDbl(XFV_INSSFATURAMENTO(XLI_J, GRID2_VALORRETIDO)) > 0) Then
                XLD_TOTALRETIDO = XLD_TOTALRETIDO + CDbl(XFV_INSSFATURAMENTO(XLI_J, GRID2_VALORRETIDO))
            End If
            XLI_J = XLI_J + 1
        Wend
            
        'INSERE CREDITO NA CONTA DE PROVISAO DO IMPOSTO
        InsereContasReceberProvisao Imposto, NumeroProvisao, Lote, ContaCorrenteDestino, XLI_CONTACONTABILDESTINO_CUSTO, XLI_CONTACONTABILDESTINO_DESPESA, XLD_TOTALRETIDO, TipoDocumentoReceber, XFV_INSSFATURAMENTO
            
        For XLI_I = 0 To 1 Step 1
            SubQOpenRecordset XLO_RS, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
            XLO_RS.AddNew
        
            XLI_FATURA = FunPegaGuardaUltimo("F")
            XLO_RS!nofi_dt_emissao = Format$(dtpProvisao.Value, "DD/MM/YY")
            
            If XLI_I = 0 Then
                XLO_RS!nofi_tx_tipomov = "S"
            Else
                XLO_RS!nofi_tx_tipomov = "E"
            End If
            
            XLO_RS!nofi_tx_status = "R"
            XLO_RS!nofi_nr_documento = Format(FunPegaGuardaUltimo("D"), "A000000000")
            XLO_RS!nofi_nr_provisao = NumeroProvisao
            XLO_RS!focl_cd_forncli = Null
            XLO_RS!nofi_tx_serie = "U"
            
            If XLI_I = 0 Then
                XLO_RS!tido_cd_TipoDoc = TipoDocumentoPagar
            Else
                XLO_RS!tido_cd_TipoDoc = TipoDocumentoReceber
            End If
            
            XLO_RS!nofi_dt_entrada = Format$(dtpProvisao.Value, "DD/MM/YY")
            XLO_RS!nofi_tx_historico = "PG PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY")
            XLO_RS!nofi_vl_valor = ValorProvisao
            
            XLI_DISTRIBUIDO = 0
            
            Dim i As Integer
            For i = 0 To XFV_INSSFATURAMENTO.UpperBound(1)
                If CDbl(XFV_INSSFATURAMENTO(i, ColunaProvisao)) > 0 Then
                    XLI_DISTRIBUIDO = XLI_DISTRIBUIDO + 1
                End If
            Next i
            
            If (XLI_DISTRIBUIDO > 1) Then
                XLO_RS!nofi_tx_distribuir = "S"
            Else
                XLO_RS!nofi_tx_distribuir = "N"
            End If
            
            XLO_RS!nofi_nr_fatura = XLI_FATURA
            XLO_RS!nofi_tx_tipofatura = "1"
            XLO_RS!empr_cd_empresa = PCodEmpresa
            
            XLO_RS.Update
            XLI_IDNOTAFISCAL = XLO_RS!nofi_cd_notafiscal
            XLO_RS.Close
           
            XLI_J = 0
            While XLI_J <= XFV_INSSFATURAMENTO.UpperBound(1)
                    If (CDbl(XFV_INSSFATURAMENTO(XLI_J, ColunaProvisao)) <> 0) Then
                    
                        SubQOpenRecordset XLO_CR, "SELECT cere_tx_classe FROM CentroResultados WHERE cere_cd_Pcr = '" & XFV_INSSFATURAMENTO(XLI_J, GRID2_CODIGOCR) & "' AND empr_cd_Empresa = " & CStr(PCodEmpresa) & "", Dinamico
                        
                        Conexao.Execute "INSERT INTO DISTRIBUICAO " & _
                                "(" & _
                                "    plco_cd_Conta, " & _
                                "    cere_cd_Pcr, " & _
                                "    nofi_cd_notafiscal, " & _
                                "    dist_vl_valor, " & _
                                "    dist_vl_GlosaDevolucao, " & _
                                "    iden_cd_Projeto " & _
                                ") " & _
                                "VALUES " & _
                                "( " & _
                                "    " & IIf(XLO_CR!cere_tx_classe = "R", XLI_CONTACONTABILDESTINO_CUSTO, XLI_CONTACONTABILDESTINO_DESPESA) & ", " & _
                                "    " & XFV_INSSFATURAMENTO(XLI_J, GRID2_CODIGOCR) & ", " & _
                                "    " & XLI_IDNOTAFISCAL & ", " & _
                                "    " & Replace(CDbl(XFV_INSSFATURAMENTO(XLI_J, ColunaProvisao)), ",", ".") & ", " & _
                                "    0, " & _
                                "    NULL " & _
                                ")"
                    
                    End If
                                       
                XLI_J = XLI_J + 1
            Wend
            
            SubQOpenRecordset XLO_RS, "SELECT * FROM Duplicatas WHERE dupl_cd_duplicata = -1", Dinamico
            XLO_RS.AddNew
            
            XLO_RS!dupl_nr_duplicata = "U"
            XLO_RS!dupl_dt_vencimento = Format$(dtpProvisao.Value, "DD/MM/YY")
            XLO_RS!dupl_vl_GlosaDevolucao = 0
            XLO_RS!dupl_vl_valor = ValorProvisao
            XLO_RS!dupl_tx_status = "R"
            XLO_RS!dupl_tx_tipopagrec = "4"
            XLO_RS!dupl_tx_docpagrec = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
            If (XLI_I = 0) Then
                XLO_RS!coco_cd_codigo = ContaCorrenteOrigem
            Else
                XLO_RS!coco_cd_codigo = ContaCorrenteDestino
            End If
            XLO_RS!bafo_cd_codigo = Null
            If (XLI_I = 0) Then
                XLO_RS!dupl_tx_debcred = "D"
            Else
                XLO_RS!dupl_tx_debcred = "C"
            End If
            XLO_RS!dupl_nr_fatura = XLI_FATURA
            XLO_RS!dupl_dt_pagrec = Format$(dtpProvisao.Value, "DD/MM/YY")
            
            XLO_RS.Update
            XLI_IDDUPLICATA = XLO_RS!dupl_cd_Duplicata
            XLO_RS.Close
            
            If (XLI_I = 1) Then
                XLI_J = 0
                While XLI_J <= XFV_INSSFATURAMENTO.UpperBound(1)
                    If (CDbl(XFV_INSSFATURAMENTO(XLI_J, ColunaProvisao)) <> 0) Then
                        
                        SubQOpenRecordset XLO_CR, "SELECT cere_tx_classe FROM CentroResultados WHERE cere_cd_Pcr = '" & XFV_INSSFATURAMENTO(XLI_J, GRID2_CODIGOCR) & "' AND empr_cd_Empresa = " & CStr(PCodEmpresa) & "", Dinamico
                        
                        XGT_SQL = "INSERT INTO LANCAMENTOS " & _
                                "(" & _
                                    "   lanc_dt_data, " & _
                                    "   lanc_nr_Lote, " & _
                                    "   lanc_cd_Lanc, " & _
                                    "   empr_cd_empresa, " & _
                                    "   plco_cd_Debito, " & _
                                    "   cere_cd_PcrDebitar, " & _
                                    "   plco_cd_Credito, " & _
                                    "   cere_cd_PcrCreditar, " & _
                                    "   lanc_vl_valor, " & _
                                    "   lanc_tx_Historico, " & _
                                    "   lanc_tx_DescCustos, " & _
                                    "   iden_cd_Projeto, " & _
                                    "   lanc_cd_OrigemFin, " & _
                                    "   lanc_tx_Origem, " & _
                                    "   lanc_cd_Estoque, " & _
                                    "   lanc_cd_Patrimonio "
                            XGT_SQL = XGT_SQL & _
                                ") " & _
                                "VALUES " & _
                                "( "
                                
                                If CDbl(XFV_INSSFATURAMENTO(XLI_J, ColunaProvisao)) > 0 Then
                                    XGT_SQL = XGT_SQL & _
                                            "   " & FunNuloData(dtpProvisao.Value, NomeSgbd) & ", " & _
                                            "   " & Lote & ", " & _
                                            "   " & funDefinirCodigoLanc(dtpProvisao.Value, Lote) & ", " & _
                                            "   " & CStr(PCodEmpresa) & ", " & _
                                            "   " & IIf(XLO_CR!cere_tx_classe = "R", XLI_CONTACONTABILDESTINO_CUSTO, XLI_CONTACONTABILDESTINO_DESPESA) & ", " & _
                                            "   " & XFV_INSSFATURAMENTO(XLI_J, GRID2_CODIGOCR) & ", " & _
                                            "   NULL, " & _
                                            "   NULL, " & _
                                            "   " & Replace(CDbl(XFV_INSSFATURAMENTO(XLI_J, ColunaProvisao)), ",", ".") & ", " & _
                                            "   'PG PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   'PG PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   NULL, " & _
                                            "   " & XLI_IDDUPLICATA & ", " & _
                                            "   'FD', " & _
                                            "   null, " & _
                                            "   null " & _
                                        ")"
                                ElseIf (CDbl(XFV_INSSFATURAMENTO(XLI_J, ColunaProvisao)) < 0) Then
                                    XGT_SQL = XGT_SQL & _
                                            "   " & FunNuloData(dtpProvisao.Value, NomeSgbd) & ", " & _
                                            "   " & Lote & ", " & _
                                            "   " & funDefinirCodigoLanc(dtpProvisao.Value, Lote) & ", " & _
                                            "   " & CStr(PCodEmpresa) & ", " & _
                                            "   NULL, " & _
                                            "   NULL, " & _
                                            "   " & IIf(XLO_CR!cere_tx_classe = "R", XLI_CONTACONTABILDESTINO_CUSTO, XLI_CONTACONTABILDESTINO_DESPESA) & ", " & _
                                            "   " & XFV_INSSFATURAMENTO(XLI_J, GRID2_CODIGOCR) & ", " & _
                                            "   " & Replace(Abs(CDbl(XFV_INSSFATURAMENTO(XLI_J, ColunaProvisao))), ",", ".") & ", " & _
                                            "   'PG PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   'PG PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   NULL, " & _
                                            "   " & XLI_IDDUPLICATA & ", " & _
                                            "   'FD', " & _
                                            "   null, " & _
                                            "   null " & _
                                        ")"
                                End If
                                
                            Conexao.Execute XGT_SQL
                    End If
                    XLI_J = XLI_J + 1
                Wend
                
                XGT_SQL = "INSERT INTO LANCAMENTOS " & _
                            "(" & _
                                "   lanc_dt_data, " & _
                                "   lanc_nr_Lote, " & _
                                "   lanc_cd_Lanc, " & _
                                "   empr_cd_empresa, " & _
                                "   plco_cd_Debito, " & _
                                "   cere_cd_PcrDebitar, " & _
                                "   plco_cd_Credito, " & _
                                "   cere_cd_PcrCreditar, " & _
                                "   lanc_vl_valor, " & _
                                "   lanc_tx_Historico, " & _
                                "   lanc_tx_DescCustos, " & _
                                "   iden_cd_Projeto, " & _
                                "   lanc_cd_OrigemFin, " & _
                                "   lanc_tx_Origem, " & _
                                "   lanc_cd_Estoque, " & _
                                "   lanc_cd_Patrimonio "
                XGT_SQL = XGT_SQL & _
                                ") " & _
                                "VALUES " & _
                                "( "
                XGT_SQL = XGT_SQL & _
                                "   " & FunNuloData(dtpProvisao.Value, NomeSgbd) & ", " & _
                                "   " & Lote & ", " & _
                                "   " & funDefinirCodigoLanc(dtpProvisao.Value, Lote) & ", " & _
                                "   " & CStr(PCodEmpresa) & ", " & _
                                "   NULL, " & _
                                "   NULL, " & _
                                "   " & XLI_CONTACONTABILORIGEM & ", " & _
                                "   NULL, " & _
                                "   " & Replace(ValorProvisao, ",", ".") & ", " & _
                                "   'PG PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                "   'PG PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                "   NULL, " & _
                                "   " & XLI_IDDUPLICATA & ", " & _
                                "   'FD', " & _
                                "   null, " & _
                                "   null " & _
                            ")"
                                
                            Conexao.Execute XGT_SQL
            End If
        Next XLI_I
End Sub

Private Sub cmdExport_Click()
    Dim sLine As String
    Dim tmpFile As String
    Dim outFile As String
    Dim i As Integer
    
    ' Sets the Dialog Title to Save File
    CommonDialog1.DialogTitle = "Salvar arquivo"
    ' Sets the File List box to Text File and All Files
    CommonDialog1.Filter = "Arquivo CSV (*.csv)|*.csv"
    ' Set the default files type to Text File
    CommonDialog1.FilterIndex = 1
    ' Sets the flags - Hide Read only, prompt to overwrite, and path must exist
    CommonDialog1.Flags = cdlOFNHideReadOnly + cdlOFNOverwritePrompt + cdlOFNPathMustExist
    ' Set dialog box so an error occurs if the dialogbox is cancelled
    CommonDialog1.CancelError = True
    ' Enables error handling to catch cancel error
    On Error Resume Next
    ' display the dialog box
    CommonDialog1.ShowSave
    If Err Then
        ' This code runs if the dialog was cancelled
        Exit Sub
    End If
    
    'Call your export function
    outFile = CommonDialog1.FileName
    tmpFile = outFile & ".tmp"
    
    tdbgDistribuicao.ExportToDelimitedFile tmpFile, , ";"
 
    Close tmpFile
    
    'Now use this to add the Headers (to a new file)
    Open tmpFile For Input As #1
    Open outFile For Output As #2
 
    'Write Headers
    For i = 0 To tdbgDistribuicao.Columns.Count - 1
         If i = 0 And tdbgDistribuicao.Columns(i).Visible Then
             sLine = Chr(34) & tdbgDistribuicao.Columns(i).Caption & Chr(34)
         ElseIf tdbgDistribuicao.Columns(i).Visible Then
             sLine = sLine & ";" & Chr(34) & tdbgDistribuicao.Columns(i).Caption & Chr(34)
         End If
    Next
 
    Print #2, sLine

     'Write contents of original file
    Do Until EOF(1)
         Line Input #1, sLine
         Print #2, sLine
    Loop
 
    Close #1
    Close #2
 
    Kill tmpFile
          
    Screen.MousePointer = vbDefault
    
    MsgBox "Total exportado: " & XFV_BASESALARIOS.Count(1) & " registros", vbInformation, "Informação"
    
End Sub

Private Sub CmdExportarINSSSobreFaturamento_Click()
  Dim sLine As String
    Dim tmpFile As String
    Dim outFile As String
    Dim i As Integer
    
    ' Sets the Dialog Title to Save File
    CommonDialog1.DialogTitle = "Salvar arquivo"
    ' Sets the File List box to Text File and All Files
    CommonDialog1.Filter = "Arquivo CSV (*.csv)|*.csv"
    ' Set the default files type to Text File
    CommonDialog1.FilterIndex = 1
    ' Sets the flags - Hide Read only, prompt to overwrite, and path must exist
    CommonDialog1.Flags = cdlOFNHideReadOnly + cdlOFNOverwritePrompt + cdlOFNPathMustExist
    ' Set dialog box so an error occurs if the dialogbox is cancelled
    CommonDialog1.CancelError = True
    ' Enables error handling to catch cancel error
    On Error Resume Next
    ' display the dialog box
    CommonDialog1.ShowSave
    If Err Then
        ' This code runs if the dialog was cancelled
        Exit Sub
    End If
    
    'Call your export function
    outFile = CommonDialog1.FileName
    tmpFile = outFile & ".tmp"
    
    tdbgINSSFaturamento.ExportToDelimitedFile tmpFile, , ";"
 
    Close tmpFile
    
    'Now use this to add the Headers (to a new file)
    Open tmpFile For Input As #1
    Open outFile For Output As #2
 
    'Write Headers
    For i = 0 To tdbgINSSFaturamento.Columns.Count - 1
         If i = 0 And tdbgINSSFaturamento.Columns(i).Visible Then
             sLine = Chr(34) & tdbgINSSFaturamento.Columns(i).Caption & Chr(34)
         ElseIf tdbgINSSFaturamento.Columns(i).Visible Then
             sLine = sLine & ";" & Chr(34) & tdbgINSSFaturamento.Columns(i).Caption & Chr(34)
         End If
    Next
 
    Print #2, sLine

     'Write contents of original file
    Do Until EOF(1)
         Line Input #1, sLine
         Print #2, sLine
    Loop
 
    Close #1
    Close #2
 
    Kill tmpFile
          
    Screen.MousePointer = vbDefault
    
    MsgBox "Total exportado: " & XFV_INSSFATURAMENTO.Count(1) & " registros", vbInformation, "Informação"
End Sub

Private Sub cmdImportarDados_Click()
    Dim XLD_TOTALGERAL As Double
    
    XFV_BASESALARIOS.ReDim 0, 0, 0, 13
    XFV_BASESALARIOS.Clear
    tdbgDistribuicao.Array = XFV_BASESALARIOS
    
    XFV_INSSFATURAMENTO.ReDim 0, 0, 0, 6
    XFV_INSSFATURAMENTO.Clear
    tdbgINSSFaturamento.Array = XFV_INSSFATURAMENTO
    
    If (optConsiderarProventos.Value = True) Then
        If FunObrigatorioTXT(txtINSS, "Percentual de INSS é Obrigatório") Then Exit Sub
    ElseIf (optConsideraContaSalario.Value = True) Then
        If FunObrigatorioCBO(CboPlanoContasCusto, "Conta Contábil de Custo é Obrigatório") Then Exit Sub
        If FunObrigatorioCBO(CboPlanoContasDespesa, "Conta Contábil de Despesa é Obrigatório") Then Exit Sub
        If (PEmpresa = "QUALIDADOS C. E SISTEMAS LTDA SALVADOR" And xChave <= 0) Then
            If FunObrigatorioTXT(txtINSS, "Percentual de INSS é Obrigatório") Then Exit Sub
        End If
    End If
    
    If (optConsiderarProvisoes.Value = True Or optConsiderarProventos.Value = True) Then
        XLD_TOTALGERAL = LerArquivo
    Else
        XLD_TOTALGERAL = LerBancoDados
    End If
    
    tdbgDistribuicao.ReBind
    Set tdbgDistribuicao.Array = XFV_BASESALARIOS
    
    tdbgINSSFaturamento.ReBind
    Set tdbgINSSFaturamento.Array = XFV_INSSFATURAMENTO
    
    lblTotalGeralProvisao.Caption = CStr(FormatNumber(XLD_TOTALGERAL, 2, True, True, True))
End Sub

Private Function validaCampos() As Boolean
    Dim result As Boolean
    Dim message As String
    
    result = False
    message = ""
 _
    If cboCCProvisao13Origem.Text = "" Then
        message = message & "Conta corrente origem para 13º é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCProvisao13Destino.Text = "" Then
        message = message & "Conta corrente destino para 13º é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCProvisaoINSS13Origem.Text = "" Then
        message = message & "Conta corrente origem para INSS 13º é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCProvisaoINSS13Destino.Text = "" Then
        message = message & "Conta corrente destino para INSS 13º é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCProvisaoFGTS13Origem.Text = "" Then
        message = message & "Conta corrente origem para FGTS 13º é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCProvisaoFGTS13Destino.Text = "" Then
        message = message & "Conta corrente destino para FGTS 13º é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCProvisaoMultaFGTS13Origem.Text = "" Then
        message = message & "Conta corrente origem para Multa FGTS 13º é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCProvisaoMultaFGTS13Destino.Text = "" Then
        message = message & "Conta corrente destino para Multa FGTS 13º é obrigatório" & vbCrLf
    End If
    
    If cboCCProvisaoFeriasOrigem.Text = "" Then
        message = message & "Conta corrente origem para Férias é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCProvisaoFeriasDestino.Text = "" Then
        message = message & "Conta corrente destino para Férias é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCProvisaoINSSFeriasOrigem.Text = "" Then
        message = message & "Conta corrente origem para INSS sobre Férias é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCProvisaoINSSFeriasDestino.Text = "" Then
        message = message & "Conta corrente destino para INSS sobre Férias é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCProvisaoFGTSFeriasOrigem.Text = "" Then
        message = message & "Conta corrente origem para FGTS sobre Férias é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCProvisaoFGTSFeriasDestino.Text = "" Then
        message = message & "Conta corrente destino para FGTS sobre Férias é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCProvisaoMultaFGTSFeriasOrigem.Text = "" Then
        message = message & "Conta corrente origem para Multa FGTS sobre Férias é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCProvisaoMultaFGTSFeriasDestino.Text = "" Then
        message = message & "Conta corrente destino para Multa FGTS sobre Férias é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCProvisaoMultaFGTSOrigem.Text = "" Then
        message = message & "Conta corrente origem para Multa sobre FGTS é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCProvisaoMultaFGTS13Destino.Text = "" Then
        message = message & "Conta corrente destino para Multa sobre FGTS é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCProvisaoINSSSalariosOrigem.Text = "" Then
        message = message & "Conta corrente origem para INSS sobre Faturamento é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCProvisaoINSSSalariosDestino.Text = "" Then
        message = message & "Conta corrente destino para INSS sobre Faturamento é obrigatório" & vbCrLf
        result = True
    End If
    
    If result = True Then
         MsgBox message, vbInformation, "Informação"
    End If
       
    validaCampos = result
    
End Function

Private Sub cmdGravar_Click()
    Dim XLI_TIPODOCPAGAR As Integer
    Dim XLI_TIPODOCRECEBER As Integer
    Dim XLI_PROVISAO As Integer
    Dim XLI_LOTE As Integer
    Dim XLI_I As Integer
    Dim XGT_SQL As String
    'PEGA OS CODIGOS DOS TIPOS DE DOCUMENTOS PARA PAGAR E RECEBER
    Dim XLO_RS As ADODB.Recordset
    Dim XLO_ProvisaoFolha As ADODB.Recordset
    
    Me.MousePointer = vbHourglass
    
    If validaCampos = True Then
        Exit Sub
    End If
       
    SubQOpenRecordset XLO_ProvisaoFolha, "SELECT * FROM ContasProvisaoFolha WHERE empr_cd_empresa =" & PCodEmpresa, "Estatico"
    
    'Armazena o plano de contas selecionado pelo usuário na tabela Empresas
    '              SubQOpenRecordset XLO_RS, "SELECT plco_cd_CodReduzido_ProvisaoFolhaPag FROM Empresas WHERE empr_cd_Empresa = " & CStr(PCodEmpresa) & "", Dinamico
    '              XLO_RS!plco_cd_CodReduzido_ProvisaoFolhaPag = DatConta.Recordset.Fields("plco_cd_codreduzido").Value
    '              XLO_RS.Update
    
    If (XLO_ProvisaoFolha.BOF And XLO_ProvisaoFolha.EOF) Then
        XGT_SQL = "INSERT INTO ContasProvisaoFolha " & _
              "(" & _
              "empr_cd_empresa, coco_cd_origem13, coco_cd_destino13, coco_cd_origemINSS, coco_cd_destinoINSS," & _
              "coco_cd_origemFGTS, coco_cd_destinoFGTS, coco_cd_origemMultaFGTS13, coco_cd_destinoMultaFGTS13," & _
              "coco_cd_origemFerias, coco_cd_destinoFerias, coco_cd_origemINSSFerias, coco_cd_destinoINSSFerias," & _
              "coco_cd_origemFGTSFerias, coco_cd_destinoFGTSFerias, coco_cd_origemMultaFGTSFerias, coco_cd_destinoMultaFGTSFerias," & _
              "coco_cd_origemMultaFGTS, coco_cd_destinoMultaFGTS, coco_cd_origemINSSFaturamento, coco_cd_destinoINSSFaturamento" & _
              ") VALUES ( " & _
              " " & PCodEmpresa & "," & CInt(txtCCProvisao13Origem.Text) & "," & CInt(txtCCProvisao13Destino.Text) & ", " & CInt(txtCCProvisaoINSS13Origem.Text) & "," & CInt(txtCCProvisaoINSS13Destino.Text) & "," & _
              " " & CInt(txtCCProvisaoFGTS13Origem.Text) & "," & CInt(txtCCProvisaoFGTS13Destino.Text) & "," & CInt(txtCCProvisaoMultaFGTS13Origem.Text) & ", " & CInt(txtCCProvisaoMultaFGTS13Destino.Text) & ", " & _
              " " & CInt(txtCCProvisaoFeriasOrigem.Text) & "," & CInt(txtCCProvisaoFeriasDestino.Text) & "," & CInt(txtCCProvisaoINSSFeriasOrigem.Text) & "," & CInt(txtCCProvisaoINSSFeriasDestino.Text) & ", " & _
              " " & CInt(txtCCProvisaoFGTSFeriasOrigem.Text) & "," & CInt(txtCCProvisaoFGTSFeriasDestino.Text) & "," & CInt(txtCCProvisaoMultaFGTSFeriasOrigem.Text) & "," & CInt(txtCCProvisaoMultaFGTSFeriasDestino.Text) & "," & _
              " " & CInt(txtCCProvisaoMultaFGTSOrigem.Text) & "," & CInt(txtCCProvisaoMultaFGTSDestino.Text) & "," & CInt(txtCCProvisaoINSSSalariosOrigem.Text) & "," & CInt(txtCCProvisaoINSSSalariosDestino.Text) & " )"
    Else
        XGT_SQL = "UPDATE ContasProvisaoFolha SET " & _
                  "coco_cd_origem13 = " & CInt(txtCCProvisao13Origem.Text) & ", coco_cd_destino13 = " & CInt(txtCCProvisao13Destino.Text) & ", coco_cd_origemINSS = " & CInt(txtCCProvisaoINSS13Origem.Text) & ", coco_cd_destinoINSS = " & CInt(txtCCProvisaoINSS13Destino.Text) & "," & _
                  "coco_cd_origemFGTS = " & CInt(txtCCProvisaoFGTS13Origem.Text) & ", coco_cd_destinoFGTS = " & CInt(txtCCProvisaoFGTS13Destino.Text) & ", coco_cd_origemMultaFGTS13 = " & CInt(txtCCProvisaoMultaFGTS13Origem.Text) & ", coco_cd_destinoMultaFGTS13 = " & CInt(txtCCProvisaoMultaFGTS13Destino.Text) & "," & _
                  "coco_cd_origemFGTSFerias = " & CInt(txtCCProvisaoFGTSFeriasOrigem.Text) & ", coco_cd_destinoFGTSFerias = " & CInt(txtCCProvisaoFGTSFeriasDestino.Text) & ", coco_cd_origemMultaFGTSFerias = " & CInt(txtCCProvisaoMultaFGTSOrigem.Text) & ", coco_cd_destinoMultaFGTSFerias = " & CInt(txtCCProvisaoMultaFGTSFeriasDestino.Text) & ", " & _
                  "coco_cd_origemMultaFGTS =  " & CInt(txtCCProvisaoMultaFGTSOrigem.Text) & ", coco_cd_destinoMultaFGTS = " & CInt(txtCCProvisaoMultaFGTSDestino.Text) & ", coco_cd_origemINSSFaturamento = " & CInt(txtCCProvisaoINSSSalariosOrigem.Text) & ", coco_cd_destinoINSSFaturamento = " & CInt(txtCCProvisaoINSSSalariosDestino.Text) & " " & _
                  " WHERE empr_cd_empresa = " & PCodEmpresa & ""
    End If
    
    Conexao.Execute XGT_SQL
    
    SubQOpenRecordset XLO_RS, "SELECT tido_cd_tipodoc, tido_tx_sigla FROM TipoDocumentos WHERE tido_tx_sigla IN ('TBCR', 'TBCP')", Estatico
    While Not XLO_RS.EOF
        
        If (XLO_RS!tido_tx_sigla = "TBCP") Then
            XLI_TIPODOCPAGAR = FunNulo(XLO_RS!tido_cd_TipoDoc)
        ElseIf (XLO_RS!tido_tx_sigla = "TBCR") Then
            XLI_TIPODOCRECEBER = FunNulo(XLO_RS!tido_cd_TipoDoc)
        End If
        
        XLO_RS.MoveNext
    Wend
    XLO_RS.Close
    Set XLO_RS = Nothing
    
    XLI_PROVISAO = FunPegaGuardaUltimo("P")
    
    SubQOpenRecordset XLO_RS, "SELECT * FROM Lancamentos WHERE lanc_dt_data = " & FunNuloData(dtpProvisao.Value, NomeSgbd) & " AND lanc_tx_origem LIKE 'F%' AND empr_cd_empresa = " & PCodEmpresa & " ORDER BY lanc_nr_lote DESC, lanc_cd_lanc DESC", Estatico
    If XLO_RS.EOF Then
       XLI_LOTE = (FunDefinirUltimoLote(dtpProvisao.Value))
    Else
       XLI_LOTE = XLO_RS!lanc_nr_Lote
    End If
    XLO_RS.Close

    XLI_I = 0
    While XLI_I <= XFV_BASESALARIOS.UpperBound(1)
         Conexao.Execute "INSERT INTO ProventosProvisao " & _
                 "(" & _
                 "    nofi_nr_provisao, " & _
                 "    cere_cd_Pcr, " & _
                 "    prpr_vl_totalproventos " & _
                 ") " & _
                 "VALUES " & _
                 "( " & _
                 "    " & XLI_PROVISAO & ", " & _
                 "    " & XFV_BASESALARIOS(XLI_I, GRID1_CODIGOCR) & ", " & _
                 "    " & Replace(CDbl(XFV_BASESALARIOS(XLI_I, GRID1_TOTALPROVENTOS)), ",", ".") & " " & _
                 ")"
            
        XLI_I = XLI_I + 1
    Wend
            
    Dim XLT_TIPO As String
    
    If (optConsiderarProvisoes.Value) Then
        XLT_TIPO = "1"
    ElseIf (optConsiderarProventos.Value) Then
        XLT_TIPO = "2"
    ElseIf (optConsideraContaSalario.Value) Then
        XLT_TIPO = "3"
    End If
    
    If optConsiderarProvisoes.Value = True Then
        Conexao.Execute "INSERT INTO Provisao (nofi_nr_provisao, prov_tx_tipo) VALUES( " & XLI_PROVISAO & ", '" & XLT_TIPO & "')"
    ElseIf optConsiderarProventos.Value = True Then
        Conexao.Execute "INSERT INTO Provisao " & _
                 "(" & _
                 "    nofi_nr_provisao, " & _
                 "    prov_vl_inss, " & _
                 "    prov_tx_tipo " & _
                 ") " & _
                 "VALUES " & _
                 "( " & _
                 "    " & XLI_PROVISAO & ", " & _
                 "    " & Replace(CDbl(txtINSS.Text), ",", ".") & ", " & _
                 "    '" & XLT_TIPO & "' " & _
                 ")"
    ElseIf optConsideraContaSalario.Value = True Then
        Conexao.Execute "INSERT INTO Provisao " & _
                 "(" & _
                 "    nofi_nr_provisao, " & _
                 "    plco_cd_conta, " & _
                 "    prov_vl_inss, " & _
                 "    prov_tx_tipo " & _
                 ") " & _
                 "VALUES " & _
                 "( " & _
                 "    " & XLI_PROVISAO & ", " & _
                 "    " & DatContaCusto.Recordset("plco_cd_conta") & ", " & _
                 "    " & Replace(CDbl(txtINSS.Text), ",", ".") & ", " & _
                 "    '" & XLT_TIPO & "' " & _
                 ")"
    End If
    
    If (CDbl(tdbgDistribuicao.Columns(GRID1_PROVISAO13).FooterText) <> 0) Then
        InsereProvisao "13º", GRID1_PROVISAO13, XLI_PROVISAO, XLI_LOTE, cboCCProvisao13Origem.BoundText, cboCCProvisao13Destino.BoundText, CDbl(tdbgDistribuicao.Columns(GRID1_PROVISAO13).FooterText), XLI_TIPODOCPAGAR, XLI_TIPODOCRECEBER
    End If
    
    If (CDbl(tdbgDistribuicao.Columns(GRID1_INSS13).FooterText) <> 0) Then
        InsereProvisao "INSS 13º", GRID1_INSS13, XLI_PROVISAO, XLI_LOTE, cboCCProvisaoINSS13Origem.BoundText, cboCCProvisaoINSS13Destino.BoundText, CDbl(tdbgDistribuicao.Columns(GRID1_INSS13).FooterText), XLI_TIPODOCPAGAR, XLI_TIPODOCRECEBER
    End If
    
    If (CDbl(tdbgDistribuicao.Columns(GRID1_FGTSMES).FooterText) <> 0) Then
        InsereProvisao "FGTS MÊS", GRID1_FGTSMES, XLI_PROVISAO, XLI_LOTE, cboCCProvisaoFGTS13Origem.BoundText, cboCCProvisaoFGTS13Destino.BoundText, CDbl(tdbgDistribuicao.Columns(GRID1_FGTSMES).FooterText), XLI_TIPODOCPAGAR, XLI_TIPODOCRECEBER
    End If
    
    If (CDbl(tdbgDistribuicao.Columns(GRID1_FGTS13).FooterText) <> 0) Then
        InsereProvisao "FGTS 13º", GRID1_FGTS13, XLI_PROVISAO, XLI_LOTE, cboCCProvisaoFGTS13Origem.BoundText, cboCCProvisaoFGTS13Destino.BoundText, CDbl(tdbgDistribuicao.Columns(GRID1_FGTS13).FooterText), XLI_TIPODOCPAGAR, XLI_TIPODOCRECEBER
    End If
    
    If (CDbl(tdbgDistribuicao.Columns(GRID1_MULTAFGTS13).FooterText) <> 0) Then
        InsereProvisao "MULTA FGTS 13º", GRID1_MULTAFGTS13, XLI_PROVISAO, XLI_LOTE, cboCCProvisaoMultaFGTS13Origem.BoundText, cboCCProvisaoMultaFGTS13Destino.BoundText, CDbl(tdbgDistribuicao.Columns(GRID1_MULTAFGTS13).FooterText), XLI_TIPODOCPAGAR, XLI_TIPODOCRECEBER
    End If
    
    If (CDbl(tdbgDistribuicao.Columns(GRID1_PROVISAOFERIAS).FooterText) <> 0) Then
        InsereProvisao "FÉRIAS", GRID1_PROVISAOFERIAS, XLI_PROVISAO, XLI_LOTE, cboCCProvisaoFeriasOrigem.BoundText, cboCCProvisaoFeriasDestino.BoundText, CDbl(tdbgDistribuicao.Columns(GRID1_PROVISAOFERIAS).FooterText), XLI_TIPODOCPAGAR, XLI_TIPODOCRECEBER
    End If
    
    If (CDbl(tdbgDistribuicao.Columns(GRID1_INSSFERIAS).FooterText) <> 0) Then
        InsereProvisao "INSS FÉRIAS", GRID1_INSSFERIAS, XLI_PROVISAO, XLI_LOTE, cboCCProvisaoINSSFeriasOrigem.BoundText, cboCCProvisaoINSSFeriasDestino.BoundText, CDbl(tdbgDistribuicao.Columns(GRID1_INSSFERIAS).FooterText), XLI_TIPODOCPAGAR, XLI_TIPODOCRECEBER
    End If
    
    If (CDbl(tdbgDistribuicao.Columns(GRID1_FGTSFERIAS).FooterText) <> 0) Then
        InsereProvisao "FGTS FÉRIAS", GRID1_FGTSFERIAS, XLI_PROVISAO, XLI_LOTE, cboCCProvisaoFGTSFeriasOrigem.BoundText, cboCCProvisaoFGTSFeriasDestino.BoundText, CDbl(tdbgDistribuicao.Columns(GRID1_FGTSFERIAS).FooterText), XLI_TIPODOCPAGAR, XLI_TIPODOCRECEBER
    End If
    
    If (CDbl(tdbgDistribuicao.Columns(GRID1_MULTAFGTSFERIAS).FooterText) <> 0) Then
        InsereProvisao "MULTA FGTS FÉRIAS", GRID1_MULTAFGTSFERIAS, XLI_PROVISAO, XLI_LOTE, cboCCProvisaoMultaFGTSFeriasOrigem.BoundText, cboCCProvisaoMultaFGTSFeriasDestino.BoundText, CDbl(tdbgDistribuicao.Columns(GRID1_MULTAFGTSFERIAS).FooterText), XLI_TIPODOCPAGAR, XLI_TIPODOCRECEBER
    End If
    
    If (CDbl(tdbgDistribuicao.Columns(GRID1_MULTAFGTS).FooterText) <> 0) Then
        InsereProvisao "MULTA FGTS", GRID1_MULTAFGTS, XLI_PROVISAO, XLI_LOTE, cboCCProvisaoMultaFGTSOrigem.BoundText, cboCCProvisaoMultaFGTSDestino.BoundText, CDbl(tdbgDistribuicao.Columns(GRID1_MULTAFGTS).FooterText), XLI_TIPODOCPAGAR, XLI_TIPODOCRECEBER
    End If
    
    If (CDbl(tdbgINSSFaturamento.Columns(GRID2_PROVISAO).FooterText) <> 0) Then
        InsereProvisaoINSSFolha "INSS COMPLEM. SALÁRIOS", GRID2_PROVISAO, XLI_PROVISAO, XLI_LOTE, cboCCProvisaoINSSSalariosOrigem.BoundText, cboCCProvisaoINSSSalariosDestino.BoundText, CDbl(tdbgINSSFaturamento.Columns(GRID2_PROVISAO).FooterText), XLI_TIPODOCPAGAR, XLI_TIPODOCRECEBER
    End If
    
    lblNumeroProvisao.Caption = CStr(Format(XLI_PROVISAO, "0"))
    
    CmdGravar.Enabled = False
    cmdImportarDados.Enabled = False
    
    Me.MousePointer = vbDefault
    
    MsgBox "Operação efetuada com sucesso", vbInformation, "Informação"
    
End Sub

Private Sub CmdSair_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    Dim XLO_RS As ADODB.Recordset
    Dim XLI_I As Integer
    Dim XLI_J As Integer
    Dim XLI_LINHA As Integer
    Dim XLI_COLUNA As Integer
    Dim XLD_TOTALPROVENTOS As Double
    Dim XLD_13 As Double
    Dim XLD_INSS13 As Double
    Dim XLD_FGTS13 As Double
    Dim XLD_MULTAFGTS13 As Double
    Dim XLD_FERIAS As Double
    Dim XLD_INSSFERIAS As Double
    Dim XLD_FGTSFERIAS As Double
    Dim XLD_MULTAFGTSFERIAS As Double
    Dim XLD_MULTAFGTS As Double
    Dim XLD_BASEFOLHA As Double
    Dim XLD_FATURAMENTO As Double
    Dim XLD_VALORRETIDO As Double
    Dim XLD_RETENCAO As Double
    Dim XLD_PROVISAO As Double
    Dim XLD_TOTALGERAL As Double
    Dim PlcoEmpresa As Object
    'Dim PlcoProvisaoFolhaPag As Object
    
    lblNumeroProvisao.Caption = ""

    If (XGT_MESTRABALHO = "00:00:00") Then
        dtpProvisao.Value = Now
    Else
        dtpProvisao.Value = DateAdd("d", -1, DateAdd("m", 1, XGT_MESTRABALHO))
    End If
    
    'Conta Contabil
    'subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' and (plco_tx_recdesp= 'D' or plco_tx_recdesp= 'G') ORDER BY plco_tx_desccontabil", Estatico
    'SubQOpenRecordset PlcoProvisaoFolhaPag, "SELECT plco_cd_CodReduzido_ProvisaoFolhaPag FROM Empresas WHERE empr_cd_empresa =" & PCodEmpresa, Estatico
    'If Not (PlcoProvisaoFolhaPag.EOF And PlcoProvisaoFolhaPag.BOF) Then
    'If Not IsNull(PlcoProvisaoFolhaPag!plco_cd_CodReduzido_ProvisaoFolhaPag) Then
    'MskConta.Text = PlcoProvisaoFolhaPag!plco_cd_CodReduzido_ProvisaoFolhaPag
    'Else
    'MskConta.Text = ""
    'End If
    'MskConta_LostFocus
    'End If
    
    subConectarControleDadosNV DatContaCusto, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' and (plco_tx_recdesp= 'D' or plco_tx_recdesp= 'G') ORDER BY plco_tx_desccontabil", Estatico
    subConectarControleDadosNV DatContaDespesa, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' and (plco_tx_recdesp= 'D' or plco_tx_recdesp= 'G') ORDER BY plco_tx_desccontabil", Estatico
    
    'Alteração filtro CC por CGC Raiz - Samuel 27/09/18
    
    If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
        subConectarControleDadosNV datCCProvisao13Origem, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'B' AND coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
        subConectarControleDadosNV datCCProvisao13Destino, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
    
        subConectarControleDadosNV datCCProvisaoINSS13Origem, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'B' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
        subConectarControleDadosNV datCCProvisaoINSS13Destino, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
    
        subConectarControleDadosNV datCCProvisaoFGTS13Origem, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'B' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
        subConectarControleDadosNV datCCProvisaoFGTS13Destino, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
    
        subConectarControleDadosNV datCCProvisaoMultaFGTS13Origem, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'B' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
        subConectarControleDadosNV datCCProvisaoMultaFGTS13Destino, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
    
        subConectarControleDadosNV datCCProvisaoFeriasOrigem, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'B' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
        subConectarControleDadosNV datCCProvisaoFeriasDestino, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
    
        subConectarControleDadosNV datCCProvisaoINSSFeriasOrigem, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'B' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
        subConectarControleDadosNV datCCProvisaoINSSFeriasDestino, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
    
        subConectarControleDadosNV datCCProvisaoFGTSFeriasOrigem, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'B' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
        subConectarControleDadosNV datCCProvisaoFGTSFeriasDestino, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
    
        subConectarControleDadosNV datCCProvisaoMultaFGTSFeriasOrigem, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'B' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
        subConectarControleDadosNV datCCProvisaoMultaFGTSFeriasDestino, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
    
        subConectarControleDadosNV datCCProvisaoMultaFGTSOrigem, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'B' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
        subConectarControleDadosNV datCCProvisaoMultaFGTSDestino, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico

        subConectarControleDadosNV datCCProvisaoINSSSalariosOrigem, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'B' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
        subConectarControleDadosNV datCCProvisaoINSSSalariosDestino, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
    Else
        subConectarControleDadosNV datCCProvisao13Origem, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'B' AND empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
        subConectarControleDadosNV datCCProvisao13Destino, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    
        subConectarControleDadosNV datCCProvisaoINSS13Origem, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'B' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
        subConectarControleDadosNV datCCProvisaoINSS13Destino, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    
        subConectarControleDadosNV datCCProvisaoFGTS13Origem, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'B' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
        subConectarControleDadosNV datCCProvisaoFGTS13Destino, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    
        subConectarControleDadosNV datCCProvisaoMultaFGTS13Origem, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'B' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
        subConectarControleDadosNV datCCProvisaoMultaFGTS13Destino, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    
        subConectarControleDadosNV datCCProvisaoFeriasOrigem, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'B' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
        subConectarControleDadosNV datCCProvisaoFeriasDestino, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    
        subConectarControleDadosNV datCCProvisaoINSSFeriasOrigem, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'B' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
        subConectarControleDadosNV datCCProvisaoINSSFeriasDestino, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    
        subConectarControleDadosNV datCCProvisaoFGTSFeriasOrigem, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'B' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
        subConectarControleDadosNV datCCProvisaoFGTSFeriasDestino, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    
        subConectarControleDadosNV datCCProvisaoMultaFGTSFeriasOrigem, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'B' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
        subConectarControleDadosNV datCCProvisaoMultaFGTSFeriasDestino, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    
        subConectarControleDadosNV datCCProvisaoMultaFGTSOrigem, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'B' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
        subConectarControleDadosNV datCCProvisaoMultaFGTSDestino, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico

        subConectarControleDadosNV datCCProvisaoINSSSalariosOrigem, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'B' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
        subConectarControleDadosNV datCCProvisaoINSSSalariosDestino, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    End If
    
    SubQOpenRecordset XLO_RS, "SELECT * FROM ContasProvisaoFolha WHERE empr_cd_empresa =" & PCodEmpresa, "Estatico"
    
    If Not (XLO_RS.BOF And XLO_RS.EOF) Then
        txtCCProvisao13Origem.Text = XLO_RS!coco_cd_origem13
        txtCCProvisao13Origem_LostFocus
        txtCCProvisaoINSS13Origem.Text = XLO_RS!coco_cd_origemINSS
        txtCCProvisaoINSS13Origem_LostFocus
        txtCCProvisaoFGTS13Origem.Text = XLO_RS!coco_cd_origemFGTS
        txtCCProvisaoFGTS13Origem_LostFocus
        txtCCProvisaoMultaFGTS13Origem.Text = XLO_RS!coco_cd_origemMultaFGTS13
        txtCCProvisaoMultaFGTS13Origem_LostFocus
        txtCCProvisaoFeriasOrigem.Text = XLO_RS!coco_cd_origemFerias
        txtCCProvisaoFeriasOrigem_LostFocus
        txtCCProvisaoINSSFeriasOrigem.Text = XLO_RS!coco_cd_origemINSSFerias
        txtCCProvisaoINSSFeriasOrigem_LostFocus
        txtCCProvisaoFGTSFeriasOrigem.Text = XLO_RS!coco_cd_origemFGTSFerias
        txtCCProvisaoFGTSFeriasOrigem_LostFocus
        txtCCProvisaoMultaFGTSFeriasOrigem.Text = XLO_RS!coco_cd_origemMultaFGTSFerias
        txtCCProvisaoMultaFGTSFeriasOrigem_LostFocus
        txtCCProvisaoMultaFGTSOrigem.Text = XLO_RS!coco_cd_origemMultaFGTS
        txtCCProvisaoMultaFGTSOrigem_LostFocus
        txtCCProvisaoINSSSalariosOrigem.Text = XLO_RS!coco_cd_origemINSSFaturamento
        txtCCProvisaoINSSSalariosOrigem_LostFocus
        txtCCProvisao13Destino.Text = XLO_RS!coco_cd_destino13
        txtCCProvisao13Destino_LostFocus
        txtCCProvisaoINSS13Destino.Text = XLO_RS!coco_cd_destinoINSS
        txtCCProvisaoINSS13Destino_LostFocus
        txtCCProvisaoFGTS13Destino.Text = XLO_RS!coco_cd_destinoFGTS
        txtCCProvisaoFGTS13Destino_LostFocus
        txtCCProvisaoMultaFGTS13Destino.Text = XLO_RS!coco_cd_destinoMultaFGTS13
        txtCCProvisaoMultaFGTS13Destino_LostFocus
        txtCCProvisaoFeriasDestino.Text = XLO_RS!coco_cd_destinoFerias
        txtCCProvisaoFeriasDestino_LostFocus
        txtCCProvisaoINSSFeriasDestino.Text = XLO_RS!coco_cd_destinoINSSFerias
        txtCCProvisaoINSSFeriasDestino_LostFocus
        txtCCProvisaoFGTSFeriasDestino.Text = XLO_RS!coco_cd_destinoFGTSFerias
        txtCCProvisaoFGTSFeriasDestino_LostFocus
        txtCCProvisaoMultaFGTSFeriasDestino.Text = XLO_RS!coco_cd_destinoMultaFGTSFerias
        txtCCProvisaoMultaFGTSFeriasDestino_LostFocus
        txtCCProvisaoMultaFGTSDestino.Text = XLO_RS!coco_cd_destinoMultaFGTS
        txtCCProvisaoMultaFGTSDestino_LostFocus
        txtCCProvisaoINSSSalariosDestino.Text = XLO_RS!coco_cd_destinoINSSFaturamento
        txtCCProvisaoINSSSalariosDestino_LostFocus
        
        CmdGravar.Enabled = True
        cmdImportarDados.Enabled = True
        
        MskContaCusto.Enabled = False
        CboPlanoContasCusto.Enabled = False
        MskContaDespesa.Enabled = False
        CboPlanoContasDespesa.Enabled = False
        txtINSS.Enabled = False
    End If
    
'     If (PEmpresa = "QUALIDADOS CONSULTORIA E SISTEMAS LTDA" And xChave <= 0) Then
'
'        txtCCProvisao13Origem.Text = 181
'        txtCCProvisao13Origem_LostFocus
'        txtCCProvisaoINSS13Origem.Text = 181
'        txtCCProvisaoINSS13Origem_LostFocus
'        txtCCProvisaoFGTS13Origem.Text = 181
'        txtCCProvisaoFGTS13Origem_LostFocus
'        txtCCProvisaoMultaFGTS13Origem.Text = 181
'        txtCCProvisaoMultaFGTS13Origem_LostFocus
'        txtCCProvisaoFeriasOrigem.Text = 181
'        txtCCProvisaoFeriasOrigem_LostFocus
'        txtCCProvisaoINSSFeriasOrigem.Text = 181
'        txtCCProvisaoINSSFeriasOrigem_LostFocus
'        txtCCProvisaoFGTSFeriasOrigem.Text = 181
'        txtCCProvisaoFGTSFeriasOrigem_LostFocus
'        txtCCProvisaoMultaFGTSFeriasOrigem.Text = 181
'        txtCCProvisaoMultaFGTSFeriasOrigem_LostFocus
'        txtCCProvisaoMultaFGTSOrigem.Text = 181
'        txtCCProvisaoMultaFGTSOrigem_LostFocus
'        txtCCProvisaoINSSSalariosOrigem.Text = 181
'        txtCCProvisaoINSSSalariosOrigem_LostFocus
'        txtCCProvisao13Destino.Text = 217
'        txtCCProvisao13Destino_LostFocus
'        txtCCProvisaoINSS13Destino.Text = 212
'        txtCCProvisaoINSS13Destino_LostFocus
'        txtCCProvisaoFGTS13Destino.Text = 219
'        txtCCProvisaoFGTS13Destino_LostFocus
'        txtCCProvisaoMultaFGTS13Destino.Text = 219
'        txtCCProvisaoMultaFGTS13Destino_LostFocus
'        txtCCProvisaoFeriasDestino.Text = 218
'        txtCCProvisaoFeriasDestino_LostFocus
'        txtCCProvisaoINSSFeriasDestino.Text = 212
'        txtCCProvisaoINSSFeriasDestino_LostFocus
'        txtCCProvisaoFGTSFeriasDestino.Text = 219
'        txtCCProvisaoFGTSFeriasDestino_LostFocus
'        txtCCProvisaoMultaFGTSFeriasDestino.Text = 219
'        txtCCProvisaoMultaFGTSFeriasDestino_LostFocus
'        txtCCProvisaoMultaFGTSDestino.Text = 219
'        txtCCProvisaoMultaFGTSDestino_LostFocus
'        txtCCProvisaoINSSSalariosDestino.Text = 212
'        txtCCProvisaoINSSSalariosDestino_LostFocus
'
'        cmdGravar.Enabled = True
'        cmdImportarDados.Enabled = True
'
'        MskConta.Enabled = False
'        CboPlanoContas.Enabled = False
'        txtINSS.Enabled = False
'    ElseIf (PEmpresa = "QUALINFO SERVICOS DE INFORMATICA LTDA - EPP" And xChave <= 0) Then
'        txtCCProvisao13Origem.Text = 256
'        txtCCProvisao13Origem_LostFocus
'        txtCCProvisaoINSS13Origem.Text = 256
'        txtCCProvisaoINSS13Origem_LostFocus
'        txtCCProvisaoFGTS13Origem.Text = 256
'        txtCCProvisaoFGTS13Origem_LostFocus
'        txtCCProvisaoMultaFGTS13Origem.Text = 256
'        txtCCProvisaoMultaFGTS13Origem_LostFocus
'        txtCCProvisaoFeriasOrigem.Text = 256
'        txtCCProvisaoFeriasOrigem_LostFocus
'        txtCCProvisaoINSSFeriasOrigem.Text = 256
'        txtCCProvisaoINSSFeriasOrigem_LostFocus
'        txtCCProvisaoFGTSFeriasOrigem.Text = 256
'        txtCCProvisaoFGTSFeriasOrigem_LostFocus
'        txtCCProvisaoMultaFGTSFeriasOrigem.Text = 256
'        txtCCProvisaoMultaFGTSFeriasOrigem_LostFocus
'        txtCCProvisaoMultaFGTSOrigem.Text = 256
'        txtCCProvisaoMultaFGTSOrigem_LostFocus
'        txtCCProvisaoINSSSalariosOrigem.Text = 256
'        txtCCProvisaoINSSSalariosOrigem_LostFocus
'        txtCCProvisao13Destino.Text = 257
'        txtCCProvisao13Destino_LostFocus
'        txtCCProvisaoINSS13Destino.Text = 261
'        txtCCProvisaoINSS13Destino_LostFocus
'        txtCCProvisaoFGTS13Destino.Text = 259
'        txtCCProvisaoFGTS13Destino_LostFocus
'        txtCCProvisaoMultaFGTS13Destino.Text = 259
'        txtCCProvisaoMultaFGTS13Destino_LostFocus
'        txtCCProvisaoFeriasDestino.Text = 258
'        txtCCProvisaoFeriasDestino_LostFocus
'        txtCCProvisaoINSSFeriasDestino.Text = 261
'        txtCCProvisaoINSSFeriasDestino_LostFocus
'        txtCCProvisaoFGTSFeriasDestino.Text = 259
'        txtCCProvisaoFGTSFeriasDestino_LostFocus
'        txtCCProvisaoMultaFGTSFeriasDestino.Text = 259
'        txtCCProvisaoMultaFGTSFeriasDestino_LostFocus
'        txtCCProvisaoMultaFGTSDestino.Text = 259
'        txtCCProvisaoMultaFGTSDestino_LostFocus
'        txtCCProvisaoINSSSalariosDestino.Text = 261
'        txtCCProvisaoINSSSalariosDestino_LostFocus
'
'        cmdGravar.Enabled = True
'        cmdImportarDados.Enabled = True
'
'        MskConta.Enabled = False
'        CboPlanoContas.Enabled = False
'        txtINSS.Enabled = False
'    Else
'        cmdGravar.Enabled = False
'        cmdImportarDados.Enabled = False
'
'        lblNumeroProvisao.Caption = CStr(xChave)

'        XGT_SQL = _
'            "SELECT DISTINCT DUPLICATAS.dupl_cd_duplicata, DUPLICATAS.coco_cd_codigo, Duplicatas.dupl_dt_PagRec FROM NotasFiscais " & _
'            "INNER JOIN Distribuicao ON NotasFiscais.nofi_cd_notafiscal = Distribuicao.nofi_cd_notafiscal " & _
'            "INNER JOIN Duplicatas ON Duplicatas.dupl_nr_fatura  = NotasFiscais.nofi_nr_fatura " & _
'            "INNER JOIN PlanoContas ON PlanoContas.plco_cd_Conta = Distribuicao.plco_cd_Conta " & _
'            "WHERE NotasFiscais.nofi_nr_provisao = " & CStr(xChave) & "  AND NotasFiscais.nofi_tx_tipomov = 'S' " & _
'            "UNION ALL " & _
'            "SELECT DISTINCT DUPLICATAS.dupl_cd_duplicata, DUPLICATAS.coco_cd_codigo, Duplicatas.dupl_dt_PagRec FROM NotasFiscais " & _
'            "INNER JOIN Distribuicao ON NotasFiscais.nofi_cd_notafiscal = Distribuicao.nofi_cd_notafiscal " & _
'            "INNER JOIN Duplicatas ON Duplicatas.dupl_nr_fatura  = NotasFiscais.nofi_nr_fatura " & _
'            "INNER JOIN PlanoContas ON PlanoContas.plco_cd_Conta = Distribuicao.plco_cd_Conta " & _
'            "WHERE NotasFiscais.nofi_nr_provisao = " & CStr(xChave) & "  AND NotasFiscais.nofi_tx_tipomov = 'E' " & _
'            "ORDER BY 1 "
'
'        SubQOpenRecordset XLO_RS, XGT_SQL, Estatico
'
'        XLI_I = 0
'        While Not XLO_RS.EOF
'            If XLI_I = 0 Then
'                txtCCProvisao13Origem.Text = XLO_RS!coco_cd_codigo
'                txtCCProvisao13Origem_LostFocus
'            ElseIf XLI_I = 1 Then
'                txtCCProvisao13Destino.Text = XLO_RS!coco_cd_codigo
'                txtCCProvisao13Destino_LostFocus
'            ElseIf XLI_I = 2 Then
'                txtCCProvisaoINSS13Origem.Text = XLO_RS!coco_cd_codigo
'                txtCCProvisaoINSS13Origem_LostFocus
'            ElseIf XLI_I = 3 Then
'                txtCCProvisaoINSS13Destino.Text = XLO_RS!coco_cd_codigo
'                txtCCProvisaoINSS13Destino_LostFocus
'            ElseIf XLI_I = 4 Then
'                txtCCProvisaoFGTS13Origem.Text = XLO_RS!coco_cd_codigo
'                txtCCProvisaoFGTS13Origem_LostFocus
'            ElseIf XLI_I = 5 Then
'                txtCCProvisaoFGTS13Destino.Text = XLO_RS!coco_cd_codigo
'                txtCCProvisaoFGTS13Destino_LostFocus
'            ElseIf XLI_I = 6 Then
'                txtCCProvisaoMultaFGTS13Origem.Text = XLO_RS!coco_cd_codigo
'                txtCCProvisaoMultaFGTS13Origem_LostFocus
'            ElseIf XLI_I = 7 Then
'                txtCCProvisaoMultaFGTS13Destino.Text = XLO_RS!coco_cd_codigo
'                txtCCProvisaoMultaFGTS13Destino_LostFocus
'            ElseIf XLI_I = 8 Then
'                txtCCProvisaoFeriasOrigem.Text = XLO_RS!coco_cd_codigo
'                txtCCProvisaoFeriasOrigem_LostFocus
'            ElseIf XLI_I = 9 Then
'                txtCCProvisaoFeriasDestino.Text = XLO_RS!coco_cd_codigo
'                txtCCProvisaoFeriasDestino_LostFocus
'            ElseIf XLI_I = 10 Then
'                txtCCProvisaoINSSFeriasOrigem.Text = XLO_RS!coco_cd_codigo
'                txtCCProvisaoINSSFeriasOrigem_LostFocus
'            ElseIf XLI_I = 11 Then
'                txtCCProvisaoINSSFeriasDestino.Text = XLO_RS!coco_cd_codigo
'                txtCCProvisaoINSSFeriasDestino_LostFocus
'            ElseIf XLI_I = 12 Then
'                txtCCProvisaoFGTSFeriasOrigem.Text = XLO_RS!coco_cd_codigo
'                txtCCProvisaoFGTSFeriasOrigem_LostFocus
'            ElseIf XLI_I = 13 Then
'                txtCCProvisaoFGTSFeriasDestino.Text = XLO_RS!coco_cd_codigo
'                txtCCProvisaoFGTSFeriasDestino_LostFocus
'            ElseIf XLI_I = 14 Then
'                txtCCProvisaoMultaFGTSFeriasOrigem.Text = XLO_RS!coco_cd_codigo
'                txtCCProvisaoMultaFGTSFeriasOrigem_LostFocus
'            ElseIf XLI_I = 15 Then
'                txtCCProvisaoMultaFGTSFeriasDestino.Text = XLO_RS!coco_cd_codigo
'                txtCCProvisaoMultaFGTSFeriasDestino_LostFocus
'            ElseIf XLI_I = 16 Then
'                txtCCProvisaoMultaFGTSOrigem.Text = XLO_RS!coco_cd_codigo
'                txtCCProvisaoMultaFGTSOrigem_LostFocus
'            ElseIf XLI_I = 17 Then
'                txtCCProvisaoMultaFGTSDestino.Text = XLO_RS!coco_cd_codigo
'                txtCCProvisaoMultaFGTSDestino_LostFocus
'            End If
'
'            XLI_I = XLI_I + 1
'            XLO_RS.MoveNext
'        Wend
'        XLO_RS.Close
'
'        SubQOpenRecordset XLO_RS, "SELECT Provisao.*, PlanoContas.plco_cd_CodReduzido FROM Provisao INNER JOIN PlanoContas ON Provisao.plco_cd_conta = PlanoContas.plco_cd_conta WHERE nofi_nr_provisao = " & CStr(xChave), Estatico
'        While Not XLO_RS.EOF
'
'            If XLO_RS!prov_tx_tipo = "1" Then
'                optConsiderarProvisoes.Value = True
'            ElseIf XLO_RS!prov_tx_tipo = "2" Then
'                optConsiderarProventos.Value = True
'                txtINSS.Text = CStr(XLO_RS!prov_vl_inss)
'            ElseIf XLO_RS!prov_tx_tipo = "3" Then
'                optConsideraContaSalario.Value = True
'                CboPlanoContas.BoundText = XLO_RS!plco_cd_CodReduzido
'                DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
'                txtINSS.Text = CStr(XLO_RS!prov_vl_inss)
'            End If
'
'            XLO_RS.MoveNext
'        Wend
'        XLO_RS.Close

'        SubQOpenRecordset XLO_RS, "SELECT TOP 1 nofi_dt_emissao FROM NOTASFISCAIS WHERE nofi_nr_provisao = " & CStr(xChave), Estatico
'        While Not XLO_RS.EOF
'            dtpProvisao.Value = XLO_RS!nofi_dt_emissao
'            XLO_RS.MoveNext
'        Wend
'        XLO_RS.Close
'
'        XLI_I = 0
'        XLD_TOTALPROVENTOS = 0
'        XLD_13 = 0
'        XLD_INSS13 = 0
'        XLD_FGTS13 = 0
'        XLD_MULTAFGTS13 = 0
'        XLD_FERIAS = 0
'        XLD_INSSFERIAS = 0
'        XLD_FGTSFERIAS = 0
'        XLD_MULTAFGTSFERIAS = 0
'        XLD_MULTAFGTS = 0
'        XLD_TOTALGERAL = 0
'
'        XFV_BASESALARIOS.ReDim 0, 0, 0, 12
'        XFV_BASESALARIOS.Clear
'        tdbgDistribuicao.Array = XFV_BASESALARIOS
'
'        XGT_SQL = _
'            "SELECT TAB.*, ProventosProvisao.prpr_vl_totalproventos AS TotalProventos FROM " & _
'            "(SELECT " & _
'            "   CENTRORESULTADOS.cere_cd_Pcr CRId,  " & _
'            "   CentroResultados.cere_cd_Estruturado CRCodigo,  " & _
'            "   CentroResultados.cere_tx_Descricao CRDescricao,   " & _
'            "   ISNULL(Provisao13.Provisao13, 0) Provisao13, " & _
'            "   ISNULL(ProvisaoINSS13.ProvisaoINSS13, 0) ProvisaoINSS13, " & _
'            "   ISNULL(ProvisaoFGTSMES.ProvisaoFGTSMES, 0) ProvisaoFGTSMES, " & _
'            "   ISNULL(ProvisaoFGTS13.ProvisaoFGTS13, 0) ProvisaoFGTS13, " & _
'            "   ISNULL(ProvisaoMultaFGTS13.ProvisaoMultaFGTS13, 0) ProvisaoMultaFGTS13, " & _
'            "   ISNULL(ProvisaoFerias.ProvisaoFerias, 0) ProvisaoFerias, " & _
'            "   ISNULL(ProvisaoINSSFerias.ProvisaoINSSFerias, 0) ProvisaoINSSFerias, " & _
'            "   ISNULL(ProvisaoFGTSFerias.ProvisaoFGTSFerias, 0) ProvisaoFGTSFerias, " & _
'            "   ISNULL(ProvisaoMultaFGTSFerias.ProvisaoMultaFGTSFerias, 0) ProvisaoMultaFGTSFerias, " & _
'            "   ISNULL(ProvisaoMultaFGTS.ProvisaoMultaFGTS, 0) ProvisaoMultaFGTS, " & _
'            "   ISNULL(Provisao13.Provisao13, 0) + ISNULL(ProvisaoINSS13.ProvisaoINSS13, 0) + ISNULL(ProvisaoFGTS13.ProvisaoFGTS13, 0) + ISNULL(ProvisaoMultaFGTS13.ProvisaoMultaFGTS13, 0) + ISNULL(ProvisaoFerias.ProvisaoFerias, 0) + ISNULL(ProvisaoINSSFerias.ProvisaoINSSFerias, 0) + ISNULL(ProvisaoFGTSFerias.ProvisaoFGTSFerias, 0) + ISNULL(ProvisaoMultaFGTSFerias.ProvisaoMultaFGTSFerias, 0) + ISNULL(ProvisaoMultaFGTS.ProvisaoMultaFGTS, 0) TotalCR " & _
'            "FROM " & _
'            "CENTRORESULTADOS "
'
'        XGT_SQL = XGT_SQL & _
'            "LEFT JOIN  " & _
'            "( " & _
'            "   SELECT Distribuicao.cere_cd_Pcr, dist_vl_valor AS Provisao13 FROM NotasFiscais  " & _
'            "   INNER JOIN Distribuicao ON NotasFiscais.nofi_cd_notafiscal = Distribuicao.nofi_cd_notafiscal  " & _
'            "   INNER JOIN Duplicatas ON Duplicatas.dupl_nr_fatura  = NotasFiscais.nofi_nr_fatura  " & _
'            "   INNER JOIN PlanoContas ON PlanoContas.plco_cd_Conta = Distribuicao.plco_cd_Conta  " & _
'            "   WHERE  " & _
'            "       NotasFiscais.nofi_nr_provisao = " & CStr(xChave) & "    " & _
'            "       AND NotasFiscais.nofi_tx_tipomov = 'E' " & _
'            "       AND NotasFiscais.nofi_tx_historico = 'PG PROVISÃO 13º ' + REPLICATE('0', 2 - LEN(CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR))) + CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR) + '/' + CAST(YEAR(NotasFiscais.nofi_dt_emissao) AS VARCHAR) " & _
'            ") Provisao13 ON Provisao13.cere_cd_Pcr = CentroResultados.cere_cd_Pcr  "
'
'        XGT_SQL = XGT_SQL & _
'            "LEFT JOIN  " & _
'            "( " & _
'            "   SELECT Distribuicao.cere_cd_Pcr, dist_vl_valor AS ProvisaoINSS13 FROM NotasFiscais  " & _
'            "   INNER JOIN Distribuicao ON NotasFiscais.nofi_cd_notafiscal = Distribuicao.nofi_cd_notafiscal  " & _
'            "   INNER JOIN Duplicatas ON Duplicatas.dupl_nr_fatura  = NotasFiscais.nofi_nr_fatura  " & _
'            "   INNER JOIN PlanoContas ON PlanoContas.plco_cd_Conta = Distribuicao.plco_cd_Conta  " & _
'            "   WHERE  " & _
'            "       NotasFiscais.nofi_nr_provisao = " & CStr(xChave) & "    " & _
'            "       AND NotasFiscais.nofi_tx_tipomov = 'E' " & _
'            "       AND NotasFiscais.nofi_tx_historico = 'PG PROVISÃO INSS 13º ' + REPLICATE('0', 2 - LEN(CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR))) + CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR) + '/' + CAST(YEAR(NotasFiscais.nofi_dt_emissao) AS VARCHAR) " & _
'            ") ProvisaoINSS13 ON ProvisaoINSS13.cere_cd_Pcr = CentroResultados.cere_cd_Pcr  "
'
'   XGT_SQL = XGT_SQL & _
'            "LEFT JOIN  " & _
'            "( " & _
'            "   SELECT Distribuicao.cere_cd_Pcr, dist_vl_valor AS ProvisaoFGTS13 FROM NotasFiscais  " & _
'            "   INNER JOIN Distribuicao ON NotasFiscais.nofi_cd_notafiscal = Distribuicao.nofi_cd_notafiscal  " & _
'            "   INNER JOIN Duplicatas ON Duplicatas.dupl_nr_fatura  = NotasFiscais.nofi_nr_fatura  " & _
'            "   INNER JOIN PlanoContas ON PlanoContas.plco_cd_Conta = Distribuicao.plco_cd_Conta  " & _
'            "   WHERE  " & _
'            "       NotasFiscais.nofi_nr_provisao = " & CStr(xChave) & "    " & _
'            "       AND NotasFiscais.nofi_tx_tipomov = 'E' " & _
'            "       AND NotasFiscais.nofi_tx_historico = 'PG PROVISÃO FGTS MÊS ' + REPLICATE('0', 2 - LEN(CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR))) + CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR) + '/' + CAST(YEAR(NotasFiscais.nofi_dt_emissao) AS VARCHAR) " & _
'            ") ProvisaoFGTSMES ON ProvisaoFGTSMES.cere_cd_Pcr = CentroResultados.cere_cd_Pcr       "
'
'        XGT_SQL = XGT_SQL & _
'            "LEFT JOIN  " & _
'            "( " & _
'            "   SELECT Distribuicao.cere_cd_Pcr, dist_vl_valor AS ProvisaoFGTS13 FROM NotasFiscais  " & _
'            "   INNER JOIN Distribuicao ON NotasFiscais.nofi_cd_notafiscal = Distribuicao.nofi_cd_notafiscal  " & _
'            "   INNER JOIN Duplicatas ON Duplicatas.dupl_nr_fatura  = NotasFiscais.nofi_nr_fatura  " & _
'            "   INNER JOIN PlanoContas ON PlanoContas.plco_cd_Conta = Distribuicao.plco_cd_Conta  " & _
'            "   WHERE  " & _
'            "       NotasFiscais.nofi_nr_provisao = " & CStr(xChave) & "    " & _
'            "       AND NotasFiscais.nofi_tx_tipomov = 'E' " & _
'            "       AND NotasFiscais.nofi_tx_historico = 'PG PROVISÃO FGTS 13º ' + REPLICATE('0', 2 - LEN(CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR))) + CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR) + '/' + CAST(YEAR(NotasFiscais.nofi_dt_emissao) AS VARCHAR) " & _
'            ") ProvisaoFGTS13 ON ProvisaoFGTS13.cere_cd_Pcr = CentroResultados.cere_cd_Pcr       "
'
'        XGT_SQL = XGT_SQL & _
'            "LEFT JOIN  " & _
'            "( " & _
'            "   SELECT Distribuicao.cere_cd_Pcr, dist_vl_valor AS ProvisaoMultaFGTS13 FROM NotasFiscais  " & _
'            "   INNER JOIN Distribuicao ON NotasFiscais.nofi_cd_notafiscal = Distribuicao.nofi_cd_notafiscal  " & _
'            "   INNER JOIN Duplicatas ON Duplicatas.dupl_nr_fatura  = NotasFiscais.nofi_nr_fatura  " & _
'            "   INNER JOIN PlanoContas ON PlanoContas.plco_cd_Conta = Distribuicao.plco_cd_Conta  " & _
'            "   WHERE  " & _
'            "       NotasFiscais.nofi_nr_provisao = " & CStr(xChave) & "    " & _
'            "       AND NotasFiscais.nofi_tx_tipomov = 'E' " & _
'            "       AND NotasFiscais.nofi_tx_historico = 'PG PROVISÃO MULTA FGTS 13º ' + REPLICATE('0', 2 - LEN(CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR))) + CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR) + '/' + CAST(YEAR(NotasFiscais.nofi_dt_emissao) AS VARCHAR) " & _
'            ") ProvisaoMultaFGTS13 ON ProvisaoMultaFGTS13.cere_cd_Pcr = CentroResultados.cere_cd_Pcr       "
'
'        XGT_SQL = XGT_SQL & _
'            "LEFT JOIN  " & _
'            "( " & _
'            "   SELECT Distribuicao.cere_cd_Pcr, dist_vl_valor AS ProvisaoFerias FROM NotasFiscais  " & _
'            "   INNER JOIN Distribuicao ON NotasFiscais.nofi_cd_notafiscal = Distribuicao.nofi_cd_notafiscal  " & _
'            "   INNER JOIN Duplicatas ON Duplicatas.dupl_nr_fatura  = NotasFiscais.nofi_nr_fatura  " & _
'            "   INNER JOIN PlanoContas ON PlanoContas.plco_cd_Conta = Distribuicao.plco_cd_Conta  " & _
'            "   WHERE  " & _
'            "       NotasFiscais.nofi_nr_provisao = " & CStr(xChave) & "    " & _
'            "       AND NotasFiscais.nofi_tx_tipomov = 'E' " & _
'            "       AND NotasFiscais.nofi_tx_historico = 'PG PROVISÃO FÉRIAS ' + REPLICATE('0', 2 - LEN(CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR))) + CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR) + '/' + CAST(YEAR(NotasFiscais.nofi_dt_emissao) AS VARCHAR) " & _
'            ") ProvisaoFerias ON ProvisaoFerias.cere_cd_Pcr = CentroResultados.cere_cd_Pcr       "
'
'        XGT_SQL = XGT_SQL & _
'            "LEFT JOIN  " & _
'            "( " & _
'            "   SELECT Distribuicao.cere_cd_Pcr, dist_vl_valor AS ProvisaoINSSFerias FROM NotasFiscais  " & _
'            "   INNER JOIN Distribuicao ON NotasFiscais.nofi_cd_notafiscal = Distribuicao.nofi_cd_notafiscal  " & _
'            "   INNER JOIN Duplicatas ON Duplicatas.dupl_nr_fatura  = NotasFiscais.nofi_nr_fatura  " & _
'            "   INNER JOIN PlanoContas ON PlanoContas.plco_cd_Conta = Distribuicao.plco_cd_Conta  " & _
'            "   WHERE  " & _
'            "       NotasFiscais.nofi_nr_provisao = " & CStr(xChave) & "    " & _
'            "       AND NotasFiscais.nofi_tx_tipomov = 'E' " & _
'            "       AND NotasFiscais.nofi_tx_historico = 'PG PROVISÃO INSS FÉRIAS ' + REPLICATE('0', 2 - LEN(CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR))) + CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR) + '/' + CAST(YEAR(NotasFiscais.nofi_dt_emissao) AS VARCHAR) " & _
'            ") ProvisaoINSSFerias ON ProvisaoINSSFerias.cere_cd_Pcr = CentroResultados.cere_cd_Pcr       "
'
'        XGT_SQL = XGT_SQL & _
'            "LEFT JOIN  " & _
'            "( " & _
'            "   SELECT Distribuicao.cere_cd_Pcr, dist_vl_valor AS ProvisaoFGTSFerias FROM NotasFiscais  " & _
'            "   INNER JOIN Distribuicao ON NotasFiscais.nofi_cd_notafiscal = Distribuicao.nofi_cd_notafiscal  " & _
'            "   INNER JOIN Duplicatas ON Duplicatas.dupl_nr_fatura  = NotasFiscais.nofi_nr_fatura  " & _
'            "   INNER JOIN PlanoContas ON PlanoContas.plco_cd_Conta = Distribuicao.plco_cd_Conta  " & _
'            "   WHERE  " & _
'            "       NotasFiscais.nofi_nr_provisao = " & CStr(xChave) & "    " & _
'            "       AND NotasFiscais.nofi_tx_tipomov = 'E' " & _
'            "       AND NotasFiscais.nofi_tx_historico = 'PG PROVISÃO FGTS FÉRIAS ' + REPLICATE('0', 2 - LEN(CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR))) + CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR) + '/' + CAST(YEAR(NotasFiscais.nofi_dt_emissao) AS VARCHAR) " & _
'            ") ProvisaoFGTSFerias ON ProvisaoFGTSFerias.cere_cd_Pcr = CentroResultados.cere_cd_Pcr   "
'
'        XGT_SQL = XGT_SQL & _
'            "LEFT JOIN  " & _
'            "( " & _
'            "   SELECT Distribuicao.cere_cd_Pcr, dist_vl_valor AS ProvisaoMultaFGTSFerias FROM NotasFiscais  " & _
'            "   INNER JOIN Distribuicao ON NotasFiscais.nofi_cd_notafiscal = Distribuicao.nofi_cd_notafiscal  " & _
'            "   INNER JOIN Duplicatas ON Duplicatas.dupl_nr_fatura  = NotasFiscais.nofi_nr_fatura  " & _
'            "   INNER JOIN PlanoContas ON PlanoContas.plco_cd_Conta = Distribuicao.plco_cd_Conta  " & _
'            "   WHERE  " & _
'            "       NotasFiscais.nofi_nr_provisao = " & CStr(xChave) & "    " & _
'            "       AND NotasFiscais.nofi_tx_tipomov = 'E' " & _
'            "       AND NotasFiscais.nofi_tx_historico = 'PG PROVISÃO MULTA FGTS FÉRIAS ' + REPLICATE('0', 2 - LEN(CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR))) + CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR) + '/' + CAST(YEAR(NotasFiscais.nofi_dt_emissao) AS VARCHAR) " & _
'            ") ProvisaoMultaFGTSFerias ON ProvisaoMultaFGTSFerias.cere_cd_Pcr = CentroResultados.cere_cd_Pcr   "
'
'        XGT_SQL = XGT_SQL & _
'            "LEFT JOIN  " & _
'            "( " & _
'            "   SELECT Distribuicao.cere_cd_Pcr, dist_vl_valor AS ProvisaoMultaFGTS FROM NotasFiscais  " & _
'            "   INNER JOIN Distribuicao ON NotasFiscais.nofi_cd_notafiscal = Distribuicao.nofi_cd_notafiscal " & _
'            "   INNER JOIN Duplicatas ON Duplicatas.dupl_nr_fatura  = NotasFiscais.nofi_nr_fatura  " & _
'            "   INNER JOIN PlanoContas ON PlanoContas.plco_cd_Conta = Distribuicao.plco_cd_Conta  " & _
'            "   WHERE  " & _
'            "       NotasFiscais.nofi_nr_provisao = " & CStr(xChave) & "    " & _
'            "       AND NotasFiscais.nofi_tx_tipomov = 'E' " & _
'            "       AND NotasFiscais.nofi_tx_historico = 'PG PROVISÃO MULTA FGTS ' + REPLICATE('0', 2 - LEN(CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR))) + CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR) + '/' + CAST(YEAR(NotasFiscais.nofi_dt_emissao) AS VARCHAR) " & _
'            ") ProvisaoMultaFGTS ON ProvisaoMultaFGTS.cere_cd_Pcr = CentroResultados.cere_cd_Pcr     "
'
'        XGT_SQL = XGT_SQL & _
'            "WHERE  " & _
'            "   NOT Provisao13.Provisao13 IS NULL OR  " & _
'            "   NOT ProvisaoINSS13.ProvisaoINSS13 IS NULL OR  " & _
'            "   NOT ProvisaoFGTS13.ProvisaoFGTS13 IS NULL OR  " & _
'            "   NOT ProvisaoMultaFGTS13.ProvisaoMultaFGTS13 IS NULL OR  " & _
'            "   NOT ProvisaoFerias.ProvisaoFerias IS NULL OR " & _
'            "   NOT ProvisaoINSSFerias.ProvisaoINSSFerias IS NULL OR  " & _
'            "   NOT ProvisaoFGTSFerias.ProvisaoFGTSFerias IS NULL OR  " & _
'            "   NOT ProvisaoMultaFGTSFerias.ProvisaoMultaFGTSFerias IS NULL OR  " & _
'            "   NOT ProvisaoMultaFGTS.ProvisaoMultaFGTS IS NULL  " & _
'            ") AS TAB INNER JOIN ProventosProvisao ON ProventosProvisao.nofi_nr_provisao = " & CStr(xChave) & "  AND ProventosProvisao.cere_cd_Pcr = TAB.CRId"
'
'        SubQOpenRecordset XLO_RS, XGT_SQL, Estatico
'
'        XFV_BASESALARIOS.Insert 1, XLO_RS.RecordCount - 1
'
'        XLI_I = 0
'        While Not XLO_RS.EOF
'
'            XFV_BASESALARIOS(XLI_I, 0) = XLO_RS!CRCodigo & " - " & XLO_RS!CRDescricao
'
'            XFV_BASESALARIOS(XLI_I, GRID1_TOTALPROVENTOS) = CStr(XLO_RS!TotalProventos)
'            XLD_TOTALPROVENTOS = XLD_TOTALPROVENTOS + XLO_RS!TotalProventos
'
'            XFV_BASESALARIOS(XLI_I, GRID1_PROVISAO13) = CStr(XLO_RS!PROVISAO13)
'            XLD_13 = XLD_13 + XLO_RS!PROVISAO13
'
'            XFV_BASESALARIOS(XLI_I, GRID1_INSS13) = CStr(XLO_RS!ProvisaoINSS13)
'            XLD_INSS13 = XLD_INSS13 + XLO_RS!ProvisaoINSS13
'
'            XFV_BASESALARIOS(XLI_I, GRID1_FGTS13) = CStr(XLO_RS!ProvisaoFGTS13)
'            XLD_FGTS13 = XLD_FGTS13 + XLO_RS!ProvisaoFGTS13
'
'            XFV_BASESALARIOS(XLI_I, GRID1_MULTAFGTS13) = CStr(XLO_RS!ProvisaoMultaFGTS13)
'            XLD_MULTAFGTS13 = XLD_MULTAFGTS13 + XLO_RS!ProvisaoMultaFGTS13
'
'            XFV_BASESALARIOS(XLI_I, GRID1_PROVISAOFERIAS) = CStr(XLO_RS!PROVISAOFERIAS)
'            XLD_FERIAS = XLD_FERIAS + XLO_RS!PROVISAOFERIAS
'
'            XFV_BASESALARIOS(XLI_I, GRID1_INSSFERIAS) = CStr(XLO_RS!ProvisaoINSSFerias)
'            XLD_INSSFERIAS = XLD_INSSFERIAS + XLO_RS!ProvisaoINSSFerias
'
'            XFV_BASESALARIOS(XLI_I, GRID1_FGTSFERIAS) = CStr(XLO_RS!ProvisaoFGTSFerias)
'            XLD_FGTSFERIAS = XLD_FGTSFERIAS + XLO_RS!ProvisaoFGTSFerias
'
'            XFV_BASESALARIOS(XLI_I, GRID1_MULTAFGTSFERIAS) = CStr(XLO_RS!ProvisaoMultaFGTSFerias)
'            XLD_MULTAFGTSFERIAS = XLD_MULTAFGTSFERIAS + XLO_RS!ProvisaoMultaFGTSFerias
'
'            XFV_BASESALARIOS(XLI_I, GRID1_MULTAFGTS) = CStr(XLO_RS!ProvisaoMultaFGTS)
'            XLD_MULTAFGTS = XLD_MULTAFGTS + XLO_RS!ProvisaoMultaFGTS
'
'            XFV_BASESALARIOS(XLI_I, GRID1_TOTALCR) = CStr(XLO_RS!TotalCR)
'            XFV_BASESALARIOS(XLI_I, GRID1_CODIGOCR) = CStr(XLO_RS!CRId)
'
'            XLD_TOTALGERAL = XLD_TOTALGERAL + XLO_RS!TotalCR
'
'            XLI_I = XLI_I + 1
'            XLO_RS.MoveNext
'
'        Wend
'        XLO_RS.Close
'
'        tdbgDistribuicao.Columns(GRID1_CR).FooterText = "TOTAL"
'        tdbgDistribuicao.Columns(GRID1_TOTALPROVENTOS).FooterText = CStr(FormatNumber(XLD_TOTALPROVENTOS, 2, True, True, True))
'        tdbgDistribuicao.Columns(GRID1_PROVISAO13).FooterText = CStr(FormatNumber(XLD_13, 2, True, True, True))
'        tdbgDistribuicao.Columns(GRID1_INSS13).FooterText = CStr(FormatNumber(XLD_INSS13, 2, True, True, True))
'        tdbgDistribuicao.Columns(GRID1_FGTS13).FooterText = CStr(FormatNumber(XLD_FGTS13, 2, True, True, True))
'        tdbgDistribuicao.Columns(GRID1_MULTAFGTS13).FooterText = CStr(FormatNumber(XLD_MULTAFGTS13, 2, True, True, True))
'        tdbgDistribuicao.Columns(GRID1_PROVISAOFERIAS).FooterText = CStr(FormatNumber(XLD_FERIAS, 2, True, True, True))
'        tdbgDistribuicao.Columns(GRID1_INSSFERIAS).FooterText = CStr(FormatNumber(XLD_INSSFERIAS, 2, True, True, True))
'        tdbgDistribuicao.Columns(GRID1_FGTSFERIAS).FooterText = CStr(FormatNumber(XLD_FGTSFERIAS, 2, True, True, True))
'        tdbgDistribuicao.Columns(GRID1_MULTAFGTSFERIAS).FooterText = CStr(FormatNumber(XLD_MULTAFGTSFERIAS, 2, True, True, True))
'        tdbgDistribuicao.Columns(GRID1_MULTAFGTS).FooterText = CStr(FormatNumber(XLD_MULTAFGTS, 2, True, True, True))
'        tdbgDistribuicao.Columns(GRID1_TOTALCR).FooterText = CStr(FormatNumber(XLD_TOTALGERAL, 2, True, True, True))
'
'        tdbgDistribuicao.ReBind
'        Set tdbgDistribuicao.Array = XFV_BASESALARIOS
'
'        XFV_INSSFATURAMENTO.ReDim 0, 0, 0, 6
'        XFV_INSSFATURAMENTO.Clear
'        tdbgINSSFaturamento.Array = XFV_INSSFATURAMENTO
'
'        subCarregaDadosNV adoINSSFaturamento, "", "", "", "EXEC sp_ProvisaoInss @empresa = " & CStr(PCodEmpresa) & ", @emissao = " & FunNuloData("01/" & Month(dtpProvisao.Value) & "/" & Year(dtpProvisao.Value), "Sql Server") & ", @aliquotaInss = " & Replace(txtINSS.Text, ",", ".") & ", @ContaSalario  = " & DatConta.Recordset("plco_cd_conta") & ", @NumeroProvisao = null"
'        If Not adoINSSFaturamento.Recordset.EOF And Not adoINSSFaturamento.Recordset.BOF Then
'            adoINSSFaturamento.Recordset.MoveFirst
'        End If
'
'        XLI_I = 0
'        While Not adoINSSFaturamento.Recordset.EOF
'
'            If XFV_INSSFATURAMENTO.UpperBound(1) <> 0 Or XFV_INSSFATURAMENTO(0, 0) <> Empty Then
'                XFV_INSSFATURAMENTO.Insert 1, XFV_INSSFATURAMENTO.UpperBound(1) + 1
'            End If
'
'            XLI_LINHA = XFV_INSSFATURAMENTO.UpperBound(1)
'            For XLI_COLUNA = 0 To GRID2_CODIGOCR
'
'                    If (XLI_COLUNA = GRID2_CODIGOCR) Then
'                        XFV_INSSFATURAMENTO(XLI_LINHA, GRID2_CODIGOCR) = CStr(adoINSSFaturamento.Recordset("CRId"))
'                    ElseIf (XLI_COLUNA = GRID2_CR) Then
'                        XFV_INSSFATURAMENTO(XLI_LINHA, GRID2_CR) = adoINSSFaturamento.Recordset("CRCodigo") & " - " & adoINSSFaturamento.Recordset("CRDescricao")
'                    ElseIf (XLI_COLUNA = GRID2_BASEFOLHA) Then
'                        XFV_INSSFATURAMENTO(XLI_LINHA, GRID2_BASEFOLHA) = CDbl(adoINSSFaturamento.Recordset("BaseFolha"))
'                        XLD_BASEFOLHA = XLD_BASEFOLHA + XFV_INSSFATURAMENTO(XLI_LINHA, GRID2_BASEFOLHA)
'                    ElseIf (XLI_COLUNA = GRID2_FATURAMENTO) Then
'                        XFV_INSSFATURAMENTO(XLI_LINHA, GRID2_FATURAMENTO) = CDbl(adoINSSFaturamento.Recordset("ValorFaturado"))
'                        XLD_FATURAMENTO = XLD_FATURAMENTO + XFV_INSSFATURAMENTO(XLI_LINHA, GRID2_FATURAMENTO)
'                    ElseIf (XLI_COLUNA = GRID2_VALORRETIDO) Then
'                        XFV_INSSFATURAMENTO(XLI_LINHA, GRID2_VALORRETIDO) = CDbl(adoINSSFaturamento.Recordset("ValorRetidoINSS"))
'                        XLD_VALORRETIDO = XLD_VALORRETIDO + XFV_INSSFATURAMENTO(XLI_LINHA, GRID2_VALORRETIDO)
'                    ElseIf (XLI_COLUNA = GRID2_RETENCAO) Then
'                        XFV_INSSFATURAMENTO(XLI_LINHA, GRID2_RETENCAO) = CDbl(adoINSSFaturamento.Recordset("RetencaoINSS"))
'                    ElseIf (XLI_COLUNA = GRID2_PROVISAO) Then
'                        XFV_INSSFATURAMENTO(XLI_LINHA, GRID2_PROVISAO) = CDbl(adoINSSFaturamento.Recordset("ValorProvisaoINSS"))
'                        XLD_PROVISAO = XLD_PROVISAO + XFV_INSSFATURAMENTO(XLI_LINHA, GRID2_PROVISAO)
'                    End If
'            Next
'
'            adoINSSFaturamento.Recordset.MoveNext
'        Wend
'        adoINSSFaturamento.Recordset.Close
'
'        XLD_TOTALGERAL = XLD_TOTALGERAL + XLD_PROVISAO
'
'        tdbgINSSFaturamento.ReBind
'        Set tdbgINSSFaturamento.Array = XFV_INSSFATURAMENTO
'
'        tdbgINSSFaturamento.Columns(GRID2_CR).FooterText = "TOTAL"
'        tdbgINSSFaturamento.Columns(GRID2_BASEFOLHA).FooterText = CStr(FormatNumber(XLD_BASEFOLHA, 2, True, True, True))
'        tdbgINSSFaturamento.Columns(GRID2_FATURAMENTO).FooterText = CStr(FormatNumber(XLD_FATURAMENTO, 2, True, True, True))
'        tdbgINSSFaturamento.Columns(GRID2_VALORRETIDO).FooterText = CStr(FormatNumber(XLD_VALORRETIDO, 2, True, True, True))
'        tdbgINSSFaturamento.Columns(GRID2_PROVISAO).FooterText = CStr(FormatNumber(XLD_PROVISAO, 2, True, True, True))
'
'         lblTotalGeralProvisao.Caption = CStr(FormatNumber(XLD_TOTALGERAL, 2, True, True, True))
'    End If

    optConsideraContaSalario.Value = 1
    
    SubQOpenRecordset PlcoEmpresa, "SELECT plco_cd_ContaCusto_Fun, plco_cd_ContaDespesa_Fun FROM Empresas WHERE empr_cd_empresa =" & PCodEmpresa, Estatico
    
    If Not (PlcoEmpresa.EOF And PlcoEmpresa.BOF) Then
        If Not IsNull(PlcoEmpresa!plco_cd_ContaCusto_Fun) Then
            DatContaCusto.Recordset.Filter = "plco_cd_Conta = " + PlcoEmpresa!plco_cd_ContaCusto_Fun
            MskContaCusto.Text = DatContaCusto.Recordset.Fields("plco_cd_CodReduzido")
        Else
            MskContaCusto.Text = ""
        End If
        
        If Not IsNull(PlcoEmpresa!plco_cd_ContaDespesa_Fun) Then
            DatContaDespesa.Recordset.Filter = "plco_cd_Conta = " + PlcoEmpresa!plco_cd_ContaDespesa_Fun
            MskContaDespesa.Text = DatContaDespesa.Recordset.Fields("plco_cd_CodReduzido")
        Else
            MskContaDespesa.Text = ""
        End If
        
        MskContaCusto_LostFocus
        MskContaDespesa_LostFocus
    End If
    
    
'    MskContaCusto.Text = "4051"
'    MskContaCusto_LostFocus
'    MskContaDespesa.Text = "5051"
'    MskContaDespesa_LostFocus
    txtINSS.Text = "27,8"
    txtINSS_LostFocus
    'optConsideraContaSalario_Click
End Sub

Private Sub optCaixa_Click()
    If optCaixa.Value Then
        lblData.Caption = "Mês de Pagamento:"
    Else
        lblData.Caption = "Mês de Competência:"
    End If
End Sub

Private Sub optCompetencia_Click()
If optCaixa.Value Then
    lblData.Caption = "Mês de Pagamento:"
Else
    lblData.Caption = "Mês de Competência:"
End If
End Sub

Private Sub optConsiderarProvisoes_Click()
    XFV_BASESALARIOS.Clear

    lblTotalGeralProvisao.Caption = "0,00"
    tdbgDistribuicao.Columns(GRID1_CR).FooterText = "TOTAL"
    tdbgDistribuicao.Columns(GRID1_TOTALPROVENTOS).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_PROVISAO13).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_INSS13).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_FGTS13).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_MULTAFGTS13).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_PROVISAOFERIAS).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_INSSFERIAS).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_FGTSFERIAS).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_MULTAFGTSFERIAS).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_MULTAFGTS).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_TOTALCR).FooterText = ""
    tdbgDistribuicao.ReBind
    tdbgDistribuicao.Refresh
    
    tdbgINSSFaturamento.Columns(GRID2_CR).FooterText = "TOTAL"
    tdbgINSSFaturamento.Columns(GRID2_BASEFOLHA).FooterText = ""
    tdbgINSSFaturamento.Columns(GRID2_FATURAMENTO).FooterText = ""
    tdbgINSSFaturamento.Columns(GRID2_VALORRETIDO).FooterText = ""
    tdbgINSSFaturamento.Columns(GRID2_PROVISAO).FooterText = ""
    tdbgINSSFaturamento.ReBind
    tdbgINSSFaturamento.Refresh
    
    MskContaCusto.Text = ""
    CboPlanoContasCusto.Text = ""
    MskContaCusto.Enabled = False
    CboPlanoContasCusto.Enabled = False
    MskContaDespesa.Text = ""
    CboPlanoContasDespesa.Text = ""
    MskContaDespesa.Enabled = False
    CboPlanoContasDespesa.Enabled = False
    txtINSS.Text = ""
    txtINSS.Enabled = False
    
End Sub

Private Sub optConsiderarProventos_Click()
    XFV_BASESALARIOS.Clear
    
    lblTotalGeralProvisao.Caption = "0,00"
    
    tdbgDistribuicao.Columns(GRID1_CR).FooterText = "TOTAL"
    tdbgDistribuicao.Columns(GRID1_TOTALPROVENTOS).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_PROVISAO13).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_INSS13).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_FGTS13).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_MULTAFGTS13).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_PROVISAOFERIAS).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_INSSFERIAS).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_FGTSFERIAS).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_MULTAFGTSFERIAS).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_MULTAFGTS).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_TOTALCR).FooterText = ""
    tdbgDistribuicao.ReBind
    tdbgDistribuicao.Refresh
    
    tdbgINSSFaturamento.Columns(GRID2_CR).FooterText = "TOTAL"
    tdbgINSSFaturamento.Columns(GRID2_BASEFOLHA).FooterText = ""
    tdbgINSSFaturamento.Columns(GRID2_FATURAMENTO).FooterText = ""
    tdbgINSSFaturamento.Columns(GRID2_VALORRETIDO).FooterText = ""
    tdbgINSSFaturamento.Columns(GRID2_PROVISAO).FooterText = ""
    tdbgINSSFaturamento.ReBind
    tdbgINSSFaturamento.Refresh
    
    MskContaCusto.Text = ""
    CboPlanoContasCusto.Text = ""
    MskContaCusto.Enabled = False
    CboPlanoContasCusto.Enabled = False
    MskContaDespesa.Text = ""
    CboPlanoContasDespesa.Text = ""
    MskContaDespesa.Enabled = False
    CboPlanoContasDespesa.Enabled = False
    txtINSS.Text = ""
    txtINSS.Enabled = True
End Sub

Private Sub optConsideraContaSalario_Click()
    Dim PlcoEmpresa As Object
    
    XFV_BASESALARIOS.Clear
    
    lblTotalGeralProvisao.Caption = "0,00"
    
    tdbgDistribuicao.Columns(GRID1_CR).FooterText = "TOTAL"
    tdbgDistribuicao.Columns(GRID1_TOTALPROVENTOS).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_PROVISAO13).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_INSS13).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_FGTS13).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_MULTAFGTS13).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_PROVISAOFERIAS).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_INSSFERIAS).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_FGTSFERIAS).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_MULTAFGTSFERIAS).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_MULTAFGTS).FooterText = ""
    tdbgDistribuicao.Columns(GRID1_TOTALCR).FooterText = ""
    tdbgDistribuicao.ReBind
    tdbgDistribuicao.Refresh
    
    tdbgINSSFaturamento.Columns(GRID2_CR).FooterText = "TOTAL"
    tdbgINSSFaturamento.Columns(GRID2_BASEFOLHA).FooterText = ""
    tdbgINSSFaturamento.Columns(GRID2_FATURAMENTO).FooterText = ""
    tdbgINSSFaturamento.Columns(GRID2_VALORRETIDO).FooterText = ""
    tdbgINSSFaturamento.Columns(GRID2_PROVISAO).FooterText = ""
    tdbgINSSFaturamento.ReBind
    tdbgINSSFaturamento.Refresh
       
    MskContaCusto.Enabled = True
    MskContaDespesa.Enabled = True
    
    CboPlanoContasCusto.Enabled = True
    CboPlanoContasDespesa.Enabled = True
    
    SubQOpenRecordset PlcoEmpresa, "SELECT plco_cd_ContaCusto_Fun, plco_cd_ContaDespesa_Fun FROM Empresas WHERE empr_cd_empresa =" & PCodEmpresa, Estatico
    
    If Not (PlcoEmpresa.EOF And PlcoEmpresa.BOF) Then
        If Not IsNull(PlcoEmpresa!plco_cd_ContaCusto_Fun) Then
            DatContaCusto.Recordset.Filter = "plco_cd_Conta = " + PlcoEmpresa!plco_cd_ContaCusto_Fun
            MskContaCusto.Text = DatContaCusto.Recordset.Fields("plco_cd_CodReduzido")
        Else
            MskContaCusto.Text = ""
        End If
        
        If Not IsNull(PlcoEmpresa!plco_cd_ContaDespesa_Fun) Then
            DatContaDespesa.Recordset.Filter = "plco_cd_Conta = " + PlcoEmpresa!plco_cd_ContaDespesa_Fun
            MskContaDespesa.Text = DatContaDespesa.Recordset.Fields("plco_cd_CodReduzido")
        Else
            MskContaDespesa.Text = ""
        End If
        
        MskContaCusto_LostFocus
        MskContaDespesa_LostFocus
    End If
    
    txtINSS.Enabled = True
    txtINSS.Text = "27,8"
    txtINSS_LostFocus
End Sub

Private Sub CboPlanoContasCusto_Change()
    Dim XLO_CHECAR As ADODB.Recordset
    If CboPlanoContasCusto.Text <> "" Then
        DatContaCusto.Recordset.Bookmark = CboPlanoContasCusto.SelectedItem
        If DatContaCusto.Recordset.Fields("plco_tx_tipo") <> "A" Then
            MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPlanoContasCusto.BoundText = MskContaCusto.Text
            CboPlanoContasCusto.SetFocus
            Exit Sub
        End If
        MskContaCusto.Text = CboPlanoContasCusto.BoundText
    End If
End Sub

Private Sub MskContaCusto_GotFocus()
    Call subSelecionaMSK(MskContaCusto)
End Sub

Private Sub MskContaCusto_LostFocus()
    If MskContaCusto.Text <> "" Then
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            MskContaCusto.Text = Format(MskContaCusto.Text, XGT_MSKCODREDUZIDO)
        End If
        CboPlanoContasCusto.BoundText = MskContaCusto.Text
        If CboPlanoContasCusto.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            MskContaCusto.SetFocus
        End If
    End If
End Sub

Private Sub CboPlanoContasDespesa_Change()
    Dim XLO_CHECAR As ADODB.Recordset
    If CboPlanoContasDespesa.Text <> "" Then
        DatContaDespesa.Recordset.Bookmark = CboPlanoContasDespesa.SelectedItem
        If DatContaDespesa.Recordset.Fields("plco_tx_tipo") <> "A" Then
            MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPlanoContasDespesa.BoundText = MskContaDespesa.Text
            CboPlanoContasDespesa.SetFocus
            Exit Sub
        End If
        MskContaDespesa.Text = CboPlanoContasDespesa.BoundText
    End If
End Sub

Private Sub MskContaDespesa_GotFocus()
    Call subSelecionaMSK(MskContaDespesa)
End Sub

Private Sub MskContaDespesa_LostFocus()
    If MskContaDespesa.Text <> "" Then
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            MskContaDespesa.Text = Format(MskContaDespesa.Text, XGT_MSKCODREDUZIDO)
        End If
        CboPlanoContasDespesa.BoundText = MskContaDespesa.Text
        If CboPlanoContasDespesa.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            MskContaDespesa.SetFocus
        End If
    End If
End Sub

Private Sub txtCCProvisao13Origem_GotFocus()
    Call subSelecionaTXT(txtCCProvisao13Origem)
End Sub

Private Sub txtCCProvisao13Origem_LostFocus()
   If txtCCProvisao13Origem.Text <> "" Then
        cboCCProvisao13Origem.BoundText = txtCCProvisao13Origem.Text
        If cboCCProvisao13Origem.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisao13Origem.SetFocus
        End If
    End If
End Sub

Private Sub cboCCProvisao13Origem_Change()
    If cboCCProvisao13Origem.Text <> "" Then
        datCCProvisao13Origem.Recordset.Bookmark = cboCCProvisao13Origem.SelectedItem
        txtCCProvisao13Origem.Text = cboCCProvisao13Origem.BoundText
    End If
End Sub

Private Sub txtCCProvisao13Destino_GotFocus()
    Call subSelecionaTXT(txtCCProvisao13Destino)
End Sub

Private Sub txtCCProvisao13Destino_LostFocus()
   If txtCCProvisao13Destino.Text <> "" Then
        cboCCProvisao13Destino.BoundText = txtCCProvisao13Destino.Text
        If cboCCProvisao13Destino.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisao13Destino.SetFocus
        End If
    End If
End Sub
    
Private Sub cboCCProvisao13Destino_Change()
    If cboCCProvisao13Destino.Text <> "" Then
        datCCProvisao13Destino.Recordset.Bookmark = cboCCProvisao13Destino.SelectedItem
        txtCCProvisao13Destino.Text = cboCCProvisao13Destino.BoundText
    End If
End Sub
    
Private Sub dtpProvisao_LostFocus()
    'Último dia do Mês
    dtpProvisao.Value = DateAdd("D", -1, DateAdd("M", 1, "01/" & Format(dtpProvisao.Value, "MM/YYYY")))
End Sub

Private Sub txtCCProvisaoINSS13Origem_GotFocus()
    Call subSelecionaTXT(txtCCProvisaoINSS13Origem)
End Sub

Private Sub txtCCProvisaoINSS13Origem_LostFocus()
   If txtCCProvisaoINSS13Origem.Text <> "" Then
        cboCCProvisaoINSS13Origem.BoundText = txtCCProvisaoINSS13Origem.Text
        If cboCCProvisaoINSS13Origem.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisaoINSS13Origem.SetFocus
        End If
    End If
End Sub

Private Sub cboCCProvisaoINSS13Origem_Change()
    If cboCCProvisaoINSS13Origem.Text <> "" Then
        datCCProvisaoINSS13Origem.Recordset.Bookmark = cboCCProvisaoINSS13Origem.SelectedItem
        txtCCProvisaoINSS13Origem.Text = cboCCProvisaoINSS13Origem.BoundText
    End If
End Sub

Private Sub txtCCProvisaoINSS13Destino_GotFocus()
    Call subSelecionaTXT(txtCCProvisaoINSS13Destino)
End Sub

Private Sub txtCCProvisaoINSS13Destino_LostFocus()
   If txtCCProvisaoINSS13Destino.Text <> "" Then
        cboCCProvisaoINSS13Destino.BoundText = txtCCProvisaoINSS13Destino.Text
        If cboCCProvisaoINSS13Destino.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisaoINSS13Destino.SetFocus
        End If
    End If
End Sub
    
Private Sub cboCCProvisaoINSS13Destino_Change()
    If cboCCProvisaoINSS13Destino.Text <> "" Then
        datCCProvisaoINSS13Destino.Recordset.Bookmark = cboCCProvisaoINSS13Destino.SelectedItem
        txtCCProvisaoINSS13Destino.Text = cboCCProvisaoINSS13Destino.BoundText
    End If
End Sub

Private Sub txtCCProvisaoFGTS13Origem_GotFocus()
    Call subSelecionaTXT(txtCCProvisaoFGTS13Origem)
End Sub

Private Sub txtCCProvisaoFGTS13Origem_LostFocus()
   If txtCCProvisaoFGTS13Origem.Text <> "" Then
        cboCCProvisaoFGTS13Origem.BoundText = txtCCProvisaoFGTS13Origem.Text
        If cboCCProvisaoFGTS13Origem.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisaoFGTS13Origem.SetFocus
        End If
    End If
End Sub

Private Sub cboCCProvisaoFGTS13Origem_Change()
    If cboCCProvisaoFGTS13Origem.Text <> "" Then
        datCCProvisaoFGTS13Origem.Recordset.Bookmark = cboCCProvisaoFGTS13Origem.SelectedItem
        txtCCProvisaoFGTS13Origem.Text = cboCCProvisaoFGTS13Origem.BoundText
    End If
End Sub

Private Sub txtCCProvisaoFGTS13Destino_GotFocus()
    Call subSelecionaTXT(txtCCProvisaoFGTS13Destino)
End Sub

Private Sub txtCCProvisaoFGTS13Destino_LostFocus()
   If txtCCProvisaoFGTS13Destino.Text <> "" Then
        cboCCProvisaoFGTS13Destino.BoundText = txtCCProvisaoFGTS13Destino.Text
        If cboCCProvisaoFGTS13Destino.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisaoFGTS13Destino.SetFocus
        End If
    End If
End Sub
    
Private Sub cboCCProvisaoFGTS13Destino_Change()
    If cboCCProvisaoFGTS13Destino.Text <> "" Then
        datCCProvisaoFGTS13Destino.Recordset.Bookmark = cboCCProvisaoFGTS13Destino.SelectedItem
        txtCCProvisaoFGTS13Destino.Text = cboCCProvisaoFGTS13Destino.BoundText
    End If
End Sub

Private Sub txtCCProvisaoMultaFGTS13Origem_GotFocus()
    Call subSelecionaTXT(txtCCProvisaoMultaFGTS13Origem)
End Sub

Private Sub txtCCProvisaoMultaFGTS13Origem_LostFocus()
   If txtCCProvisaoMultaFGTS13Origem.Text <> "" Then
        cboCCProvisaoMultaFGTS13Origem.BoundText = txtCCProvisaoMultaFGTS13Origem.Text
        If cboCCProvisaoMultaFGTS13Origem.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisaoMultaFGTS13Origem.SetFocus
        End If
    End If
End Sub

Private Sub cboCCProvisaoMultaFGTS13Origem_Change()
    If cboCCProvisaoMultaFGTS13Origem.Text <> "" Then
        datCCProvisaoMultaFGTS13Origem.Recordset.Bookmark = cboCCProvisaoMultaFGTS13Origem.SelectedItem
        txtCCProvisaoMultaFGTS13Origem.Text = cboCCProvisaoMultaFGTS13Origem.BoundText
    End If
End Sub

Private Sub txtCCProvisaoMultaFGTS13Destino_GotFocus()
    Call subSelecionaTXT(txtCCProvisaoMultaFGTS13Destino)
End Sub

Private Sub txtCCProvisaoMultaFGTS13Destino_LostFocus()
   If txtCCProvisaoMultaFGTS13Destino.Text <> "" Then
        cboCCProvisaoMultaFGTS13Destino.BoundText = txtCCProvisaoMultaFGTS13Destino.Text
        If cboCCProvisaoMultaFGTS13Destino.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisaoMultaFGTS13Destino.SetFocus
        End If
    End If
End Sub
    
Private Sub cboCCProvisaoMultaFGTS13Destino_Change()
    If cboCCProvisaoMultaFGTS13Destino.Text <> "" Then
        datCCProvisaoMultaFGTS13Destino.Recordset.Bookmark = cboCCProvisaoMultaFGTS13Destino.SelectedItem
        txtCCProvisaoMultaFGTS13Destino.Text = cboCCProvisaoMultaFGTS13Destino.BoundText
    End If
End Sub

Private Sub txtCCProvisaoFeriasOrigem_GotFocus()
    Call subSelecionaTXT(txtCCProvisaoFeriasOrigem)
End Sub

Private Sub txtCCProvisaoFeriasOrigem_LostFocus()
   If txtCCProvisaoFeriasOrigem.Text <> "" Then
        cboCCProvisaoFeriasOrigem.BoundText = txtCCProvisaoFeriasOrigem.Text
        If cboCCProvisaoFeriasOrigem.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisaoFeriasOrigem.SetFocus
        End If
    End If
End Sub

Private Sub cboCCProvisaoFeriasOrigem_Change()
    If cboCCProvisaoFeriasOrigem.Text <> "" Then
        datCCProvisaoFeriasOrigem.Recordset.Bookmark = cboCCProvisaoFeriasOrigem.SelectedItem
        txtCCProvisaoFeriasOrigem.Text = cboCCProvisaoFeriasOrigem.BoundText
    End If
End Sub

Private Sub txtCCProvisaoFeriasDestino_GotFocus()
    Call subSelecionaTXT(txtCCProvisaoFeriasDestino)
End Sub

Private Sub txtCCProvisaoFeriasDestino_LostFocus()
   If txtCCProvisaoFeriasDestino.Text <> "" Then
        cboCCProvisaoFeriasDestino.BoundText = txtCCProvisaoFeriasDestino.Text
        If cboCCProvisaoFeriasDestino.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisaoFeriasDestino.SetFocus
        End If
    End If
End Sub
    
Private Sub cboCCProvisaoFeriasDestino_Change()
    If cboCCProvisaoFeriasDestino.Text <> "" Then
        datCCProvisaoFeriasDestino.Recordset.Bookmark = cboCCProvisaoFeriasDestino.SelectedItem
        txtCCProvisaoFeriasDestino.Text = cboCCProvisaoFeriasDestino.BoundText
    End If
End Sub

Private Sub txtCCProvisaoINSSFeriasOrigem_GotFocus()
    Call subSelecionaTXT(txtCCProvisaoINSSFeriasOrigem)
End Sub

Private Sub txtCCProvisaoINSSFeriasOrigem_LostFocus()
   If txtCCProvisaoINSSFeriasOrigem.Text <> "" Then
        cboCCProvisaoINSSFeriasOrigem.BoundText = txtCCProvisaoINSSFeriasOrigem.Text
        If cboCCProvisaoINSSFeriasOrigem.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisaoINSSFeriasOrigem.SetFocus
        End If
    End If
End Sub

Private Sub cboCCProvisaoINSSFeriasOrigem_Change()
    If cboCCProvisaoINSSFeriasOrigem.Text <> "" Then
        datCCProvisaoINSSFeriasOrigem.Recordset.Bookmark = cboCCProvisaoINSSFeriasOrigem.SelectedItem
        txtCCProvisaoINSSFeriasOrigem.Text = cboCCProvisaoINSSFeriasOrigem.BoundText
    End If
End Sub

Private Sub txtCCProvisaoINSSFeriasDestino_GotFocus()
    Call subSelecionaTXT(txtCCProvisaoINSSFeriasDestino)
End Sub

Private Sub txtCCProvisaoINSSFeriasDestino_LostFocus()
   If txtCCProvisaoINSSFeriasDestino.Text <> "" Then
        cboCCProvisaoINSSFeriasDestino.BoundText = txtCCProvisaoINSSFeriasDestino.Text
        If cboCCProvisaoINSSFeriasDestino.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisaoINSSFeriasDestino.SetFocus
        End If
    End If
End Sub
    
Private Sub cboCCProvisaoINSSFeriasDestino_Change()
    If cboCCProvisaoINSSFeriasDestino.Text <> "" Then
        datCCProvisaoINSSFeriasDestino.Recordset.Bookmark = cboCCProvisaoINSSFeriasDestino.SelectedItem
        txtCCProvisaoINSSFeriasDestino.Text = cboCCProvisaoINSSFeriasDestino.BoundText
    End If
End Sub

Private Sub txtCCProvisaoFGTSFeriasOrigem_GotFocus()
    Call subSelecionaTXT(txtCCProvisaoFGTSFeriasOrigem)
End Sub

Private Sub txtCCProvisaoFGTSFeriasOrigem_LostFocus()
   If txtCCProvisaoFGTSFeriasOrigem.Text <> "" Then
        cboCCProvisaoFGTSFeriasOrigem.BoundText = txtCCProvisaoFGTSFeriasOrigem.Text
        If cboCCProvisaoFGTSFeriasOrigem.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisaoFGTSFeriasOrigem.SetFocus
        End If
    End If
End Sub

Private Sub cboCCProvisaoFGTSFeriasOrigem_Change()
    If cboCCProvisaoFGTSFeriasOrigem.Text <> "" Then
        datCCProvisaoFGTSFeriasOrigem.Recordset.Bookmark = cboCCProvisaoFGTSFeriasOrigem.SelectedItem
        txtCCProvisaoFGTSFeriasOrigem.Text = cboCCProvisaoFGTSFeriasOrigem.BoundText
    End If
End Sub

Private Sub txtCCProvisaoFGTSFeriasDestino_GotFocus()
    Call subSelecionaTXT(txtCCProvisaoFGTSFeriasDestino)
End Sub

Private Sub txtCCProvisaoFGTSFeriasDestino_LostFocus()
   If txtCCProvisaoFGTSFeriasDestino.Text <> "" Then
        cboCCProvisaoFGTSFeriasDestino.BoundText = txtCCProvisaoFGTSFeriasDestino.Text
        If cboCCProvisaoFGTSFeriasDestino.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisaoFGTSFeriasDestino.SetFocus
        End If
    End If
End Sub
    
Private Sub cboCCProvisaoFGTSFeriasDestino_Change()
    If cboCCProvisaoFGTSFeriasDestino.Text <> "" Then
        datCCProvisaoFGTSFeriasDestino.Recordset.Bookmark = cboCCProvisaoFGTSFeriasDestino.SelectedItem
        txtCCProvisaoFGTSFeriasDestino.Text = cboCCProvisaoFGTSFeriasDestino.BoundText
    End If
End Sub

Private Sub txtCCProvisaoMultaFGTSFeriasOrigem_GotFocus()
    Call subSelecionaTXT(txtCCProvisaoMultaFGTSFeriasOrigem)
End Sub

Private Sub txtCCProvisaoMultaFGTSFeriasOrigem_LostFocus()
   If txtCCProvisaoMultaFGTSFeriasOrigem.Text <> "" Then
        cboCCProvisaoMultaFGTSFeriasOrigem.BoundText = txtCCProvisaoMultaFGTSFeriasOrigem.Text
        If cboCCProvisaoMultaFGTSFeriasOrigem.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisaoMultaFGTSFeriasOrigem.SetFocus
        End If
    End If
End Sub

Private Sub cboCCProvisaoMultaFGTSFeriasOrigem_Change()
    If cboCCProvisaoMultaFGTSFeriasOrigem.Text <> "" Then
        datCCProvisaoMultaFGTSFeriasOrigem.Recordset.Bookmark = cboCCProvisaoMultaFGTSFeriasOrigem.SelectedItem
        txtCCProvisaoMultaFGTSFeriasOrigem.Text = cboCCProvisaoMultaFGTSFeriasOrigem.BoundText
    End If
End Sub

Private Sub txtCCProvisaoMultaFGTSFeriasDestino_GotFocus()
    Call subSelecionaTXT(txtCCProvisaoMultaFGTSFeriasDestino)
End Sub

Private Sub txtCCProvisaoMultaFGTSFeriasDestino_LostFocus()
   If txtCCProvisaoMultaFGTSFeriasDestino.Text <> "" Then
        cboCCProvisaoMultaFGTSFeriasDestino.BoundText = txtCCProvisaoMultaFGTSFeriasDestino.Text
        If cboCCProvisaoMultaFGTSFeriasDestino.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisaoMultaFGTSFeriasDestino.SetFocus
        End If
    End If
End Sub
    
Private Sub cboCCProvisaoMultaFGTSFeriasDestino_Change()
    If cboCCProvisaoMultaFGTSFeriasDestino.Text <> "" Then
        datCCProvisaoMultaFGTSFeriasDestino.Recordset.Bookmark = cboCCProvisaoMultaFGTSFeriasDestino.SelectedItem
        txtCCProvisaoMultaFGTSFeriasDestino.Text = cboCCProvisaoMultaFGTSFeriasDestino.BoundText
    End If
End Sub

Private Sub txtCCProvisaoMultaFGTSOrigem_GotFocus()
    Call subSelecionaTXT(txtCCProvisaoMultaFGTSOrigem)
End Sub

Private Sub txtCCProvisaoMultaFGTSOrigem_LostFocus()
   If txtCCProvisaoMultaFGTSOrigem.Text <> "" Then
        cboCCProvisaoMultaFGTSOrigem.BoundText = txtCCProvisaoMultaFGTSOrigem.Text
        If cboCCProvisaoMultaFGTSOrigem.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisaoMultaFGTSOrigem.SetFocus
        End If
    End If
End Sub

Private Sub cboCCProvisaoMultaFGTSOrigem_Change()
    If cboCCProvisaoMultaFGTSOrigem.Text <> "" Then
        datCCProvisaoMultaFGTSOrigem.Recordset.Bookmark = cboCCProvisaoMultaFGTSOrigem.SelectedItem
        txtCCProvisaoMultaFGTSOrigem.Text = cboCCProvisaoMultaFGTSOrigem.BoundText
    End If
End Sub

Private Sub txtCCProvisaoMultaFGTSDestino_GotFocus()
    Call subSelecionaTXT(txtCCProvisaoMultaFGTSDestino)
End Sub

Private Sub txtCCProvisaoMultaFGTSDestino_LostFocus()
   If txtCCProvisaoMultaFGTSDestino.Text <> "" Then
        cboCCProvisaoMultaFGTSDestino.BoundText = txtCCProvisaoMultaFGTSDestino.Text
        If cboCCProvisaoMultaFGTSDestino.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisaoMultaFGTSDestino.SetFocus
        End If
    End If
End Sub
    
Private Sub cboCCProvisaoMultaFGTSDestino_Change()
    If cboCCProvisaoMultaFGTSDestino.Text <> "" Then
        datCCProvisaoMultaFGTSDestino.Recordset.Bookmark = cboCCProvisaoMultaFGTSDestino.SelectedItem
        txtCCProvisaoMultaFGTSDestino.Text = cboCCProvisaoMultaFGTSDestino.BoundText
    End If
End Sub

Private Sub txtCCProvisaoINSSSalariosOrigem_GotFocus()
    Call subSelecionaTXT(txtCCProvisaoINSSSalariosOrigem)
End Sub

Private Sub txtCCProvisaoINSSSalariosOrigem_LostFocus()
   If txtCCProvisaoINSSSalariosOrigem.Text <> "" Then
        cboCCProvisaoINSSSalariosOrigem.BoundText = txtCCProvisaoINSSSalariosOrigem.Text
        If cboCCProvisaoINSSSalariosOrigem.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisaoINSSSalariosOrigem.SetFocus
        End If
    End If
End Sub

Private Sub cboCCProvisaoINSSSalariosOrigem_Change()
    If cboCCProvisaoINSSSalariosOrigem.Text <> "" Then
        datCCProvisaoINSSSalariosOrigem.Recordset.Bookmark = cboCCProvisaoINSSSalariosOrigem.SelectedItem
        txtCCProvisaoINSSSalariosOrigem.Text = cboCCProvisaoINSSSalariosOrigem.BoundText
    End If
End Sub

Private Sub txtCCProvisaoINSSSalariosDestino_GotFocus()
    Call subSelecionaTXT(txtCCProvisaoINSSSalariosDestino)
End Sub

Private Sub txtCCProvisaoINSSSalariosDestino_LostFocus()
   If txtCCProvisaoINSSSalariosDestino.Text <> "" Then
        cboCCProvisaoINSSSalariosDestino.BoundText = txtCCProvisaoINSSSalariosDestino.Text
        If cboCCProvisaoINSSSalariosDestino.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisaoINSSSalariosDestino.SetFocus
        End If
    End If
End Sub
    
Private Sub cboCCProvisaoINSSSalariosDestino_Change()
    If cboCCProvisaoINSSSalariosDestino.Text <> "" Then
        datCCProvisaoINSSSalariosDestino.Recordset.Bookmark = cboCCProvisaoINSSSalariosDestino.SelectedItem
        txtCCProvisaoINSSSalariosDestino.Text = cboCCProvisaoINSSSalariosDestino.BoundText
    End If
End Sub

Private Sub txtINSS_KeyPress(KeyAscii As Integer)
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtINSS_LostFocus()
    If IsNumeric(txtINSS.Text) Then
        txtINSS.Text = Format$(txtINSS.Text, "##,##0.000")
    Else
        txtINSS.Text = ""
    End If
End Sub
