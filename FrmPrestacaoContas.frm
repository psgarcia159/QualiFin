VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmPrestacaoContas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Prestação de Contas de Adiantamentos Concedidos"
   ClientHeight    =   7275
   ClientLeft      =   30
   ClientTop       =   1695
   ClientWidth     =   10275
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7275
   ScaleWidth      =   10275
   StartUpPosition =   1  'CenterOwner
   Begin Threed.SSPanel PanDistribuicao 
      Height          =   1845
      Left            =   525
      TabIndex        =   78
      Top             =   2160
      Visible         =   0   'False
      Width           =   9420
      _Version        =   65536
      _ExtentX        =   16616
      _ExtentY        =   3254
      _StockProps     =   15
      ForeColor       =   16711680
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   1
      BevelInner      =   1
      Alignment       =   0
      Begin VB.TextBox TxtPercDistribuicao 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   1530
         MaxLength       =   10
         TabIndex        =   82
         Top             =   990
         Width           =   660
      End
      Begin VB.TextBox TxtVldistribuicao 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   2880
         TabIndex        =   81
         Top             =   960
         Width           =   1455
      End
      Begin VB.CommandButton CmdSairDistribuicao 
         BackColor       =   &H00000000&
         Caption         =   "&Retornar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   7800
         TabIndex        =   80
         Top             =   1380
         Width           =   1140
      End
      Begin VB.CommandButton CmdConfirmaDistribuicao 
         BackColor       =   &H00000000&
         Caption         =   "&Confirmar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   6600
         TabIndex        =   79
         Top             =   1380
         Width           =   1140
      End
      Begin MSMask.MaskEdBox MskConta 
         Height          =   330
         Left            =   1530
         TabIndex        =   83
         Top             =   600
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo CboPlanoContas 
         Bindings        =   "FrmPrestacaoContas.frx":0000
         Height          =   330
         Left            =   2400
         TabIndex        =   84
         Top             =   600
         Width           =   6570
         _ExtentX        =   11589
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
         Height          =   315
         Left            =   1530
         TabIndex        =   85
         Top             =   180
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPcr 
         Bindings        =   "FrmPrestacaoContas.frx":0017
         Height          =   330
         Left            =   2400
         TabIndex        =   86
         Top             =   180
         Width           =   6570
         _ExtentX        =   11589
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
      Begin MSDataListLib.DataCombo CboIdentificador 
         Bindings        =   "FrmPrestacaoContas.frx":002C
         Height          =   315
         Left            =   5535
         TabIndex        =   87
         Top             =   990
         Width           =   3075
         _ExtentX        =   5424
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
         Left            =   8610
         TabIndex        =   88
         Top             =   990
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmPrestacaoContas.frx":004B
         Picture         =   "FrmPrestacaoContas.frx":049D
      End
      Begin Threed.SSCommand CmdLimparCR 
         Height          =   315
         Left            =   9000
         TabIndex        =   89
         Top             =   180
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmPrestacaoContas.frx":05AF
         Picture         =   "FrmPrestacaoContas.frx":0A01
      End
      Begin Threed.SSCommand CmdLimparCC 
         Height          =   315
         Left            =   9000
         TabIndex        =   90
         Top             =   570
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmPrestacaoContas.frx":0B13
         Picture         =   "FrmPrestacaoContas.frx":0F65
      End
      Begin VB.Label LblCR 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Centro Custo:"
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
         Left            =   -240
         TabIndex        =   92
         Top             =   240
         Width           =   1695
      End
      Begin VB.Label LblIdentificador 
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
         Left            =   4350
         TabIndex        =   95
         Top             =   1035
         Width           =   1155
      End
      Begin VB.Label LblPercentual 
         BackStyle       =   0  'Transparent
         Caption         =   "Percentual:"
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
         Left            =   450
         TabIndex        =   94
         Top             =   1020
         Width           =   1095
      End
      Begin VB.Label LblVlDist 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Valor :"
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
         Left            =   2040
         TabIndex        =   93
         Top             =   1035
         Width           =   810
      End
      Begin VB.Label LblCC 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Conta Contábil:"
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
         TabIndex        =   91
         Top             =   600
         Width           =   1350
      End
   End
   Begin Threed.SSPanel PnlRestDevolucao 
      Height          =   5895
      Left            =   4800
      TabIndex        =   41
      Top             =   1440
      Visible         =   0   'False
      Width           =   9720
      _Version        =   65536
      _ExtentX        =   17145
      _ExtentY        =   10398
      _StockProps     =   15
      Caption         =   " Restituição"
      ForeColor       =   12582912
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   1
      BevelInner      =   1
      FloodColor      =   0
      Alignment       =   0
      Begin VB.Frame Frame2 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Distribuição"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3015
         Left            =   240
         TabIndex        =   71
         Top             =   2280
         Width           =   9255
         Begin VB.CommandButton CmdImportarDistribuicaoRest 
            Caption         =   "Importar"
            Height          =   330
            Left            =   7995
            TabIndex        =   96
            Top             =   1620
            Width           =   1080
         End
         Begin VB.CommandButton CmdAlteraDistribuicaoRest 
            Caption         =   "&Al&terar"
            Height          =   330
            Left            =   7995
            TabIndex        =   74
            Top             =   780
            Width           =   1080
         End
         Begin VB.CommandButton CmdRemoverDistribuicaoRest 
            Caption         =   "Excl&uir"
            Height          =   330
            Left            =   7995
            TabIndex        =   73
            Top             =   1200
            Width           =   1080
         End
         Begin VB.CommandButton CmdInsereDistribuicaoRest 
            Caption         =   "Ins&erir"
            Height          =   330
            Left            =   7995
            TabIndex        =   72
            Top             =   360
            Width           =   1080
         End
         Begin TrueDBGrid70.TDBGrid TDBGrid3 
            Height          =   2055
            Left            =   120
            TabIndex        =   75
            Top             =   360
            Width           =   7815
            _ExtentX        =   13785
            _ExtentY        =   3625
            _LayoutType     =   4
            _RowHeight      =   12
            _WasPersistedAsPixels=   0
            Columns(0)._VlistStyle=   0
            Columns(0)._MaxComboItems=   5
            Columns(0).Caption=   "CodPcr"
            Columns(0).DataField=   ""
            Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(1)._VlistStyle=   0
            Columns(1)._MaxComboItems=   5
            Columns(1).Caption=   "Centro Custo"
            Columns(1).DataField=   ""
            Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(2)._VlistStyle=   0
            Columns(2)._MaxComboItems=   5
            Columns(2).Caption=   "CodConta"
            Columns(2).DataField=   ""
            Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(3)._VlistStyle=   0
            Columns(3)._MaxComboItems=   5
            Columns(3).Caption=   "Conta Contábil"
            Columns(3).DataField=   ""
            Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(4)._VlistStyle=   0
            Columns(4)._MaxComboItems=   5
            Columns(4).Caption=   "Valor"
            Columns(4).DataField=   ""
            Columns(4).NumberFormat=   "Standard"
            Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(5)._VlistStyle=   0
            Columns(5)._MaxComboItems=   5
            Columns(5).Caption=   "Devolução"
            Columns(5).DataField=   ""
            Columns(5).NumberFormat=   "Standard"
            Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(6)._VlistStyle=   0
            Columns(6)._MaxComboItems=   5
            Columns(6).Caption=   "Valor Líquido"
            Columns(6).DataField=   ""
            Columns(6).NumberFormat=   "Standard"
            Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(7)._VlistStyle=   0
            Columns(7)._MaxComboItems=   5
            Columns(7).Caption=   "Percentual"
            Columns(7).DataField=   ""
            Columns(7).NumberFormat=   "Percent"
            Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(8)._VlistStyle=   0
            Columns(8)._MaxComboItems=   5
            Columns(8).Caption=   "CodIdentificador"
            Columns(8).DataField=   ""
            Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(9)._VlistStyle=   0
            Columns(9)._MaxComboItems=   5
            Columns(9).Caption=   "Identificador"
            Columns(9).DataField=   ""
            Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   10
            Splits(0)._UserFlags=   0
            Splits(0).ExtendRightColumn=   -1  'True
            Splits(0).MarqueeStyle=   3
            Splits(0).RecordSelectorWidth=   503
            Splits(0).AllowColMove=   -1  'True
            Splits(0).DividerColor=   12632256
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=10"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
            Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
            Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1048848"
            Splits(0)._ColumnProps(6)=   "Column(0).Visible=0"
            Splits(0)._ColumnProps(7)=   "Column(0).WrapText=1"
            Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(9)=   "Column(1).Width=2566"
            Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=2487"
            Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
            Splits(0)._ColumnProps(13)=   "Column(1)._ColStyle=1049104"
            Splits(0)._ColumnProps(14)=   "Column(1).WrapText=1"
            Splits(0)._ColumnProps(15)=   "Column(1).AllowFocus=0"
            Splits(0)._ColumnProps(16)=   "Column(1).Order=2"
            Splits(0)._ColumnProps(17)=   "Column(1)._MinWidth=33"
            Splits(0)._ColumnProps(18)=   "Column(2).Width=2725"
            Splits(0)._ColumnProps(19)=   "Column(2).DividerColor=0"
            Splits(0)._ColumnProps(20)=   "Column(2)._WidthInPix=2646"
            Splits(0)._ColumnProps(21)=   "Column(2)._EditAlways=0"
            Splits(0)._ColumnProps(22)=   "Column(2)._ColStyle=1048848"
            Splits(0)._ColumnProps(23)=   "Column(2).Visible=0"
            Splits(0)._ColumnProps(24)=   "Column(2).WrapText=1"
            Splits(0)._ColumnProps(25)=   "Column(2).Order=3"
            Splits(0)._ColumnProps(26)=   "Column(2)._MinWidth=86574240"
            Splits(0)._ColumnProps(27)=   "Column(3).Width=2619"
            Splits(0)._ColumnProps(28)=   "Column(3).DividerColor=0"
            Splits(0)._ColumnProps(29)=   "Column(3)._WidthInPix=2540"
            Splits(0)._ColumnProps(30)=   "Column(3)._EditAlways=0"
            Splits(0)._ColumnProps(31)=   "Column(3)._ColStyle=1049104"
            Splits(0)._ColumnProps(32)=   "Column(3).WrapText=1"
            Splits(0)._ColumnProps(33)=   "Column(3).AllowFocus=0"
            Splits(0)._ColumnProps(34)=   "Column(3).Order=4"
            Splits(0)._ColumnProps(35)=   "Column(3)._MinWidth=86574240"
            Splits(0)._ColumnProps(36)=   "Column(4).Width=2566"
            Splits(0)._ColumnProps(37)=   "Column(4).DividerColor=0"
            Splits(0)._ColumnProps(38)=   "Column(4)._WidthInPix=2487"
            Splits(0)._ColumnProps(39)=   "Column(4)._EditAlways=0"
            Splits(0)._ColumnProps(40)=   "Column(4)._ColStyle=1049362"
            Splits(0)._ColumnProps(41)=   "Column(4).WrapText=1"
            Splits(0)._ColumnProps(42)=   "Column(4).AllowFocus=0"
            Splits(0)._ColumnProps(43)=   "Column(4).Order=5"
            Splits(0)._ColumnProps(44)=   "Column(4)._MinWidth=86573588"
            Splits(0)._ColumnProps(45)=   "Column(5).Width=2725"
            Splits(0)._ColumnProps(46)=   "Column(5).DividerColor=0"
            Splits(0)._ColumnProps(47)=   "Column(5)._WidthInPix=2646"
            Splits(0)._ColumnProps(48)=   "Column(5)._EditAlways=0"
            Splits(0)._ColumnProps(49)=   "Column(5)._ColStyle=1049362"
            Splits(0)._ColumnProps(50)=   "Column(5).Visible=0"
            Splits(0)._ColumnProps(51)=   "Column(5).WrapText=1"
            Splits(0)._ColumnProps(52)=   "Column(5).Order=6"
            Splits(0)._ColumnProps(53)=   "Column(6).Width=2725"
            Splits(0)._ColumnProps(54)=   "Column(6).DividerColor=0"
            Splits(0)._ColumnProps(55)=   "Column(6)._WidthInPix=2646"
            Splits(0)._ColumnProps(56)=   "Column(6)._EditAlways=0"
            Splits(0)._ColumnProps(57)=   "Column(6)._ColStyle=1049362"
            Splits(0)._ColumnProps(58)=   "Column(6).Visible=0"
            Splits(0)._ColumnProps(59)=   "Column(6).WrapText=1"
            Splits(0)._ColumnProps(60)=   "Column(6).Order=7"
            Splits(0)._ColumnProps(61)=   "Column(7).Width=1746"
            Splits(0)._ColumnProps(62)=   "Column(7).DividerColor=0"
            Splits(0)._ColumnProps(63)=   "Column(7)._WidthInPix=1667"
            Splits(0)._ColumnProps(64)=   "Column(7)._EditAlways=0"
            Splits(0)._ColumnProps(65)=   "Column(7)._ColStyle=1049106"
            Splits(0)._ColumnProps(66)=   "Column(7).WrapText=1"
            Splits(0)._ColumnProps(67)=   "Column(7).AllowFocus=0"
            Splits(0)._ColumnProps(68)=   "Column(7).Order=8"
            Splits(0)._ColumnProps(69)=   "Column(8).Width=2725"
            Splits(0)._ColumnProps(70)=   "Column(8).DividerColor=0"
            Splits(0)._ColumnProps(71)=   "Column(8)._WidthInPix=2646"
            Splits(0)._ColumnProps(72)=   "Column(8)._EditAlways=0"
            Splits(0)._ColumnProps(73)=   "Column(8).AllowSizing=0"
            Splits(0)._ColumnProps(74)=   "Column(8)._ColStyle=1049104"
            Splits(0)._ColumnProps(75)=   "Column(8).Visible=0"
            Splits(0)._ColumnProps(76)=   "Column(8).WrapText=1"
            Splits(0)._ColumnProps(77)=   "Column(8).Order=9"
            Splits(0)._ColumnProps(78)=   "Column(9).Width=2725"
            Splits(0)._ColumnProps(79)=   "Column(9).DividerColor=0"
            Splits(0)._ColumnProps(80)=   "Column(9)._WidthInPix=2646"
            Splits(0)._ColumnProps(81)=   "Column(9)._EditAlways=0"
            Splits(0)._ColumnProps(82)=   "Column(9)._ColStyle=1049104"
            Splits(0)._ColumnProps(83)=   "Column(9).WrapText=1"
            Splits(0)._ColumnProps(84)=   "Column(9).Order=10"
            Splits.Count    =   1
            PrintInfos(0)._StateFlags=   3
            PrintInfos(0).Name=   "piInternal 0"
            PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageHeaderHeight=   0
            PrintInfos(0).PageFooterHeight=   0
            PrintInfos.Count=   1
            DataMode        =   4
            DefColWidth     =   0
            HeadLines       =   1
            FootLines       =   1
            MultipleLines   =   0
            CellTipsWidth   =   0
            DeadAreaBackColor=   12632256
            RowDividerColor =   12632256
            RowSubDividerColor=   12632256
            DirectionAfterEnter=   1
            MaxRows         =   250000
            _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
            _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=0,.valignment=0,.bgcolor=&H80000005&"
            _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
            _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
            _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=48,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
            _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
            _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
            _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
            _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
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
            _StyleDefs(24)  =   "Splits(0).Style:id=43,.parent=1,.valignment=2,.wraptext=-1"
            _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
            _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
            _StyleDefs(27)  =   "Splits(0).FooterStyle:id=45,.parent=3"
            _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
            _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
            _StyleDefs(30)  =   "Splits(0).EditorStyle:id=47,.parent=7"
            _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
            _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
            _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
            _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
            _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
            _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=16,.parent=43"
            _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=13,.parent=44"
            _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=14,.parent=45"
            _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=15,.parent=47"
            _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=28,.parent=43,.alignment=0,.valignment=2"
            _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=44,.alignment=2"
            _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=45"
            _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=47"
            _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=20,.parent=43"
            _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=17,.parent=44"
            _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=18,.parent=45"
            _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=19,.parent=47"
            _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=32,.parent=43,.alignment=0,.valignment=2"
            _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=29,.parent=44,.alignment=2"
            _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=30,.parent=45"
            _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=31,.parent=47"
            _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=58,.parent=43,.alignment=1,.valignment=2"
            _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=55,.parent=44,.alignment=1"
            _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=56,.parent=45"
            _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=57,.parent=47"
            _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=66,.parent=43,.alignment=1"
            _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=63,.parent=44,.alignment=1"
            _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=64,.parent=45"
            _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=65,.parent=47"
            _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=24,.parent=43,.alignment=1"
            _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=21,.parent=44,.alignment=1"
            _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=22,.parent=45"
            _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=23,.parent=47"
            _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=62,.parent=43,.alignment=1,.valignment=2"
            _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=59,.parent=44,.alignment=2"
            _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=60,.parent=45"
            _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=61,.parent=47"
            _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=70,.parent=43"
            _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=67,.parent=44,.alignment=2"
            _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=68,.parent=45"
            _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=69,.parent=47"
            _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=74,.parent=43"
            _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=71,.parent=44,.alignment=2"
            _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=72,.parent=45"
            _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=73,.parent=47"
            _StyleDefs(76)  =   "Named:id=33:Normal"
            _StyleDefs(77)  =   ":id=33,.parent=0"
            _StyleDefs(78)  =   "Named:id=34:Heading"
            _StyleDefs(79)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(80)  =   ":id=34,.wraptext=-1"
            _StyleDefs(81)  =   "Named:id=35:Footing"
            _StyleDefs(82)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(83)  =   "Named:id=36:Selected"
            _StyleDefs(84)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(85)  =   "Named:id=37:Caption"
            _StyleDefs(86)  =   ":id=37,.parent=34,.alignment=2"
            _StyleDefs(87)  =   "Named:id=38:HighlightRow"
            _StyleDefs(88)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
            _StyleDefs(89)  =   "Named:id=39:EvenRow"
            _StyleDefs(90)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
            _StyleDefs(91)  =   "Named:id=40:OddRow"
            _StyleDefs(92)  =   ":id=40,.parent=33"
            _StyleDefs(93)  =   "Named:id=41:RecordSelector"
            _StyleDefs(94)  =   ":id=41,.parent=34"
            _StyleDefs(95)  =   "Named:id=42:FilterBar"
            _StyleDefs(96)  =   ":id=42,.parent=33"
         End
         Begin VB.Label Label5 
            BackStyle       =   0  'Transparent
            Caption         =   "Valor Total:"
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
            Height          =   210
            Left            =   5400
            TabIndex        =   77
            Top             =   2520
            Width           =   1140
         End
         Begin VB.Label LblValorTotalDistribRest 
            BackStyle       =   0  'Transparent
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   6450
            TabIndex        =   76
            Top             =   2520
            Width           =   1485
         End
      End
      Begin MSAdodcLib.Adodc DatHistorico2 
         Height          =   330
         Left            =   3600
         Top             =   1920
         Visible         =   0   'False
         Width           =   2595
         _ExtentX        =   4577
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
         Caption         =   "DatHistorico2"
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
      Begin MSAdodcLib.Adodc DatContaCorrente 
         Height          =   330
         Left            =   2460
         Top             =   1560
         Visible         =   0   'False
         Width           =   2295
         _ExtentX        =   4048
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
         Caption         =   "DatContaCorrente"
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
      Begin VB.CommandButton CmdConfRestDev 
         BackColor       =   &H00000000&
         Caption         =   "&Confirmar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   7150
         TabIndex        =   52
         Top             =   5400
         Width           =   1140
      End
      Begin VB.CommandButton CmdSairRestDev 
         BackColor       =   &H00000000&
         Caption         =   "&Retornar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   8350
         TabIndex        =   53
         Top             =   5400
         Width           =   1140
      End
      Begin VB.TextBox TxtDocPagto 
         Enabled         =   0   'False
         Height          =   315
         Left            =   7710
         TabIndex        =   48
         Top             =   1125
         Width           =   1760
      End
      Begin VB.TextBox TxtVlRestDev 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1740
         MaxLength       =   14
         TabIndex        =   44
         Top             =   705
         Width           =   1515
      End
      Begin VB.ComboBox CboTipoPagto 
         Height          =   315
         ItemData        =   "FrmPrestacaoContas.frx":1077
         Left            =   1755
         List            =   "FrmPrestacaoContas.frx":1090
         Style           =   2  'Dropdown List
         TabIndex        =   47
         Top             =   1125
         Width           =   4305
      End
      Begin VB.ComboBox CboStatusrestdev 
         Height          =   315
         ItemData        =   "FrmPrestacaoContas.frx":10EA
         Left            =   7440
         List            =   "FrmPrestacaoContas.frx":10F4
         Style           =   2  'Dropdown List
         TabIndex        =   43
         Top             =   285
         Width           =   2040
      End
      Begin VB.ComboBox CboTipoPagto2 
         Height          =   315
         ItemData        =   "FrmPrestacaoContas.frx":1112
         Left            =   1755
         List            =   "FrmPrestacaoContas.frx":112B
         Style           =   2  'Dropdown List
         TabIndex        =   42
         Top             =   1125
         Width           =   2625
      End
      Begin VB.TextBox TxtCCorrente 
         Height          =   330
         Left            =   1755
         MaxLength       =   4
         TabIndex        =   49
         Top             =   1530
         Width           =   450
      End
      Begin MSDataListLib.DataCombo CboHistoricoRestDev 
         Bindings        =   "FrmPrestacaoContas.frx":1185
         Height          =   315
         Left            =   1740
         TabIndex        =   51
         Top             =   1935
         Width           =   7750
         _ExtentX        =   13679
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         ListField       =   "hist_tx_descricao"
         BoundColumn     =   "hist_cd_codigo"
         Text            =   "CboHistoricoRestDev"
      End
      Begin MSDataListLib.DataCombo CboCCorrente2 
         Bindings        =   "FrmPrestacaoContas.frx":11A0
         Height          =   330
         Left            =   2250
         TabIndex        =   50
         Top             =   1530
         Width           =   7240
         _ExtentX        =   12779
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
      Begin MSComCtl2.DTPicker DtpVencRestDev 
         Height          =   315
         Left            =   4800
         TabIndex        =   45
         Top             =   705
         Width           =   1600
         _ExtentX        =   2831
         _ExtentY        =   556
         _Version        =   393216
         DateIsNull      =   -1  'True
         Format          =   81592321
         CurrentDate     =   37460
      End
      Begin MSComCtl2.DTPicker DtpPagRestDev 
         Height          =   315
         Left            =   7870
         TabIndex        =   46
         Top             =   705
         Width           =   1600
         _ExtentX        =   2831
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   81592321
         CurrentDate     =   37460
      End
      Begin VB.Label LblVencRestDev 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Vencimento:"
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
         Left            =   3650
         TabIndex        =   61
         Top             =   735
         Width           =   1125
      End
      Begin VB.Label LblHistorico3 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Histórico:"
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
         Left            =   825
         TabIndex        =   60
         Top             =   1980
         Width           =   885
      End
      Begin VB.Label LblVlRestDev 
         BackStyle       =   0  'Transparent
         Caption         =   "Valor:"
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
         Height          =   210
         Left            =   1200
         TabIndex        =   59
         Top             =   735
         Width           =   525
      End
      Begin VB.Label LblStatus 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Status:"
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
         Left            =   6615
         TabIndex        =   58
         Top             =   315
         Width           =   765
      End
      Begin VB.Label LblCCorrente 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BackStyle       =   0  'Transparent
         Caption         =   "Conta Corrente:"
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
         Left            =   345
         TabIndex        =   57
         Top             =   1575
         Width           =   1365
      End
      Begin VB.Label LblTipoPagamento 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo Pagamento:"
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
         TabIndex        =   56
         Top             =   1170
         Width           =   1635
      End
      Begin VB.Label LblDocPagRec 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Doc. Pagamento:"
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
         Left            =   5520
         TabIndex        =   55
         Top             =   1170
         Width           =   2145
      End
      Begin VB.Label LblPagtoRestDev 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Pagamento:"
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
         Left            =   6405
         TabIndex        =   54
         Top             =   735
         Width           =   1335
      End
   End
   Begin Threed.SSPanel PnlDespesa 
      Height          =   5865
      Left            =   2640
      TabIndex        =   23
      Top             =   480
      Visible         =   0   'False
      Width           =   9735
      _Version        =   65536
      _ExtentX        =   17171
      _ExtentY        =   10345
      _StockProps     =   15
      Caption         =   "Cadastro de Despesas"
      ForeColor       =   12582912
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   1
      BevelInner      =   1
      Alignment       =   0
      Begin VB.TextBox TxtItemDespesa 
         Enabled         =   0   'False
         Height          =   315
         Left            =   4980
         TabIndex        =   70
         Top             =   210
         Width           =   615
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Distribuição"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3495
         Left            =   240
         TabIndex        =   62
         Top             =   1800
         Width           =   9255
         Begin VB.CommandButton CmdImportarDistribuicao 
            Caption         =   "Importar"
            Height          =   330
            Left            =   7995
            TabIndex        =   97
            Top             =   1620
            Width           =   1080
         End
         Begin VB.CommandButton CmdInsereDistribuicao 
            Caption         =   "Ins&erir"
            Height          =   330
            Left            =   7995
            TabIndex        =   65
            Top             =   360
            Width           =   1080
         End
         Begin VB.CommandButton CmdRemoverDistribuicao 
            Caption         =   "Excl&uir"
            Height          =   330
            Left            =   7995
            TabIndex        =   64
            Top             =   1200
            Width           =   1080
         End
         Begin VB.CommandButton CmdAlteraDistribuicao 
            Caption         =   "&Al&terar"
            Height          =   330
            Left            =   7995
            TabIndex        =   63
            Top             =   780
            Width           =   1080
         End
         Begin TrueDBGrid70.TDBGrid TDBGrid2 
            Height          =   2535
            Left            =   120
            TabIndex        =   68
            Top             =   240
            Width           =   7815
            _ExtentX        =   13785
            _ExtentY        =   4471
            _LayoutType     =   4
            _RowHeight      =   12
            _WasPersistedAsPixels=   0
            Columns(0)._VlistStyle=   0
            Columns(0)._MaxComboItems=   5
            Columns(0).Caption=   "CodPcr"
            Columns(0).DataField=   ""
            Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(1)._VlistStyle=   0
            Columns(1)._MaxComboItems=   5
            Columns(1).Caption=   "Centro Custo"
            Columns(1).DataField=   ""
            Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(2)._VlistStyle=   0
            Columns(2)._MaxComboItems=   5
            Columns(2).Caption=   "CodConta"
            Columns(2).DataField=   ""
            Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(3)._VlistStyle=   0
            Columns(3)._MaxComboItems=   5
            Columns(3).Caption=   "Conta Contábil"
            Columns(3).DataField=   ""
            Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(4)._VlistStyle=   0
            Columns(4)._MaxComboItems=   5
            Columns(4).Caption=   "Valor"
            Columns(4).DataField=   ""
            Columns(4).NumberFormat=   "Standard"
            Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(5)._VlistStyle=   0
            Columns(5)._MaxComboItems=   5
            Columns(5).Caption=   "Devolução"
            Columns(5).DataField=   ""
            Columns(5).NumberFormat=   "Standard"
            Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(6)._VlistStyle=   0
            Columns(6)._MaxComboItems=   5
            Columns(6).Caption=   "Valor Líquido"
            Columns(6).DataField=   ""
            Columns(6).NumberFormat=   "Standard"
            Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(7)._VlistStyle=   0
            Columns(7)._MaxComboItems=   5
            Columns(7).Caption=   "Percentual"
            Columns(7).DataField=   ""
            Columns(7).NumberFormat=   "Percent"
            Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(8)._VlistStyle=   0
            Columns(8)._MaxComboItems=   5
            Columns(8).Caption=   "CodIdentificador"
            Columns(8).DataField=   ""
            Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(9)._VlistStyle=   0
            Columns(9)._MaxComboItems=   5
            Columns(9).Caption=   "Identificador"
            Columns(9).DataField=   ""
            Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(10)._VlistStyle=   0
            Columns(10)._MaxComboItems=   5
            Columns(10).Caption=   "Item Despesa"
            Columns(10).DataField=   ""
            Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   11
            Splits(0)._UserFlags=   0
            Splits(0).ExtendRightColumn=   -1  'True
            Splits(0).MarqueeStyle=   3
            Splits(0).RecordSelectorWidth=   503
            Splits(0).AllowColMove=   -1  'True
            Splits(0).DividerColor=   12632256
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=11"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
            Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
            Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1048848"
            Splits(0)._ColumnProps(6)=   "Column(0).Visible=0"
            Splits(0)._ColumnProps(7)=   "Column(0).WrapText=1"
            Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(9)=   "Column(1).Width=2566"
            Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=2487"
            Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
            Splits(0)._ColumnProps(13)=   "Column(1)._ColStyle=1049104"
            Splits(0)._ColumnProps(14)=   "Column(1).WrapText=1"
            Splits(0)._ColumnProps(15)=   "Column(1).AllowFocus=0"
            Splits(0)._ColumnProps(16)=   "Column(1).Order=2"
            Splits(0)._ColumnProps(17)=   "Column(1)._MinWidth=33"
            Splits(0)._ColumnProps(18)=   "Column(2).Width=2725"
            Splits(0)._ColumnProps(19)=   "Column(2).DividerColor=0"
            Splits(0)._ColumnProps(20)=   "Column(2)._WidthInPix=2646"
            Splits(0)._ColumnProps(21)=   "Column(2)._EditAlways=0"
            Splits(0)._ColumnProps(22)=   "Column(2)._ColStyle=1048848"
            Splits(0)._ColumnProps(23)=   "Column(2).Visible=0"
            Splits(0)._ColumnProps(24)=   "Column(2).WrapText=1"
            Splits(0)._ColumnProps(25)=   "Column(2).Order=3"
            Splits(0)._ColumnProps(26)=   "Column(2)._MinWidth=86574240"
            Splits(0)._ColumnProps(27)=   "Column(3).Width=2619"
            Splits(0)._ColumnProps(28)=   "Column(3).DividerColor=0"
            Splits(0)._ColumnProps(29)=   "Column(3)._WidthInPix=2540"
            Splits(0)._ColumnProps(30)=   "Column(3)._EditAlways=0"
            Splits(0)._ColumnProps(31)=   "Column(3)._ColStyle=1049104"
            Splits(0)._ColumnProps(32)=   "Column(3).WrapText=1"
            Splits(0)._ColumnProps(33)=   "Column(3).AllowFocus=0"
            Splits(0)._ColumnProps(34)=   "Column(3).Order=4"
            Splits(0)._ColumnProps(35)=   "Column(3)._MinWidth=86574240"
            Splits(0)._ColumnProps(36)=   "Column(4).Width=2566"
            Splits(0)._ColumnProps(37)=   "Column(4).DividerColor=0"
            Splits(0)._ColumnProps(38)=   "Column(4)._WidthInPix=2487"
            Splits(0)._ColumnProps(39)=   "Column(4)._EditAlways=0"
            Splits(0)._ColumnProps(40)=   "Column(4)._ColStyle=1049362"
            Splits(0)._ColumnProps(41)=   "Column(4).WrapText=1"
            Splits(0)._ColumnProps(42)=   "Column(4).AllowFocus=0"
            Splits(0)._ColumnProps(43)=   "Column(4).Order=5"
            Splits(0)._ColumnProps(44)=   "Column(4)._MinWidth=86573588"
            Splits(0)._ColumnProps(45)=   "Column(5).Width=2725"
            Splits(0)._ColumnProps(46)=   "Column(5).DividerColor=0"
            Splits(0)._ColumnProps(47)=   "Column(5)._WidthInPix=2646"
            Splits(0)._ColumnProps(48)=   "Column(5)._EditAlways=0"
            Splits(0)._ColumnProps(49)=   "Column(5)._ColStyle=1049362"
            Splits(0)._ColumnProps(50)=   "Column(5).Visible=0"
            Splits(0)._ColumnProps(51)=   "Column(5).WrapText=1"
            Splits(0)._ColumnProps(52)=   "Column(5).Order=6"
            Splits(0)._ColumnProps(53)=   "Column(6).Width=2725"
            Splits(0)._ColumnProps(54)=   "Column(6).DividerColor=0"
            Splits(0)._ColumnProps(55)=   "Column(6)._WidthInPix=2646"
            Splits(0)._ColumnProps(56)=   "Column(6)._EditAlways=0"
            Splits(0)._ColumnProps(57)=   "Column(6)._ColStyle=1049362"
            Splits(0)._ColumnProps(58)=   "Column(6).Visible=0"
            Splits(0)._ColumnProps(59)=   "Column(6).WrapText=1"
            Splits(0)._ColumnProps(60)=   "Column(6).Order=7"
            Splits(0)._ColumnProps(61)=   "Column(7).Width=1746"
            Splits(0)._ColumnProps(62)=   "Column(7).DividerColor=0"
            Splits(0)._ColumnProps(63)=   "Column(7)._WidthInPix=1667"
            Splits(0)._ColumnProps(64)=   "Column(7)._EditAlways=0"
            Splits(0)._ColumnProps(65)=   "Column(7)._ColStyle=1049106"
            Splits(0)._ColumnProps(66)=   "Column(7).WrapText=1"
            Splits(0)._ColumnProps(67)=   "Column(7).AllowFocus=0"
            Splits(0)._ColumnProps(68)=   "Column(7).Order=8"
            Splits(0)._ColumnProps(69)=   "Column(8).Width=2725"
            Splits(0)._ColumnProps(70)=   "Column(8).DividerColor=0"
            Splits(0)._ColumnProps(71)=   "Column(8)._WidthInPix=2646"
            Splits(0)._ColumnProps(72)=   "Column(8)._EditAlways=0"
            Splits(0)._ColumnProps(73)=   "Column(8).AllowSizing=0"
            Splits(0)._ColumnProps(74)=   "Column(8)._ColStyle=1049104"
            Splits(0)._ColumnProps(75)=   "Column(8).Visible=0"
            Splits(0)._ColumnProps(76)=   "Column(8).WrapText=1"
            Splits(0)._ColumnProps(77)=   "Column(8).Order=9"
            Splits(0)._ColumnProps(78)=   "Column(9).Width=2725"
            Splits(0)._ColumnProps(79)=   "Column(9).DividerColor=0"
            Splits(0)._ColumnProps(80)=   "Column(9)._WidthInPix=2646"
            Splits(0)._ColumnProps(81)=   "Column(9)._EditAlways=0"
            Splits(0)._ColumnProps(82)=   "Column(9)._ColStyle=1049104"
            Splits(0)._ColumnProps(83)=   "Column(9).WrapText=1"
            Splits(0)._ColumnProps(84)=   "Column(9).Order=10"
            Splits(0)._ColumnProps(85)=   "Column(10).Width=2725"
            Splits(0)._ColumnProps(86)=   "Column(10).DividerColor=0"
            Splits(0)._ColumnProps(87)=   "Column(10)._WidthInPix=2646"
            Splits(0)._ColumnProps(88)=   "Column(10)._EditAlways=0"
            Splits(0)._ColumnProps(89)=   "Column(10)._ColStyle=1048848"
            Splits(0)._ColumnProps(90)=   "Column(10).Visible=0"
            Splits(0)._ColumnProps(91)=   "Column(10).WrapText=1"
            Splits(0)._ColumnProps(92)=   "Column(10).Order=11"
            Splits.Count    =   1
            PrintInfos(0)._StateFlags=   3
            PrintInfos(0).Name=   "piInternal 0"
            PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageHeaderHeight=   0
            PrintInfos(0).PageFooterHeight=   0
            PrintInfos.Count=   1
            DataMode        =   4
            DefColWidth     =   0
            HeadLines       =   1
            FootLines       =   1
            MultipleLines   =   0
            CellTipsWidth   =   0
            DeadAreaBackColor=   12632256
            RowDividerColor =   12632256
            RowSubDividerColor=   12632256
            DirectionAfterEnter=   1
            MaxRows         =   250000
            _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
            _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=0,.valignment=0,.bgcolor=&H80000005&"
            _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
            _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
            _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=48,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
            _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
            _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
            _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
            _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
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
            _StyleDefs(24)  =   "Splits(0).Style:id=43,.parent=1,.valignment=2,.wraptext=-1"
            _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
            _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
            _StyleDefs(27)  =   "Splits(0).FooterStyle:id=45,.parent=3"
            _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
            _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
            _StyleDefs(30)  =   "Splits(0).EditorStyle:id=47,.parent=7"
            _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
            _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
            _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
            _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
            _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
            _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=16,.parent=43"
            _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=13,.parent=44"
            _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=14,.parent=45"
            _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=15,.parent=47"
            _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=28,.parent=43,.alignment=0,.valignment=2"
            _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=44,.alignment=2"
            _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=45"
            _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=47"
            _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=20,.parent=43"
            _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=17,.parent=44"
            _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=18,.parent=45"
            _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=19,.parent=47"
            _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=32,.parent=43,.alignment=0,.valignment=2"
            _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=29,.parent=44,.alignment=2"
            _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=30,.parent=45"
            _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=31,.parent=47"
            _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=58,.parent=43,.alignment=1,.valignment=2"
            _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=55,.parent=44,.alignment=1"
            _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=56,.parent=45"
            _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=57,.parent=47"
            _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=66,.parent=43,.alignment=1"
            _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=63,.parent=44,.alignment=1"
            _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=64,.parent=45"
            _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=65,.parent=47"
            _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=24,.parent=43,.alignment=1"
            _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=21,.parent=44,.alignment=1"
            _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=22,.parent=45"
            _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=23,.parent=47"
            _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=62,.parent=43,.alignment=1,.valignment=2"
            _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=59,.parent=44,.alignment=2"
            _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=60,.parent=45"
            _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=61,.parent=47"
            _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=70,.parent=43"
            _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=67,.parent=44,.alignment=2"
            _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=68,.parent=45"
            _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=69,.parent=47"
            _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=74,.parent=43"
            _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=71,.parent=44,.alignment=2"
            _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=72,.parent=45"
            _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=73,.parent=47"
            _StyleDefs(76)  =   "Splits(0).Columns(10).Style:id=78,.parent=43"
            _StyleDefs(77)  =   "Splits(0).Columns(10).HeadingStyle:id=75,.parent=44"
            _StyleDefs(78)  =   "Splits(0).Columns(10).FooterStyle:id=76,.parent=45"
            _StyleDefs(79)  =   "Splits(0).Columns(10).EditorStyle:id=77,.parent=47"
            _StyleDefs(80)  =   "Named:id=33:Normal"
            _StyleDefs(81)  =   ":id=33,.parent=0"
            _StyleDefs(82)  =   "Named:id=34:Heading"
            _StyleDefs(83)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(84)  =   ":id=34,.wraptext=-1"
            _StyleDefs(85)  =   "Named:id=35:Footing"
            _StyleDefs(86)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(87)  =   "Named:id=36:Selected"
            _StyleDefs(88)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(89)  =   "Named:id=37:Caption"
            _StyleDefs(90)  =   ":id=37,.parent=34,.alignment=2"
            _StyleDefs(91)  =   "Named:id=38:HighlightRow"
            _StyleDefs(92)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
            _StyleDefs(93)  =   "Named:id=39:EvenRow"
            _StyleDefs(94)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
            _StyleDefs(95)  =   "Named:id=40:OddRow"
            _StyleDefs(96)  =   ":id=40,.parent=33"
            _StyleDefs(97)  =   "Named:id=41:RecordSelector"
            _StyleDefs(98)  =   ":id=41,.parent=34"
            _StyleDefs(99)  =   "Named:id=42:FilterBar"
            _StyleDefs(100) =   ":id=42,.parent=33"
         End
         Begin VB.Label LblValorTotalDistrib 
            BackStyle       =   0  'Transparent
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   6450
            TabIndex        =   67
            Top             =   3000
            Width           =   1485
         End
         Begin VB.Label Label11 
            BackStyle       =   0  'Transparent
            Caption         =   "Valor Total:"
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
            Height          =   210
            Left            =   5400
            TabIndex        =   66
            Top             =   3000
            Width           =   1140
         End
      End
      Begin MSAdodcLib.Adodc DatConta 
         Height          =   330
         Left            =   4800
         Top             =   5400
         Visible         =   0   'False
         Width           =   2130
         _ExtentX        =   3757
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
      Begin VB.CommandButton CmdSairDespesas 
         BackColor       =   &H00000000&
         Caption         =   "&Retornar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   8350
         TabIndex        =   33
         Top             =   5400
         Width           =   1140
      End
      Begin VB.CommandButton Botao_Conf 
         BackColor       =   &H00000000&
         Caption         =   "&Confirmar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   7150
         TabIndex        =   32
         Top             =   5400
         Width           =   1140
      End
      Begin VB.TextBox TxtVlDespesa 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   7890
         MaxLength       =   14
         TabIndex        =   25
         Top             =   210
         Width           =   1560
      End
      Begin MSAdodcLib.Adodc DatHistorico 
         Height          =   330
         Left            =   3120
         Top             =   1320
         Visible         =   0   'False
         Width           =   2595
         _ExtentX        =   4577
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
         Caption         =   "DatHistorico"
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
      Begin MSDataListLib.DataCombo CboHistorico 
         Bindings        =   "FrmPrestacaoContas.frx":11BF
         Height          =   315
         Left            =   1800
         TabIndex        =   31
         Top             =   1395
         Width           =   7275
         _ExtentX        =   12832
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         ListField       =   "hist_tx_descricao"
         BoundColumn     =   "hist_cd_codigo"
         Text            =   "CboHistorico"
      End
      Begin MSDataListLib.DataCombo CboTipoDoc 
         Bindings        =   "FrmPrestacaoContas.frx":11DA
         Height          =   315
         Left            =   1800
         TabIndex        =   29
         Top             =   1005
         Width           =   5040
         _ExtentX        =   8890
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "tido_tx_descricao"
         BoundColumn     =   "tido_cd_tipodoc"
         Text            =   "CboTipoDoc"
      End
      Begin Threed.SSCommand CmdLimparHistorico 
         Height          =   330
         Left            =   9120
         TabIndex        =   24
         Top             =   1395
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmPrestacaoContas.frx":11F3
         Picture         =   "FrmPrestacaoContas.frx":1645
      End
      Begin MSMask.MaskEdBox MskNumdocumento 
         Height          =   315
         Left            =   8310
         TabIndex        =   30
         Top             =   1020
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         PromptChar      =   " "
      End
      Begin MSComCtl2.DTPicker DtpEntrada 
         Height          =   315
         Left            =   1800
         TabIndex        =   26
         Top             =   600
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         _Version        =   393216
         DateIsNull      =   -1  'True
         Format          =   81592321
         CurrentDate     =   37460
      End
      Begin MSComCtl2.DTPicker DtpEmissao 
         Height          =   315
         Left            =   4260
         TabIndex        =   27
         Top             =   600
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         DateIsNull      =   -1  'True
         Format          =   81592321
         CurrentDate     =   37460
      End
      Begin MSComCtl2.DTPicker DtpPagto 
         Height          =   315
         Left            =   8235
         TabIndex        =   28
         Top             =   600
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         DateIsNull      =   -1  'True
         Format          =   81592321
         CurrentDate     =   37460
      End
      Begin MSAdodcLib.Adodc DatTipoDoc 
         Height          =   330
         Left            =   2880
         Top             =   5160
         Visible         =   0   'False
         Width           =   2175
         _ExtentX        =   3836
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
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Item:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   4440
         TabIndex        =   69
         Top             =   240
         Width           =   555
      End
      Begin VB.Label LblHistorico2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Histórico:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   590
         TabIndex        =   40
         Top             =   1380
         Width           =   1125
      End
      Begin VB.Label LblVlDespesas 
         BackStyle       =   0  'Transparent
         Caption         =   "Valor:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   7290
         TabIndex        =   39
         Top             =   240
         Width           =   555
      End
      Begin VB.Label LblPagto 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Pagamento:"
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
         Left            =   7020
         TabIndex        =   38
         Top             =   630
         Width           =   1125
      End
      Begin VB.Label LblEntrada 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Entrada:"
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
         Left            =   480
         TabIndex        =   37
         Top             =   630
         Width           =   1245
      End
      Begin VB.Label LblTipoDoc 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo Documento:"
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
         Left            =   210
         TabIndex        =   36
         Top             =   1020
         Width           =   1515
      End
      Begin VB.Label LblEmissão 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Emissão:"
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
         Left            =   3195
         TabIndex        =   35
         Top             =   630
         Width           =   1005
      End
      Begin VB.Label LblNumDoc 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Nº Documento:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   6885
         TabIndex        =   34
         Top             =   1005
         Width           =   1365
      End
   End
   Begin Threed.SSPanel PanConjunto 
      Align           =   1  'Align Top
      Height          =   600
      Left            =   0
      TabIndex        =   10
      Top             =   0
      Width           =   10275
      _Version        =   65536
      _ExtentX        =   18124
      _ExtentY        =   1058
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   1
      Begin MSAdodcLib.Adodc DatFornecedor 
         Height          =   330
         Left            =   3240
         Top             =   6720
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
      Begin MSDataListLib.DataCombo CboFornecedor 
         Bindings        =   "FrmPrestacaoContas.frx":1757
         Height          =   315
         Left            =   1245
         TabIndex        =   1
         Top             =   120
         Width           =   4755
         _ExtentX        =   8387
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "focl_tx_fantasia"
         BoundColumn     =   "focl_cd_forncli"
         Text            =   ""
      End
      Begin VB.Label LblValorTotal 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   7350
         TabIndex        =   0
         Top             =   130
         Width           =   1515
      End
      Begin VB.Label Lblfornecedor 
         Caption         =   "Favorecido:"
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
         Left            =   120
         TabIndex        =   9
         Top             =   120
         Width           =   1080
      End
      Begin VB.Label LblValor 
         Alignment       =   1  'Right Justify
         Caption         =   "Saldo Atual:"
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
         Left            =   6135
         TabIndex        =   8
         Top             =   170
         Width           =   1155
      End
   End
   Begin MSComDlg.CommonDialog dlgImportaPrestacaoContas 
      Left            =   2400
      Top             =   6600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin Threed.SSPanel PanRelAdiantamento 
      Height          =   1710
      Left            =   2040
      TabIndex        =   15
      Top             =   2040
      Visible         =   0   'False
      Width           =   5550
      _Version        =   65536
      _ExtentX        =   9790
      _ExtentY        =   3016
      _StockProps     =   15
      Caption         =   "C/C Adiantamento a Fornecedores"
      ForeColor       =   12582912
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   1
      BevelInner      =   1
      Alignment       =   0
      Begin VB.Frame FraPeriodo 
         BackColor       =   &H00E0E0E0&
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
         Left            =   165
         TabIndex        =   18
         Top             =   390
         Width           =   5235
         Begin MSComCtl2.DTPicker dtpInicio 
            Height          =   315
            Left            =   975
            TabIndex        =   19
            Top             =   300
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   81592321
            CurrentDate     =   37455
         End
         Begin MSComCtl2.DTPicker dtpFim 
            Height          =   315
            Left            =   3255
            TabIndex        =   20
            Top             =   300
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   81592321
            CurrentDate     =   37455
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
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
            Height          =   195
            Left            =   435
            TabIndex        =   22
            Top             =   345
            Width           =   495
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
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
            Height          =   195
            Left            =   2715
            TabIndex        =   21
            Top             =   345
            Width           =   495
         End
      End
      Begin VB.CommandButton CmdRetornaRel 
         BackColor       =   &H00000000&
         Caption         =   "&Retornar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   4290
         TabIndex        =   17
         Top             =   1290
         Width           =   1110
      End
      Begin VB.CommandButton CmdImprimir 
         BackColor       =   &H00000000&
         Caption         =   "&Imprimir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   3120
         TabIndex        =   16
         Top             =   1290
         Width           =   1110
      End
      Begin MSAdodcLib.Adodc Adodc1 
         Height          =   330
         Left            =   -1260
         Top             =   2745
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
         Caption         =   "DatHistorico"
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
      Begin MSAdodcLib.Adodc Adodc2 
         Height          =   330
         Left            =   -1260
         Top             =   2400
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
      Begin MSAdodcLib.Adodc Adodc3 
         Height          =   330
         Left            =   -1305
         Top             =   2085
         Visible         =   0   'False
         Width           =   1890
         _ExtentX        =   3334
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
   End
   Begin Threed.SSCommand CmdGravar 
      Height          =   330
      Left            =   7320
      TabIndex        =   6
      Top             =   6720
      Width           =   1365
      _Version        =   65536
      _ExtentX        =   2408
      _ExtentY        =   582
      _StockProps     =   78
      Caption         =   "&Gravar"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Enabled         =   0   'False
   End
   Begin Threed.SSCommand CmdDesistir 
      Height          =   330
      Left            =   8760
      TabIndex        =   7
      Top             =   6720
      Width           =   1365
      _Version        =   65536
      _ExtentX        =   2408
      _ExtentY        =   582
      _StockProps     =   78
      Caption         =   "&Sair"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   240
      Top             =   6600
      Visible         =   0   'False
      Width           =   1875
      _ExtentX        =   3307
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
   Begin Threed.SSPanel PnlPrestContas 
      Height          =   5895
      Left            =   0
      TabIndex        =   11
      Top             =   600
      Width           =   10290
      _Version        =   65536
      _ExtentX        =   18150
      _ExtentY        =   10398
      _StockProps     =   15
      Caption         =   "Despesas"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   0
      Enabled         =   0   'False
      Begin TrueDBGrid70.TDBGrid TDBGrid1 
         Height          =   5055
         Left            =   120
         TabIndex        =   12
         Top             =   240
         Width           =   10050
         _ExtentX        =   17727
         _ExtentY        =   8916
         _LayoutType     =   4
         _RowHeight      =   26
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Entrada"
         Columns(0).DataField=   ""
         Columns(0).NumberFormat=   "dd/mm/yy"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Emissão"
         Columns(1).DataField=   ""
         Columns(1).NumberFormat=   "dd/mm/yy"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Nº Documento"
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Histórico"
         Columns(3).DataField=   ""
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Valor"
         Columns(4).DataField=   ""
         Columns(4).NumberFormat=   "Standard"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Pagamento"
         Columns(5).DataField=   ""
         Columns(5).NumberFormat=   "Short Date"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "CodTipoDoc"
         Columns(6).DataField=   ""
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Tipo Documento"
         Columns(7).DataField=   ""
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   8
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   503
         Splits(0).AllowColMove=   -1  'True
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=8"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1376"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1296"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1049105"
         Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
         Splits(0)._ColumnProps(7)=   "Column(0).AllowFocus=0"
         Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(9)=   "Column(1).Width=1402"
         Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=1323"
         Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(13)=   "Column(1)._ColStyle=1049105"
         Splits(0)._ColumnProps(14)=   "Column(1).WrapText=1"
         Splits(0)._ColumnProps(15)=   "Column(1).AllowFocus=0"
         Splits(0)._ColumnProps(16)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(17)=   "Column(1)._MinWidth=80414148"
         Splits(0)._ColumnProps(18)=   "Column(2).Width=1984"
         Splits(0)._ColumnProps(19)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(20)=   "Column(2)._WidthInPix=1905"
         Splits(0)._ColumnProps(21)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(22)=   "Column(2)._ColStyle=1049104"
         Splits(0)._ColumnProps(23)=   "Column(2).WrapText=1"
         Splits(0)._ColumnProps(24)=   "Column(2).AllowFocus=0"
         Splits(0)._ColumnProps(25)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(26)=   "Column(3).Width=5001"
         Splits(0)._ColumnProps(27)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(28)=   "Column(3)._WidthInPix=4921"
         Splits(0)._ColumnProps(29)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(30)=   "Column(3)._ColStyle=1049104"
         Splits(0)._ColumnProps(31)=   "Column(3).WrapText=1"
         Splits(0)._ColumnProps(32)=   "Column(3).AllowFocus=0"
         Splits(0)._ColumnProps(33)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(34)=   "Column(3)._MinWidth=81618960"
         Splits(0)._ColumnProps(35)=   "Column(4).Width=1746"
         Splits(0)._ColumnProps(36)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(37)=   "Column(4)._WidthInPix=1667"
         Splits(0)._ColumnProps(38)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(39)=   "Column(4)._ColStyle=1049362"
         Splits(0)._ColumnProps(40)=   "Column(4).WrapText=1"
         Splits(0)._ColumnProps(41)=   "Column(4).AllowFocus=0"
         Splits(0)._ColumnProps(42)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(43)=   "Column(5).Width=1640"
         Splits(0)._ColumnProps(44)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(45)=   "Column(5)._WidthInPix=1561"
         Splits(0)._ColumnProps(46)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(47)=   "Column(5)._ColStyle=1049105"
         Splits(0)._ColumnProps(48)=   "Column(5).WrapText=1"
         Splits(0)._ColumnProps(49)=   "Column(5).AllowFocus=0"
         Splits(0)._ColumnProps(50)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(51)=   "Column(6).Width=2725"
         Splits(0)._ColumnProps(52)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(53)=   "Column(6)._WidthInPix=2646"
         Splits(0)._ColumnProps(54)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(55)=   "Column(6)._ColStyle=1048848"
         Splits(0)._ColumnProps(56)=   "Column(6).Visible=0"
         Splits(0)._ColumnProps(57)=   "Column(6).WrapText=1"
         Splits(0)._ColumnProps(58)=   "Column(6).Order=7"
         Splits(0)._ColumnProps(59)=   "Column(7).Width=2302"
         Splits(0)._ColumnProps(60)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(61)=   "Column(7)._WidthInPix=2223"
         Splits(0)._ColumnProps(62)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(63)=   "Column(7)._ColStyle=1049104"
         Splits(0)._ColumnProps(64)=   "Column(7).WrapText=1"
         Splits(0)._ColumnProps(65)=   "Column(7).AllowFocus=0"
         Splits(0)._ColumnProps(66)=   "Column(7).Order=8"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   3
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         AllowUpdate     =   0   'False
         DataMode        =   4
         DefColWidth     =   0
         HeadLines       =   1,5
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         MultiSelect     =   2
         DeadAreaBackColor=   12632256
         RowDividerColor =   12632256
         RowSubDividerColor=   12632256
         DirectionAfterEnter=   1
         MaxRows         =   250000
         _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
         _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=0,.valignment=0,.bgcolor=&H80000005&"
         _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
         _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
         _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=32,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
         _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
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
         _StyleDefs(24)  =   "Splits(0).Style:id=43,.parent=1,.valignment=2,.wraptext=-1"
         _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
         _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
         _StyleDefs(27)  =   "Splits(0).FooterStyle:id=45,.parent=3"
         _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
         _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
         _StyleDefs(30)  =   "Splits(0).EditorStyle:id=47,.parent=7"
         _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
         _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
         _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
         _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
         _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=28,.parent=43,.alignment=2,.valignment=2"
         _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=44,.alignment=2"
         _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=45"
         _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=47"
         _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=32,.parent=43,.alignment=2,.valignment=2"
         _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=44,.alignment=2"
         _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=45"
         _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=47"
         _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=58,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=55,.parent=44,.alignment=2"
         _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=56,.parent=45"
         _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=57,.parent=47"
         _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=62,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=59,.parent=44,.alignment=2"
         _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=60,.parent=45"
         _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=61,.parent=47"
         _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=66,.parent=43,.alignment=1,.valignment=2"
         _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=63,.parent=44,.alignment=1"
         _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=64,.parent=45"
         _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=65,.parent=47"
         _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=70,.parent=43,.alignment=2,.valignment=2"
         _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=67,.parent=44,.alignment=2"
         _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=68,.parent=45"
         _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=69,.parent=47"
         _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=16,.parent=43"
         _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=13,.parent=44"
         _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=14,.parent=45"
         _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=15,.parent=47"
         _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=74,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=71,.parent=44,.alignment=2"
         _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=72,.parent=45"
         _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=73,.parent=47"
         _StyleDefs(68)  =   "Named:id=33:Normal"
         _StyleDefs(69)  =   ":id=33,.parent=0"
         _StyleDefs(70)  =   "Named:id=34:Heading"
         _StyleDefs(71)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(72)  =   ":id=34,.wraptext=-1"
         _StyleDefs(73)  =   "Named:id=35:Footing"
         _StyleDefs(74)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(75)  =   "Named:id=36:Selected"
         _StyleDefs(76)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(77)  =   "Named:id=37:Caption"
         _StyleDefs(78)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(79)  =   "Named:id=38:HighlightRow"
         _StyleDefs(80)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(81)  =   "Named:id=39:EvenRow"
         _StyleDefs(82)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(83)  =   "Named:id=40:OddRow"
         _StyleDefs(84)  =   ":id=40,.parent=33"
         _StyleDefs(85)  =   "Named:id=41:RecordSelector"
         _StyleDefs(86)  =   ":id=41,.parent=34"
         _StyleDefs(87)  =   "Named:id=42:FilterBar"
         _StyleDefs(88)  =   ":id=42,.parent=33"
      End
      Begin VB.CommandButton CmdRestDevolucao 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Restituição/&Devolução"
         Enabled         =   0   'False
         Height          =   330
         Left            =   3615
         TabIndex        =   5
         Top             =   5445
         Width           =   1815
      End
      Begin VB.CommandButton CmdInsereDespesa 
         Caption         =   "I&nserir"
         Height          =   330
         Left            =   105
         TabIndex        =   2
         Top             =   5445
         Width           =   1080
      End
      Begin VB.CommandButton CmdRemoverDespesa 
         Caption         =   "&Excluir"
         Height          =   330
         Left            =   2445
         TabIndex        =   4
         Top             =   5445
         Width           =   1080
      End
      Begin VB.CommandButton CmdAlteraDespesa 
         Caption         =   "&Alterar"
         Height          =   330
         Left            =   1275
         TabIndex        =   3
         Top             =   5445
         Width           =   1080
      End
      Begin VB.Label LblTotaldespesas 
         BackStyle       =   0  'Transparent
         Caption         =   "Total de Despesas:"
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
         Height          =   210
         Left            =   6930
         TabIndex        =   14
         Top             =   5490
         Width           =   1725
      End
      Begin VB.Label LblTotPrestContas 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   8625
         TabIndex        =   13
         Top             =   5460
         Width           =   1485
      End
   End
   Begin MSAdodcLib.Adodc DatIdentificador 
      Height          =   330
      Left            =   3240
      Top             =   6840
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
Attribute VB_Name = "FrmPrestacaoContas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Xtipomov As String
Dim Xdebcred As String
Dim Xdespesa As String
Dim Fatura As Long 'gera o novo nº da fatura
Dim RestDev As String
Dim XControle As Long
Dim XTotRestDev As Double

Dim Vetor1 As New XArray
Dim Vetor2 As New XArray 'Vetor com os dados da rest/devolucao
Dim Vetor3 As New XArray 'Vetor com os dados de todas distribuições da prestação de contas
Dim Vetor4 As New XArray 'Vetor com os dados de todas distribuições da restituição
Dim VetorDistribuicaoItem As New XArray
Dim entrou As Boolean 'Cadastrou uma Restituiçào ou uma Devolução
Dim ValorTotalDistribuicao As Double 'Acumula o total de distribuições até compor o valor total da nota
Dim XDistribuicao As String 'Armazena o tipo de operação (A:alteração, I: inserção)do grid que será executada
Dim XPcr As String  'Armazena o pcr digitado na distribuicao
Dim xcc As String   'Armazena a conta contábil digitada na distribuicao
Dim XDistribuido As String 'verifica se o valor total foi distribuido
Dim Data_EmpObr As String ' Declaração em 09/06/08 - Patrícia
Dim XCLASSE_CENTROCUSTO As String * 1 ' Declaração em 05/06/08 - Patrícia
Dim XCLASSE_CCONTABIL As String * 1 ' Declaração em 05/06/08 - PatríciA
Dim XTipoLancamento As String 'Controle do tipo de lancamento (P) Prestação de contas (R) Restituicao/Devolução

Sub subInsereRegistro(VetorCampos As Variant, Vetor As XArray, Qtd As Integer)
  Dim Cont As Integer
  Dim X As Integer
  
  'Insere um regitro no vetor
  
  'VetorCampos - vetor simples com os valores a inserir na respectiva ordem do grid
  'Vetor - vetor que será preenchido
  'qtd - qtd. de posições do vetor
  
  If Vetor.UpperBound(1) <> 0 Or Vetor(0, 0) <> Empty Then
    Vetor.Insert 1, Vetor.UpperBound(1) + 1
  End If
  Cont = Vetor.UpperBound(1)
  For X = 0 To Qtd
    subSetaVal Vetor, Cont, X, FunNulo(VetorCampos(X))
  Next
End Sub

Sub subDesabilitaBotoes()
    CmdInsereDespesa.Enabled = False
    CmdAlteraDespesa.Enabled = False
    CmdRemoverDespesa.Enabled = False
End Sub
                                                        
Sub subHabilitaBotoes()
    CmdInsereDespesa.Enabled = True
    CmdAlteraDespesa.Enabled = True
    CmdRemoverDespesa.Enabled = True
End Sub

Function funChecarCampos() As Boolean
    funChecarCampos = True
    If Not (entrou) Then
        If FunObrigatorioTXT(TxtVlDespesa, "O preenchimento do campo Valor é obrigatório.") Then Exit Function
'        If FunObrigatorioCBO(CboPcr, "O preenchimento do campo Centro Resultado é obrigatório.") Then Exit Function
'        If FunObrigatorioMSK(MskConta, "O preenchimento do campo Conta Contábil é obrigatório.") Then Exit Function
        If Vetor3(0, 0) = Empty Then
            MsgBox "É obrigatório realizar a distribuição da despesa", vbInformation, "Atenção"
            Exit Function
        End If
    Else
        If FunObrigatorioCBOX(CboStatusrestdev, "Status é Obrigatório") Then Exit Function
        If CboStatusrestdev.ListIndex = 1 Then 'Realizado
            If IsNull(DtpPagRestDev.Value) Then
                MsgBox "O preenchimento da Data de Pagamento é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
                Exit Function
            End If
        End If
        If RestDev = "R" Then
            If FunObrigatorioCBOX(CboTipoPagto, "O preenchimento do campo Tipo Pagamento é obrigatório.") Then Exit Function
        Else
            If FunObrigatorioCBOX(CboTipoPagto2, "O preenchimento do campo Tipo Pagamento é obrigatório.") Then Exit Function
        End If
        If FunObrigatorioCBO(CboCCorrente2, "O preenchimento do campo Conta Corrente é obrigatório.") Then Exit Function
        If FunObrigatorioCBO(CboHistoricoRestDev, "Histórico é Obrigatório") Then Exit Function
        'If FunObrigatorioCBO(CboPcr2, "O preenchimento do campo Centro Resultado é obrigatório.") Then Exit Function
        'If FunObrigatorioMSK(MskConta2, "O preenchimento do campo Conta Contábil é obrigatório.") Then Exit Function
    End If
    
    funChecarCampos = False
End Function

Sub subPrepararInsercao()
  DtpPagto.Value = Format(Now, "dd/mm/yy")
  TxtVlDespesa.Text = ""
  CboPcr.Text = ""
  Mskconta.Text = ""
  CboPlanoContas.Text = ""
  CboHistorico.Text = ""
  CboTipoDoc.Text = ""
  MskNumdocumento.Text = ""
End Sub

Private Sub botao_conf_Click()
  On Error GoTo TrataErro
  'Função para verificar preenchimento dos campos obrigatórios
  If funChecarCampos Then Exit Sub
  
  If CDbl(LblValorTotalDistrib.Caption) < CDbl(TxtVlDespesa.Text) Then
      MsgBox "Ainda falta um valor restante a distribuir.", vbInformation, "Atenção"
      Exit Sub
  End If
      
  '***************CONTABILIDADE*******************
  If XGB_PQUALICONT Then 'Se possui o módulo de contabilidade
    If funMesFechado(DtpPagto.Value) <> "A" Then
      MsgBox "Não é possível cadastrar a Nota com essa data de Pagamento, pois o mês contábil já foi fechado. " _
          + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
      Exit Sub
    End If
  End If
  '***********************************************

  If Xdespesa = "I" Then
    subInsereRegistroVetor _
      Array(Format(DtpEntrada.Value, "dd/mm/yyyy"), Format(DtpEmissao.Value, "dd/mm/yyyy"), MskNumdocumento.Text, CboHistorico.Text, TxtVlDespesa.Text, Format(DtpPagto.Value, "dd/mm/yyyy"), CboTipoDoc.BoundText, CboTipoDoc.Text, DatPcr.Recordset.Fields("cere_cd_pcr"), MskPcr.Text, DatConta.Recordset.Fields("plco_cd_conta"), Mskconta.Text), _
      Vetor1, _
      TDBGrid1
  ElseIf Xdespesa = "A" Then
    LblTotPrestContas = CDbl(LblTotPrestContas) - CDbl(TxtVlDespesa.Text)
    With TDBGrid1
      .Columns("Entrada").Text = Format(DtpEntrada.Value, "dd/mm/yyyy")
      .Columns("Emissão").Text = Format(DtpEmissao.Value, "dd/mm/yyyy")
      .Columns("Pagamento").Text = Format(DtpPagto.Value, "dd/mm/yyyy")
      .Columns("Histórico").Text = FunNulo(CboHistorico.Text)
      .Columns("Valor").Text = Format$(TxtVlDespesa.Text, "standard")
'      .Columns("CodPcr").Text = DatPcr.Recordset.Fields("cere_cd_pcr")
'      .Columns("Centro Resultado").Text = CboPcr.BoundText
'      .Columns("CodConta").Text = DatConta.Recordset.Fields("plco_cd_conta")
'      .Columns("Conta Contábil").Text = MskConta.Text
      .Columns("CodTipoDoc").Text = CboTipoDoc.BoundText
      .Columns("Tipo Documento").Text = CboTipoDoc.Text
      .Columns("Nº Documento").Text = MskNumdocumento.Text
      .Update
    End With
  End If
  
  DtpEntrada.Enabled = True
  PnlDespesa.Visible = False
  PnlDespesa.Enabled = False
      
  If Vetor1(0, 0) <> Empty Then
    subHabilitaBotoes
    LblTotPrestContas.Caption = (funSomaColuna(Vetor1, 4))
  Else
    CmdInsereDespesa.Enabled = True
  End If
  
  TDBGrid1.Enabled = True
  CmdRestDevolucao.Enabled = True
  cmdGravar.Enabled = True
 
  
ResumoDoErro:
  Exit Sub

TrataErro:
  funTrataErros (ComMensagem)
  Resume ResumoDoErro
End Sub


Private Sub CboCCorrente2_Change()
    If CboCCorrente2.Text <> "" Then
        DatContaCorrente.Recordset.Bookmark = CboCCorrente2.SelectedItem
        TxtCCorrente.Text = CboCCorrente2.BoundText
    End If
End Sub

Public Sub CboFornecedor_LostFocus()
    'CboFornecedor_Change
End Sub

Public Sub CboFornecedor_Change()
  Dim codforn As Long    'Código do Fornecedor (favorecido)
  Dim xsaldo As Double      'Saldo do Fornecedor
  Dim ResDoc As ADODB.Recordset
  Dim ResAdiant As ADODB.Recordset
  Dim Sql As String
  
  If CboFornecedor.BoundText = "" Then Exit Sub
  codforn = CboFornecedor.BoundText
  CmdRestDevolucao.Enabled = False
  PnlPrestContas.Enabled = False
  subDesabilitaBotoes
  
  'Calculo do Saldo Anterior
  xsaldo = 0
  DatFornecedor.Recordset.Bookmark = CboFornecedor.SelectedItem
  SubQOpenRecordset ResDoc, _
    "SELECT sum(dupl_vl_valor) as Adiantamento " & _
    "FROM ConsFINRelFornecedor " & _
    "WHERE  (ConsFINRelFornecedor.tido_tx_adiantamento='1' OR tido_tx_sigla = 'REST') " & _
    "  AND ConsFINRelFornecedor.dupl_tx_debcred='D' " & _
    "  AND ConsFINRelFornecedor.dupl_tx_status='R' " & _
    "  AND focl_cd_forncli = '" & CboFornecedor.BoundText & "' AND empr_cd_empresa = " & PCodEmpresa & "", _
    Estatico
  
  xsaldo = FunNuloVal(ResDoc!Adiantamento)
  ResDoc.Close
  SubQOpenRecordset ResDoc, _
    "SELECT sum(dupl_vl_valor) as Descontos " & _
    "FROM ConsFINRelFornecedor " & _
    "WHERE tido_tx_sigla<>'REST' and (tido_tx_sigla='DEV' OR tido_tx_prestcontas='1' OR desc_tx_tipo = 'DA') " & _
    "  AND dupl_tx_status='R' " & _
    "  AND focl_cd_forncli = '" & CboFornecedor.BoundText & "' AND empr_cd_empresa = " & PCodEmpresa & "", _
    Estatico
  xsaldo = xsaldo - FunNuloVal(ResDoc!Descontos)
  ResDoc.Close
  '--------------------------

  PnlPrestContas.Enabled = True
  CmdInsereDespesa.Enabled = True
  CmdAlteraDespesa.Enabled = False
  CmdRemoverDespesa.Enabled = False
  LblValorTotal.Caption = Format$(xsaldo, "standard")
  If LblValorTotal.Caption <> 0 Then CmdRestDevolucao.Enabled = True
  
  'Carrega o grid de despesas
  Sql = _
    "SELECT * FROM ConsFINPrestContas " & _
    "WHERE tido_tx_prestcontas = '1' " & _
    "  and empr_cd_empresa = " & PCodEmpresa & _
    "  and focl_cd_forncli = " & CboFornecedor.BoundText & _
    "  and nofi_tx_controle = ''"
    
  subCarregaVetor _
    Sql, _
    Array("nofi_dt_entrada", "nofi_dt_emissao", "nofi_nr_documento", "nofi_tx_historico", "dupl_vl_valor", "dupl_dt_pagrec", "tido_cd_tipodoc", "cere_cd_pcr", "cere_cd_estruturado", "plco_cd_conta", "plco_cd_codreduzido"), _
    Vetor1, _
    TDBGrid1
    
  subConectarControleDadosNV _
    DatTipoDoc, _
    "SELECT * FROM Tipodocumentos where tido_tx_prestcontas = '1' and tido_tx_bancario = '0' ORDER BY tido_tx_descricao", _
    Estatico
    
  subConectarControleDadosNV _
    DatHistorico, _
    "SELECT * FROM Historicos WHERE hist_tx_Tipo = 'D' ORDER BY hist_tx_descricao", _
    Estatico
    
  subConectarControleDadosNV _
    DatPcr, _
    "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", _
    Estatico
    
  subConectarControleDadosNV _
    DatConta, _
    "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' and (plco_tx_recdesp= 'D' or plco_tx_recdesp= 'G') ORDER BY plco_tx_desccontabil", _
    Estatico
End Sub

Private Sub CboFornecedor_DblClick(Area As Integer)
  FrmFatura.MousePointer = vbHourglass
  FrmFornecedores.Show 1
  MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub CboHistorico_KeyPress(KeyAscii As Integer)
    If Len(CboHistorico) = 50 Then
        If KeyAscii <> 8 And CboHistorico.SelLength = 0 Then
            KeyAscii = 0
            Beep
        End If
    End If
End Sub

Private Sub CboHistoricoRestDev_KeyPress(KeyAscii As Integer)
    If Len(CboHistoricoRestDev) = 50 Then
        If KeyAscii <> 8 And CboHistoricoRestDev.SelLength = 0 Then
            KeyAscii = 0
            Beep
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

'Private Sub CboPcr2_Change()
'    If CboPcr2.Text <> "" Then
'        DatPcr.Recordset.bookmark = CboPcr2.SelectedItem
'        If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
'            MsgBox "Este item do Centro de Custo não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
'            CboPcr2.BoundText = MskPcr2.Text
'            CboPcr2.SetFocus
'            Exit Sub
'        End If
'        MskPcr2.Text = CboPcr2.BoundText
'    End If
'End Sub

Private Sub cboPlanoContas_Change()
    If CboPlanoContas.Text <> "" Then
        DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
        If DatConta.Recordset.Fields("plco_tx_tipo") <> "A" Then
            MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            'CboPlanoContas.BoundText = MskConta2.Text
            CboPlanoContas.BoundText = Mskconta.Text
            CboPlanoContas.SetFocus
            Exit Sub
        End If
        Mskconta.Text = CboPlanoContas.BoundText
    End If
End Sub

'Private Sub CboPlanoContas2_Change()
'    If CboPlanoContas2.Text <> "" Then
'        DatConta2.Recordset.bookmark = CboPlanoContas2.SelectedItem
'        If DatConta2.Recordset.Fields("plco_tx_tipo") <> "A" Then
'            MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
'            CboPlanoContas2.BoundText = MskConta2.Text
'            CboPlanoContas2.SetFocus
'            Exit Sub
'        End If
'        MskConta2.Text = CboPlanoContas2.BoundText
'    End If
'End Sub

Private Sub CboStatusrestdev_Click()
    If CboStatusrestdev.ListIndex = 1 Then
        TxtDocPagto.Enabled = True
        DtpPagRestDev.Enabled = True
        DtpPagRestDev.Value = Format$(Now, "DD/MM/YY")
    Else
        TxtDocPagto.Text = ""
        TxtDocPagto.Enabled = False
        DtpPagRestDev.Value = Null
        DtpPagRestDev.Enabled = False
    End If
End Sub

Private Sub CmdAlteraDespesa_Click()
    
    If TDBGrid1.ApproxCount > 0 And TDBGrid1.Columns("Entrada").Text <> "" Then
        subDesabilitaBotoes
        TDBGrid1.Enabled = False
        
        Xdespesa = "A"
    
        TxtVlDespesa.Text = Format$(TDBGrid1.Columns("Valor"), "standard")
        DtpEntrada.Value = Format$(TDBGrid1.Columns("Entrada").Text, "DD/MM/YY")
        DtpEmissao.Value = Format$(TDBGrid1.Columns("Emissão").Text, "DD/MM/YY")
        DtpPagto.Value = Format$(TDBGrid1.Columns("Pagamento").Text, "DD/MM/YY")
        CboTipoDoc.BoundText = TDBGrid1.Columns("CodTipoDoc").Text
        MskNumdocumento.Text = TDBGrid1.Columns("Nº Documento").Text
'        CboPcr.BoundText = TDBGrid1.Columns("Centro Resultado").Text
'        MskConta.Text = TDBGrid1.Columns("Conta Contábil").Text
'        Me.CboPlanoContas.BoundText = TDBGrid1.Columns("Conta Contábil").Text
        CboHistorico.Text = TDBGrid1.Columns("Histórico").Text
        
        PnlDespesa.Visible = True
        PnlDespesa.Enabled = True
        PnlDespesa.Left = (Me.Width - PnlDespesa.Width) / 2
        PnlDespesa.Top = (Me.Height - PnlDespesa.Height) / 2
        PnlDespesa.Caption = "Alteração de Despesas"
        
        TxtItemDespesa.Text = TDBGrid1.Bookmark + 1
        AtualizarGridDistribuicao
   
   End If
   
    XTipoLancamento = "P"
    CmdInsereDespesa.TabIndex = 0
   
End Sub

Private Sub CmdAlteraDistribuicaoRest_Click()
        
    TDBGrid3.Enabled = False
    
    PanDistribuicao.Visible = True
    PanDistribuicao.Enabled = True
    XDistribuicao = "A"

    If IsNull(TDBGrid3.Columns(1).Text) = False And TDBGrid3.Columns(1).Text <> "" Then
        MskPcr.Text = TDBGrid3.Columns(1).Text & Space(Len(pPCRmascara) - Len(TDBGrid3.Columns(1).Text))
    End If
         
    Mskconta.Text = TDBGrid3.Columns(3).Text
    CboPlanoContas.BoundText = Mskconta.Text
    CboPcr.BoundText = MskPcr.Text
    XPcr = CboPcr.BoundText
    
    Verifica_DataEmissao
    xcc = Mskconta.Text
    
    If IsNull(TDBGrid3.Columns(4).Text) = False And TDBGrid3.Columns(4).Text <> "" Then
        TxtVldistribuicao.Text = Format(CDbl(TDBGrid3.Columns(4).Text), "standard")
    End If
    
    If IsNull(TDBGrid3.Columns(7).Text) = False And TDBGrid3.Columns(7).Text <> "" Then
        TxtPercDistribuicao.Text = Mid(TDBGrid3.Columns(7).Text, 1, (Len(TDBGrid3.Columns(7).Text) - 1))
    End If

    CboIdentificador.BoundText = TDBGrid3.Columns(8).Text
    CboIdentificador.Text = TDBGrid3.Columns(9).Text
    
    DesabilitaBotoesDistribuicao
    cmdGravar.Enabled = False
    
    If MskPcr.Enabled = True Then MskPcr.SetFocus
    
    Exit Sub
End Sub

Private Sub CmdConfirmaDistribuicao_Click()
    
    Dim XLF_VALORNOTA As Double
    Dim XLF_VALORDISTRIB As Double
    Dim Xvalor
    Dim Mensagem As String
    Dim ResEstoque As Object

    'Função para verificar preenchimento dos campos obrigatórios
    If ChecarCamposDistribuicao Then Exit Sub
    
    'Inserido em 09/06/08 - Patrícia
    ' Verifica a Classificação "Empreemdimento\Obra" dos Centros de Custos e Contas Contábeis da Distribuição
     Mensagem = FunVerificaClassEmprObr(Str(DatPcr.Recordset.Fields("cere_cd_Pcr")), Mskconta.Text, PCodEmpresa)
     If Mensagem <> "" Then
        MsgBox Mensagem & "!", vbExclamation, "AVISO"
        CboPlanoContas.SetFocus
        Exit Sub
     End If
    '**** Fim 09/06/08 - Patrícia
    
    'Inserido em 06/04/2011 Andre Figueiredo
    'Verifica se o Centro de Custo não é analítico
    If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
        MsgBox "Este item do Centro de Custo não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
        CboPcr.BoundText = MskPcr.Text
        CboPcr.SetFocus
        Exit Sub
    End If
       
    If XTipoLancamento = "P" Then
    
        XLF_VALORNOTA = CDbl(TxtVlDespesa.Text)
       
        If XDistribuicao = "A" Then
           ValorTotalDistribuicao = ValorTotalDistribuicao - XLF_VALORNOTA
        End If
      
        XLF_VALORDISTRIB = (ValorTotalDistribuicao + CDbl(TxtVldistribuicao.Text))
        If CDbl(Format(((XLF_VALORNOTA * 100) / 100), "##,##0.00")) < CDbl(Format((((ValorTotalDistribuicao + CDbl(TxtVldistribuicao.Text)) * 100) / 100), "##,##0.00")) Then
            MsgBox "As distribuições excederam o valor total da Nota Fiscal", vbCritical, "ATENÇÃO"
            TxtVldistribuicao.SetFocus
            Exit Sub
        Else
            If (XPcr = MskPcr.Text) And (xcc = Mskconta.Text) Then
                If XDistribuicao = "I" Then
                    subInsereRegistroVetor Array(DatPcr.Recordset.Fields("cere_cd_pcr"), MskPcr.Text, DatConta.Recordset.Fields("plco_cd_conta"), Mskconta.Text, TxtVldistribuicao.Text, 0, TxtVldistribuicao.Text, (TxtPercDistribuicao.Text / 100), CboIdentificador.BoundText, CboIdentificador.Text, TxtItemDespesa.Text), Vetor3, TDBGrid2
                ElseIf XDistribuicao = "A" Then
                    subAlteraRegistroVetor Array(DatPcr.Recordset.Fields("cere_cd_pcr"), MskPcr.Text, DatConta.Recordset.Fields("plco_cd_conta"), Mskconta.Text, TxtVldistribuicao.Text, 0, TxtVldistribuicao.Text, (TxtPercDistribuicao.Text / 100), CboIdentificador.BoundText, CboIdentificador.Text, TxtItemDespesa.Text), Vetor3, TDBGrid2, IndiceVetorItemDistribuicao(Vetor3, TDBGrid2.Bookmark, CInt(TxtItemDespesa.Text))
                End If
            Else
                If ExisteDistribuicao(2, Array(0, 2), Array(DatPcr.Recordset.Fields("cere_cd_pcr"), DatConta.Recordset.Fields("plco_cd_conta")), Vetor3, TDBGrid2) Then
                   MsgBox "Distribuição já Cadastrada", vbCritical, "ATENÇÃO"
                   If XDistribuicao = "I" Then
                      TxtVldistribuicao.SetFocus
                      CmdInsereDistribuicao_Click
                   ElseIf XDistribuicao = "A" Then
                        ValorTotalDistribuicao = ValorTotalDistribuicao + CDbl(TxtVldistribuicao)
                        Exit Sub
                   End If
                Else
                    If XDistribuicao = "I" Then
                       subInsereRegistroVetor Array(DatPcr.Recordset.Fields("cere_cd_pcr"), MskPcr.Text, DatConta.Recordset.Fields("plco_cd_conta"), Mskconta.Text, TxtVldistribuicao.Text, 0, TxtVldistribuicao.Text, (CDbl(TxtPercDistribuicao.Text) / 100), CboIdentificador.BoundText, CboIdentificador.Text, TxtItemDespesa.Text), Vetor3, TDBGrid2
                    ElseIf XDistribuicao = "A" Then
                         subAlteraRegistroVetor Array(DatPcr.Recordset.Fields("cere_cd_pcr"), MskPcr.Text, DatConta.Recordset.Fields("plco_cd_conta"), Mskconta.Text, TxtVldistribuicao.Text, 0, TxtVldistribuicao.Text, (TxtPercDistribuicao.Text / 100), CboIdentificador.BoundText, CboIdentificador.Text, TxtItemDespesa.Text), Vetor3, TDBGrid2, IndiceVetorItemDistribuicao(Vetor3, TDBGrid2.Bookmark, CInt(TxtItemDespesa.Text))
                    End If
                End If
            End If
        End If
        
        AtualizarGridDistribuicao
        
        If XDistribuido = "N" Then
            If TxtVlDespesa.Text = CDbl(LblValorTotalDistrib.Caption) Then
               XDistribuido = "S"
            End If
        End If
    
    Else
         
         XLF_VALORNOTA = CDbl(TxtVlRestDev.Text)
         
        If XDistribuicao = "A" Then
           ValorTotalDistribuicao = ValorTotalDistribuicao - XLF_VALORNOTA
        End If
       
        XLF_VALORDISTRIB = (ValorTotalDistribuicao + CDbl(TxtVldistribuicao.Text))
        If CDbl(Format(((XLF_VALORNOTA * 100) / 100), "##,##0.00")) < CDbl(Format((((ValorTotalDistribuicao + CDbl(TxtVldistribuicao.Text)) * 100) / 100), "##,##0.00")) Then
            MsgBox "As distribuições excederam o valor total da restituição/devolução", vbCritical, "ATENÇÃO"
            TxtVldistribuicao.SetFocus
            Exit Sub
        Else
            If (XPcr = MskPcr.Text) And (xcc = Mskconta.Text) Then
                If XDistribuicao = "I" Then
                    subInsereRegistroVetor Array(DatPcr.Recordset.Fields("cere_cd_pcr"), MskPcr.Text, DatConta.Recordset.Fields("plco_cd_conta"), Mskconta.Text, TxtVldistribuicao.Text, 0, TxtVldistribuicao.Text, (TxtPercDistribuicao.Text / 100), CboIdentificador.BoundText, CboIdentificador.Text), Vetor4, TDBGrid3
                ElseIf XDistribuicao = "A" Then
                    subAlteraRegistroVetor Array(DatPcr.Recordset.Fields("cere_cd_pcr"), MskPcr.Text, DatConta.Recordset.Fields("plco_cd_conta"), Mskconta.Text, TxtVldistribuicao.Text, 0, TxtVldistribuicao.Text, (TxtPercDistribuicao.Text / 100), CboIdentificador.BoundText, CboIdentificador.Text), Vetor4, TDBGrid3, TDBGrid3.Bookmark
                End If
            Else
                If ExisteDistribuicao(2, Array(0, 2), Array(DatPcr.Recordset.Fields("cere_cd_pcr"), DatConta.Recordset.Fields("plco_cd_conta")), Vetor4, TDBGrid3) Then
                   MsgBox "Distribuição já Cadastrada", vbCritical, "ATENÇÃO"
                   If XDistribuicao = "I" Then
                      TxtVldistribuicao.SetFocus
                      CmdInsereDistribuicao_Click
                   ElseIf XDistribuicao = "A" Then
                        ValorTotalDistribuicao = ValorTotalDistribuicao + CDbl(TxtVldistribuicao)
                        Exit Sub
                   End If
                Else
                    If XDistribuicao = "I" Then
                       subInsereRegistroVetor Array(DatPcr.Recordset.Fields("cere_cd_pcr"), MskPcr.Text, DatConta.Recordset.Fields("plco_cd_conta"), Mskconta.Text, TxtVldistribuicao.Text, 0, TxtVldistribuicao.Text, (CDbl(TxtPercDistribuicao.Text) / 100), CboIdentificador.BoundText, CboIdentificador.Text), Vetor4, TDBGrid3
                    ElseIf XDistribuicao = "A" Then
                         subAlteraRegistroVetor Array(DatPcr.Recordset.Fields("cere_cd_pcr"), MskPcr.Text, DatConta.Recordset.Fields("plco_cd_conta"), Mskconta.Text, TxtVldistribuicao.Text, 0, TxtVldistribuicao.Text, (TxtPercDistribuicao.Text / 100), CboIdentificador.BoundText, CboIdentificador.Text), Vetor4, TDBGrid3, TDBGrid3.Bookmark
                    End If
                End If
            End If
        End If
        
        AtualizarGridDistribuicaoRes
        
        If XDistribuido = "N" Then
            If TxtVlRestDev.Text = CDbl(LblValorTotalDistribRest.Caption) Then
               XDistribuido = "S"
            End If
        End If

    End If
    
    
    PanDistribuicao.Enabled = False
    PanDistribuicao.Visible = False
    HabilitaBotoesDistribuicao
    
    '----------------------------------------------------------.
    MskPcr.Mask = ""
    MskPcr.Text = ""
    MskPcr.Mask = pPCRmascara
    CboPcr.Text = ""
    Mskconta.Mask = ""
    Mskconta.Text = ""
    CboPlanoContas.Text = ""
    cmdGravar.Enabled = True
    
End Sub

Private Sub CmdDesistir_Click()
    Unload Me
End Sub

Private Sub cmdGravar_Click()
    Dim Sql As String
    Dim XNumDoc As String
    Dim ResFormulario As ADODB.Recordset
    Dim ResTipoDoc As ADODB.Recordset
    Dim XCodDoc As Integer
    Dim XLT_DOCPAGREC As String
    Dim ChaveTemp As Long
    Dim XLT_INSERIRTEMP As String
    Dim row As Integer

    On Error GoTo TrataErro
          
    If Not entrou Then
        If LblValorTotal.Caption < XTotRestDev + LblTotPrestContas.Caption Then
            MsgBox "Existe Valor a Restituir!", vbInformation, "ATENÇÃO"
        ElseIf LblValorTotal.Caption > XTotRestDev + LblTotPrestContas.Caption Then
            MsgBox "Existe Valor a Devolver!", vbInformation, "ATENÇÃO"
        End If
    End If
              
    'Verifica se o fornecedor possui conta contábil de adiantamento
    DatFornecedor.Recordset.Bookmark = CboFornecedor.SelectedItem
    
    While IsNull(DatFornecedor.Recordset.Fields("plco_cd_ContaProvAdiant")) Or DatFornecedor.Recordset.Fields("plco_cd_ContaProvAdiant") = ""
        ChaveTemp = Chave

        If MsgBox("O fornecedor não possui Conta Contábil para Adiantamento." _
            + Chr(13) + "Clique em 'Sim' para cadastrá-la ou 'Não' para sair do cadastro do Adiantamento.", vbQuestion + vbYesNo, "ATENÇÃO") = vbNo Then
            Exit Sub
        End If

        Pessoa = DatFornecedor.Recordset.Fields("focl_tx_Tipo")
        FornClie = DatFornecedor.Recordset.Fields("focl_tx_classe")
        XFormForn = "FrmNotasFiscais"
        XLT_INSERIRTEMP = XInserir
        XInserir = "A"
        Chave = DatFornecedor.Recordset.Fields("focl_cd_forncli")
        FrmFornecedores.TxtCgc = DatFornecedor.Recordset.Fields("focl_tx_cgccpf")
        FrmFornecedores.Show 1
        Chave = ChaveTemp
        XInserir = XLT_INSERIRTEMP
        
        Set Formulario = FrmPrestacaoContas
        
        FrmPrestacaoContas.DatFornecedor.Refresh
        FrmPrestacaoContas.CboFornecedor.BoundText = XGV_FornNotaFiscal
        DatFornecedor.Recordset.Bookmark = CboFornecedor.SelectedItem
    Wend
              
'******************* Grava dados das despesa **********************
    If Vetor1(0, 0) <> Empty Then
    
         SubQOpenRecordset ResFormulario, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
        

         TDBGrid1.MoveFirst
         Do While Not TDBGrid1.EOF
             ResFormulario.AddNew
             
             Fatura = FunPegaGuardaUltimo("F")
             If TDBGrid1.Columns("Nº Documento").Text = "" Then
                 XNumDoc = Format(FunPegaGuardaUltimo("D"), "A000000000")
             Else
                 XNumDoc = TDBGrid1.Columns("Nº Documento")
             End If
             XControle = FunPegaGuardaUltimo("C")
             
             ResFormulario!nofi_dt_entrada = Format$(TDBGrid1.Columns("Entrada").Text, "DD/MM/YY")
             ResFormulario!nofi_dt_emissao = Format$(TDBGrid1.Columns("Emissão").Text, "DD/MM/YY")
             ResFormulario!nofi_tx_historico = FunNulo(TDBGrid1.Columns("Histórico").Text)
             ResFormulario!nofi_vl_valor = FunNuloVal(TDBGrid1.Columns("Valor").Text)
             ResFormulario!tido_cd_TipoDoc = TDBGrid1.Columns("CodTipoDoc").Text
             ResFormulario!nofi_nr_fatura = Fatura
             ResFormulario!nofi_tx_controle = XControle
             ResFormulario!nofi_tx_tipomov = "S"
             ResFormulario!nofi_tx_status = "R"
             ResFormulario!nofi_nr_documento = XNumDoc
             ResFormulario!focl_cd_forncli = CboFornecedor.BoundText
             ResFormulario!nofi_tx_serie = "U"
             ResFormulario!nofi_tx_distribuir = "S"
             ResFormulario!nofi_tx_tipofatura = "1"
             ResFormulario!empr_cd_empresa = PCodEmpresa
             
             ResFormulario.Update
             
             Chave = ResFormulario!nofi_cd_notafiscal
             
             'Grava Distribuição
'             Sql = "INSERT INTO Distribuicao(cere_cd_pcr,plco_cd_conta,dist_vl_valor,nofi_cd_notafiscal)" & _
'             " VALUES ('" & TDBGrid1.Columns("CodPcr").Text & "','" & TDBGrid1.Columns("CodConta").Text & "'," & FunNuloVal(FunTrataFloat(TDBGrid1.Columns("Valor").Text)) & "," & Chave & ")"
'             Conexao.Execute Sql
             
             For row = 0 To Vetor3.UpperBound(1)
                
                 If CInt(Vetor3(row, 10)) = (TDBGrid1.Bookmark + 1) Then
                    
                    Sql = "INSERT INTO Distribuicao(cere_cd_pcr,plco_cd_conta,dist_vl_valor,nofi_cd_notafiscal)" & _
                    " VALUES ('" & Vetor3(row, 0) & "','" & Vetor3(row, 2) & "'," & FunTrataFloat(Vetor3(row, 4)) & "," & Chave & ")"
                    Conexao.Execute Sql
        
                End If

             Next row
             
             
             'Grava Duplicata
             Sql = "INSERT INTO Duplicatas(dupl_nr_duplicata,dupl_dt_vencimento,dupl_vl_valor,dupl_tx_status,dupl_tx_tipopagrec,dupl_tx_debcred,dupl_tx_DocPagRec,dupl_nr_fatura,dupl_dt_pagrec)" & _
                   " VALUES ('U'," & FunNuloData(TDBGrid1.Columns("Pagamento").Text, NomeSgbd) & "," & FunNuloVal(FunTrataFloat(TDBGrid1.Columns("Valor").Text)) & ",'R','6','D','" & Format(CStr(FunPegaGuardaUltimo("PR")), "A00000") & "'," & Fatura & "," & FunNuloData(TDBGrid1.Columns("Pagamento").Text, NomeSgbd) & ")"
             Conexao.Execute Sql
             
             '***************CONTABILIDADE*******************
             'contabiliza sempre porque já nasce realizado
             'A variável ResTipoDoc foi reutilizada para abrir a tabela de duplicatas para obter seu código
             SubQOpenRecordset ResTipoDoc, "SELECT dupl_cd_Duplicata FROM Duplicatas WHERE dupl_nr_Fatura = " & Fatura & "", Estatico
             SubContabilizarParcela ResTipoDoc!dupl_cd_Duplicata, DtpPagto.Value, False, False
             ResTipoDoc.Close
             '***********************************************
             
             
            '******************REGISTRA LOG DA OPERAÇÃO**************************
            ReDim XGM_MATRIZLOG(4, 2) As Variant
            
            XGM_MATRIZLOG(0, 0) = "Nº Doc" 'Número de documento da nota fiscal.
            XGM_MATRIZLOG(1, 0) = "PP" 'Número de fatura da nota fiscal.
            XGM_MATRIZLOG(2, 0) = "Valor" 'Valor da nota fiscal.
            XGM_MATRIZLOG(3, 0) = "Historico" 'Histórico da nota fiscal
            XGM_MATRIZLOG(0, 1) = XNumDoc
            XGM_MATRIZLOG(1, 1) = Fatura
            XGM_MATRIZLOG(2, 1) = FunNuloVal(TDBGrid1.Columns("Valor").Text)
            XGM_MATRIZLOG(3, 1) = FunNulo(TDBGrid1.Columns("Histórico").Text)
            
            Call subRegistraLog("FrmPrestacaoContas", "1", funCriaDescricaoLog(XGM_MATRIZLOG, PRESTAR_CONTAS, PRESTACAO_CONTAS))
            '*******************************************************************
                          
             TDBGrid1.MoveNext
         Loop
                                 
         ResFormulario.Close
    End If
                  
'************** Gravar os dados da Restituição/Devolução *******
    If entrou Then
        If Vetor2(0, 0) <> Empty Then
            'Obter o código do tipo do documento
            If RestDev = "R" Then 'Restituição
                SubQOpenRecordset ResTipoDoc, "SELECT tido_cd_tipodoc FROM TipoDocumentos WHERE tido_tx_sigla= 'REST'", Estatico
                Xtipomov = "S"
                Xdebcred = "D"
                
                If Vetor2(0, 2) = "C" Then
                    XLT_DOCPAGREC = ""
                Else
                    If Vetor2(0, 4) <> Empty And Vetor2(0, 4) <> "" Then
                        XLT_DOCPAGREC = Vetor2(0, 4)
                    Else
                        XLT_DOCPAGREC = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
                    End If
                End If
            ElseIf RestDev = "D" Then 'Devolução
                If TxtDocPagto.Text <> "" Then
                    XLT_DOCPAGREC = TxtDocPagto.Text
                Else
                    XLT_DOCPAGREC = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
                End If
            
                SubQOpenRecordset ResTipoDoc, "SELECT tido_cd_tipodoc FROM TipoDocumentos WHERE tido_tx_sigla= 'DEV'", Estatico
                Xtipomov = "E"
                Xdebcred = "C"
            End If
            
            XCodDoc = ResTipoDoc!tido_cd_TipoDoc
            ResTipoDoc.Close
            
            SubQOpenRecordset ResFormulario, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
            ResFormulario.AddNew
            
            Fatura = FunPegaGuardaUltimo("F")
            XNumDoc = Format(FunPegaGuardaUltimo("D"), "A000000000")
            XControle = FunPegaGuardaUltimo("C")
            
            ResFormulario!nofi_vl_valor = FunNuloVal(Vetor2(0, 0))
            ResFormulario!nofi_dt_entrada = Format$(Vetor2(0, 1), "DD/MM/YY")
            ResFormulario!nofi_dt_emissao = Format$(Vetor2(0, 1), "DD/MM/YY")
            ResFormulario!nofi_tx_status = Vetor2(0, 2)
            ResFormulario!nofi_tx_historico = FunNulo(Vetor2(0, 6))
            ResFormulario!nofi_nr_fatura = Fatura
            ResFormulario!nofi_tx_controle = XControle
            ResFormulario!nofi_tx_tipomov = Xtipomov
            ResFormulario!nofi_nr_documento = XNumDoc
            ResFormulario!focl_cd_forncli = CboFornecedor.BoundText
            ResFormulario!nofi_tx_serie = "U"
            ResFormulario!nofi_tx_distribuir = "N"
            
            ResFormulario!nofi_tx_tipofatura = "1"
            ResFormulario!empr_cd_empresa = PCodEmpresa
            
            If RestDev = "R" Then 'Restituição
                ResFormulario!tido_cd_TipoDoc = XCodDoc
            ElseIf RestDev = "D" Then 'Devolução
                ResFormulario!tido_cd_TipoDoc = XCodDoc
            End If
            
            ResFormulario.Update
            
            Chave = ResFormulario!nofi_cd_notafiscal
            
            ResFormulario.Close
            
            'Grava Distribuição
'            Sql = "INSERT INTO Distribuicao(cere_cd_pcr,plco_cd_conta,dist_vl_valor,nofi_cd_notafiscal)" & _
'            " VALUES ('" & Vetor2(0, 7) & "','" & Vetor2(0, 9) & "'," & FunNuloVal(FunTrataFloat(Vetor2(0, 0))) & "," & Chave & ")"
'            Conexao.Execute Sql

            row = 0
            
            For row = 0 To Vetor4.UpperBound(1)
            
                Sql = "INSERT INTO Distribuicao(cere_cd_pcr,plco_cd_conta,dist_vl_valor,nofi_cd_notafiscal)" & _
                " VALUES ('" & Vetor4(row, 0) & "','" & Vetor4(row, 2) & "'," & FunTrataFloat(Vetor4(row, 4)) & "," & Chave & ")"
                Conexao.Execute Sql

            Next row
            
            'Grava Duplicata
            Sql = "INSERT INTO Duplicatas(dupl_nr_duplicata,dupl_vl_valor,dupl_dt_vencimento,dupl_tx_status,dupl_tx_tipopagrec,dupl_tx_docpagrec,coco_cd_codigo,dupl_tx_debcred,dupl_nr_fatura,dupl_dt_pagrec)" & _
                  " VALUES ('U'," & FunNuloVal(FunTrataFloat(Vetor2(0, 0))) & ", " & FunNuloData(Vetor2(0, 1), NomeSgbd) & ",'" & Vetor2(0, 2) & "','" & Vetor2(0, 3) & "','" & XLT_DOCPAGREC & "','" & Vetor2(0, 5) & "','" & Xdebcred & "'," & Fatura & "," & FunNuloData(Vetor2(0, 7), NomeSgbd) & ")"
            Conexao.Execute Sql
            
            
            '******************REGISTRA LOG DA OPERAÇÃO**************************
            ReDim XGM_MATRIZLOG(6, 2) As Variant
            
            XGM_MATRIZLOG(0, 0) = "Nº Doc" 'Número de documento da nota fiscal.
            XGM_MATRIZLOG(1, 0) = "PP" 'Número de fatura da nota fiscal.
            XGM_MATRIZLOG(2, 0) = "Status"  'Status da transferencia
            XGM_MATRIZLOG(3, 0) = "Movimentação"  'Informa se a nota é débito ou crédito
            XGM_MATRIZLOG(4, 0) = "Valor" 'Valor da nota fiscal.
            XGM_MATRIZLOG(5, 0) = "Historico" 'Histórico da nota fiscal
            XGM_MATRIZLOG(0, 1) = XNumDoc
            XGM_MATRIZLOG(1, 1) = Fatura
            XGM_MATRIZLOG(2, 1) = Vetor2(0, 2)
            XGM_MATRIZLOG(3, 1) = Xtipomov
            XGM_MATRIZLOG(4, 1) = FunNuloVal(Vetor2(0, 0))
            XGM_MATRIZLOG(5, 1) = FunNulo(Vetor2(0, 6))
            
            If Xtipomov = "S" Then
                Call subRegistraLog("FrmPrestacaoContas", "1", funCriaDescricaoLog(XGM_MATRIZLOG, RESTITUIR_ADIANTAMENTO, PRESTACAO_CONTAS))
            Else
                Call subRegistraLog("FrmPrestacaoContas", "1", funCriaDescricaoLog(XGM_MATRIZLOG, DEVOLVER_ADIANTAMENTO, PRESTACAO_CONTAS))
            End If
            '*******************************************************************
        
        End If
        
        '***************CONTABILIDADE*******************
        If CboStatusrestdev.Text = "Realizado" Then 'contabiliza só se for realizado, pois não existe provisão para TB
            SubQOpenRecordset ResFormulario, "SELECT dupl_cd_Duplicata FROM Duplicatas WHERE dupl_nr_Fatura = " & Fatura & "", Estatico
            SubContabilizarParcela ResFormulario!dupl_cd_Duplicata, DtpPagRestDev.Value, False, False
            ResFormulario.Close
        End If
        '***********************************************
    End If
          
    If MsgBox("Deseja imprimir relatório da C/C de Adiantamento?", vbQuestion + vbYesNo, "ATENÇÃO") = vbYes Then
        XFormulario = "RelCCAdiant"
        PanRelAdiantamento.Visible = True
        PanRelAdiantamento.Enabled = True
    Else
        Unload Me
    End If
    Exit Sub
      
TrataErro:
    funTrataErros (ComMensagem)
End Sub

Private Sub CmdImportarDistribuicao_Click()

Dim XLI_NUMLINHA                    As Integer
    Dim XLF_VALOR                       As String
    Dim XLT_CODCENTROCUSTO              As String
    Dim XLT_CODCONTACONTABIL            As String
    Dim XLT_IDENTIFICADOR               As String
    Dim XLT_NOMEARQUIVO                 As String
    Dim XLO_EXCEL                       As New Excel.Application
    Dim XLO_WB                          As Excel.Workbook
    Dim XLO_WS                          As Excel.Worksheet
    Dim Achou                           As Boolean
    Dim ValorTotalDistribuicao          As Double 'Acumula o total de distribuições até compor o valor total da nota
    Dim CodCentroResultados             As String
    Dim CodPlanoContas                  As String
  
    If TxtVlDespesa.Text <> "" Then
    
        dlgImportaPrestacaoContas.CancelError = False
        dlgImportaPrestacaoContas.FileName = dlgImportaPrestacaoContas.Filter
        'dlgImportaPrestacaoContas.Filter = "Arquivo de Excel (*.xls)|*.xls|Arquivo de Excel (*.xlsx)|*.xlsx"
        dlgImportaPrestacaoContas.ShowOpen
    
        If dlgImportaPrestacaoContas.FileName = "" Then
            Exit Sub
        Else
            XGT_LOCALARQ = dlgImportaPrestacaoContas.FileName
            XGT_ARQUIVO = dlgImportaPrestacaoContas.FileTitle
        End If
      
        XLT_NOMEARQUIVO = XGT_LOCALARQ
        XLI_NUMLINHA = 2
        ValorTotalDistribuicao = 0
      
        If XLT_NOMEARQUIVO <> "" Then
            
            'Abrir o arquivo do Excel
            Set XLO_WB = XLO_EXCEL.Workbooks.Open(XLT_NOMEARQUIVO)
            'Definir qual a planilha de trabalho
            XLO_WB.Sheets(1).Select
            
            If Not XLO_EXCEL.Worksheets(1) Is Nothing Then
      
                       'Percorre as linhas da planilha para capturar as informações
                While XLO_WB.Application.Cells(XLI_NUMLINHA, 1) <> "" And _
                      XLO_WB.Application.Cells(XLI_NUMLINHA, 2) <> "" And _
                      XLO_WB.Application.Cells(XLI_NUMLINHA, 3) <> ""
    
                    
                    XLT_CODCENTROCUSTO = XLO_WB.Application.Cells(XLI_NUMLINHA, 1)
                    XLT_CODCONTACONTABIL = XLO_WB.Application.Cells(XLI_NUMLINHA, 2)
                    XLF_VALOR = XLO_WB.Application.Cells(XLI_NUMLINHA, 3)
                    XLT_IDENTIFICADOR = XLO_WB.Application.Cells(XLI_NUMLINHA, 4)
                    
                    
                    If Not DatPcr.Recordset.EOF Then
                            DatPcr.Recordset.MoveFirst
                        End If
                        
                        Achou = False
                        
                        'Verifica se existe o centro de resultados informado pelo usuário
                        While Not DatPcr.Recordset.EOF And Achou = False
                        
                            If DatPcr.Recordset.Fields("cere_cd_Estruturado").Value = XLT_CODCENTROCUSTO Then
                                CodCentroResultados = DatPcr.Recordset.Fields("cere_cd_Pcr").Value
                                Achou = True
                            End If
                        
                            DatPcr.Recordset.MoveNext
                        Wend
                        
                        DatPcr.Recordset.MoveFirst
                        
                        If Not Achou Then
                            MsgBox ("O Centro de Resultados informado na linha " + CStr(XLI_NUMLINHA) + " não existe. A importação foi cancelada")
                            Exit Sub
                        End If
                        
                        If Not DatConta.Recordset.EOF Then
                            DatConta.Recordset.MoveFirst
                        End If
                        
                        Achou = False
                        
                        'Verifica se existe a conta contábil informado pelo usuário
                        While Not DatConta.Recordset.EOF And Achou = False
                            If DatConta.Recordset.Fields("plco_cd_CodReduzido").Value = XLT_CODCONTACONTABIL Then
                                CodPlanoContas = DatConta.Recordset.Fields("plco_cd_Conta").Value
                                Achou = True
                            End If
                            DatConta.Recordset.MoveNext
                        Wend
                        
                        DatConta.Recordset.MoveFirst
                        
                        If Not Achou Then
                            MsgBox ("A Conta Contábil informada na linha " + CStr(XLI_NUMLINHA) + " não existe. A importação foi cancelada")
                            Exit Sub
                        End If
    
                        If TDBGrid1.Columns("Entrada").Text = "" And TDBGrid1.Bookmark = 0 Then
                            TxtItemDespesa.Text = 1
                        Else
                              TxtItemDespesa.Text = TDBGrid1.ApproxCount + 1
                        End If
                        
                        
                        If CDbl(Format(((CDbl(TxtVlDespesa.Text) * 100) / 100), "##,##0.00")) < CDbl(Format((((ValorTotalDistribuicao + CDbl(XLF_VALOR)) * 100) / 100), "##,##0.00")) Then
                            MsgBox "As distribuições excederam o valor total da Nota Fiscal", vbCritical, "ATENÇÃO"
                            Exit Sub
                        Else
                            ValorTotalDistribuicao = ValorTotalDistribuicao + XLF_VALOR
                        End If

                        TxtVldistribuicao.Text = XLF_VALOR
                        TxtVldistribuicao_LostFocus
                        XDistribuicao = "I"
                        If ExisteDistribuicao(2, Array(0, 2), Array(CodCentroResultados, CodPlanoContas), Vetor3, TDBGrid2) Then
                            MsgBox "Distribuição já Cadastrada", vbCritical, "ATENÇÃO"
                            If XDistribuicao = "I" Then
                            CmdInsereDistribuicao_Click
                            ElseIf XDistribuicao = "A" Then
                                ValorTotalDistribuicao = ValorTotalDistribuicao + CDbl(XLF_VALOR)
                                Exit Sub
                            End If
                            Else
                                If XDistribuicao = "I" Then
                                    subInsereRegistroVetor Array(CodCentroResultados, XLT_CODCENTROCUSTO, CodPlanoContas, XLT_CODCONTACONTABIL, TxtVldistribuicao.Text, 0, TxtVldistribuicao.Text, (TxtPercDistribuicao.Text / 100), CboIdentificador.BoundText, CboIdentificador.Text, TxtItemDespesa.Text), Vetor3, TDBGrid2
                                    End If
                        End If
                    
                        AtualizarGridDistribuicao
                        
                        If XDistribuido = "N" Then
                            If TxtVlDespesa.Text = CDbl(LblValorTotalDistrib.Caption) Then
                               XDistribuido = "S"
                            End If
                        End If
                        
                        XLI_NUMLINHA = XLI_NUMLINHA + 1
               Wend
               
               HabilitaBotoesDistribuicao
               
            End If
        End If
    Else
        MsgBox ("Informe o valor da despesa!")
    End If

End Sub

Private Sub CmdImportarDistribuicaoRest_Click()

    Dim XLI_NUMLINHA                    As Integer
    Dim XLF_VALOR                       As String
    Dim XLT_CODCENTROCUSTO              As String
    Dim XLT_CODCONTACONTABIL            As String
    Dim XLT_IDENTIFICADOR               As String
    Dim XLT_NOMEARQUIVO                 As String
    Dim XLO_EXCEL                       As New Excel.Application
    Dim XLO_WB                          As Excel.Workbook
    Dim XLO_WS                          As Excel.Worksheet
    Dim Achou                           As Boolean
    Dim ValorTotalDistribuicao          As Double 'Acumula o total de distribuições até compor o valor total da nota
    Dim CodCentroResultados             As String
    Dim CodPlanoContas                  As String
    
    If TxtVlRestDev.Text <> "" Then
    
        dlgImportaPrestacaoContas.CancelError = False
        dlgImportaPrestacaoContas.FileName = dlgImportaPrestacaoContas.Filter
        'dlgImportaPrestacaoContas.Filter = "Arquivo de Excel (*.xls)|*.xls|Arquivo de Excel (*.xlsx)|*.xlsx"
        dlgImportaPrestacaoContas.ShowOpen
    
        If dlgImportaPrestacaoContas.FileName = "" Then
            Exit Sub
        Else
            XGT_LOCALARQ = dlgImportaPrestacaoContas.FileName
            XGT_ARQUIVO = dlgImportaPrestacaoContas.FileTitle
        End If
      
        XLT_NOMEARQUIVO = XGT_LOCALARQ
        XLI_NUMLINHA = 2
        ValorTotalDistribuicao = 0
        
        If XLT_NOMEARQUIVO <> "" Then
            
            'Abrir o arquivo do Excel
            Set XLO_WB = XLO_EXCEL.Workbooks.Open(XLT_NOMEARQUIVO)
            'Definir qual a planilha de trabalho
            XLO_WB.Sheets(1).Select
            
            If Not XLO_EXCEL.Worksheets(1) Is Nothing Then
      
                       'Percorre as linhas da planilha para capturar as informações
                While XLO_WB.Application.Cells(XLI_NUMLINHA, 1) <> "" And _
                      XLO_WB.Application.Cells(XLI_NUMLINHA, 2) <> "" And _
                      XLO_WB.Application.Cells(XLI_NUMLINHA, 3) <> ""
    
                    
                    XLT_CODCENTROCUSTO = XLO_WB.Application.Cells(XLI_NUMLINHA, 1)
                    XLT_CODCONTACONTABIL = XLO_WB.Application.Cells(XLI_NUMLINHA, 2)
                    XLF_VALOR = XLO_WB.Application.Cells(XLI_NUMLINHA, 3)
                    XLT_IDENTIFICADOR = XLO_WB.Application.Cells(XLI_NUMLINHA, 4)
                    
                    
                    If Not DatPcr.Recordset.EOF Then
                            DatPcr.Recordset.MoveFirst
                        End If
                        
                        Achou = False
                        
                        'Verifica se existe o centro de resultados informado pelo usuário
                        While Not DatPcr.Recordset.EOF And Achou = False
                        
                            If DatPcr.Recordset.Fields("cere_cd_Estruturado").Value = XLT_CODCENTROCUSTO Then
                                CodCentroResultados = DatPcr.Recordset.Fields("cere_cd_Pcr").Value
                                Achou = True
                            End If
                        
                            DatPcr.Recordset.MoveNext
                        Wend
                        
                        DatPcr.Recordset.MoveFirst
                        
                        If Not Achou Then
                            MsgBox ("O Centro de Resultados informado na linha " + CStr(XLI_NUMLINHA) + " não existe. A importação foi cancelada")
                            Exit Sub
                        End If
                        
                        If Not DatConta.Recordset.EOF Then
                            DatConta.Recordset.MoveFirst
                        End If
                        
                        Achou = False
                        
                        'Verifica se existe a conta contábil informado pelo usuário
                        While Not DatConta.Recordset.EOF And Achou = False
                            If DatConta.Recordset.Fields("plco_cd_CodReduzido").Value = XLT_CODCONTACONTABIL Then
                                CodPlanoContas = DatConta.Recordset.Fields("plco_cd_Conta").Value
                                Achou = True
                            End If
                            DatConta.Recordset.MoveNext
                        Wend
                        
                        DatConta.Recordset.MoveFirst
                        
                        If Not Achou Then
                            MsgBox ("A Conta Contábil informada na linha " + CStr(XLI_NUMLINHA) + " não existe. A importação foi cancelada")
                            Exit Sub
                        End If
    
    
                        If CDbl(Format(((CDbl(TxtVlRestDev.Text) * 100) / 100), "##,##0.00")) < CDbl(Format((((ValorTotalDistribuicao + CDbl(XLF_VALOR)) * 100) / 100), "##,##0.00")) Then
                            MsgBox "As distribuições excederam o valor total da Nota Fiscal", vbCritical, "ATENÇÃO"
                            Exit Sub
                        Else
                            ValorTotalDistribuicao = ValorTotalDistribuicao + XLF_VALOR
                        End If
    
                        TxtVldistribuicao.Text = XLF_VALOR
                        TxtVldistribuicao_LostFocus
                        XDistribuicao = "I"
                        ValorTotalDistribuicao = (ValorTotalDistribuicao + CDbl(XLF_VALOR))
                        If ExisteDistribuicao(2, Array(0, 2), Array(DatPcr.Recordset.Fields("cere_cd_pcr"), DatConta.Recordset.Fields("plco_cd_conta")), Vetor4, TDBGrid3) Then
                                   MsgBox "Distribuição já Cadastrada", vbCritical, "ATENÇÃO"
                                   If XDistribuicao = "I" Then
                                      CmdInsereDistribuicao_Click
                                   ElseIf XDistribuicao = "A" Then
                                        ValorTotalDistribuicao = ValorTotalDistribuicao + CDbl(XLF_VALOR)
                                        Exit Sub
                                   End If
                                Else
                                    If XDistribuicao = "I" Then
                                    subInsereRegistroVetor Array(CodCentroResultados, XLT_CODCENTROCUSTO, CodPlanoContas, XLT_CODCONTACONTABIL, TxtVldistribuicao.Text, 0, TxtVldistribuicao.Text, (TxtPercDistribuicao.Text / 100), CboIdentificador.BoundText, CboIdentificador.Text, TxtItemDespesa.Text), Vetor4, TDBGrid3
                                    End If
                        End If
                    
                        AtualizarGridDistribuicaoRes
                        
                        If XDistribuido = "N" Then
                            If TxtVlRestDev.Text = CDbl(LblValorTotalDistribRest.Caption) Then
                               XDistribuido = "S"
                            End If
                        End If
                        
                        XLI_NUMLINHA = XLI_NUMLINHA + 1
               Wend
            End If
        End If
    Else
        MsgBox ("Informe o valor da restituição/devolução!")
    End If

End Sub


Private Sub CmdImprimir_Click()
    Dim FiltroPeriodo As String
    Dim FiltroSaldoAnt As String
    Dim FiltroForn As String
    Dim xsaldo As Single
    Dim XData As String
    Dim ResTotal As ADODB.Recordset
    Dim ResAdiant As ADODB.Recordset
  
    FrmPrestacaoContas.MousePointer = vbHourglass
    XGT_CONJUNCAO = ""
    XGT_SELECAO = ""
  
    'Período
    If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "ConsFINRelFornecedor.dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & _
            " AND ConsFINRelFornecedor.dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ""
        XGT_CONJUNCAO = " AND "
        FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
    ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "ConsFINRelFornecedor.dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ""
        XGT_CONJUNCAO = " AND "
        FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
    ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "ConsFINRelFornecedor.dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ""
        XGT_CONJUNCAO = " AND "
        FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "dd/mm/yy")
    Else
        FiltroPeriodo = "Período: Geral"
    End If
          
    'Fornecedor
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINRelFornecedor.focl_cd_forncli = " & CboFornecedor.BoundText
    XGT_CONJUNCAO = " AND "
    FiltroForn = "Fornecedor: " & Trim$(CboFornecedor.Text)
          
    'Filtra a empresa Ativa
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINRelFornecedor.empr_cd_empresa = " & CStr(PCodEmpresa)
  
    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelFornecedor WHERE " & XGT_SELECAO)
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        Exit Sub
    End If
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
    'Calculo do Saldo Anterior
    FiltroSaldoAnt = ""
    xsaldo = 0
    If (Not IsNull(dtpInicio.Value)) Then
        XData = dtpInicio.Value
        FiltroSaldoAnt = " AND dupl_dt_pagrec < '" & Format$(dtpInicio.Value, "mm/dd/yyyy") & "' AND focl_cd_forncli = '" & CboFornecedor.BoundText & "'"
        If FiltroSaldoAnt <> "" Then
            SubQOpenRecordset ResTotal, "SELECT sum(dupl_vl_valor) as Adiantamento FROM ConsFINRelFornecedor WHERE (ConsFINRelFornecedor.tido_tx_adiantamento='1' or ConsFINRelFornecedor.tido_tx_sigla='REST') and ConsFINRelFornecedor.dupl_tx_debcred='D' and ConsFINRelFornecedor.dupl_tx_status='R' " & FiltroSaldoAnt, Estatico
            xsaldo = FunNuloVal(ResTotal!Adiantamento)
            SubQOpenRecordset ResAdiant, "SELECT sum(dupl_vl_valor) as Descontos FROM ConsFINRelFornecedor WHERE (tido_tx_sigla='DEV' or tido_tx_prestcontas='1' or desc_tx_tipo = 'DA') and tido_tx_sigla<>'REST' and dupl_tx_status='R'  " & FiltroSaldoAnt, Estatico
            xsaldo = xsaldo - FunNuloVal(ResAdiant!Descontos)
            ResTotal.Close
            ResAdiant.Close
        End If
    End If
  
    'Carrega os relatórios
    FrmVisRelatorios.Caption = "Conta Corrente Adiantamento a Fornecedores"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\Relccadiantfornec.rpt")

    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("Fornecedor").Text = Chr(34) + FiltroForn + Chr(34)
        .GetItemByName("Periodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
        .GetItemByName("SaldoAnterior").Text = Chr(34) + Format$(xsaldo, "Standard") + Chr(34)
        .GetItemByName("Data").Text = Chr(34) + XData + Chr(34)
        .GetItemByName("Codigo").Text = PCodEmpresa
    End With
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorioMoldal XGR_RELATORIO, Me
    FrmPrestacaoContas.MousePointer = vbDefault
    
    Unload Me
End Sub

Private Sub CmdInsereDespesa_Click()
  FrmPrestacaoContas.MousePointer = vbHourglass
  Chave = -1
  ChaveDp = -1
  subPrepararInsercao
  Xdespesa = "I"
  PnlDespesa.Visible = True
  PnlDespesa.Enabled = True
  PnlDespesa.Left = (Me.Width - PnlDespesa.Width) / 2
  PnlDespesa.Top = (Me.Height - PnlDespesa.Height) / 2
  DtpEntrada.Value = Format$(Now, "DD/MM/YY")
  DtpEmissao.Value = Format$(Now, "DD/MM/YY")
  DtpPagto.Value = Format$(Now, "DD/MM/YY")
  MskPcr.Mask = ""
  MskPcr.Text = ""
  MskPcr.Mask = pPCRmascara
  TxtVlDespesa.SetFocus
  CmdAlteraDespesa.Enabled = True
  CmdRemoverDespesa.Enabled = True
  FrmPrestacaoContas.MousePointer = vbDefault
  CmdInsereDespesa.TabIndex = 0
  If TDBGrid1.Columns("Entrada").Text = "" And TDBGrid1.Bookmark = 0 Then
        TxtItemDespesa.Text = 1
  Else
        TxtItemDespesa.Text = TDBGrid1.ApproxCount + 1
  End If
  
  XTipoLancamento = "P"
  AtualizarGridDistribuicao
  
End Sub

Private Sub CmdInsereDistribuicao_Click()
    FrmPrestacaoContas.MousePointer = vbHourglass
        
    PreparaInsercaoDistribuicao
    XDistribuicao = "I"
    If TxtVlDespesa.Text <> "" And TxtVlDespesa.Text = LblValorTotalDistrib Then
       MsgBox "As distribuições já atingiram o valor total da despesa", vbCritical, "ATENÇÃO"
    Else
        PanDistribuicao.Visible = True
        PanDistribuicao.Enabled = True
        MskPcr.SetFocus
        DesabilitaBotoesDistribuicao
    End If
        
    FrmPrestacaoContas.MousePointer = vbDefault
    
End Sub

Private Sub CmdInsereDistribuicaoRest_Click()
    FrmPrestacaoContas.MousePointer = vbHourglass
        
    PreparaInsercaoDistribuicao
    XDistribuicao = "I"
    If XTipoLancamento = "P" And TxtVlDespesa.Text <> "" And TxtVlDespesa.Text = LblValorTotalDistrib Then
       MsgBox "As distribuições já atingiram o valor total da despesa", vbCritical, "ATENÇÃO"
    ElseIf XTipoLancamento = "R" And TxtVlRestDev.Text <> "" And TxtVlRestDev.Text = LblValorTotalDistribRest Then
        MsgBox "As distribuições já atingiram o valor total da restituição/devolução", vbCritical, "ATENÇÃO"
    Else
        PanDistribuicao.Visible = True
        PanDistribuicao.Enabled = True
        MskPcr.SetFocus
        DesabilitaBotoesDistribuicao
    End If
        
    FrmPrestacaoContas.MousePointer = vbDefault
    
End Sub

Private Sub CmdLimparHistorico_Click()
    CboHistorico.BoundText = 0
    CboHistorico.Text = ""
End Sub

Private Sub CmdRemoverDespesa_Click()
   Dim Houve_Erro As Integer

   Houve_Erro = False
   subDesabilitaBotoes
   TDBGrid1.Enabled = False
   
   If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
        subRemoveRegistroVetor Vetor1, TDBGrid1
   End If
   
   If Vetor1(0, 0) <> Empty Then
       subHabilitaBotoes
       LblTotPrestContas.Caption = (funSomaColuna(Vetor1, 4))
   Else
       CmdInsereDespesa.Enabled = True
       LblTotPrestContas.Caption = ""
   End If
   
   TDBGrid1.Enabled = True
    CmdInsereDespesa.TabIndex = 0
    CmdInsereDespesa.SetFocus
   Exit Sub

RotuloErro:
    Houve_Erro = True
    funTrataErros (ComMensagem)
    Resume Next
End Sub

Private Sub CmdConfRestDev_Click()
  Dim XStatus As String
  Dim X As Integer, TipoPag As Integer
  
  On Error GoTo TrataErro
  
  Vetor2.ReDim 0, 0, 0, 8
  If Vetor2(0, 0) <> Empty Then
    For X = 0 To 7
      Vetor2(0, X) = Empty
    Next
  End If
  
  entrou = True
  
  'Função para verificar preenchimento dos campos obrigatórios
  If funChecarCampos Then Exit Sub
  
  'Restituição ou devolução
  If RestDev = "D" Then
    Xdebcred = "C"
    TipoPag = CboTipoPagto2.ItemData(CboTipoPagto2.ListIndex)
  ElseIf RestDev = "R" Then
    Xdebcred = "D"
    TipoPag = CboTipoPagto.ItemData(CboTipoPagto.ListIndex)
  End If
  
  If CboStatusrestdev.ListIndex = 0 Then 'Compromissado
    XStatus = "C"
  ElseIf CboStatusrestdev.ListIndex = 1 Then 'Realizado
    XStatus = "R"
    '***************CONTABILIDADE*******************
    If XGB_PQUALICONT Then 'Se possui o módulo de contabilidade
      If funMesFechado(DtpPagRestDev.Value) <> "A" Then
          If RestDev = "D" Then 'Devolução
              MsgBox "Não é possível cadastrar a Devolução com essa data de Recebimento, pois o mês contábil já foi fechado. " _
                  + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
          ElseIf RestDev = "R" Then
              MsgBox "Não é possível cadastrar a Restituição com essa data de Pagamento, pois o mês contábil já foi fechado. " _
                  + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
          End If
          Exit Sub
      End If
    End If
    '***********************************************
  End If
         
'  subInsereRegistro _
'    Array( _
'      TxtVlRestDev.Text, _
'      Format(DtpVencRestDev.Value, "dd/mm/yyyy"), _
'      XStatus, _
'      TipoPag, _
'      TxtDocPagto.Text, _
'      CboCCorrente2.BoundText, _
'      CboHistoricoRestDev.Text, _
'      DatPcr.Recordset.Fields("cere_cd_pcr"), _
'      MskPcr2.Text, _
'      DatConta.Recordset.Fields("plco_cd_conta"), _
'      MskConta2.Text, _
'      Format(DtpPagRestDev.Value, "dd/mm/yyyy")), _
'    Vetor2, 11
  
  subInsereRegistro _
    Array( _
      TxtVlRestDev.Text, _
      Format(DtpVencRestDev.Value, "dd/mm/yyyy"), _
      XStatus, _
      TipoPag, _
      TxtDocPagto.Text, _
      CboCCorrente2.BoundText, _
      CboHistoricoRestDev.Text, _
      Format(DtpPagRestDev.Value, "dd/mm/yyyy")), _
    Vetor2, 7
  XTotRestDev = CDbl(TxtVlRestDev.Text)
  
  PnlRestDevolucao.Visible = False
  PnlRestDevolucao.Enabled = False
     
  CmdInsereDespesa.Enabled = False
  CmdRestDevolucao.Enabled = False
  cmdGravar_Click
    
    Exit Sub

TrataErro:
  funTrataErros (ComMensagem)
End Sub

Private Sub CmdRemoverDistribuicaoRest_Click()
    DesabilitaBotoesDistribuicao
   
    TDBGrid3.Enabled = False
   
    If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
        subRemoveRegistroVetor Vetor4, TDBGrid3
    End If

    If Vetor3(0, 0) <> Empty Then
        HabilitaBotoesDistribuicao
        LblValorTotalDistribRest.Caption = funSomaColuna(Vetor4, 4)
        ValorTotalDistribuicao = CDbl(LblValorTotalDistribRest.Caption)
    Else
        LblValorTotalDistribRest.Caption = ""
        ValorTotalDistribuicao = 0
        CmdInsereDistribuicaoRest.Enabled = True
    End If
   
    TDBGrid3.Enabled = True
 
End Sub

Private Sub CmdRestDevolucao_Click()
  Dim VALOR As Double
  Dim TotalDespesas As Double
  
  'Alteração filtro CC por CGC Raiz - Samuel 27/09/18
  If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
    subConectarControleDadosNV DatContaCorrente, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
  Else
    subConectarControleDadosNV DatContaCorrente, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
  End If
  
  If LblTotPrestContas.Caption <> "" Then TotalDespesas = CDbl(LblTotPrestContas.Caption)
  VALOR = CDbl(LblValorTotal.Caption) - TotalDespesas
  ValorTotalDistribuicao = 0

  If VALOR = 0 Then
    MsgBox "Não existe valor a Restituir ou a Devolver.", vbInformation, "ATENÇÃO"
    subHabilitaBotoes
    Exit Sub
  ElseIf VALOR < 0 Then
    RestDev = "R"
    CboStatusrestdev.ListIndex = 0
    CboStatusrestdev.Enabled = True
    PnlRestDevolucao.Caption = "Restituição"

    subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' and (plco_tx_recdesp= 'D' or plco_tx_recdesp= 'G') ORDER BY plco_tx_desccontabil", Estatico
    subConectarControleDadosNV DatHistorico2, "SELECT * FROM Historicos WHERE hist_tx_Tipo = 'D' ORDER BY hist_tx_descricao", Estatico
    CboTipoPagto.Visible = True
    CboTipoPagto2.Visible = False
    LblPagtoRestDev.Caption = "Pagamento:"
    LblTipoPagamento.Caption = "Tipo Pagamento:"
    LblDocPagRec.Caption = "Doc. Pagamento:"
    CboHistoricoRestDev.Text = "Restituição de Adiantamento: " + "" & CboFornecedor.Text & ""
  Else
    RestDev = "D"
    CboStatusrestdev.ListIndex = 1
    CboStatusrestdev.Enabled = False
    PnlRestDevolucao.Caption = "Devolução"

    subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo='A' and (plco_tx_recdesp= 'R' or plco_tx_recdesp= 'G') ORDER BY plco_tx_desccontabil", Estatico
    subConectarControleDadosNV DatHistorico2, "SELECT * FROM Historicos WHERE hist_tx_Tipo = 'R' ORDER BY hist_tx_descricao", Estatico
    CboTipoPagto.Visible = False
    CboTipoPagto2.Visible = True
    LblPagtoRestDev.Caption = "Recebimento:"
    LblTipoPagamento.Caption = "Tipo Recebimento:"
    LblDocPagRec.Caption = "Doc. Recebimento:"
    CboHistoricoRestDev.Text = "Devolução de Adiantamento: " + "" & CboFornecedor.Text & ""
  End If
  VALOR = Abs(VALOR)

  PnlRestDevolucao.Visible = True
  PnlRestDevolucao.Enabled = True
  PnlRestDevolucao.Left = (Me.Width - PnlRestDevolucao.Width) / 2
  PnlRestDevolucao.Top = (Me.Height - PnlRestDevolucao.Height) / 2
  TxtVlRestDev.Text = Format$(VALOR, "standard")
  TxtVlRestDev.SetFocus
  DtpPagRestDev.Value = Null
  DtpVencRestDev.Value = Format$(Now, "DD/MM/YY")
  TxtDocPagto.Text = ""
  CboCCorrente2.Text = ""
'  MskPcr2.Mask = ""
'  MskPcr2.Text = ""
'  MskPcr2.Mask = pPCRmascara
  If CboStatusrestdev.Enabled = True Then CboStatusrestdev.SetFocus
  XTipoLancamento = "R"
End Sub

Private Sub CmdRetornaRel_Click()
    Unload Me
End Sub

Private Sub CmdSairDespesas_Click()
    PnlDespesa.Visible = False
    PnlDespesa.Enabled = False
    
    TDBGrid1.Enabled = True
    
    'TDBGrid1.MoveFirst
    If (TDBGrid1.ApproxCount) <> 0 Then
        CmdInsereDespesa.Enabled = True
        CmdAlteraDespesa.Enabled = True
        CmdRemoverDespesa.Enabled = True
    Else
        CmdInsereDespesa.Enabled = True
    End If
    CmdInsereDespesa.TabIndex = 0
End Sub

Private Sub CmdSairDistribuicao_Click()
    Dim ResEstoque As Object

    PanDistribuicao.Visible = False
    PanDistribuicao.Enabled = False
       
    XDistribuicao = ""
    TDBGrid2.Enabled = True
    HabilitaBotoesDistribuicao
    cmdGravar.Enabled = True
    
    MskPcr.Mask = ""
    MskPcr.Text = ""
    MskPcr.Mask = pPCRmascara
    CboPcr.Text = ""
    Mskconta.Mask = ""
    Mskconta.Text = ""
    CboPlanoContas.Text = ""
    
End Sub

Private Sub CmdSairRestDev_Click()
    PnlRestDevolucao.Visible = False
    PnlRestDevolucao.Enabled = False
End Sub

Private Sub Form_Load()
  On Error GoTo TrataErro
  
  Set Formulario = Me
  Data_EmpObr = "10/06/2008" ' Alteração em 09/06/08 - Patrícia
    
  subConectarControleDadosNV DatFornecedor, _
    "SELECT * FROM ConsGENFornCli " & _
    "WHERE focl_tx_classe = 'F' " & _
    "and empr_cd_empresa = " & PCodEmpresa & " ORDER BY focl_tx_fantasia ", Estatico
    
  subConectarControleDadosNV DatIdentificador, "SELECT * FROM Identificadores ORDER BY iden_tx_descricao", Estatico

  Xdespesa = "I"
  entrou = False
  CboTipoPagto.RemoveItem (1)
  CboTipoPagto.RemoveItem (1)
  CboTipoPagto.RemoveItem (1)
  CboTipoPagto.RemoveItem (2)
  CboTipoPagto2.RemoveItem (1)
  CboTipoPagto2.RemoveItem (1)
  CboTipoPagto2.RemoveItem (1)
  CboTipoPagto2.RemoveItem (1)
  
  'Cássio 25/08/2016
  'Seleciona o fornecedor escolhido pelo usuário no contas apagar através do alerta de saldo de adiantamento
  If XGV_FornNotaFiscal <> 0 Then
        CboFornecedor.BoundText = XGV_FornNotaFiscal
  End If
  
  Vetor3.ReDim 0, 0, 0, TDBGrid2.Columns.Count - 1
  Vetor3.Clear
  
  Vetor4.ReDim 0, 0, 0, TDBGrid3.Columns.Count - 1
  Vetor4.Clear
    
Exit Sub

TrataErro:
  If Err.Number = NumberTravaRegistro Then
    MsgBox "O exemplo está sendo alterado por outro usuário.", vbCritical, "ATENÇÃO"
    Unload Me
    Exit Sub
  ElseIf Err.Number = NumberRegistroExcluido Then
    MsgBox "O exemplo foi excluído por outro usuário!", vbCritical, "ATENÇÃO"
    Unload Me
    Exit Sub
  Else
    funTrataErros (ComMensagem)
  End If
End Sub


Private Sub MskConta_GotFocus()
    Call subSelecionaMSK(Mskconta)
End Sub

Private Sub mskConta_LostFocus()
    If Mskconta.Text <> "" Then
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            Mskconta.Text = Format(Mskconta.Text, XGT_MSKCODREDUZIDO)
        End If
        CboPlanoContas.BoundText = Mskconta.Text
        If CboPlanoContas.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            Mskconta.SetFocus
        End If
    End If
End Sub

'Private Sub MskConta2_GotFocus()
'    Call subSelecionaMSK(MskConta2)
'End Sub
'
'Private Sub MskConta2_LostFocus()
'    If MskConta2.Text <> "" Then
'        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
'            MskConta2.Text = Format(MskConta2.Text, XGT_MSKCODREDUZIDO)
'        End If
'        CboPlanoContas2.BoundText = MskConta2.Text
'        If CboPlanoContas2.Text = "" Then
'            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
'            MskConta2.SetFocus
'        End If
'    End If
'End Sub

Private Sub dtpEntrada_LostFocus()
    If DateDiff("d", DtpEntrada.Value, Now) < 0 Then
       MsgBox "A data de entrada é posterior a data atual!", vbCritical, "ATENÇÃO"
       DtpEntrada.SetFocus
       Exit Sub
    End If
End Sub

Private Sub dtpPagto_LostFocus()
    If Not IsNull(DtpPagto.Value) Then
        If DateDiff("d", DtpPagto.Value, DtpEntrada.Value) < 0 Then
            MsgBox "A data de Pagamento é posterior a data de entrada !", vbCritical, "ATENÇÃO"
            DtpPagto.SetFocus
            Exit Sub
        End If
    End If
End Sub

Private Sub MskPcr_GotFocus()
    Call subSelecionaMSK(MskPcr)
End Sub

Private Sub MskPcr_LostFocus()
    MskPcr.PromptInclude = False
    If MskPcr.Text <> "" Then
        If Len(MskPcr.Text) <> Len(pPCRmascara) And pPCRnivel = 1 Then
            MskPcr.Text = funFormataCCusto(MskPcr.Text)
        End If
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

'Private Sub MskPcr2_GotFocus()
'    Call subSelecionaMSK(MskPcr2)
'End Sub
'
'Private Sub MskPcr2_LostFocus()
'    MskPcr2.PromptInclude = False
'    If MskPcr2.Text <> "" Then
'        If Len(MskPcr2.Text) <> Len(pPCRmascara) And pPCRnivel = 1 Then
'            MskPcr2.Text = funFormataCCusto(MskPcr2.Text)
'        End If
'        MskPcr2.Mask = pPCRmascara
'        MskPcr2.PromptInclude = True
'        CboPcr2.BoundText = MskPcr2.Text
'        If CboPcr2.Text = "" Then
'            MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
'            If MskPcr2.Visible = True Then MskPcr2.SetFocus
'        End If
'    End If
'    MskPcr2.PromptInclude = True
'End Sub

Private Sub TDBGrid1_SelChange(Cancel As Integer)
'Rotina para somar um conjunto de campos selecionados de uma coluna

Dim XLD_TOTALSELECAO As Variant
    Dim i As Integer

    i = 0

    XLD_TOTALSELECAO = 0

    If TDBGrid1.SelRange Then
        If TDBGrid1.SelStartCol = TDBGrid1.SelEndCol And (TDBGrid1.SelEndCol = 4) Then

            For i = 0 To TDBGrid1.SelBookmarks.Count - 1 Step 1

                If (TDBGrid1.Columns(TDBGrid1.SelEndCol).CellValue(TDBGrid1.SelBookmarks(i))) <> "" Then
                    XLD_TOTALSELECAO = XLD_TOTALSELECAO + (TDBGrid1.Columns(TDBGrid1.SelEndCol).CellValue(TDBGrid1.SelBookmarks(i)))
                End If
            Next

            MsgBox "Total selecionado: R$ " & Format(CStr(XLD_TOTALSELECAO), "0.00"), vbInformation, "Seleção"
        End If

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

Private Sub TxtVlDespesa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub TxtVlDespesa_LostFocus()
    If IsNumeric(TxtVlDespesa.Text) Then
        TxtVlDespesa.Text = Format$(TxtVlDespesa.Text, "##,##0.00")
    Else
        TxtVlDespesa.Text = ""
    End If
End Sub

Private Sub TxtVlRestDev_KeyPress(KeyAscii As Integer)
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub TxtVlRestDev_LostFocus()
    If IsNumeric(TxtVlRestDev.Text) Then
        TxtVlRestDev.Text = Format$(TxtVlRestDev.Text, "##,##0.00")
    Else
        TxtVlRestDev.Text = ""
    End If
End Sub

Private Sub PreparaInsercaoDistribuicao()
    
    TxtPercDistribuicao.Text = ""
    If XTipoLancamento = "P" Then
    
        If TxtVlDespesa.Text <> "" Then
            If LblValorTotalDistrib.Caption = "" Then
                LblValorTotalDistrib.Caption = "0"
            End If
            TxtVldistribuicao.Text = Format(CStr(CDbl(TxtVlDespesa.Text) - CDbl(LblValorTotalDistrib.Caption)), "standard")
            Call TxtVldistribuicao_LostFocus
        End If
        
    Else
            
        If TxtVlRestDev.Text <> "" Then
            If LblValorTotalDistribRest.Caption = "" Then
                LblValorTotalDistribRest.Caption = "0"
            End If
            TxtVldistribuicao.Text = Format(CStr(CDbl(TxtVlRestDev.Text) - CDbl(LblValorTotalDistribRest.Caption)), "standard")
            Call TxtVldistribuicao_LostFocus
        End If
        
    End If
    
    MskPcr.Mask = ""
    MskPcr.Text = ""
    MskPcr.Mask = pPCRmascara
    CboPcr.Text = ""
    Mskconta.Mask = ""
    Mskconta.Text = ""
    CboPlanoContas.Text = ""
   
End Sub

Private Sub PreparaInsercaoDistribuicaoRest()
    
    TxtPercDistribuicao.Text = ""
    If TxtVlRestDev.Text <> "" Then
        If LblValorTotalDistribRest.Caption = "" Then
            LblValorTotalDistribRest.Caption = "0"
        End If
        TxtVldistribuicao.Text = Format(CStr(CDbl(TxtVlRestDev.Text) - CDbl(LblValorTotalDistribRest.Caption)), "standard")
        Call TxtVldistribuicao_LostFocus
    End If
    MskPcr.Mask = ""
    MskPcr.Text = ""
    MskPcr.Mask = pPCRmascara
    CboPcr.Text = ""
    Mskconta.Mask = ""
    Mskconta.Text = ""
    CboPlanoContas.Text = ""
   
End Sub

Private Sub TxtVldistribuicao_LostFocus()
    
    If XTipoLancamento = "P" Then
        
        If TxtVldistribuicao.Text <> "" Then
            If TxtVlDespesa.Text <> "" Then
                TxtPercDistribuicao.Text = ((CDbl(TxtVldistribuicao.Text) / CDbl(TxtVlDespesa.Text)) * 100)
            Else
                MsgBox ("Informe o valor da despesa!")
                TxtVldistribuicao.Text = Empty
            End If
        End If
    
    Else
    
        If TxtVlRestDev.Text <> "" Then
            TxtPercDistribuicao.Text = ((CDbl(TxtVldistribuicao.Text) / CDbl(TxtVlRestDev.Text)) * 100)
        End If
        
    End If

End Sub

Private Sub TxtVldistribuicao_GotFocus()
    Call subSelecionaTXT(TxtVldistribuicao)
End Sub


Sub DesabilitaBotoesDistribuicao()

    CmdInsereDistribuicao.Enabled = False
    CmdRemoverDistribuicao.Enabled = False
    CmdAlteraDistribuicao.Enabled = False
    
End Sub
                                                        
Sub HabilitaBotoesDistribuicao()

    CmdInsereDistribuicao.Enabled = True
    CmdRemoverDistribuicao.Enabled = True
    CmdAlteraDistribuicao.Enabled = True
    
End Sub


Private Sub Verifica_DataEmissao()
    
    If pVinculaCrCc = True Then
        CboPlanoContas.Enabled = True
        If (DtpEmissao) >= CDate(Data_VinculoCRCC) Then
            If CboPcr.Text <> "" Then
                DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
                
                If EntSaida = "E" Then
                    subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCVinculadaCombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' and (plco_tx_recdesp= 'R' or plco_tx_recdesp= 'G') and cere_cd_Pcr = " & DatPcr.Recordset.Fields("cere_cd_Pcr") & " ORDER BY plco_tx_desccontabil", Estatico
                Else
                    subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCVinculadaCombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' and (plco_tx_recdesp= 'D' or plco_tx_recdesp= 'G') and cere_cd_Pcr = " & DatPcr.Recordset.Fields("cere_cd_Pcr") & " ORDER BY plco_tx_desccontabil", Estatico
                End If
                
                If (Mskconta.Text <> "") Then
                    DatConta.Recordset.Find ("plco_cd_CodReduzido = " & Mskconta.Text)
                    
                    If DatConta.Recordset.EOF Then
                        Mskconta.Mask = ""
                        Mskconta.Text = ""
                        CboPlanoContas.Text = ""
                    End If
                End If
            End If
        End If
        
        CboPlanoContas.Enabled = True
    End If
    
End Sub

Function ChecarCamposDistribuicao() As Boolean
    ChecarCamposDistribuicao = True
    
     If FunObrigatorioTXT(TxtVldistribuicao, "O preenchimento do campo Valor é obrigatório.") Then Exit Function
     If FunObrigatorioCBO(CboPcr, "O preenchimento do campo Centro Custo é obrigatório.") Then Exit Function
     If FunObrigatorioMSK(Mskconta, "O preenchimento do campo Conta Contábil é obrigatório.") Then Exit Function
    
    ChecarCamposDistribuicao = False
    
End Function


Function FunVerificaClassEmprObr(CentroCusto As String, CContabil As String, Empresa As Integer) As String
'Criação da Função em 09/06/08 - Patrícia
'Função que realiza a verificação da classificação "Empreendimento\Obra" dos Centros de Custos e Contas Contábeis
'Só serão aceitos CRs e Contas Contábeis com a mesma Classificação "Empreendimento\Obra" ou Classificação Nula.

    Dim ResEmpObr As Object
    Dim Sql As String
    Dim Desc_CREmpObr As String
    Dim Desc_CCEmpObr As String
    Dim Mensagen As String

    '******** Início Rotina de Classificação "Empreendimento\Obra"
    Mensagen = ""
    If (DtpEmissao) >= CDate(Data_EmpObr) Then
        Sql = "SELECT * FROM CentroResultados WHERE cere_cd_Pcr= " & CentroCusto & " and empr_cd_Empresa= " & Str(Empresa)
        SubQOpenRecordset ResEmpObr, Sql, "Estatico"
        If Not (ResEmpObr.BOF And ResEmpObr.EOF) Then
            XCLASSE_CENTROCUSTO = RTrim(LTrim(FunNulo(ResEmpObr!cere_tx_EmpObr)))
            If XCLASSE_CENTROCUSTO = "E" Then
                        Desc_CREmpObr = "Empreendimento"
            ElseIf XCLASSE_CENTROCUSTO = "O" Then
                        Desc_CREmpObr = "Obra"
           End If
        End If
        ResEmpObr.Close
        Sql = "SELECT * FROM PlanoContas WHERE plco_cd_CodReduzido= '" & CContabil & "'" & " and empr_cd_Empresa= " & Str(Empresa)
        SubQOpenRecordset ResEmpObr, Sql, "Estatico"
        If Not (ResEmpObr.BOF And ResEmpObr.EOF) Then
                If Trim(FunNulo(ResEmpObr!plco_tx_EmpObr)) = "E" Then
                    Desc_CCEmpObr = "Empreendimento"
                ElseIf Trim(FunNulo(ResEmpObr!plco_tx_EmpObr)) = "O" Then
                    Desc_CCEmpObr = "Obra"
                    Else
                        Desc_CCEmpObr = "Sem Classificação"
                End If

                If XCLASSE_CENTROCUSTO = "E" Or XCLASSE_CENTROCUSTO = "O" Then 'Se o CR estiver classificado, só poderá informar conta com a mesma classificação ou classificação = Nullo
                    If Trim(FunNulo(ResEmpObr!plco_tx_EmpObr)) = "E" Or Trim(FunNulo(ResEmpObr!plco_tx_EmpObr)) = "O" Then
                        If Trim(FunNulo(ResEmpObr!plco_tx_EmpObr)) <> XCLASSE_CENTROCUSTO Then
                            Mensagen = "O Centro de Custo é do tipo " & Desc_CREmpObr & " e a Conta Contábil é do tipo " & Desc_CCEmpObr & "!"
                        End If
                    End If
                End If
        End If
        ResEmpObr.Close
    End If
'******** Fim Rotina de Classificação "Empreendimento\Obra"
  FunVerificaClassEmprObr = Mensagen
End Function

Function ExisteDistribuicao(Numchaves As Byte, coluna As Variant, VALOR As Variant, Vetor As XArray, Grid As TDBGrid) As Boolean
    Dim Cont As Integer, Achou As Boolean
    Dim X As Integer, Y As Integer
    
    'Verifica se o registro está cadastrado no vetor
    
    ExisteDistribuicao = False
    
    While X <= Vetor.UpperBound(1)
        If Vetor(X, coluna(0)) = CStr(VALOR(0)) Then
            If Numchaves = 1 Then
                ExisteDistribuicao = True
                X = Vetor.UpperBound(1)
            Else
                Achou = True
                Y = 1
                While Achou And Y <= Numchaves - 1
                    'If coluna(Y) <> Valor(Y) Then
                    If Vetor(X, coluna(Y)) <> CStr(VALOR(Y)) Then
                        Achou = False
                    End If
                    Y = Y + 1
                Wend
                If Achou Then
                    ExisteDistribuicao = True
                    X = Vetor.UpperBound(1)
                End If
            End If
        End If
        X = X + 1
    Wend
End Function


Private Sub CmdAlteraDistribuicao_Click()
    
    TDBGrid2.Enabled = False
    
    PanDistribuicao.Visible = True
    PanDistribuicao.Enabled = True
    XDistribuicao = "A"

    If IsNull(TDBGrid2.Columns(1).Text) = False And TDBGrid2.Columns(1).Text <> "" Then
        MskPcr.Text = TDBGrid2.Columns(1).Text & Space(Len(pPCRmascara) - Len(TDBGrid2.Columns(1).Text))
    End If
         
    Mskconta.Text = TDBGrid2.Columns(3).Text
    CboPlanoContas.BoundText = Mskconta.Text
    CboPcr.BoundText = MskPcr.Text
    XPcr = CboPcr.BoundText
    
    Verifica_DataEmissao
    xcc = Mskconta.Text
    
    If IsNull(TDBGrid2.Columns(4).Text) = False And TDBGrid2.Columns(4).Text <> "" Then
        TxtVldistribuicao.Text = Format(CDbl(TDBGrid2.Columns(4).Text), "standard")
    End If
    
    If IsNull(TDBGrid2.Columns(7).Text) = False And TDBGrid2.Columns(7).Text <> "" Then
        TxtPercDistribuicao.Text = Mid(TDBGrid2.Columns(7).Text, 1, (Len(TDBGrid2.Columns(7).Text) - 1))
    End If

    CboIdentificador.BoundText = TDBGrid2.Columns(8).Text
    CboIdentificador.Text = TDBGrid2.Columns(9).Text
    
    DesabilitaBotoesDistribuicao
    cmdGravar.Enabled = False
    
    If MskPcr.Enabled = True Then MskPcr.SetFocus
    
    Exit Sub
    
End Sub

Private Sub CmdRemoverDistribuicao_Click()
       
    DesabilitaBotoesDistribuicao
   
    TDBGrid2.Enabled = False
   
    If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
        subRemoveRegistroVetor Vetor3, TDBGrid2
    End If

    If Vetor3(0, 0) <> Empty Then
        HabilitaBotoesDistribuicao
        LblValorTotalDistrib.Caption = funSomaColuna(Vetor3, 4)
        ValorTotalDistribuicao = CDbl(LblValorTotalDistrib.Caption)
    Else
        LblValorTotalDistrib.Caption = ""
        ValorTotalDistribuicao = 0
        CmdInsereDistribuicao.Enabled = True
        TDBGrid2.Delete
        Vetor3.ReDim 0, 0, 0, 11
        
        subLimpaVetor Vetor3, TDBGrid2
    End If
   
    TDBGrid2.Enabled = True
 
    Exit Sub

End Sub

Private Sub TxtPercDistribuicao_GotFocus()
    Call subSelecionaTXT(TxtPercDistribuicao)
End Sub


Private Sub TxtPercDistribuicao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
    If KeyAscii = vbKeyReturn Then Exit Sub
    If KeyAscii = vbKeyBack Then Exit Sub
    If Len(TxtPercDistribuicao.Text) >= 7 Then
        KeyAscii = 0
        TxtPercDistribuicao.Text = Left$(TxtPercDistribuicao.Text, 7)
    End If

End Sub

Private Sub TxtPercDistribuicao_LostFocus()
    If TxtPercDistribuicao.Text <> "" And TxtVlDespesa.Text <> "" Then
        TxtVldistribuicao.Text = Format$(((CDbl(TxtVlDespesa.Text) * CDbl(TxtPercDistribuicao.Text)) / 100), "##,##0.00")
    End If
End Sub



Function CarregarDistribuicaoPorItem(Vetor As XArray, VetorDestino As XArray, item As Integer)
    Dim row As Long, Col As Long
    Dim VetorDistribuicao As New XArray
    Dim Cont As Integer
    Dim X As Integer
    
    Cont = 0
    
    VetorDestino.ReDim 0, 0, 0, TDBGrid2.Columns.Count - 1
    VetorDestino.Clear

    For row = Vetor.LowerBound(1) To Vetor.UpperBound(1)
        If Vetor(row, 10) = item Then
           
            If VetorDestino.UpperBound(1) <> 0 Or VetorDestino(0, 0) <> Empty Then
                VetorDestino.Insert 1, VetorDestino.UpperBound(1) + 1
            End If
            Cont = VetorDestino.UpperBound(1)
            For X = 0 To TDBGrid2.Columns.Count - 1
                subSetaVal VetorDestino, Cont, X, FunNulo(Vetor(row, X))
            Next

           
        End If
    Next row
    
End Function


Function IndiceVetorItemDistribuicao(Vetor As XArray, indiceGridDistribuicao, item As Integer) As Integer
    Dim row As Long
    Dim Col As Long
    Dim indiceRegistroPesquisa As Integer
    
    IndiceVetorItemDistribuicao = 0
    indiceRegistroPesquisa = 0
    
    For row = Vetor.LowerBound(1) To Vetor.UpperBound(1)
        If Vetor(row, 10) = item Then
            indiceRegistroPesquisa = indiceRegistroPesquisa + 1
            If (indiceRegistroPesquisa - 1) = indiceGridDistribuicao Then
                IndiceVetorItemDistribuicao = row
            End If
        End If
    Next row
    
End Function


Private Sub AtualizarGridDistribuicao()

    'Buscas as distribuições por item de despesa para alimentar o grid
    CarregarDistribuicaoPorItem Vetor3, VetorDistribuicaoItem, CInt(TxtItemDespesa.Text)

    TDBGrid2.Array = VetorDistribuicaoItem
    TDBGrid2.ReBind
    TDBGrid2.Enabled = True
    
    If Vetor3(0, 0) <> Empty Then
       LblValorTotalDistrib.Caption = SomaDistribuicaoItem(Vetor3, 4, CInt(TxtItemDespesa.Text))
       ValorTotalDistribuicao = CDbl(LblValorTotalDistrib.Caption)
    Else
        LblValorTotalDistrib.Caption = ""
        ValorTotalDistribuicao = 0
        CmdInsereDistribuicao.Enabled = True
    End If
    
End Sub


Private Sub AtualizarGridDistribuicaoRes()

    TDBGrid3.Array = Vetor4
    TDBGrid3.ReBind
    TDBGrid3.Enabled = True
    
    If Vetor4(0, 0) <> Empty Then
       LblValorTotalDistribRest.Caption = funSomaColuna(Vetor4, 4)
       ValorTotalDistribuicao = CDbl(LblValorTotalDistribRest.Caption)
    Else
        LblValorTotalDistribRest.Caption = ""
        ValorTotalDistribuicao = 0
        CmdInsereDistribuicaoRest.Enabled = True
    End If
    
End Sub

'Calcula a soma dos valores de uma determinada coluna do vetor
Function SomaDistribuicaoItem(Vetor As XArray, coluna As Byte, item As Integer) As String
    Dim row As Long, Col As Long
    Dim Acumulador As Double
        
    Acumulador = 0
    For row = Vetor.LowerBound(1) To Vetor.UpperBound(1)
        If IsNumeric(Vetor(row, coluna)) And Vetor(row, 10) = item Then
            Acumulador = Acumulador + CDbl(Vetor(row, coluna))
        End If
    Next row
    
    SomaDistribuicaoItem = Format$(Acumulador, "standard")
    
End Function
