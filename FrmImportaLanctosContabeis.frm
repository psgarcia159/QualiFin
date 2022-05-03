VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Begin VB.Form FrmImportaLanctosContabeis 
   Caption         =   "Importar Lançamentos Contábeis da Folha de Pagamento"
   ClientHeight    =   8595
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   8430
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8595
   ScaleWidth      =   8430
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox TxtLanctos 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   800
      TabIndex        =   32
      Text            =   "0"
      Top             =   8100
      Width           =   735
   End
   Begin VB.TextBox TxtTotalCR 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   4600
      TabIndex        =   28
      Text            =   "0,00"
      Top             =   8100
      Width           =   1500
   End
   Begin VB.TextBox TxtTotalDB 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   2300
      TabIndex        =   27
      Text            =   "0,00"
      Top             =   8100
      Width           =   1500
   End
   Begin VB.CommandButton CmdGravar 
      Caption         =   "&Gravar"
      Enabled         =   0   'False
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
      Left            =   6240
      TabIndex        =   24
      Top             =   8040
      Width           =   900
   End
   Begin VB.CommandButton CmdSair 
      Caption         =   "&Sair"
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
      Left            =   7320
      TabIndex        =   23
      Top             =   8040
      Width           =   900
   End
   Begin TrueDBGrid70.TDBGrid TDBGrid1 
      Height          =   4455
      Left            =   240
      TabIndex        =   22
      Top             =   3360
      Width           =   7935
      _ExtentX        =   13996
      _ExtentY        =   7858
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Data"
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Conta DB"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Conta CR"
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Valor  "
      Columns(3).DataField=   ""
      Columns(3).NumberFormat=   "Standard"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "  Histórico"
      Columns(4).DataField=   ""
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Lote"
      Columns(5).DataField=   ""
      Columns(5).NumberFormat=   "General Number"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Empresa"
      Columns(6).DataField=   ""
      Columns(6).NumberFormat=   "General Number"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "C. Custo DB"
      Columns(7).DataField=   ""
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "C. Custo CR"
      Columns(8).DataField=   ""
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   9
      Splits(0)._UserFlags=   0
      Splits(0).RecordSelectorWidth=   953
      Splits(0).DividerColor=   15790320
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=9"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=1"
      Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(6)=   "Column(1).Width=2725"
      Splits(0)._ColumnProps(7)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(8)=   "Column(1)._WidthInPix=2646"
      Splits(0)._ColumnProps(9)=   "Column(1)._ColStyle=1"
      Splits(0)._ColumnProps(10)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(11)=   "Column(2).Width=2725"
      Splits(0)._ColumnProps(12)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(13)=   "Column(2)._WidthInPix=2646"
      Splits(0)._ColumnProps(14)=   "Column(2)._ColStyle=1"
      Splits(0)._ColumnProps(15)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(16)=   "Column(3).Width=2725"
      Splits(0)._ColumnProps(17)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(18)=   "Column(3)._WidthInPix=2646"
      Splits(0)._ColumnProps(19)=   "Column(3)._ColStyle=2"
      Splits(0)._ColumnProps(20)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(21)=   "Column(4).Width=2725"
      Splits(0)._ColumnProps(22)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(23)=   "Column(4)._WidthInPix=2646"
      Splits(0)._ColumnProps(24)=   "Column(4)._ColStyle=0"
      Splits(0)._ColumnProps(25)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(26)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(27)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(28)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(29)=   "Column(5)._ColStyle=1"
      Splits(0)._ColumnProps(30)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(31)=   "Column(6).Width=2725"
      Splits(0)._ColumnProps(32)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(33)=   "Column(6)._WidthInPix=2646"
      Splits(0)._ColumnProps(34)=   "Column(6)._ColStyle=1"
      Splits(0)._ColumnProps(35)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(36)=   "Column(7).Width=2725"
      Splits(0)._ColumnProps(37)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(38)=   "Column(7)._WidthInPix=2646"
      Splits(0)._ColumnProps(39)=   "Column(7)._ColStyle=1"
      Splits(0)._ColumnProps(40)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(41)=   "Column(8).Width=2725"
      Splits(0)._ColumnProps(42)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(43)=   "Column(8)._WidthInPix=2646"
      Splits(0)._ColumnProps(44)=   "Column(8)._ColStyle=1"
      Splits(0)._ColumnProps(45)=   "Column(8).Order=9"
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
      HeadLines       =   1
      FootLines       =   1
      Caption         =   "Conferência da planilha"
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   15790320
      RowDividerColor =   15790320
      RowSubDividerColor=   15790320
      DirectionAfterEnter=   1
      MaxRows         =   250000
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
      _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1"
      _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
      _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
      _StyleDefs(27)  =   "Splits(0).FooterStyle:id=15,.parent=3"
      _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
      _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
      _StyleDefs(30)  =   "Splits(0).EditorStyle:id=17,.parent=7"
      _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
      _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
      _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
      _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
      _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.alignment=2"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=32,.parent=13,.alignment=2"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=46,.parent=13,.alignment=2"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=50,.parent=13,.alignment=1"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=14"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=54,.parent=13,.alignment=0"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=51,.parent=14"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=52,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=53,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=58,.parent=13,.alignment=2"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=55,.parent=14"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=56,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=57,.parent=17"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=62,.parent=13,.alignment=2"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=59,.parent=14"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=60,.parent=15"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=61,.parent=17"
      _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=66,.parent=13,.alignment=2"
      _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=63,.parent=14"
      _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=64,.parent=15"
      _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=65,.parent=17"
      _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=70,.parent=13,.alignment=2"
      _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=67,.parent=14"
      _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=68,.parent=15"
      _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=69,.parent=17"
      _StyleDefs(72)  =   "Named:id=33:Normal"
      _StyleDefs(73)  =   ":id=33,.parent=0"
      _StyleDefs(74)  =   "Named:id=34:Heading"
      _StyleDefs(75)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(76)  =   ":id=34,.wraptext=-1"
      _StyleDefs(77)  =   "Named:id=35:Footing"
      _StyleDefs(78)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(79)  =   "Named:id=36:Selected"
      _StyleDefs(80)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(81)  =   "Named:id=37:Caption"
      _StyleDefs(82)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(83)  =   "Named:id=38:HighlightRow"
      _StyleDefs(84)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(85)  =   "Named:id=39:EvenRow"
      _StyleDefs(86)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(87)  =   "Named:id=40:OddRow"
      _StyleDefs(88)  =   ":id=40,.parent=33"
      _StyleDefs(89)  =   "Named:id=41:RecordSelector"
      _StyleDefs(90)  =   ":id=41,.parent=34"
      _StyleDefs(91)  =   "Named:id=42:FilterBar"
      _StyleDefs(92)  =   ":id=42,.parent=33"
   End
   Begin VB.TextBox TxtArquivo 
      Enabled         =   0   'False
      Height          =   375
      Left            =   900
      TabIndex        =   1
      Top             =   240
      Width           =   6100
   End
   Begin VB.CommandButton CmdProcurar 
      Caption         =   "&Procurar..."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7080
      TabIndex        =   0
      Top             =   240
      Width           =   1100
   End
   Begin VB.Frame FrameColunas 
      Caption         =   "Definição das colunas na planilha:"
      Height          =   2295
      Left            =   240
      TabIndex        =   3
      Top             =   840
      Width           =   7935
      Begin VB.CheckBox ChkCabecalho 
         Caption         =   "Planilha contém linha de cabeçalho"
         Height          =   300
         Left            =   1440
         TabIndex        =   30
         Top             =   1800
         Value           =   1  'Checked
         Width           =   3015
      End
      Begin VB.CommandButton CmdImportar 
         Caption         =   "&Importar"
         Enabled         =   0   'False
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
         Left            =   6240
         TabIndex        =   29
         Top             =   1800
         Width           =   1100
      End
      Begin VB.TextBox TxtCCCR 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   6360
         MaxLength       =   1
         TabIndex        =   20
         Text            =   "I"
         Top             =   1320
         Width           =   975
      End
      Begin VB.TextBox TxtCCDB 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   6360
         MaxLength       =   1
         TabIndex        =   18
         Text            =   "H"
         Top             =   840
         Width           =   975
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   6360
         MaxLength       =   1
         TabIndex        =   16
         Text            =   "G"
         Top             =   400
         Width           =   975
      End
      Begin VB.TextBox TxtLote 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   3840
         MaxLength       =   1
         TabIndex        =   14
         Text            =   "F"
         Top             =   1320
         Width           =   975
      End
      Begin VB.TextBox TxtHistorico 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   3840
         MaxLength       =   1
         TabIndex        =   12
         Text            =   "E"
         Top             =   840
         Width           =   975
      End
      Begin VB.TextBox TxtValor 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   3840
         MaxLength       =   1
         TabIndex        =   10
         Text            =   "D"
         Top             =   400
         Width           =   975
      End
      Begin VB.TextBox TxtCtaCR 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1440
         MaxLength       =   1
         TabIndex        =   8
         Text            =   "C"
         Top             =   1320
         Width           =   975
      End
      Begin VB.TextBox TxtCtaDB 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1440
         MaxLength       =   1
         TabIndex        =   6
         Text            =   "B"
         Top             =   840
         Width           =   975
      End
      Begin VB.TextBox TxtData 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1440
         MaxLength       =   1
         TabIndex        =   4
         Text            =   "A"
         Top             =   400
         Width           =   975
      End
      Begin VB.Label LblCCCR 
         Alignment       =   1  'Right Justify
         Caption         =   "C. Custo CR:"
         Height          =   255
         Left            =   5040
         TabIndex        =   21
         Top             =   1320
         Width           =   1215
      End
      Begin VB.Label LblCCDB 
         Alignment       =   1  'Right Justify
         Caption         =   "C. Custo DB:"
         Height          =   255
         Left            =   5040
         TabIndex        =   19
         Top             =   840
         Width           =   1215
      End
      Begin VB.Label LblEmpresa 
         Alignment       =   1  'Right Justify
         Caption         =   "Empresa:"
         Height          =   255
         Left            =   5040
         TabIndex        =   17
         Top             =   405
         Width           =   1215
      End
      Begin VB.Label LblLote 
         Alignment       =   1  'Right Justify
         Caption         =   "Lote:"
         Height          =   255
         Left            =   2520
         TabIndex        =   15
         Top             =   1320
         Width           =   1215
      End
      Begin VB.Label LblHistorico 
         Alignment       =   1  'Right Justify
         Caption         =   "Historico:"
         Height          =   255
         Left            =   2520
         TabIndex        =   13
         Top             =   840
         Width           =   1215
      End
      Begin VB.Label LblValor 
         Alignment       =   1  'Right Justify
         Caption         =   "Valor:"
         Height          =   255
         Left            =   2520
         TabIndex        =   11
         Top             =   405
         Width           =   1215
      End
      Begin VB.Label LblCtaCR 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Crédito:"
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   1320
         Width           =   1215
      End
      Begin VB.Label LblCtaDB 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Débito:"
         Height          =   255
         Left            =   120
         TabIndex        =   7
         Top             =   840
         Width           =   1215
      End
      Begin VB.Label LblData 
         Alignment       =   1  'Right Justify
         Caption         =   "Data:"
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   400
         Width           =   1215
      End
   End
   Begin MSComDlg.CommonDialog dlgArquivo 
      Left            =   3240
      Top             =   8520
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label LblLanctos 
      Caption         =   "Lanc.:"
      Height          =   255
      Left            =   240
      TabIndex        =   31
      Top             =   8145
      Width           =   500
   End
   Begin VB.Label LblTotalCR 
      Alignment       =   1  'Right Justify
      Caption         =   "Créditos:"
      Height          =   255
      Left            =   3800
      TabIndex        =   26
      Top             =   8145
      Width           =   735
   End
   Begin VB.Label LblTotalDB 
      Alignment       =   1  'Right Justify
      Caption         =   "Débitos:"
      Height          =   255
      Left            =   1500
      TabIndex        =   25
      Top             =   8145
      Width           =   735
   End
   Begin VB.Label LblArquivo 
      Caption         =   "Arquivo:"
      Height          =   255
      Left            =   240
      TabIndex        =   2
      Top             =   300
      Width           =   615
   End
End
Attribute VB_Name = "FrmImportaLanctosContabeis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'
' - Declaração/Dimensionamento de objetos utilizados na integração
' -------------------------------------------------------------------------
Dim XLT_COL(8)          As String       ' Array com os labels das colunas da planilha
Dim XLO_ARRAY           As New XArray   ' Array dinâmico para montagem do Grid
Dim XLT_TIPO_ARQUVIO    As String       ' Tipo de arquivo utilizado na entrada (XLS, CSV/TXT)
Dim XLI_LOTE_DEFAULT    As Integer      ' Número de lote pré-definido

Option Explicit

'
' - São permitidas somente as colunas com label de A a Z
' --------------------------------------------------------
Private Function FunValidaColuna(coluna As String) As Boolean

    Dim IsOk            As Boolean
    
    If coluna <> "" Then
        IsOk = coluna Like "[A-Z]"
    Else
        IsOk = False
    End If
    
    If Not IsOk Then
        MsgBox "São válidas somente as colunas com label de A a Z.", vbCritical + vbOKOnly, "ATENÇÃO"
    End If
    
    FunValidaColuna = IsOk
    
End Function

'
' - Valida o array de colunas (não podem haver colunas iguais)
' --------------------------------------------------------
Private Function FunValidaArrayColunas() As Boolean

    Dim I               As Integer
    Dim J               As Integer
        
    For I = 1 To 8
        For J = 0 To I - 1
            If XLT_COL(I) = XLT_COL(J) Then
                FunValidaArrayColunas = False
                MsgBox "Não pode haver duas ou mais colunas com o mesmo label.", vbCritical + vbOKOnly, "ATENÇÃO"
                Exit Function
            End If
        Next J
    Next I
    
    FunValidaArrayColunas = True
    
End Function

'
' - Retorna o código da conta ou NULL
' -----------------------------------------------------------------------------
Private Function FunGetCdConta(Empresa As Integer, Conta As String) As String

    Dim XLT_SQL                 As String
    Dim XLO_RS                  As ADODB.Recordset
    
    FunGetCdConta = "NULL"
    
    If (Empresa <> 0 And Trim(Conta) <> "") Then
        
        XLT_SQL = "SELECT plco_cd_Conta" & _
                  "  FROM PlanoContas" & _
                  " WHERE empr_cd_empresa      = " & Empresa & _
                  "   AND (plco_cd_CodReduzido = '" & Conta & "'" & _
                  "    OR  plco_cd_Estruturado = '" & Conta & "')"
    
        SubQOpenRecordset XLO_RS, XLT_SQL, Estatico
    
        If Not XLO_RS.EOF Then
            FunGetCdConta = "'" & XLO_RS!plco_cd_Conta & "'"
        End If
        
        XLO_RS.Close
    
    End If
    
End Function

'
' - Retorna o código do Centro de Custo ou NULL
' -----------------------------------------------------------------------------
Private Function FunGetCdPcr(Empresa As Integer, Pcr As String) As String

    Dim XLT_SQL                 As String
    Dim XLO_RS                  As ADODB.Recordset
    
    FunGetCdPcr = "NULL"
    
    If (Empresa <> 0 And Trim(Pcr) <> "") Then
        
        XLT_SQL = "SELECT cere_cd_Pcr" & _
                  "  FROM CentroResultados" & _
                  " WHERE empr_cd_empresa      = " & Empresa & _
                  "   AND (cere_cd_EstrutSM    = '" & Pcr & "'" & _
                  "    OR  cere_cd_Estruturado = '" & Pcr & "')"
    
        SubQOpenRecordset XLO_RS, XLT_SQL, Estatico
    
        If Not XLO_RS.EOF Then
            FunGetCdPcr = "'" & XLO_RS!cere_cd_Pcr & "'"
        End If
    
        XLO_RS.Close
    
    End If
    
End Function

Private Sub cmdGravar_Click()

    Dim XLT_SQL                 As String
    Dim XLO_RS                  As ADODB.Recordset

    Dim XLI_EMPRESA             As Integer
    Dim XLI_LOTE                As Integer
    Dim XLD_DATA                As Date
    Dim I                       As Integer
    Dim J                       As Integer
    Dim K                       As Integer
    
    On Error GoTo TrataErro
    
    Me.MousePointer = vbHourglass

    CmdGravar.Enabled = False

    '
    ' - Inicializa campos para pesquisa com os dados da 1ª linha da planilha
    '
    '  - Definição das colunas em  XLO_ARRAY:
    '    XLO_ARRAY(X, 0) = Data
    '    XLO_ARRAY(X, 1) = Conta DB
    '    XLO_ARRAY(X, 2) = Conta CR
    '    XLO_ARRAY(X, 3) = Valor
    '    XLO_ARRAY(X, 4) = Histórico
    '    XLO_ARRAY(X, 5) = Lote
    '    XLO_ARRAY(X, 6) = Empresa
    '    XLO_ARRAY(X, 7) = Centro de Custo DB
    '    XLO_ARRAY(X, 8) = Centro de Custo CR
    ' -------------------------------------------------------------------------
    XLD_DATA = XLO_ARRAY(0, 0)
'   XLI_LOTE = XLO_ARRAY(0, 5)      ' - Desconsiderar o Nº do lote informado na planilha
    XLI_LOTE = XLI_LOTE_DEFAULT     '   assumir o lote default (999) definido p/Luis Amorim em 19/04/2022
    
    ' - Converte o código de empresa vindo de RH (800)
    If XLO_ARRAY(0, 6) = 800 Then
        XLI_EMPRESA = 1
    Else
        XLI_EMPRESA = PCodEmpresa
    End If
        
    '
    ' - Verifica se existem Lançamentos para o lote informado na planilha
    ' -------------------------------------------------------------------------
    XLT_SQL = "SELECT Distinct(lanc_nr_Lote)" & _
              "  FROM Lancamentos" & _
              " WHERE lanc_dt_data    = " & FunNuloData(XLD_DATA, NomeSgbd) & _
              "   AND empr_cd_empresa = " & XLI_EMPRESA & _
              "   AND lanc_nr_Lote    = " & XLI_LOTE
              
    Debug.Print ("XLT_SQL = " & XLT_SQL)
              
    SubQOpenRecordset XLO_RS, XLT_SQL, Estatico
    
    If Not XLO_RS.EOF Then
        '
        ' - Existe lote com o número e data informados na planilha/default (999)
        ' ---------------------------------------------------------------------
        Dim res    As VbMsgBoxResult
        
        res = MsgBox("Já existe um lote '" & XLI_LOTE & "' para a empresa '" & XLI_EMPRESA & "' e data '" & XLD_DATA & "'! Deseja substituí-lo?", VbMsgBoxStyle.vbYesNo + vbQuestion, "Aviso")
        
        If (res = vbYes) Then
        
            MsgBox "O lote atual e seus respectivos lançamentos serão removidos, antes de inserir o novo lote!", VbMsgBoxStyle.vbInformation, "Aviso"
            
            '
            ' - Monta o SQL para remoção dos lançamentos e executa o comando
            ' -----------------------------------------------------------------
            XLT_SQL = "DELETE" & _
                      "  FROM Lancamentos" & _
                      " WHERE lanc_dt_data    = " & FunNuloData(XLD_DATA, NomeSgbd) & _
                      "   AND empr_cd_empresa = " & XLI_EMPRESA & _
                      "   AND lanc_nr_Lote    = " & XLI_LOTE
            
            Conexao.BeginTrans
            Conexao.Execute XLT_SQL
            Conexao.CommitTrans
            
            MsgBox "O lote foi removido!", VbMsgBoxStyle.vbInformation, "Aviso"
        
        Else
        
            MsgBox "A importação da planilha não será concluida, o lote atual permanecerá inalterado.", VbMsgBoxStyle.vbInformation, "Aviso"
            XLO_RS.Close
            Me.MousePointer = vbDefault
            Exit Sub
            
        End If

    End If
    
    XLO_RS.Close

    ' -------------------------------------------------------------------------
    ' - Inicio da operação, com a leitura do Array e gravação dos lançamentos
    ' -------------------------------------------------------------------------
    
    Conexao.BeginTrans
    
    For I = 0 To XLO_ARRAY.Count(1) - 1
        
        '
        ' - Converte o código de empresa vindo de RH (800)
        ' ---------------------------------------------------------------------
'        If XLO_ARRAY(I, 6) = 800 Then
'            XLI_EMPRESA = 1
'        Else
'            XLI_EMPRESA = PCodEmpresa
'        End If
        
        '
        ' - Montagem do comando INSERT na tabela  Lancamentos
        ' ---------------------------------------------------------------------
        XGT_SQL = "INSERT INTO Lancamentos (" & _
                  "  lanc_dt_data," & _
                  "  lanc_nr_Lote," & _
                  "  lanc_cd_Lanc," & _
                  "  empr_cd_empresa," & _
                  "  plco_cd_Debito," & _
                  "  cere_cd_PcrDebitar," & _
                  "  plco_cd_Credito," & _
                  "  cere_cd_PcrCreditar," & _
                  "  lanc_vl_valor," & _
                  "  lanc_tx_Historico," & _
                  "  lanc_tx_DescCustos," & _
                  "  iden_cd_Projeto," & _
                  "  lanc_cd_OrigemFin," & _
                  "  lanc_tx_Origem," & _
                  "  lanc_cd_Estoque," & _
                  "  lanc_cd_Patrimonio" & _
                  ") VALUES ("
        
        XGT_SQL = XGT_SQL & _
                  "  " & FunNuloData(XLO_ARRAY(I, 0), NomeSgbd) & "," & _
                  "  " & XLI_LOTE & "," & _
                  "  " & funDefinirCodigoLanc(XLO_ARRAY(I, 0), XLI_LOTE) & "," & _
                  "  " & CStr(XLI_EMPRESA) & "," & _
                  "  " & FunGetCdConta(XLI_EMPRESA, XLO_ARRAY(I, 1)) & "," & _
                  "  " & FunGetCdPcr(XLI_EMPRESA, XLO_ARRAY(I, 7)) & "," & _
                  "  " & FunGetCdConta(XLI_EMPRESA, XLO_ARRAY(I, 2)) & "," & _
                  "  " & FunGetCdPcr(XLI_EMPRESA, XLO_ARRAY(I, 8)) & "," & _
                  "  " & Replace(Replace(XLO_ARRAY(I, 3), ".", ""), ",", ".") & "," & _
                  "  '" & XLO_ARRAY(I, 4) & "'," & _
                  "  '" & XLO_ARRAY(I, 4) & "'," & _
                  "  NULL," & _
                  "  NULL," & _
                  "  NULL," & _
                  "  NULL," & _
                  "  NULL " & _
                  ")"

        Conexao.Execute XGT_SQL

    Next I
    
    Conexao.CommitTrans

    MsgBox "A importação da planilha foi concluida com sucesso.", VbMsgBoxStyle.vbInformation, "Aviso"

    Me.MousePointer = vbDefault
    
    Exit Sub

TrataErro:

    funTrataErros (ComMensagem)

End Sub

Private Sub cmdImportar_Click()

    Dim XLD_TOTAL_CR        As Double
    Dim XLD_TOTAL_DB        As Double
    Dim XLI_ROW_INI         As Integer
    Dim XLL_ROW_FIM         As Long
    Dim XLT_LABEL           As String
    Dim I                   As Integer
    Dim J                   As Integer
    Dim K                   As Integer

    'On Error GoTo TrataErro
    
    If Not FunValidaArrayColunas Then
        Exit Sub
    End If
    
    Me.MousePointer = vbHourglass
    
    CmdImportar.Enabled = False
    
    '
    ' - Inicializa variáveis
    ' -------------------------------------------------------------------------
    XLD_TOTAL_CR = 0
    XLD_TOTAL_DB = 0
    
    If ChkCabecalho.Value = 1 Then
        XLI_ROW_INI = 2
    Else
        XLI_ROW_INI = 1
    End If
    
    XLL_ROW_FIM = 0
    
    If XLT_TIPO_ARQUVIO = "xls" Then
        
        Dim XLO_XLAPP           As New Excel.Application
        Dim XLO_XLBOOK          As Excel.Workbook
        Dim XLO_XLSHEET         As Excel.Worksheet
        
        '
        ' - Abre o Workbook
        ' ---------------------------------------------------------------------
        Set XLO_XLBOOK = XLO_XLAPP.Workbooks.Open(TxtArquivo.Text)
        
        '
        ' - Atribui a primeira planilha ao objeto XLO_XLSHEET
        ' ---------------------------------------------------------------------
        Set XLO_XLSHEET = XLO_XLBOOK.Worksheets(1)
        
        '
        ' - Conta a quantidade de linhas usadas na planilha para dimensionar o
        '   array
        ' ---------------------------------------------------------------------
        For I = XLI_ROW_INI To XLO_XLSHEET.UsedRange.Rows.Count
            
            XLT_LABEL = XLT_COL(0) & I          ' Define label da coluna de data
            
            If XLO_XLSHEET.Range(XLT_LABEL).Value <> "" Then
                XLL_ROW_FIM = I
            Else
                Exit For
            End If
            
        Next I
        
        '
        ' - Redimensiona o Array que irá alimentar o Grid (row, col)
        ' ---------------------------------------------------------------------
        XLO_ARRAY.ReDim 0, (XLL_ROW_FIM - XLI_ROW_INI), 0, 8
        
        '
        ' - Percorre todas as Linhas (Loop externo)
        ' ---------------------------------------------------------------------
        For I = XLI_ROW_INI To XLL_ROW_FIM
        
            K = I - XLI_ROW_INI                     ' estabelece o indice referente à linha do array
            
            '
            ' - Percorre todas as colunas na linha (Loop interno)
            ' -----------------------------------------------------------------
            For J = 0 To 8
            
                XLT_LABEL = XLT_COL(J) & I          ' estabelece label da coluna
                XLO_ARRAY(K, J) = XLO_XLSHEET.Range(XLT_LABEL).Value
                            
                ' Acumula valores a DB e a CR
                If J = 3 Then
                    
                    If XLO_ARRAY(K, J - 2) <> "" Then
                        XLD_TOTAL_DB = XLD_TOTAL_DB + CDbl(XLO_ARRAY(K, J))
                    Else
                        XLD_TOTAL_CR = XLD_TOTAL_CR + CDbl(XLO_ARRAY(K, J))
                    End If
                    
                End If
                            
            Next J
                
        Next I
                    '
        ' - Fecha a planilha e libera o Excel
        ' -------------------------------------------------------------------------
        XLO_XLBOOK.Close True
        XLO_XLAPP.Application.Quit
        
        '
        ' - Libera o espaço de memória utilizado na interface
        ' -------------------------------------------------------------------------
        Set XLO_XLSHEET = Nothing
        Set XLO_XLBOOK = Nothing
        Set XLO_XLAPP = Nothing
  
    Else
    
        Dim XLT_LINHA                   As String
        Dim XLT_MATRIZ()                As Variant
        Dim XLT_PATTERN                 As String
        Dim l                           As Integer
        
        XLT_PATTERN = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
        
        '
        ' - Abre o Arquivo CSV/TXT para contar a quantidade de linhas p/redimensionar
        '   as matrizes XLT_MATRIZ e XLO_ARRAY
        ' -------------------------------------------------------------------------
        Open TxtArquivo.Text For Input As #1
                
        XLL_ROW_FIM = 0
        
        Do Until EOF(1)                                 ' Varre todas as linhas do Arquivo
            Line Input #1, XLT_LINHA                    ' Le os dados do arquivo, Linha a Linha
            XLL_ROW_FIM = XLL_ROW_FIM + 1
        Loop
        
        Close #1
        
        ReDim XLT_MATRIZ(0 To XLL_ROW_FIM - 1)
        
        '
        ' - Reabre o Arquivo CSV/TXT e carrega-o na matriz XLV_CSV
        ' -------------------------------------------------------------------------
        Open TxtArquivo.Text For Input As #1
                
        K = 0
        
        Do Until EOF(1)                                 ' Varre todas as linhas do Arquivo
            Line Input #1, XLT_LINHA                    ' Le os dados do arquivo, Linha a Linha
            If XLT_LINHA <> "" Then
                XLT_MATRIZ(K) = Split(XLT_LINHA, ";")   ' Joga os dados da Linha em uma matriz
                K = K + 1
            End If
        Loop
        
        Close #1
                
        '
        ' - Redimensiona o Array que irá alimentar o Grid (row, col)
        ' ---------------------------------------------------------------------
        XLO_ARRAY.ReDim 0, (XLL_ROW_FIM - XLI_ROW_INI), 0, 8
        
        '
        ' - Percorre todas as Linhas (Loop externo)
        ' ---------------------------------------------------------------------
        For I = XLI_ROW_INI To XLL_ROW_FIM
        
            K = I - XLI_ROW_INI                     ' estabelece o indice referente à linha do array
            
            '
            ' - Percorre todas as colunas na linha (Loop interno)
            ' -----------------------------------------------------------------
            For J = 0 To 8
            
                l = InStr(1, XLT_PATTERN, XLT_COL(J)) - 1
                                
                ' Formata a data, caso não venha formatada
                If J = 0 Then
                    If (Len(XLT_MATRIZ(K)(l)) <= 8 And InStr(1, XLT_MATRIZ(K)(l), "/") = 0) Then
                        XLO_ARRAY(K, J) = Format(XLT_MATRIZ(K)(l), "00\/00\/0000")
                    Else
                        XLO_ARRAY(K, J) = XLT_MATRIZ(K)(l)
                    End If
                Else
                    XLO_ARRAY(K, J) = XLT_MATRIZ(K)(l)
                End If
                            
                ' Acumula valores a DB e a CR
                If J = 3 Then
                    
                    If (XLO_ARRAY(K, J - 2) <> "" And XLO_ARRAY(K, J - 2) <> " ") Then
                        XLD_TOTAL_DB = XLD_TOTAL_DB + CDbl(XLO_ARRAY(K, J))
                    Else
                        XLD_TOTAL_CR = XLD_TOTAL_CR + CDbl(XLO_ARRAY(K, J))
                    End If
                    
                End If
                            
            Next J
                
        Next I
        
    End If
    
    '
    ' - Bind True DBGrid Control to this XArray instance and rebind
    ' -------------------------------------------------------------------------
    Set TDBGrid1.Array = XLO_ARRAY
    TDBGrid1.ReBind
    
    '
    ' - Atribui valores de totais formatados em uma String($)
    ' -------------------------------------------------------------------------
    TxtLanctos.Text = Format$((XLL_ROW_FIM - XLI_ROW_INI + 1), "###,##0")
    TxtTotalDB.Text = Format$(XLD_TOTAL_DB, "######,###,##0.00")
    TxtTotalCR.Text = Format$(XLD_TOTAL_CR, "######,###,##0.00")
    
    CmdGravar.Enabled = True

    Me.MousePointer = vbDefault
    
    Exit Sub

TrataErro:

    funTrataErros (ComMensagem)

End Sub

Private Sub CmdProcurar_Click()

    On Error GoTo TrataErro

    dlgArquivo.CancelError = False
    dlgArquivo.InitDir = "c:\"
    dlgArquivo.Filter = "Arquivos Excel (*.xls)|*.xls|Arquivos Texto (*.csv,*.txt)|*.csv;*.txt"
    dlgArquivo.ShowOpen
    
    If dlgArquivo.FileName = "" Then
        Exit Sub
    End If
    
    TxtArquivo.Text = dlgArquivo.FileName
    
    If InStr(1, LCase$(TxtArquivo.Text), "xls") > 0 Then
    
        XLT_TIPO_ARQUVIO = "xls"
        
        ' Insere os valores default em XLT_COL
        XLT_COL(0) = "A"            ' Data
        XLT_COL(1) = "B"            ' Conta DB
        XLT_COL(2) = "C"            ' Conta CR
        XLT_COL(3) = "D"            ' Valor
        XLT_COL(4) = "E"            ' Histórico
        XLT_COL(5) = "F"            ' Lote
        XLT_COL(6) = "G"            ' Empresa
        XLT_COL(7) = "H"            ' Centro de Custo DB
        XLT_COL(8) = "I"            ' Centro de Custo CR
        
        ChkCabecalho.Value = 1      ' Por default, arquivo xls tem cabeçalho

    Else
    
        XLT_TIPO_ARQUVIO = "csv"
        
        ' Insere os valores default em XLT_COL
        XLT_COL(0) = "A"            ' Data
        XLT_COL(1) = "B"            ' Conta DB
        XLT_COL(2) = "C"            ' Conta CR
        XLT_COL(3) = "D"            ' Valor
        XLT_COL(4) = "F"            ' Histórico
        XLT_COL(5) = "G"            ' Lote
        XLT_COL(6) = "H"            ' Empresa
        XLT_COL(7) = "I"            ' Centro de Custo DB
        XLT_COL(8) = "J"            ' Centro de Custo CR
        
        ChkCabecalho.Value = 0      ' Por default, arquivo csv/txt não tem cabeçalho
        
    End If
    
    ' - Atribui as informações de coluna aos campos da tela
    TxtData.Text = XLT_COL(0)
    TxtCtaDB.Text = XLT_COL(1)
    TxtCtaCR.Text = XLT_COL(2)
    TxtValor.Text = XLT_COL(3)
    TxtHistorico.Text = XLT_COL(4)
    TxtLote.Text = XLT_COL(5)
    TxtEmpresa.Text = XLT_COL(6)
    TxtCCDB.Text = XLT_COL(7)
    TxtCCCR.Text = XLT_COL(8)
    
    ' - Habilita controles
    HabilitaControles (True)
    CmdImportar.Enabled = True

    ' - Zera Grid e totais
    XLO_ARRAY.Clear
    
    Set TDBGrid1.Array = XLO_ARRAY
    TDBGrid1.ReBind

    TxtLanctos.Text = "0"
    TxtTotalDB.Text = "0,00"
    TxtTotalCR.Text = "0,00"
    
    Exit Sub

TrataErro:

    funTrataErros (ComMensagem)

End Sub

Private Sub CmdSair_Click()
  Unload Me
End Sub

Private Sub Form_Load()
    
    ' - Ajustar a Tela à resolução do monitor
    Me.Top = Int((Resolucaoy - Me.ScaleHeight) / 2)
    Me.Left = Int((ResolucaoX - Me.ScaleWidth) / 2)
    
    XLI_LOTE_DEFAULT = 999      ' Número de lote a ser gerado no sistema conforme definiçao de Luis Amorim
    
    ' - Desabilita os botões e demais controles até o botão de Procura ou Sair for clickado
    HabilitaControles (False)
    CmdGravar.Enabled = False
    CmdImportar.Enabled = False


End Sub

Private Sub HabilitaControles(OnOff As Boolean)

    ' - Habilita/Desabilita os campos relacionados às colunas
    ChkCabecalho.Enabled = OnOff
    TDBGrid1.Enabled = OnOff
    TxtData.Enabled = OnOff
    TxtCtaDB.Enabled = OnOff
    TxtCtaCR.Enabled = OnOff
    TxtValor.Enabled = OnOff
    TxtHistorico.Enabled = OnOff
    TxtLote.Enabled = OnOff
    TxtEmpresa.Enabled = OnOff
    TxtCCDB.Enabled = OnOff
    TxtCCCR.Enabled = OnOff
    
End Sub

Private Sub TxtData_LostFocus()
    If FunValidaColuna(TxtData.Text) Then
        XLT_COL(0) = TxtData.Text
    Else
        TxtData.SetFocus
    End If
End Sub

Private Sub TxtCtaDB_LostFocus()
    If FunValidaColuna(TxtCtaDB.Text) Then
        XLT_COL(1) = TxtCtaDB.Text
    Else
        TxtCtaDB.SetFocus
    End If
End Sub

Private Sub TxtCtaCR_LostFocus()
    If FunValidaColuna(TxtCtaCR.Text) Then
        XLT_COL(2) = TxtCtaCR.Text
    Else
        TxtCtaCR.SetFocus
    End If
End Sub

Private Sub txtValor_LostFocus()
    If FunValidaColuna(TxtValor.Text) Then
        XLT_COL(3) = TxtValor.Text
    Else
        TxtValor.SetFocus
    End If
End Sub

Private Sub TxtHistorico_LostFocus()
    If FunValidaColuna(TxtHistorico.Text) Then
        XLT_COL(4) = TxtHistorico.Text
    Else
        TxtHistorico.SetFocus
    End If
End Sub

Private Sub TxtLote_LostFocus()
    If FunValidaColuna(TxtLote.Text) Then
        XLT_COL(5) = TxtLote.Text
    Else
        TxtLote.SetFocus
    End If
End Sub

Private Sub txtEmpresa_LostFocus()
    If FunValidaColuna(TxtEmpresa.Text) Then
        XLT_COL(6) = TxtEmpresa.Text
    Else
        TxtEmpresa.SetFocus
    End If
End Sub

Private Sub TxtCCDB_LostFocus()
    If FunValidaColuna(TxtCCDB.Text) Then
        XLT_COL(7) = TxtCCDB.Text
    Else
        TxtCCDB.SetFocus
    End If
End Sub

Private Sub TxtCCCR_LostFocus()
    If FunValidaColuna(TxtCCCR.Text) Then
        XLT_COL(8) = TxtCCCR.Text
    Else
        TxtCCCR.SetFocus
    End If
End Sub

