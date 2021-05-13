VERSION 5.00
Object = "{F6125AB1-8AB1-11CE-A77F-08002B2F4E98}#2.0#0"; "MSRDC20.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "TDBG7.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "CRYSTL32.OCX"
Begin VB.Form TelaComposicao 
   Caption         =   "Manutenção e Consulta dos Movimentos de Contas a Pagar"
   ClientHeight    =   5070
   ClientLeft      =   60
   ClientTop       =   1320
   ClientWidth     =   9465
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   5070
   ScaleWidth      =   9465
   Begin MSRDC.MSRDC Data1 
      Height          =   375
      Left            =   8160
      Top             =   4560
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   661
      _Version        =   393216
      Options         =   0
      CursorDriver    =   0
      BOFAction       =   0
      EOFAction       =   0
      RecordsetType   =   1
      LockType        =   3
      QueryType       =   0
      Prompt          =   3
      Appearance      =   1
      QueryTimeout    =   30
      RowsetSize      =   100
      LoginTimeout    =   15
      KeysetSize      =   0
      MaxRows         =   0
      ErrorThreshold  =   -1
      BatchSize       =   15
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Enabled         =   -1  'True
      ReadOnly        =   0   'False
      Appearance      =   -1  'True
      DataSourceName  =   ""
      RecordSource    =   ""
      UserName        =   ""
      Password        =   ""
      Connect         =   ""
      LogMessages     =   ""
      Caption         =   "Data1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.CommandButton CmdAlterar 
      BackColor       =   &H00000000&
      Caption         =   "&Alterar"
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
      Left            =   8304
      TabIndex        =   7
      Top             =   1080
      Width           =   975
   End
   Begin VB.CommandButton CmdInserir 
      BackColor       =   &H00000000&
      Caption         =   "&Inserir"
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
      Left            =   8304
      TabIndex        =   6
      Top             =   480
      Width           =   975
   End
   Begin VB.CommandButton CmdExcluir 
      Caption         =   "&Excluir"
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
      Left            =   8304
      TabIndex        =   5
      Top             =   1680
      Width           =   975
   End
   Begin VB.CommandButton Botao_Fil 
      Caption         =   "Se&leções"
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
      Left            =   8304
      TabIndex        =   4
      Top             =   2280
      Width           =   975
   End
   Begin VB.CommandButton CmdOrdem 
      Caption         =   "&Ordem"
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
      Left            =   8304
      TabIndex        =   3
      Top             =   2880
      Width           =   975
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "Im&primir"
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
      Left            =   8304
      TabIndex        =   2
      Top             =   3480
      Width           =   975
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
      Left            =   8280
      TabIndex        =   1
      Top             =   4080
      Width           =   975
   End
   Begin TrueDBGrid70.TDBGrid TdbGrid1 
      Bindings        =   "TelaComposicao.frx":0000
      Height          =   4848
      Left            =   120
      TabIndex        =   0
      Top             =   144
      Width           =   8064
      _ExtentX        =   14235
      _ExtentY        =   8546
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Data de Entrada"
      Columns(0).DataField=   "DtEntrada"
      Columns(0).NumberFormat=   "Short Date"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "St."
      Columns(1).DataField=   "STATUS"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Código Fornecedor"
      Columns(2).DataField=   "CodFornecedor"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Fornecedor"
      Columns(3).DataField=   "Fornecedor"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Tipo Doc."
      Columns(4).DataField=   "CodTipoDocumento"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Nº Doc"
      Columns(5).DataField=   "NumDocumento"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Data da Emissão"
      Columns(6).DataField=   "DtEmissao"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Centro de Resultado"
      Columns(7).DataField=   "CodPcr"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Conta Contábil"
      Columns(8).DataField=   "CodConta"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "Histórico"
      Columns(9).DataField=   "Historico"
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "Export. Cont."
      Columns(10).DataField=   "CONTABIL"
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   11
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).Locked=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=11"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1455"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1376"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1049121"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(0)._MinWidth=64"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=582"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=503"
      Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=1049122"
      Splits(0)._ColumnProps(13)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(14)=   "Column(2).Width=1931"
      Splits(0)._ColumnProps(15)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(16)=   "Column(2)._WidthInPix=1852"
      Splits(0)._ColumnProps(17)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(18)=   "Column(2)._ColStyle=1049122"
      Splits(0)._ColumnProps(19)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(20)=   "Column(3).Width=4233"
      Splits(0)._ColumnProps(21)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(22)=   "Column(3)._WidthInPix=4154"
      Splits(0)._ColumnProps(23)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(24)=   "Column(3)._ColStyle=1049120"
      Splits(0)._ColumnProps(25)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(26)=   "Column(4).Width=1005"
      Splits(0)._ColumnProps(27)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(28)=   "Column(4)._WidthInPix=926"
      Splits(0)._ColumnProps(29)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(30)=   "Column(4)._ColStyle=1049122"
      Splits(0)._ColumnProps(31)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(32)=   "Column(5).Width=1905"
      Splits(0)._ColumnProps(33)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(34)=   "Column(5)._WidthInPix=1826"
      Splits(0)._ColumnProps(35)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(36)=   "Column(5)._ColStyle=1049120"
      Splits(0)._ColumnProps(37)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(38)=   "Column(6).Width=1455"
      Splits(0)._ColumnProps(39)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(40)=   "Column(6)._WidthInPix=1376"
      Splits(0)._ColumnProps(41)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(42)=   "Column(6)._ColStyle=1049121"
      Splits(0)._ColumnProps(43)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(44)=   "Column(7).Width=1720"
      Splits(0)._ColumnProps(45)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(46)=   "Column(7)._WidthInPix=1640"
      Splits(0)._ColumnProps(47)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(48)=   "Column(7)._ColStyle=1049121"
      Splits(0)._ColumnProps(49)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(50)=   "Column(8).Width=1455"
      Splits(0)._ColumnProps(51)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(52)=   "Column(8)._WidthInPix=1376"
      Splits(0)._ColumnProps(53)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(54)=   "Column(8)._ColStyle=1049121"
      Splits(0)._ColumnProps(55)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(56)=   "Column(9).Width=7779"
      Splits(0)._ColumnProps(57)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(58)=   "Column(9)._WidthInPix=7699"
      Splits(0)._ColumnProps(59)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(60)=   "Column(9)._ColStyle=1049120"
      Splits(0)._ColumnProps(61)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(62)=   "Column(10).Width=1296"
      Splits(0)._ColumnProps(63)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(64)=   "Column(10)._WidthInPix=1217"
      Splits(0)._ColumnProps(65)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(66)=   "Column(10)._ColStyle=1049122"
      Splits(0)._ColumnProps(67)=   "Column(10).Order=11"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      DefColWidth     =   0
      HeadLines       =   2
      FootLines       =   1
      TabAction       =   1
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
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=780,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33"
      _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bgcolor=&H8000000F&"
      _StyleDefs(9)   =   ":id=2,.fgcolor=&H80000012&,.bold=0,.fontsize=780,.italic=0,.underline=0"
      _StyleDefs(10)  =   ":id=2,.strikethrough=0,.charset=0"
      _StyleDefs(11)  =   ":id=2,.fontname=MS Sans Serif"
      _StyleDefs(12)  =   "FooterStyle:id=3,.parent=1,.namedParent=35"
      _StyleDefs(13)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(14)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
      _StyleDefs(15)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(16)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(17)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(18)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(19)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(20)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
      _StyleDefs(21)  =   "Splits(0).Style:id=43,.parent=1"
      _StyleDefs(22)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
      _StyleDefs(23)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
      _StyleDefs(24)  =   "Splits(0).FooterStyle:id=45,.parent=3"
      _StyleDefs(25)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
      _StyleDefs(26)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
      _StyleDefs(27)  =   "Splits(0).EditorStyle:id=47,.parent=7"
      _StyleDefs(28)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
      _StyleDefs(29)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
      _StyleDefs(30)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
      _StyleDefs(31)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
      _StyleDefs(32)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
      _StyleDefs(33)  =   "Splits(0).Columns(0).Style:id=28,.parent=43,.alignment=2,.valignment=1"
      _StyleDefs(34)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=44,.alignment=2"
      _StyleDefs(35)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=45"
      _StyleDefs(36)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=47"
      _StyleDefs(37)  =   "Splits(0).Columns(1).Style:id=32,.parent=43,.alignment=1,.valignment=1"
      _StyleDefs(38)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=44,.alignment=2"
      _StyleDefs(39)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=45"
      _StyleDefs(40)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=47"
      _StyleDefs(41)  =   "Splits(0).Columns(2).Style:id=58,.parent=43,.alignment=1,.valignment=1"
      _StyleDefs(42)  =   "Splits(0).Columns(2).HeadingStyle:id=55,.parent=44,.alignment=2"
      _StyleDefs(43)  =   "Splits(0).Columns(2).FooterStyle:id=56,.parent=45"
      _StyleDefs(44)  =   "Splits(0).Columns(2).EditorStyle:id=57,.parent=47"
      _StyleDefs(45)  =   "Splits(0).Columns(3).Style:id=62,.parent=43,.alignment=0,.valignment=1"
      _StyleDefs(46)  =   "Splits(0).Columns(3).HeadingStyle:id=59,.parent=44,.alignment=2"
      _StyleDefs(47)  =   "Splits(0).Columns(3).FooterStyle:id=60,.parent=45"
      _StyleDefs(48)  =   "Splits(0).Columns(3).EditorStyle:id=61,.parent=47"
      _StyleDefs(49)  =   "Splits(0).Columns(4).Style:id=66,.parent=43,.alignment=1,.valignment=1"
      _StyleDefs(50)  =   "Splits(0).Columns(4).HeadingStyle:id=63,.parent=44,.alignment=2"
      _StyleDefs(51)  =   "Splits(0).Columns(4).FooterStyle:id=64,.parent=45"
      _StyleDefs(52)  =   "Splits(0).Columns(4).EditorStyle:id=65,.parent=47"
      _StyleDefs(53)  =   "Splits(0).Columns(5).Style:id=70,.parent=43,.alignment=0,.valignment=1"
      _StyleDefs(54)  =   "Splits(0).Columns(5).HeadingStyle:id=67,.parent=44,.alignment=2"
      _StyleDefs(55)  =   "Splits(0).Columns(5).FooterStyle:id=68,.parent=45"
      _StyleDefs(56)  =   "Splits(0).Columns(5).EditorStyle:id=69,.parent=47"
      _StyleDefs(57)  =   "Splits(0).Columns(6).Style:id=74,.parent=43,.alignment=2,.valignment=1"
      _StyleDefs(58)  =   "Splits(0).Columns(6).HeadingStyle:id=71,.parent=44,.alignment=2"
      _StyleDefs(59)  =   "Splits(0).Columns(6).FooterStyle:id=72,.parent=45"
      _StyleDefs(60)  =   "Splits(0).Columns(6).EditorStyle:id=73,.parent=47"
      _StyleDefs(61)  =   "Splits(0).Columns(7).Style:id=78,.parent=43,.alignment=2,.valignment=1"
      _StyleDefs(62)  =   "Splits(0).Columns(7).HeadingStyle:id=75,.parent=44,.alignment=2"
      _StyleDefs(63)  =   "Splits(0).Columns(7).FooterStyle:id=76,.parent=45"
      _StyleDefs(64)  =   "Splits(0).Columns(7).EditorStyle:id=77,.parent=47"
      _StyleDefs(65)  =   "Splits(0).Columns(8).Style:id=82,.parent=43,.alignment=2,.valignment=1"
      _StyleDefs(66)  =   "Splits(0).Columns(8).HeadingStyle:id=79,.parent=44,.alignment=2"
      _StyleDefs(67)  =   "Splits(0).Columns(8).FooterStyle:id=80,.parent=45"
      _StyleDefs(68)  =   "Splits(0).Columns(8).EditorStyle:id=81,.parent=47"
      _StyleDefs(69)  =   "Splits(0).Columns(9).Style:id=86,.parent=43,.alignment=0,.valignment=1"
      _StyleDefs(70)  =   "Splits(0).Columns(9).HeadingStyle:id=83,.parent=44,.alignment=2"
      _StyleDefs(71)  =   "Splits(0).Columns(9).FooterStyle:id=84,.parent=45"
      _StyleDefs(72)  =   "Splits(0).Columns(9).EditorStyle:id=85,.parent=47"
      _StyleDefs(73)  =   "Splits(0).Columns(10).Style:id=90,.parent=43,.alignment=1,.valignment=1"
      _StyleDefs(74)  =   "Splits(0).Columns(10).HeadingStyle:id=87,.parent=44,.alignment=2"
      _StyleDefs(75)  =   "Splits(0).Columns(10).FooterStyle:id=88,.parent=45"
      _StyleDefs(76)  =   "Splits(0).Columns(10).EditorStyle:id=89,.parent=47"
      _StyleDefs(77)  =   "Named:id=33:Normal"
      _StyleDefs(78)  =   ":id=33,.parent=0"
      _StyleDefs(79)  =   "Named:id=34:Heading"
      _StyleDefs(80)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(81)  =   ":id=34,.wraptext=-1"
      _StyleDefs(82)  =   "Named:id=35:Footing"
      _StyleDefs(83)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(84)  =   "Named:id=36:Selected"
      _StyleDefs(85)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(86)  =   "Named:id=37:Caption"
      _StyleDefs(87)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(88)  =   "Named:id=38:HighlightRow"
      _StyleDefs(89)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(90)  =   "Named:id=39:EvenRow"
      _StyleDefs(91)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(92)  =   "Named:id=40:OddRow"
      _StyleDefs(93)  =   ":id=40,.parent=33"
      _StyleDefs(94)  =   "Named:id=41:RecordSelector"
      _StyleDefs(95)  =   ":id=41,.parent=34"
      _StyleDefs(96)  =   "Named:id=42:FilterBar"
      _StyleDefs(97)  =   ":id=42,.parent=33"
   End
   Begin Crystal.CrystalReport RptListagem 
      Left            =   8760
      Top             =   0
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
End
Attribute VB_Name = "TelaComposicao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub HabilitaBotoes()

    'Objetivo: Habilita os Botões da Tela
    CmdInserir.Enabled = True
    CmdAlterar.Enabled = True
    CmdExcluir.Enabled = True
    CmdSair.Enabled = True
    CmdImprimir.Enabled = True
    CmdOrdem.Enabled = True

    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       Botao_Fil.Enabled = False
    Else
       Botao_Fil.Enabled = True
    End If
End Sub
Private Sub DesabilitaBotoes()
    'Objetivo: Desabilita os Botões da Tela
    CmdInserir.Enabled = False
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    Botao_Fil.Enabled = False
    CmdSair.Enabled = False
    CmdImprimir.Enabled = False
    CmdOrdem.Enabled = False
End Sub

Private Sub Botao_Fil_Click()
    DesabilitaBotoes

    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal

    If Filtrou = True Then
        ContaReg Data1
        QRefresh Data1
    End If
    
    HabilitaBotoes
    
    If funTabelaVazia(Data1) Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False
       CmdOrdem.Enabled = False
       CmdImprimir.Enabled = False
    End If
    
    TDBGrid1.SetFocus
End Sub

Private Sub CmdAlterar_Click()
    FrmContasPagar.Show 1
    QRefresh Data1
End Sub

Private Sub CmdExcluir_Click()
    Dim opcao As Integer
    Dim Houve_Erro As Integer

    Houve_Erro = False
    
    If CmdExcluir.Caption = "&Cancelar" Then     'O botão ativo é o "cancelar"
    
       HabilitaBotoes
       
       CmdInserir.Caption = "&Inserir"
       CmdExcluir.Caption = "&Excluir"
       
       If funTabelaVazia(Data1) = True Then
          CmdAlterar.Enabled = False
          CmdExcluir.Enabled = False
          CmdImprimir.Enabled = False
          CmdOrdem.Enabled = False
       End If
       
       If Data1.EditMode = dbEditAdd Then
            QCancelUpdate Data1
       End If
       
        TDBGrid1.Refresh
        
    Else        'Botão ativo é o "Excluir"
    
       DesabilitaBotoes
       
       opcao = MsgBox("Confirma Remoção do Registro ?", 273, "CUIDADO")
       
       If opcao = 1 Then  'Confirma exclusão
          On Error GoTo RotuloErro
          QDelete Data1
          If Houve_Erro = False Then
             TDBGrid1.Refresh
             Quantid = Quantid - 1
             MdiPrincipal.BarraStatus.Panels(2).Text = Str(Quantid) + "/" + Str(Quantid)
             If ContFil <> 0 Then
                ContaReg Data1
             End If
          End If
                  
          HabilitaBotoes
          If RDODataVazio(Data1) Then
             CmdAlterar.Enabled = False
             CmdExcluir.Enabled = False
             CmdImprimir.Enabled = False
             CmdOrdem.Enabled = False
          End If
          
       Else
          HabilitaBotoes
       End If
       
       
    End If
    
    TDBGrid1.SetFocus
    TDBGrid1.Col = 0
    
    Exit Sub
    
RotuloErro:
    Houve_Erro = True
    funTrataErros (ComMensagem)
    Resume Next
End Sub

Private Sub CmdInserir_Click()
    FrmContasPagar.Show 1
    QRefresh Data1
    HabilitaBotoes
    If RDODataVazio(Data1) Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False
       CmdImprimir.Enabled = False
       CmdOrdem.Enabled = False
    End If

End Sub

Private Sub CmdOrdem_Click()
    
    DesabilitaBotoes
    TelaOrdem.Show 1
    HabilitaBotoes
    TDBGrid1.SetFocus
    
End Sub

Private Sub CmdSair_Click()
    MdiPrincipal.BarraStatus.Panels(2).Text = ""
    MdiPrincipal.BarraStatus.Panels(1).Text = ""
    MdiPrincipal.MousePointer = vbDefault
    Unload Me
End Sub

Private Sub Form_Load()
    Set Formulario = TelaComposicao
    
    subCarregaDados Data1, "", "DtEntrada", "", "SELECT * FROM ENTRADADOCUMENTOS"
    
    HabilitaBotoes
    
    If RDODataVazio(Data1) Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False
       CmdImprimir.Enabled = False
       CmdOrdem.Enabled = False
    End If

    
End Sub
Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
        ExecutaFiltro Data1, TDBGrid1, x
    End If
    
    HabilitaBotoes
    
    If funTabelaVazia(Data1) = True Then
        CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False 'Desabilita o botão Excluir
       CmdImprimir.Enabled = False
       CmdOrdem.Enabled = False
    End If
End Sub

