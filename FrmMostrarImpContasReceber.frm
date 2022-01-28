VERSION 5.00
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form FrmMostrarImpContasReceber 
   Caption         =   "Visualização do arquivo a ser importado"
   ClientHeight    =   6720
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12585
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   6720
   ScaleMode       =   0  'User
   ScaleWidth      =   12585
   StartUpPosition =   1  'CenterOwner
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Height          =   5655
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   12015
      _ExtentX        =   21193
      _ExtentY        =   9975
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Linha"
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Tipo de Documento"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Código do Cliente"
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Número do Documento"
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Número do Banco"
      Columns(4).DataField=   ""
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Data da Competência"
      Columns(5).DataField=   ""
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Data de Emissão"
      Columns(6).DataField=   ""
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Valor"
      Columns(7).DataField=   ""
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Código do Centro de Custo"
      Columns(8).DataField=   ""
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "Código da Conta Contábil"
      Columns(9).DataField=   ""
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "Descrição do Identificador"
      Columns(10).DataField=   ""
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "Data de Vencimento"
      Columns(11).DataField=   ""
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "Código da Conta de Recebimento"
      Columns(12).DataField=   ""
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "Histórico"
      Columns(13).DataField=   ""
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   14
      Splits(0)._UserFlags=   0
      Splits(0).AllowRowSizing=   0   'False
      Splits(0).RecordSelectorWidth=   688
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).DividerColor=   14215660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=14"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=926"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=847"
      Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(5)=   "Column(1).Width=2725"
      Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=2646"
      Splits(0)._ColumnProps(8)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(9)=   "Column(2).Width=2434"
      Splits(0)._ColumnProps(10)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(11)=   "Column(2)._WidthInPix=2355"
      Splits(0)._ColumnProps(12)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(13)=   "Column(3).Width=3175"
      Splits(0)._ColumnProps(14)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(15)=   "Column(3)._WidthInPix=3096"
      Splits(0)._ColumnProps(16)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(17)=   "Column(4).Width=2725"
      Splits(0)._ColumnProps(18)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(19)=   "Column(4)._WidthInPix=2646"
      Splits(0)._ColumnProps(20)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(21)=   "Column(5).Width=3016"
      Splits(0)._ColumnProps(22)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(23)=   "Column(5)._WidthInPix=2937"
      Splits(0)._ColumnProps(24)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(25)=   "Column(6).Width=2408"
      Splits(0)._ColumnProps(26)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(27)=   "Column(6)._WidthInPix=2328"
      Splits(0)._ColumnProps(28)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(29)=   "Column(7).Width=3360"
      Splits(0)._ColumnProps(30)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(31)=   "Column(7)._WidthInPix=3281"
      Splits(0)._ColumnProps(32)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(33)=   "Column(8).Width=3757"
      Splits(0)._ColumnProps(34)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(35)=   "Column(8)._WidthInPix=3678"
      Splits(0)._ColumnProps(36)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(37)=   "Column(9).Width=3519"
      Splits(0)._ColumnProps(38)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(39)=   "Column(9)._WidthInPix=3440"
      Splits(0)._ColumnProps(40)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(41)=   "Column(10).Width=3704"
      Splits(0)._ColumnProps(42)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(43)=   "Column(10)._WidthInPix=3625"
      Splits(0)._ColumnProps(44)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(45)=   "Column(11).Width=2805"
      Splits(0)._ColumnProps(46)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(47)=   "Column(11)._WidthInPix=2725"
      Splits(0)._ColumnProps(48)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(49)=   "Column(12).Width=4577"
      Splits(0)._ColumnProps(50)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(51)=   "Column(12)._WidthInPix=4498"
      Splits(0)._ColumnProps(52)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(53)=   "Column(13).Width=20373"
      Splits(0)._ColumnProps(54)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(55)=   "Column(13)._WidthInPix=20294"
      Splits(0)._ColumnProps(56)=   "Column(13).Order=14"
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
      DeadAreaBackColor=   14215660
      RowDividerColor =   14215660
      RowSubDividerColor=   14215660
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
      _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37,.locked=-1"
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
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=90,.parent=13"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=87,.parent=14"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=88,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=89,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=28,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=14"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=32,.parent=13"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=29,.parent=14"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=30,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=31,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=46,.parent=13"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=43,.parent=14"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=44,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=45,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=50,.parent=13"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=47,.parent=14"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=48,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=49,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=58,.parent=13"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=55,.parent=14"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=56,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=57,.parent=17"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=62,.parent=13"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=59,.parent=14"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=60,.parent=15"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=61,.parent=17"
      _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=66,.parent=13"
      _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=63,.parent=14"
      _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=64,.parent=15"
      _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=65,.parent=17"
      _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=74,.parent=13"
      _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=71,.parent=14"
      _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=72,.parent=15"
      _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=73,.parent=17"
      _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=86,.parent=13"
      _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=83,.parent=14"
      _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=84,.parent=15"
      _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=85,.parent=17"
      _StyleDefs(76)  =   "Splits(0).Columns(10).Style:id=82,.parent=13"
      _StyleDefs(77)  =   "Splits(0).Columns(10).HeadingStyle:id=79,.parent=14"
      _StyleDefs(78)  =   "Splits(0).Columns(10).FooterStyle:id=80,.parent=15"
      _StyleDefs(79)  =   "Splits(0).Columns(10).EditorStyle:id=81,.parent=17"
      _StyleDefs(80)  =   "Splits(0).Columns(11).Style:id=78,.parent=13"
      _StyleDefs(81)  =   "Splits(0).Columns(11).HeadingStyle:id=75,.parent=14"
      _StyleDefs(82)  =   "Splits(0).Columns(11).FooterStyle:id=76,.parent=15"
      _StyleDefs(83)  =   "Splits(0).Columns(11).EditorStyle:id=77,.parent=17"
      _StyleDefs(84)  =   "Splits(0).Columns(12).Style:id=70,.parent=13"
      _StyleDefs(85)  =   "Splits(0).Columns(12).HeadingStyle:id=67,.parent=14"
      _StyleDefs(86)  =   "Splits(0).Columns(12).FooterStyle:id=68,.parent=15"
      _StyleDefs(87)  =   "Splits(0).Columns(12).EditorStyle:id=69,.parent=17"
      _StyleDefs(88)  =   "Splits(0).Columns(13).Style:id=54,.parent=13"
      _StyleDefs(89)  =   "Splits(0).Columns(13).HeadingStyle:id=51,.parent=14"
      _StyleDefs(90)  =   "Splits(0).Columns(13).FooterStyle:id=52,.parent=15"
      _StyleDefs(91)  =   "Splits(0).Columns(13).EditorStyle:id=53,.parent=17"
      _StyleDefs(92)  =   "Named:id=33:Normal"
      _StyleDefs(93)  =   ":id=33,.parent=0"
      _StyleDefs(94)  =   "Named:id=34:Heading"
      _StyleDefs(95)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(96)  =   ":id=34,.wraptext=-1"
      _StyleDefs(97)  =   "Named:id=35:Footing"
      _StyleDefs(98)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(99)  =   "Named:id=36:Selected"
      _StyleDefs(100) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(101) =   "Named:id=37:Caption"
      _StyleDefs(102) =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(103) =   "Named:id=38:HighlightRow"
      _StyleDefs(104) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(105) =   "Named:id=39:EvenRow"
      _StyleDefs(106) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(107) =   "Named:id=40:OddRow"
      _StyleDefs(108) =   ":id=40,.parent=33"
      _StyleDefs(109) =   "Named:id=41:RecordSelector"
      _StyleDefs(110) =   ":id=41,.parent=34"
      _StyleDefs(111) =   "Named:id=42:FilterBar"
      _StyleDefs(112) =   ":id=42,.parent=33"
   End
   Begin VB.CommandButton btnCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   10920
      TabIndex        =   2
      Top             =   6120
      Width           =   1335
   End
   Begin VB.CommandButton btnConfirmar 
      Caption         =   "Confirmar"
      Height          =   375
      Left            =   9480
      TabIndex        =   1
      Top             =   6120
      Width           =   1215
   End
End
Attribute VB_Name = "FrmMostrarImpContasReceber"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Const COLUNASGRID_LINHA As Integer = 0
Const COLUNASGRID_TIPODOCUMENTO As Integer = 1
Const COLUNASGRID_CODIGOCLIENTE As Integer = 2
Const COLUNASGRID_NUMDOCUMENTO As Integer = 3
Const COLUNASGRID_NUMBANCO As Integer = 4
Const COLUNASGRID_DTCOMPETENCIA As Integer = 5
Const COLUNASGRID_DTEMISSAO As Integer = 6
Const COLUNASGRID_VALOR As Integer = 7
Const COLUNASGRID_CODCENTROCUSTO As Integer = 8
Const COLUNASGRID_CODCONTACONTABIL As Integer = 9
Const COLUNASGRID_DESCIDENTIFICADOR As Integer = 10
Const COLUNASGRID_DTVENCIMENTO As Integer = 11
Const COLUNASGRID_CODCONTACORRENTE As Integer = 12
Const COLUNASGRID_HISTORICO As Integer = 13
Const COLUNASGRID_StatusImportacao As Integer = 13

Dim VFT_DATASOURCE  As New XArrayDB


Enum INDICE_CAMPOS
    TIPO_DOCUMENTO = 1
    CODIGO_CLIENTE = 11
    NUMERO_DOCUMENTO = 21
    NUMERO_BANCO = 31
    DATA_COMPETENCIA = 34
    DATA_EMISSAO = 42
    VALORDOCUMENTO = 50
    CODIDO_CENTROCUSTO = 65
    CODIDO_CONTACONTABIL = 95
    DESCRICAO_IDENTIFICADOR = 125
    DATA_VENCIMENTO = 175
    CODIGO_CONTACORRENTE = 183
    Historico = 193
End Enum


Enum TAMANHO_CAMPOS
    TIPO_DOCUMENTO = 10
    CODIGO_CLIENTE = 10
    NUMERO_DOCUMENTO = 10
    NUMERO_BANCO = 3
    DATA_COMPETENCIA = 8
    DATA_EMISSAO = 8
    VALORDOCUMENTO = 15
    CODIDO_CENTROCUSTO = 30
    CODIDO_CONTACONTABIL = 30
    DESCRICAO_IDENTIFICADOR = 50
    DATA_VENCIMENTO = 8
    CODIGO_CONTACORRENTE = 10
    Historico = 100
End Enum


Private XLB_CONFIRMA As Boolean
Dim marca As BookmarkEnum

Private Sub BtnCancelar_Click()
  XLB_CONFIRMA = False
    Unload Me
End Sub

Private Sub btnConfirmar_Click()

    Dim XLI_NumFat                      As Double
    Dim Cont                            As Integer
    Dim XLO_COMANDO                     As New ADODB.Command
    Dim XLT_DetalheErro                 As String
    Dim XLO_TEMP                        As New ADODB.Recordset
    Dim XLO_GeraRelatorio               As New ADODB.Recordset
    Dim XLI_CodAtual                    As Integer
    Dim XLI_UltimoCodigoImportado       As Integer

    Dim XLO_RelCRNaoImportados          As New ADODB.Recordset
    'Armazena o código do erro gerado pela procedure
    Dim XLT_codErro                     As String
    Dim XFB_PROVISIONA As Boolean   'Indica se a NF deve ou não ser provisionada
    
    XLI_CodAtual = -1
    
    
    On Error GoTo TrataErro
    'Cria uma tabela temporária no banco armazenando as contas que não foram importados para gerar o relatório
    Conexao.Execute (" CREATE TABLE dbo.relatorioImportacao (      " & _
                     "              tipoDocumento INT,          " & _
                     "              codCliente INT,             " & _
                     "              numDocumento VARCHAR(10),   " & _
                     "              numBanco INT,               " & _
                     "              dataCompetencia VARCHAR(10),   " & _
                     "              dataEmissao VARCHAR(10),       " & _
                     "              Valor FLOAT,                " & _
                     "              centroCusto VARCHAR(30),    " & _
                     "              contaContabil  VARCHAR(30), " & _
                     "              dataVencimento  VARCHAR(10),   " & _
                     "              contaCorrrente  INT,        " & _
                     "              historico  VARCHAR(100),     " & _
                     "              status VARCHAR(250)         ) ")


    'Percorre todo array contendo os dados a serem importados
    
    For Cont = 0 To VFT_DATASOURCE.UpperBound(1)
    

        If Month(CDate(VFT_DATASOURCE(Cont, COLUNASGRID_DTVENCIMENTO))) = Month(CDate(VFT_DATASOURCE(Cont, COLUNASGRID_DTCOMPETENCIA))) Then
             If (XGI_QTDDIASPROVISAO > 0) Or (XGI_QTDDIASPROVISAO = 0) Then '13/04/10
                 If ((CDate(VFT_DATASOURCE(Cont, COLUNASGRID_DTVENCIMENTO)) - CDate(VFT_DATASOURCE(Cont, COLUNASGRID_DTCOMPETENCIA))) >= XGI_QTDDIASPROVISAO) Then
                     XFB_PROVISIONA = True
                 Else
                     XFB_PROVISIONA = False
                 End If
             Else
                 XFB_PROVISIONA = False
             End If
         Else
             XFB_PROVISIONA = True
         End If
   
      
        '***************CONTABILIDADE*******************
        If XFB_PROVISIONA Then
            If funMesFechado(CDate(VFT_DATASOURCE(Cont, COLUNASGRID_DTCOMPETENCIA))) <> "A" Then
                XLT_DetalheErro = "Não é possível cadastrar a Nota nessa data, pois o mês contábil já foi fechado. "
               GoTo Erro
                Exit Sub
            End If
        End If
        
         
        'insere a conta a receber
        If VFT_DATASOURCE(Cont, COLUNASGRID_DTCOMPETENCIA) = VFT_DATASOURCE(Cont, COLUNASGRID_DTEMISSAO) Then
        
            'O controle de transação é feito na procedure
                       
                       
            'Pega o numero do faturamento da NF
            XLI_NumFat = FunPegaGuardaUltimo("F")
                   
            With XLO_COMANDO
                .CommandTimeout = 0
                .CommandText = "sp_ins_ContasReceber"
                .CommandType = adCmdStoredProc
                Set XLO_COMANDO.ActiveConnection = Conexao
                'Cria automaticamente todos os parâmetros dentro do objeto Comando
                .Parameters.Refresh
            End With

            'Adiciona os parâmetros a procedure
            XLO_COMANDO.Parameters(1).Value = VFT_DATASOURCE(Cont, COLUNASGRID_TIPODOCUMENTO)
            XLO_COMANDO.Parameters(2).Value = VFT_DATASOURCE(Cont, COLUNASGRID_CODIGOCLIENTE)
            XLO_COMANDO.Parameters(3).Value = VFT_DATASOURCE(Cont, COLUNASGRID_NUMDOCUMENTO)
            XLO_COMANDO.Parameters(4).Value = VFT_DATASOURCE(Cont, COLUNASGRID_NUMBANCO)
            XLO_COMANDO.Parameters(5).Value = VFT_DATASOURCE(Cont, COLUNASGRID_DTCOMPETENCIA)
            XLO_COMANDO.Parameters(6).Value = VFT_DATASOURCE(Cont, COLUNASGRID_DTEMISSAO)
            XLO_COMANDO.Parameters(7).Value = Mid(VFT_DATASOURCE(Cont, COLUNASGRID_VALOR), 2, Len(VFT_DATASOURCE(Cont, COLUNASGRID_VALOR)) - 3) + "," + Right(VFT_DATASOURCE(Cont, COLUNASGRID_VALOR), 2)
            XLO_COMANDO.Parameters(8).Value = removerZeroEsquerda(VFT_DATASOURCE(Cont, COLUNASGRID_CODCENTROCUSTO))
            XLO_COMANDO.Parameters(9).Value = removerZeroEsquerda(VFT_DATASOURCE(Cont, COLUNASGRID_CODCONTACONTABIL))
            XLO_COMANDO.Parameters(10).Value = VFT_DATASOURCE(Cont, COLUNASGRID_DTVENCIMENTO)
            XLO_COMANDO.Parameters(11).Value = VFT_DATASOURCE(Cont, COLUNASGRID_CODCONTACORRENTE)
            XLO_COMANDO.Parameters(12).Value = FunNulo(FunTrataString(VFT_DATASOURCE(Cont, COLUNASGRID_HISTORICO)))
            XLO_COMANDO.Parameters(13).Value = XLI_NumFat
             
            XLO_COMANDO.Execute
            
            'Pega da tabela temporaria criada pela procedure o ultimo código de importação e o código do erro caso exista
            Set XLO_TEMP = Conexao.Execute("SELECT * FROM TEMP1")
            Conexao.Execute ("drop table TEMP1")
            
            
            'Se for a primeira vez pega o codigo referente a importação da ultima conta importada
            If XLI_CodAtual = -1 Then
                 XLI_CodAtual = XLO_TEMP!Ultimo
                 XLI_UltimoCodigoImportado = XLI_CodAtual + 1
            Else
                XLI_UltimoCodigoImportado = XLI_UltimoCodigoImportado + 1
            End If
            
            'verifica se ocorreu erro na procedure no banco
            XLT_codErro = XLO_TEMP!Erro
            If XLT_codErro <> "" Then
                XLT_DetalheErro = XLT_codErro
                XLT_codErro = ""
                GoTo Erro
            Else
                If XFB_PROVISIONA And XLI_NumFat <> 0 Then
                        SubProvisao Conversion.CLng(XLI_NumFat), CDate(VFT_DATASOURCE(Cont, COLUNASGRID_DTCOMPETENCIA))
                End If
            End If
               
        Else

           If VFT_DATASOURCE(Cont, COLUNASGRID_DTCOMPETENCIA) <> VFT_DATASOURCE(Cont, COLUNASGRID_DTEMISSAO) Then
                XLT_DetalheErro = XLT_DetalheErro + " Data da Competência e de Emissão são diferentes"
           End If
           
Erro:
           
            Dim Xvalor As String
            Xvalor = removerZeroEsquerda(Mid(VFT_DATASOURCE(Cont, COLUNASGRID_VALOR), 2, Len(VFT_DATASOURCE(Cont, COLUNASGRID_VALOR)) - 3) + "," + Right(VFT_DATASOURCE(Cont, COLUNASGRID_VALOR), 2))
            'Inseri na tabela temporária os registros não importados
            Conexao.Execute (" INSERT INTO dbo.relatorioImportacao (      " & _
                            "              tipoDocumento,              " & _
                            "              codCliente,                 " & _
                            "              numDocumento,               " & _
                            "              numBanco,                   " & _
                            "              dataCompetencia,            " & _
                            "              dataEmissao,                " & _
                            "              Valor,                      " & _
                            "              centroCusto,                " & _
                            "              contaContabil,              " & _
                            "              dataVencimento,             " & _
                            "              contaCorrrente,             " & _
                            "              historico,                  " & _
                            "              status           )           " & _
                            " VALUES ( " & VFT_DATASOURCE(Cont, COLUNASGRID_TIPODOCUMENTO) & "," & VFT_DATASOURCE(Cont, COLUNASGRID_CODIGOCLIENTE) & _
                            ",'" & VFT_DATASOURCE(Cont, COLUNASGRID_NUMDOCUMENTO) & "'," & VFT_DATASOURCE(Cont, COLUNASGRID_NUMBANCO) & _
                            ",'" & VFT_DATASOURCE(Cont, COLUNASGRID_DTCOMPETENCIA) & "','" & VFT_DATASOURCE(Cont, COLUNASGRID_DTEMISSAO) & _
                            "'," & Conversion.Val(Xvalor) & ",'" & removerZeroEsquerda(VFT_DATASOURCE(Cont, COLUNASGRID_CODCENTROCUSTO)) & "'" & _
                            ",'" & removerZeroEsquerda(VFT_DATASOURCE(Cont, COLUNASGRID_CODCONTACONTABIL)) & "','" & VFT_DATASOURCE(Cont, COLUNASGRID_DTVENCIMENTO) & _
                            "'," & VFT_DATASOURCE(Cont, COLUNASGRID_CODCONTACORRENTE) & ",'" & VFT_DATASOURCE(Cont, COLUNASGRID_HISTORICO) & "'" & _
                            ",'" & XLT_DetalheErro & "')")
        End If
                                                                   
    Next Cont
     
    'Gera o relatório
         
    SubQOpenRecordset XLO_GeraRelatorio, "SELECT * FROM ConsRelImporContasReceber WHERE nofi_vl_importacao > " & XLI_CodAtual & " AND nofi_vl_importacao <=" & XLI_UltimoCodigoImportado, Estatico
    
    SubQOpenRecordset XLO_RelCRNaoImportados, "SELECT * FROM relatorioImportacao", Estatico
    
    Conexao.Execute ("DROP TABLE relatorioImportacao ")
    
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_Empresa = 1")
    
    'Carrega o relatório
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelFinImportacaoContasReceber.rpt")
    
   
   XGR_RELATORIO.Database.SetDataSource XGO_RSCABECALHO
         
    With FrmVisRelatorios
        .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_GeraRelatorio, "ConsRelImporContasReceber"
        .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_RelCRNaoImportados, "relatorioImportacao"
        .SubVerRelatorio XGR_RELATORIO, ""
         Me.MousePointer = vbDefault
    End With
      
    Unload Me
Exit Sub
             
TrataErro:
      'Caso exista a tabela relatorioImportacao no banco limpa os registro e procegue com a importação
      If Err.Description = "There is already an object named 'relatorioImportacao' in the database." Then
         Conexao.Execute ("DELETE FROM relatorioImportacao ")
        Resume Next
      End If
      XLT_DetalheErro = Err.Description
      Resume Erro
End Sub


Function removerZeroEsquerda(VALOR As String) As String
    Dim Cont As Integer
    Dim novastring As String
    Dim encontrou As Boolean
     
    While Not encontrou
        Cont = Cont + 1
        novastring = Mid(VALOR, Cont, Len(VALOR))
        If Left(VALOR, Cont) <> 0 Then
            encontrou = True
        End If
     Wend
    
    removerZeroEsquerda = novastring
End Function

Private Sub Form_Load()
AbreArquivo
End Sub

Public Property Get ConfirmaImportacao() As Boolean
    ConfirmaImportacao = XLB_CONFIRMA
End Property

Function AbreArquivo() As Boolean
    Dim XLT_NOMEARQUIVO                 As String
    Dim XLT_TEXTOLINHA                  As String
    Dim XLI_ARQ                         As Integer
    Dim XLI_NUMLINHA                    As Integer
    
    Dim XLT_TIPODOCUMENTO               As String
    Dim XLT_CODCLIENTE                  As String
    Dim XLI_NUMDOCUMENTO                As String
    Dim XLT_NUMBANCO                    As String
    Dim XLD_DTCOMPETENCIA               As String
    Dim XLD_DTEMISSAO                   As String
    Dim XLF_VALOR                       As String
    Dim XLT_CODCENTROCUSTO              As String
    Dim XLT_CODCONTACONTABIL            As String
    Dim XLT_DESCIDENTICADOR             As String
    Dim XLD_DTVENCIMENTO                As String
    Dim XLT_CODCONTACORRENTE            As String
    Dim XLT_HISTORICO                   As String
    
    Dim Cont                            As Integer
    Dim linha_col                       As String
    Dim linha                           As String
    Dim coluna                          As String
      
    XLT_NOMEARQUIVO = XGT_LOCALARQ
    XLI_NUMLINHA = 0
        
    'Verificando se o arquivo existe:
    If Dir$(XLT_NOMEARQUIVO) = "" Then
        'O arquivo NÃO existe.
        MsgBox "O arquivo não foi informado!", vbExclamation, "ATENÇÃO"
        Exit Function
    End If
    XLI_ARQ = FreeFile
    
    Open XLT_NOMEARQUIVO For Input As XLI_ARQ
    
    'Verificando se o arquivo está em branco:
    If LOF(XLI_ARQ) = 0 Then
        'O arquivo está em branco.
        MsgBox "O arquivo está em branco!", vbExclamation, "ATENÇÃO"
        'Fecha o arquivo
        Close XLI_ARQ
        Exit Function
    End If


    'Vetor - variavel global do tipo vetor que será preenchido para popular o grid
    VFT_DATASOURCE.ReDim 0, 0, 0, TDBGrid1.Columns.Count - 1
    VFT_DATASOURCE.Clear
    TDBGrid1.Array = VFT_DATASOURCE
    
    
    Do While Not EOF(XLI_ARQ) 'Enquanto ñ chegar ao fim do arq...
        Line Input #XLI_ARQ, XLT_TEXTOLINHA
        
         If VerificaString(XLT_TEXTOLINHA) = False Then
                XLT_STATUS = "Linha com erro"
         Else
                XLT_STATUS = "OK"
         End If
            
            
        'REDIMENSIONA O VETOR NOVAMENTE PARA INSERIR MAIS UMA LINHA
        If VFT_DATASOURCE.UpperBound(1) <> 0 Or VFT_DATASOURCE(0, 0) <> Empty Then
            VFT_DATASOURCE.Insert 1, VFT_DATASOURCE.UpperBound(1) + 1
        End If
                      
        XLT_TIPODOCUMENTO = Mid(XLT_TEXTOLINHA, INDICE_CAMPOS.TIPO_DOCUMENTO, TAMANHO_CAMPOS.TIPO_DOCUMENTO)
        XLT_CODCLIENTE = 125
        XLI_NUMDOCUMENTO = Mid(XLT_TEXTOLINHA, INDICE_CAMPOS.NUMERO_DOCUMENTO, TAMANHO_CAMPOS.NUMERO_DOCUMENTO)
        XLT_NUMBANCO = Mid(XLT_TEXTOLINHA, INDICE_CAMPOS.NUMERO_BANCO, TAMANHO_CAMPOS.NUMERO_BANCO)
        XLD_DTCOMPETENCIA = Mid(XLT_TEXTOLINHA, 34, 2) + "/" + Mid(XLT_TEXTOLINHA, 36, 2) + "/" + Mid(XLT_TEXTOLINHA, 38, 4)
        XLD_DTEMISSAO = Mid(XLT_TEXTOLINHA, 42, 2) + "/" + Mid(XLT_TEXTOLINHA, 44, 2) + "/" + Mid(XLT_TEXTOLINHA, 46, 4)
        XLF_VALOR = Mid(XLT_TEXTOLINHA, INDICE_CAMPOS.VALORDOCUMENTO, TAMANHO_CAMPOS.VALORDOCUMENTO)
        XLT_CODCENTROCUSTO = Mid(XLT_TEXTOLINHA, INDICE_CAMPOS.CODIDO_CENTROCUSTO, TAMANHO_CAMPOS.CODIDO_CENTROCUSTO)
        XLT_DESCIDENTICADOR = Mid(XLT_TEXTOLINHA, INDICE_CAMPOS.DESCRICAO_IDENTIFICADOR, TAMANHO_CAMPOS.DESCRICAO_IDENTIFICADOR)
        XLT_CODCONTACONTABIL = Mid(XLT_TEXTOLINHA, INDICE_CAMPOS.CODIDO_CONTACONTABIL, TAMANHO_CAMPOS.CODIDO_CONTACONTABIL)
        XLD_DTVENCIMENTO = Mid(XLT_TEXTOLINHA, 175, 2) + "/" + Mid(XLT_TEXTOLINHA, 177, 2) + "/" + Mid(XLT_TEXTOLINHA, 179, 4)
        XLT_CODCONTACORRENTE = 40
        XLT_HISTORICO = Mid(XLT_TEXTOLINHA, INDICE_CAMPOS.Historico, TAMANHO_CAMPOS.Historico)
                
        'ATRIBUE AO VETOR NA LINHA CORRESPONDENTE OS VALORES LIDOS
        VFT_DATASOURCE(XLI_NUMLINHA, COLUNASGRID_LINHA) = XLI_NUMLINHA + 1
        VFT_DATASOURCE(XLI_NUMLINHA, COLUNASGRID_TIPODOCUMENTO) = XLT_TIPODOCUMENTO
        VFT_DATASOURCE(XLI_NUMLINHA, COLUNASGRID_CODIGOCLIENTE) = 125
        VFT_DATASOURCE(XLI_NUMLINHA, COLUNASGRID_NUMDOCUMENTO) = XLI_NUMDOCUMENTO
        VFT_DATASOURCE(XLI_NUMLINHA, COLUNASGRID_NUMBANCO) = XLT_NUMBANCO
        VFT_DATASOURCE(XLI_NUMLINHA, COLUNASGRID_DTCOMPETENCIA) = XLD_DTCOMPETENCIA
        VFT_DATASOURCE(XLI_NUMLINHA, COLUNASGRID_DTEMISSAO) = XLD_DTEMISSAO
        VFT_DATASOURCE(XLI_NUMLINHA, COLUNASGRID_VALOR) = XLF_VALOR
        VFT_DATASOURCE(XLI_NUMLINHA, COLUNASGRID_CODCENTROCUSTO) = XLT_CODCENTROCUSTO
        VFT_DATASOURCE(XLI_NUMLINHA, COLUNASGRID_DESCIDENTIFICADOR) = XLT_DESCIDENTICADOR
        VFT_DATASOURCE(XLI_NUMLINHA, COLUNASGRID_CODCONTACONTABIL) = XLT_CODCONTACONTABIL
        VFT_DATASOURCE(XLI_NUMLINHA, COLUNASGRID_DTVENCIMENTO) = XLD_DTVENCIMENTO
        VFT_DATASOURCE(XLI_NUMLINHA, COLUNASGRID_CODCONTACORRENTE) = 40
        VFT_DATASOURCE(XLI_NUMLINHA, COLUNASGRID_HISTORICO) = XLT_HISTORICO
           
        
        'INCREMENTA UMA LINHA
        XLI_NUMLINHA = XLI_NUMLINHA + 1
        
        
    Loop
    
    TDBGrid1.ReBind
          
    'Fecha o arquivo
    Close XLI_ARQ
    
    AbreArquivo = True
    
End Function

Function VerificaString(Texto As String) As Boolean
    Dim Cont As Integer
      
    For Cont = 1 To Len(Texto)
        
        If (((Asc(Mid(Texto, Cont, 1)) >= 32) And (Asc(Mid(Texto, Cont, 1)) <= 126))) Or (((Asc(Mid(Texto, Cont, 1)) >= 128) And (Asc(Mid(Texto, Cont, 1)) <= 255))) Then
            VerificaString = True
            
        Else
            
            VerificaString = False ' se achou o primeiro caracter estranho a função já retorna falso
            GoTo Fim
            
        End If
    Next Cont
Fim:
End Function

