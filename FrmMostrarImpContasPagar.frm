VERSION 5.00
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form FrmMostrarImpContasPagar 
   Caption         =   "Visualização do arquivo a ser importado (Contas a Pagar)"
   ClientHeight    =   6720
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12585
   ScaleHeight     =   14134.08
   ScaleMode       =   0  'User
   ScaleWidth      =   12585
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnConfirmar 
      Caption         =   "Confirmar"
      Height          =   375
      Left            =   9480
      TabIndex        =   2
      Top             =   6120
      Width           =   1215
   End
   Begin VB.CommandButton btnCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   10920
      TabIndex        =   1
      Top             =   6120
      Width           =   1335
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Height          =   5655
      Left            =   240
      TabIndex        =   0
      Top             =   241
      Width           =   12015
      _ExtentX        =   21193
      _ExtentY        =   9975
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   4
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Importar"
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Linha"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Tipo de Documento"
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "CNPJ/CPF"
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Fornecedor"
      Columns(4).DataField=   ""
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Nº DOC"
      Columns(5).DataField=   ""
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Valor R$"
      Columns(6).DataField=   ""
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Histórico"
      Columns(7).DataField=   ""
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Data de Competência"
      Columns(8).DataField=   ""
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "Data de Emissão"
      Columns(9).DataField=   ""
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "Data de Vencimento"
      Columns(10).DataField=   ""
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "Código do Centro de Custo"
      Columns(11).DataField=   ""
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "Código da Conta Contábil"
      Columns(12).DataField=   ""
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "Código da Conta de Pagamento"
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
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=8193"
      Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(6)=   "Column(1).Width=926"
      Splits(0)._ColumnProps(7)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(8)=   "Column(1)._WidthInPix=847"
      Splits(0)._ColumnProps(9)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(10)=   "Column(2).Width=2725"
      Splits(0)._ColumnProps(11)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(12)=   "Column(2)._WidthInPix=2646"
      Splits(0)._ColumnProps(13)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(14)=   "Column(3).Width=2434"
      Splits(0)._ColumnProps(15)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(16)=   "Column(3)._WidthInPix=2355"
      Splits(0)._ColumnProps(17)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(18)=   "Column(4).Width=3175"
      Splits(0)._ColumnProps(19)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(20)=   "Column(4)._WidthInPix=3096"
      Splits(0)._ColumnProps(21)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(22)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(23)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(24)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(25)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(26)=   "Column(6).Width=3016"
      Splits(0)._ColumnProps(27)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(28)=   "Column(6)._WidthInPix=2937"
      Splits(0)._ColumnProps(29)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(30)=   "Column(7).Width=2408"
      Splits(0)._ColumnProps(31)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(32)=   "Column(7)._WidthInPix=2328"
      Splits(0)._ColumnProps(33)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(34)=   "Column(8).Width=3757"
      Splits(0)._ColumnProps(35)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(36)=   "Column(8)._WidthInPix=3678"
      Splits(0)._ColumnProps(37)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(38)=   "Column(9).Width=3519"
      Splits(0)._ColumnProps(39)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(40)=   "Column(9)._WidthInPix=3440"
      Splits(0)._ColumnProps(41)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(42)=   "Column(10).Width=2805"
      Splits(0)._ColumnProps(43)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(44)=   "Column(10)._WidthInPix=2725"
      Splits(0)._ColumnProps(45)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(46)=   "Column(11).Width=4577"
      Splits(0)._ColumnProps(47)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(48)=   "Column(11)._WidthInPix=4498"
      Splits(0)._ColumnProps(49)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(50)=   "Column(12).Width=20373"
      Splits(0)._ColumnProps(51)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(52)=   "Column(12)._WidthInPix=20294"
      Splits(0)._ColumnProps(53)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(54)=   "Column(13).Width=2725"
      Splits(0)._ColumnProps(55)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(56)=   "Column(13)._WidthInPix=2646"
      Splits(0)._ColumnProps(57)=   "Column(13).Order=14"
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
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=82,.parent=13,.alignment=2,.locked=-1"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=79,.parent=14"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=80,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=81,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=90,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=87,.parent=14"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=88,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=89,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=28,.parent=13"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=25,.parent=14"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=26,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=27,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=32,.parent=13"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=29,.parent=14"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=30,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=31,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=46,.parent=13"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=43,.parent=14"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=44,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=45,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=50,.parent=13"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=47,.parent=14"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=48,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=49,.parent=17"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=58,.parent=13"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=55,.parent=14"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=56,.parent=15"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=57,.parent=17"
      _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=62,.parent=13"
      _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=59,.parent=14"
      _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=60,.parent=15"
      _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=61,.parent=17"
      _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=74,.parent=13"
      _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=71,.parent=14"
      _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=72,.parent=15"
      _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=73,.parent=17"
      _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=86,.parent=13"
      _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=83,.parent=14"
      _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=84,.parent=15"
      _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=85,.parent=17"
      _StyleDefs(76)  =   "Splits(0).Columns(10).Style:id=78,.parent=13"
      _StyleDefs(77)  =   "Splits(0).Columns(10).HeadingStyle:id=75,.parent=14"
      _StyleDefs(78)  =   "Splits(0).Columns(10).FooterStyle:id=76,.parent=15"
      _StyleDefs(79)  =   "Splits(0).Columns(10).EditorStyle:id=77,.parent=17"
      _StyleDefs(80)  =   "Splits(0).Columns(11).Style:id=70,.parent=13"
      _StyleDefs(81)  =   "Splits(0).Columns(11).HeadingStyle:id=67,.parent=14"
      _StyleDefs(82)  =   "Splits(0).Columns(11).FooterStyle:id=68,.parent=15"
      _StyleDefs(83)  =   "Splits(0).Columns(11).EditorStyle:id=69,.parent=17"
      _StyleDefs(84)  =   "Splits(0).Columns(12).Style:id=54,.parent=13"
      _StyleDefs(85)  =   "Splits(0).Columns(12).HeadingStyle:id=51,.parent=14"
      _StyleDefs(86)  =   "Splits(0).Columns(12).FooterStyle:id=52,.parent=15"
      _StyleDefs(87)  =   "Splits(0).Columns(12).EditorStyle:id=53,.parent=17"
      _StyleDefs(88)  =   "Splits(0).Columns(13).Style:id=66,.parent=13"
      _StyleDefs(89)  =   "Splits(0).Columns(13).HeadingStyle:id=63,.parent=14"
      _StyleDefs(90)  =   "Splits(0).Columns(13).FooterStyle:id=64,.parent=15"
      _StyleDefs(91)  =   "Splits(0).Columns(13).EditorStyle:id=65,.parent=17"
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
End
Attribute VB_Name = "FrmMostrarImpContasPagar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim VFT_DATASOURCE  As New XArray
Dim QTD_LINHAS      As Integer
Dim Inconsistencia  As Boolean
Dim ListaInconsistencias As String

Enum INDICE_CAMPOSARQUIVO
    TIPO_DOCUMENTO = 2
    CNPJ_CPF = 3
    Fornecedor = 4
    NUMERO_DOCUMENTO = 5
    VALORDOCUMENTO = 6
    Historico = 7
    DATA_COMPETECIA = 8
    DATA_EMISSAO = 9
    DATA_VENCIMENTO = 10
    CODIDO_CENTROCUSTO = 11
    CODIDO_CONTACONTABIL = 12
    CODIDO_CONTACORRENTE = 13
    
End Enum

Private Sub Form_Load()
AbreArquivo
Me.TDBGrid1.FetchRowStyle = True
End Sub

Function AbreArquivo() As Boolean
    Dim XLT_NOMEARQUIVO                 As String
    Dim XLT_TEXTOLINHA                  As String
    Dim XLI_ARQ                         As Integer
    Dim XLI_NUMLINHA                    As Integer
    
    Dim XLT_TIPODOCUMENTO               As String
    Dim XLT_CPF_CNPJ                    As String
    Dim XLI_FORNECEDOR                  As String
    Dim XLI_NUMDOCUMENTO                As String
    Dim XLF_VALOR                       As String
    Dim XLT_HISTORICO                   As String
    Dim XLD_DTCOMPETENCIA               As String
    Dim XLD_DTEMISSAO                   As String
    Dim XLD_DTVENCIMENTO                As String
    Dim XLT_CODCENTROCUSTO              As String
    Dim XLT_CODCONTACONTABIL            As String
    Dim XLT_CODCONTACORRENTE            As String
    Dim XLT_CHKIMPORTAR                 As CheckBox
    
    
    Dim Cont                            As Integer
    
    Dim XLO_EXCEL As New Excel.Application
    Dim XLO_WB As Excel.Workbook
    Dim XLO_WS As Excel.Worksheet
    Dim XLB_FLAGIMPORTAR As Boolean
    Dim XLB_ADICIONARLINHA As Boolean
      
    XLT_NOMEARQUIVO = XGT_LOCALARQ
    XLI_NUMLINHA = 2
    QTD_LINHAS = 0
    Inconsistencia = False
    XLB_ADICIONARLINHA = False
    
    'Vetor - variavel global do tipo vetor que será preenchido para popular o grid
    VFT_DATASOURCE.ReDim 0, 0, 0, TDBGrid1.Columns.Count - 1
    VFT_DATASOURCE.Clear
    TDBGrid1.Array = VFT_DATASOURCE
    
    If XLT_NOMEARQUIVO <> "" Then
        
        'Abrir o arquivo do Excel
        Set XLO_WB = XLO_EXCEL.Workbooks.Open(XLT_NOMEARQUIVO)
        'Definir qual a planilha de trabalho
        XLO_WB.Sheets(1).Select
        
        If Not XLO_EXCEL.Worksheets(1) Is Nothing Then
    
            'Percorre as linhas da planilha para capturar as informações
            While XLO_WB.Application.Cells(XLI_NUMLINHA, 1) <> "" And _
                  XLO_WB.Application.Cells(XLI_NUMLINHA, 2) <> "" And _
                  XLO_WB.Application.Cells(XLI_NUMLINHA, 4) <> "" And _
                  XLO_WB.Application.Cells(XLI_NUMLINHA, 5) <> "" And _
                  XLO_WB.Application.Cells(XLI_NUMLINHA, 6) <> "" And _
                  XLO_WB.Application.Cells(XLI_NUMLINHA, 7) <> "" And _
                  XLO_WB.Application.Cells(XLI_NUMLINHA, 8) <> "" And _
                  XLO_WB.Application.Cells(XLI_NUMLINHA, 9) <> "" And _
                  XLO_WB.Application.Cells(XLI_NUMLINHA, 10) <> "" And _
                  XLO_WB.Application.Cells(XLI_NUMLINHA, 11) <> "" And _
                  XLO_WB.Application.Cells(XLI_NUMLINHA, 12) <> ""
                    
                'XLB_FLAGIMPORTAR = True
            
                'REDIMENSIONA O VETOR NOVAMENTE PARA INSERIR MAIS UMA LINHA
                'If VFT_DATASOURCE.UpperBound(1) <> 0 Or VFT_DATASOURCE(0, 0) <> Empty Then
                If XLB_ADICIONARLINHA Then
                    VFT_DATASOURCE.Insert 1, VFT_DATASOURCE.UpperBound(1) + 1
                End If
                              
                XLT_TIPODOCUMENTO = XLO_WB.Application.Cells(XLI_NUMLINHA, 1)
                XLT_CPF_CNPJ = XLO_WB.Application.Cells(XLI_NUMLINHA, 2)
                
                If XLO_WB.Application.Cells(XLI_NUMLINHA, 3) <> "" Then
                    XLI_FORNECEDOR = XLO_WB.Application.Cells(XLI_NUMLINHA, 3)
                Else
                    XLI_FORNECEDOR = ""
                End If
                
                
                'REDIMENSIONA O VETOR NOVAMENTE PARA INSERIR MAIS UMA LINHA
                'If VFT_DATASOURCE.UpperBound(1) <> 0 Or VFT_DATASOURCE(0, 0) <> Empty Then
                '    VFT_DATASOURCE.Insert 1, VFT_DATASOURCE.UpperBound(1) + 1
                'End If
                
                
                XLI_NUMDOCUMENTO = XLO_WB.Application.Cells(XLI_NUMLINHA, 4)
                XLF_VALOR = XLO_WB.Application.Cells(XLI_NUMLINHA, 5)
                XLT_HISTORICO = XLO_WB.Application.Cells(XLI_NUMLINHA, 6)
                XLD_DTCOMPETENCIA = XLO_WB.Application.Cells(XLI_NUMLINHA, 7)
                XLD_DTEMISSAO = XLO_WB.Application.Cells(XLI_NUMLINHA, 8)
                XLD_DTVENCIMENTO = XLO_WB.Application.Cells(XLI_NUMLINHA, 9)
                XLT_CODCENTROCUSTO = XLO_WB.Application.Cells(XLI_NUMLINHA, 10)
                XLT_CODCONTACONTABIL = XLO_WB.Application.Cells(XLI_NUMLINHA, 11)
                XLT_CODCONTACORRENTE = XLO_WB.Application.Cells(XLI_NUMLINHA, 12)
                
                        
                'ATRIBUE AO VETOR NA LINHA CORRESPONDENTE OS VALORES LIDOS
                VFT_DATASOURCE(XLI_NUMLINHA - 2, 1) = XLI_NUMLINHA - 1
                VFT_DATASOURCE(XLI_NUMLINHA - 2, INDICE_CAMPOSARQUIVO.TIPO_DOCUMENTO) = XLT_TIPODOCUMENTO
                VFT_DATASOURCE(XLI_NUMLINHA - 2, INDICE_CAMPOSARQUIVO.CNPJ_CPF) = XLT_CPF_CNPJ
                VFT_DATASOURCE(XLI_NUMLINHA - 2, INDICE_CAMPOSARQUIVO.Fornecedor) = XLI_FORNECEDOR
                VFT_DATASOURCE(XLI_NUMLINHA - 2, INDICE_CAMPOSARQUIVO.NUMERO_DOCUMENTO) = XLI_NUMDOCUMENTO
                VFT_DATASOURCE(XLI_NUMLINHA - 2, INDICE_CAMPOSARQUIVO.VALORDOCUMENTO) = XLF_VALOR
                VFT_DATASOURCE(XLI_NUMLINHA - 2, INDICE_CAMPOSARQUIVO.Historico) = XLT_HISTORICO
                VFT_DATASOURCE(XLI_NUMLINHA - 2, INDICE_CAMPOSARQUIVO.DATA_COMPETECIA) = XLD_DTCOMPETENCIA
                VFT_DATASOURCE(XLI_NUMLINHA - 2, INDICE_CAMPOSARQUIVO.DATA_EMISSAO) = XLD_DTEMISSAO
                VFT_DATASOURCE(XLI_NUMLINHA - 2, INDICE_CAMPOSARQUIVO.DATA_VENCIMENTO) = XLD_DTVENCIMENTO
                VFT_DATASOURCE(XLI_NUMLINHA - 2, INDICE_CAMPOSARQUIVO.CODIDO_CENTROCUSTO) = XLT_CODCENTROCUSTO
                VFT_DATASOURCE(XLI_NUMLINHA - 2, INDICE_CAMPOSARQUIVO.CODIDO_CONTACONTABIL) = XLT_CODCONTACONTABIL
                VFT_DATASOURCE(XLI_NUMLINHA - 2, INDICE_CAMPOSARQUIVO.CODIDO_CONTACORRENTE) = XLT_CODCONTACORRENTE

        
                'INCREMENTA UMA LINHA
                XLI_NUMLINHA = XLI_NUMLINHA + 1
                QTD_LINHAS = QTD_LINHAS + 1
                XLB_ADICIONARLINHA = True
        
            Wend
        End If
    End If
    
    ValidarRegistros
    
    TDBGrid1.ReBind
    
    If Inconsistencia Then
        MsgBox "Houve inconsistências nos registros importados. Corrija as inconsistências ou clique em confirmar para salvar apenas os registros válidos.", vbExclamation, "ATENÇÃO"
        MsgBox "Registros inconsistentes:" & vbCrLf & vbCrLf + ListaInconsistencias, vbExclamationm, "ATENÇÃO"
    End If
          
    'Fecha o arquivo
    Close XLI_ARQ
    
    ' Fechar a planilha sem salvar alterações
    ' Para salvar mude False para True
    XLO_WB.Close False

    ' Liberamos a memória
    Set XLO_WB = Nothing
    Set XLO_EXCEL = Nothing
        
    AbreArquivo = True
    
End Function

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
    Dim QtqImportado                    As Integer

    Dim XLO_RelCRNaoImportados          As New ADODB.Recordset
    'Armazena o código do erro gerado pela procedure
    Dim XLT_codErro                     As String
    Dim XFB_PROVISIONA As Boolean   'Indica se a NF deve ou não ser provisionada
    Dim RegistrosValidos As Boolean
    Dim FechaTela As Boolean
    
    XLI_CodAtual = -1
    QtqImportado = 0
    RegistrosValidos = True
    FechaTela = True

    For Index = 0 To VFT_DATASOURCE.UpperBound(1)
        If VFT_DATASOURCE(0, 1) = Empty Then
            RegistrosValidos = False
            Exit For
        ElseIf VFT_DATASOURCE(Index, 1) = "" Or VFT_DATASOURCE(Index, 2) = "" Or VFT_DATASOURCE(Index, 4) = "" Or VFT_DATASOURCE(Index, 5) = "" Or _
            VFT_DATASOURCE(Index, 6) = "" Or VFT_DATASOURCE(Index, 7) = "" Or VFT_DATASOURCE(Index, 8) = "" Or VFT_DATASOURCE(Index, 9) = "" Or _
            VFT_DATASOURCE(Index, 10) = "" Or VFT_DATASOURCE(Index, 11) = "" Or VFT_DATASOURCE(Index, 12) = "" Then

                RegistrosValidos = False
                Exit For
        End If
    Next Index
    
    If RegistrosValidos = True Then
    
        'Percorre todo array contendo os dados a serem importados
        For Cont = 0 To VFT_DATASOURCE.UpperBound(1)
        
        If VFT_DATASOURCE(Cont, 0) <> 0 Then 'Se o checkbox estiver marcado para importar
                
                If XGT_TIPOEXPORTACAO = "PC" Then
                    If Month(CDate(VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.DATA_VENCIMENTO))) = Month(CDate(VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.DATA_COMPETECIA))) Then
                         If (XGI_QTDDIASPROVISAO > 0) Or (XGI_QTDDIASPROVISAO = 0) Then '13/04/10
                             If ((CDate(VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.DATA_VENCIMENTO)) - CDate(VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.DATA_COMPETECIA))) >= XGI_QTDDIASPROVISAO) Then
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
                End If
              
                '***************CONTABILIDADE*******************
                If XFB_PROVISIONA Then
                    If funMesFechado(CDate(VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.DATA_COMPETECIA))) <> "A" Then
                        XLT_DetalheErro = "Não é possível cadastrar a Nota nessa data, pois o mês contábil já foi fechado. "
                        FechaTela = False
                       'GoTo Erro
                        Exit Sub
                    End If
                End If
                
                 
                'insere a conta a receber
                If VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.DATA_COMPETECIA) = VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.DATA_EMISSAO) Then
                
                    'O controle de transação é feito na procedure
                               
                               
                    'Pega o numero do faturamento da NF
                    XLI_NumFat = FunPegaGuardaUltimo("F")
                           
                    With XLO_COMANDO
                        .CommandTimeout = 0
                        .CommandText = "sp_ins_ContasPagar"
                        .CommandType = adCmdStoredProc
                        Set XLO_COMANDO.ActiveConnection = Conexao
                        'Cria automaticamente todos os parâmetros dentro do objeto Comando
                        .Parameters.Refresh
                    End With
        
                    'Adiciona os parâmetros a procedure
                    XLO_COMANDO.Parameters(1).Value = CInt(VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.TIPO_DOCUMENTO))
                    XLO_COMANDO.Parameters(2).Value = VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.CNPJ_CPF)
                    XLO_COMANDO.Parameters(3).Value = VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.NUMERO_DOCUMENTO)
                    XLO_COMANDO.Parameters(4).Value = CDate(VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.DATA_COMPETECIA))
                    XLO_COMANDO.Parameters(5).Value = CDate(VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.DATA_EMISSAO))
                    XLO_COMANDO.Parameters(6).Value = CDec(VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.VALORDOCUMENTO))
                    XLO_COMANDO.Parameters(7).Value = VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.CODIDO_CENTROCUSTO)
                    XLO_COMANDO.Parameters(8).Value = VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.CODIDO_CONTACONTABIL)
                    XLO_COMANDO.Parameters(9).Value = CDate(VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.DATA_VENCIMENTO))
                    XLO_COMANDO.Parameters(10).Value = CInt(VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.CODIDO_CONTACORRENTE))
                    XLO_COMANDO.Parameters(11).Value = FunNulo(FunTrataString(VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.Historico)))
                    XLO_COMANDO.Parameters(12).Value = PCodEmpresa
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
                        FechaTela = False
                        'GoTo Erro
                    Else
                        If XFB_PROVISIONA And XLI_NumFat <> 0 Then
                                SubProvisao Conversion.CLng(XLI_NumFat), CDate(VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.DATA_COMPETECIA))
                        End If
                    End If
                    
                    QtqImportado = QtqImportado + 1
                       
                Else
        
                   If VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.DATA_COMPETECIA) <> VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.DATA_EMISSAO) Then
                        XLT_DetalheErro = XLT_DetalheErro + " Data de Entrada e Data de Emissão são diferentes"
                   End If
                End If
            End If
        Next Cont
     
    If FechaTela Then
        Unload Me
        If QtqImportado > 0 Then
            MsgBox CStr(QtqImportado) + " registro(s) importado(s) com sucesso.", vbInformation, "INFORMAÇÃO"
        Else
            MsgBox "Não houve importação de registros.", vbInformation, "INFORMAÇÃO"
        End If
    End If
    
    Else
        MsgBox "Existem campos não preenchidos no arquivo.", vbExclamation, "ATENÇÃO"
    End If
      
Exit Sub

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

Function ValidarRegistros()
    
    Dim Cont As Integer
    Dim TipoDocumento As String
    Dim CodFornecedor As String
    Dim CentroCusto As String
    Dim ContaContabil As String
    Dim ContaCorrente As String
    Dim XLO_REGISTRO As New ADODB.Recordset
    
    ListaInconsistencias = Empty
     
     For Cont = 0 To VFT_DATASOURCE.UpperBound(1)
     
     VFT_DATASOURCE(Cont, 0) = 1 'Marca o checkbox por padrão
     
     TipoDocumento = VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.TIPO_DOCUMENTO)
     Set XLO_REGISTRO = Conexao.Execute("SELECT tido_cd_TipoDoc FROM TipoDocumentos WHERE tido_cd_TipoDoc = " + TipoDocumento)
     If XLO_REGISTRO.BOF = True And XLO_REGISTRO.EOF = True Then
        VFT_DATASOURCE(Cont, 0) = 0
        Inconsistencia = True
        ListaInconsistencias = ListaInconsistencias + "Linha " + CStr(Cont + 1) + ": Tipo de Documento." & vbCrLf
     End If
     
     CodFornecedor = VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.CNPJ_CPF)
     Set XLO_REGISTRO = Conexao.Execute("SELECT focl_cd_FornCli FROM FornClientes WHERE focl_tx_Classe = 'F' AND focl_tx_CgcCpf = '" + CodFornecedor + "'")
     If XLO_REGISTRO.BOF = True And XLO_REGISTRO.EOF = True Then
        VFT_DATASOURCE(Cont, 0) = 0
        Inconsistencia = True
        ListaInconsistencias = ListaInconsistencias + "Linha " + CStr(Cont + 1) + ": Código do Fornecedor." & vbCrLf
     End If
     
     CentroCusto = VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.CODIDO_CENTROCUSTO)
     Set XLO_REGISTRO = Conexao.Execute("SELECT cere_cd_Pcr FROM CentroResultados WHERE cere_cd_Estruturado = '" + CentroCusto + "' AND empr_cd_Empresa = " + CStr(PCodEmpresa))
     If XLO_REGISTRO.BOF = True And XLO_REGISTRO.EOF = True Then
        VFT_DATASOURCE(Cont, 0) = 0
        Inconsistencia = True
        ListaInconsistencias = ListaInconsistencias + "Linha " + CStr(Cont + 1) + ": Centro de Custo." & vbCrLf
     End If
     
     ContaContabil = VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.CODIDO_CONTACONTABIL)
     Set XLO_REGISTRO = Conexao.Execute("SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_Estruturado = '" + ContaContabil + "' AND empr_cd_Empresa = " + CStr(PCodEmpresa))
     If XLO_REGISTRO.BOF = True And XLO_REGISTRO.EOF = True Then
        VFT_DATASOURCE(Cont, 0) = 0
        Inconsistencia = True
        ListaInconsistencias = ListaInconsistencias + "Linha " + CStr(Cont + 1) + ": Conta Contábil." & vbCrLf
     End If
     
     ContaCorrente = VFT_DATASOURCE(Cont, INDICE_CAMPOSARQUIVO.CODIDO_CONTACORRENTE)
     Set XLO_REGISTRO = Conexao.Execute("SELECT coco_cd_codigo FROM ContasCorrente WHERE coco_cd_codigo = CONVERT(INT, " + ContaCorrente + ")")
     If XLO_REGISTRO.BOF = True And XLO_REGISTRO.EOF = True Then
        VFT_DATASOURCE(Cont, 0) = 0
        Inconsistencia = True
        ListaInconsistencias = ListaInconsistencias + "Linha " + CStr(Cont + 1) + ": Conta Corrente." & vbCrLf
     End If
     
     Next Cont
     
End Function
