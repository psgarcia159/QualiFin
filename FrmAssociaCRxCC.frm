VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmAssociaCRxCC 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Associa Conta Contábil a Centro de Resultado"
   ClientHeight    =   9420
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12405
   LinkTopic       =   "Associa Conta Contábil a Centro de Resultado"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9420
   ScaleWidth      =   12405
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   9120
      TabIndex        =   3
      Top             =   8880
      Width           =   1455
   End
   Begin VB.CommandButton cmdSair 
      Caption         =   "&Sair"
      Height          =   375
      Left            =   10680
      TabIndex        =   2
      Top             =   8880
      Width           =   1455
   End
   Begin VB.CommandButton cmdGravar 
      Caption         =   "&Gravar"
      Height          =   375
      Left            =   7560
      TabIndex        =   1
      Top             =   8880
      Width           =   1455
   End
   Begin TrueDBGrid70.TDBGrid tdbGrid1 
      Height          =   7785
      Left            =   120
      TabIndex        =   0
      Top             =   840
      Width           =   12105
      _ExtentX        =   21352
      _ExtentY        =   13732
      _LayoutType     =   4
      _RowHeight      =   28
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Código Interno"
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Código Estruturado"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Código Reduzido"
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Descrição"
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   84
      Columns(4)._MaxComboItems=   5
      Columns(4).ValueItems(0)._DefaultItem=   0
      Columns(4).ValueItems(0).Value=   "N"
      Columns(4).ValueItems(0).Value.vt=   8
      Columns(4).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(4).ValueItems(0).DisplayValue(0)=   "bHQAACYEAABCTSYEAAAAAAAANgAAACgAAAASAAAAEgAAAAEAGAAAAAAA8AMAAAAAAAAAAAAAAAAA"
      Columns(4).ValueItems(0).DisplayValue(1)=   "AAAAAAD/////////////////////////////////////////////////////////////////////"
      Columns(4).ValueItems(0).DisplayValue(2)=   "//8AAP//////////////////////////////////////////////////////////////////////"
      Columns(4).ValueItems(0).DisplayValue(3)=   "/wAA////////////////////////////////////////////////////////////////////////"
      Columns(4).ValueItems(0).DisplayValue(4)=   "AAD///////////////////////////////////////////////////////////////////////8A"
      Columns(4).ValueItems(0).DisplayValue(5)=   "AP///////////4CAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgP///////////////wAA"
      Columns(4).ValueItems(0).DisplayValue(6)=   "////////////gICA////////////////////////////////////gICA////////////////AAD/"
      Columns(4).ValueItems(0).DisplayValue(7)=   "//////////+AgID///////////////////////////////////+AgID///////////////8AAP//"
      Columns(4).ValueItems(0).DisplayValue(8)=   "/////////4CAgP///////////////////////////////////4CAgP///////////////wAA////"
      Columns(4).ValueItems(0).DisplayValue(9)=   "////////gICA////////////////////////////////////gICA////////////////AAD/////"
      Columns(4).ValueItems(0).DisplayValue(10)=   "//////+AgID///////////////////////////////////+AgID///////////////8AAP//////"
      Columns(4).ValueItems(0).DisplayValue(11)=   "/////4CAgP///////////////////////////////////4CAgP///////////////wAA////////"
      Columns(4).ValueItems(0).DisplayValue(12)=   "////gICA////////////////////////////////////gICA////////////////AAD/////////"
      Columns(4).ValueItems(0).DisplayValue(13)=   "//+AgID///////////////////////////////////+AgID///////////////8AAP//////////"
      Columns(4).ValueItems(0).DisplayValue(14)=   "/4CAgP///////////////////////////////////4CAgP///////////////wAA////////////"
      Columns(4).ValueItems(0).DisplayValue(15)=   "gICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICA////////////////AAD/////////////"
      Columns(4).ValueItems(0).DisplayValue(16)=   "//////////////////////////////////////////////////////////8AAP//////////////"
      Columns(4).ValueItems(0).DisplayValue(17)=   "/////////////////////////////////////////////////////////wAA////////////////"
      Columns(4).ValueItems(0).DisplayValue(18)=   "////////////////////////////////////////////////////////AAA="
      Columns(4).ValueItems(0).DisplayValue.vt=   9
      Columns(4).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(4).ValueItems(1)._DefaultItem=   0
      Columns(4).ValueItems(1).Value=   "S"
      Columns(4).ValueItems(1).Value.vt=   8
      Columns(4).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(4).ValueItems(1).DisplayValue(0)=   "bHQAABIEAABCTRIEAAAAAAAANgAAACgAAAARAAAAEwAAAAEAGAAAAAAA3AMAAAAAAAAAAAAAAAAA"
      Columns(4).ValueItems(1).DisplayValue(1)=   "AAAAAAD///////////////////////////////////////////////////////////////////8A"
      Columns(4).ValueItems(1).DisplayValue(2)=   "////////////////////////////////////////////////////////////////////AP//////"
      Columns(4).ValueItems(1).DisplayValue(3)=   "/////////////////////////////////////////////////////////////wD/////////////"
      Columns(4).ValueItems(1).DisplayValue(4)=   "//////////////////////////////////////////////////////8A////////////gICAgICA"
      Columns(4).ValueItems(1).DisplayValue(5)=   "gICAgICAgICAgICAgICAgICAgICAgICAgICA////////////AP///////////4CAgP//////////"
      Columns(4).ValueItems(1).DisplayValue(6)=   "/////////////////////////4CAgP///////////wD///////////+AgID///////////8AAAD/"
      Columns(4).ValueItems(1).DisplayValue(7)=   "//////////////////+AgID///////////8A////////////gICA////////AAAAAAAAAAAA////"
      Columns(4).ValueItems(1).DisplayValue(8)=   "////////////gICA////////////AP///////////4CAgP///wAAAAAAAAAAAAAAAAAAAP//////"
      Columns(4).ValueItems(1).DisplayValue(9)=   "/////4CAgP///////////wD///////////+AgID///8AAAAAAAD///8AAAAAAAAAAAD///////+A"
      Columns(4).ValueItems(1).DisplayValue(10)=   "gID///////////8A////////////gICA////AAAA////////////AAAAAAAAAAAA////gICA////"
      Columns(4).ValueItems(1).DisplayValue(11)=   "////////AP///////////4CAgP///////////////////////wAAAAAAAP///4CAgP//////////"
      Columns(4).ValueItems(1).DisplayValue(12)=   "/wD///////////+AgID///////////////////////////8AAAD///+AgID///////////8A////"
      Columns(4).ValueItems(1).DisplayValue(13)=   "////////gICA////////////////////////////////////gICA////////////AP//////////"
      Columns(4).ValueItems(1).DisplayValue(14)=   "/4CAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgP///////////wD/////////////////"
      Columns(4).ValueItems(1).DisplayValue(15)=   "//////////////////////////////////////////////////8A////////////////////////"
      Columns(4).ValueItems(1).DisplayValue(16)=   "////////////////////////////////////////////AP//////////////////////////////"
      Columns(4).ValueItems(1).DisplayValue(17)=   "/////////////////////////////////////wD/////////////////////////////////////"
      Columns(4).ValueItems(1).DisplayValue(18)=   "//////////////////////////////8A"
      Columns(4).ValueItems(1).DisplayValue.vt=   9
      Columns(4).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(4).ValueItems.Count=   2
      Columns(4).Caption=   "Selecionar"
      Columns(4).DataField=   ""
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   5
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   4
      Splits(0).RecordSelectorWidth=   503
      Splits(0).AllowColMove=   -1  'True
      Splits(0).FetchRowStyle=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=5"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1048848"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=2778"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=2699"
      Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=1049104"
      Splits(0)._ColumnProps(13)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(14)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(15)=   "Column(2).Width=2725"
      Splits(0)._ColumnProps(16)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(17)=   "Column(2)._WidthInPix=2646"
      Splits(0)._ColumnProps(18)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._ColStyle=1048848"
      Splits(0)._ColumnProps(20)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(21)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(22)=   "Column(3).Width=10081"
      Splits(0)._ColumnProps(23)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(24)=   "Column(3)._WidthInPix=10001"
      Splits(0)._ColumnProps(25)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(26)=   "Column(3)._ColStyle=1048848"
      Splits(0)._ColumnProps(27)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(28)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(29)=   "Column(4).Width=609"
      Splits(0)._ColumnProps(30)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(31)=   "Column(4)._WidthInPix=529"
      Splits(0)._ColumnProps(32)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(33)=   "Column(4)._ColStyle=1049105"
      Splits(0)._ColumnProps(34)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(35)=   "Column(4).Order=5"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   3
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      DataMode        =   4
      DefColWidth     =   1,134
      HeadLines       =   2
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
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=224,.bold=0,.fontsize=825,.italic=0"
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
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=20,.parent=43"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=17,.parent=44"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=18,.parent=45"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=19,.parent=47"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=62,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=59,.parent=44,.alignment=2"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=60,.parent=45"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=61,.parent=47"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=82,.parent=43"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=79,.parent=44"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=80,.parent=45"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=81,.parent=47"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=16,.parent=43"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=13,.parent=44"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=14,.parent=45"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=15,.parent=47"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=70,.parent=43,.alignment=2,.valignment=2"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=67,.parent=44,.alignment=2"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=68,.parent=45"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=69,.parent=47"
      _StyleDefs(56)  =   "Named:id=33:Normal"
      _StyleDefs(57)  =   ":id=33,.parent=0"
      _StyleDefs(58)  =   "Named:id=34:Heading"
      _StyleDefs(59)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(60)  =   ":id=34,.wraptext=-1"
      _StyleDefs(61)  =   "Named:id=35:Footing"
      _StyleDefs(62)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(63)  =   "Named:id=36:Selected"
      _StyleDefs(64)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(65)  =   "Named:id=37:Caption"
      _StyleDefs(66)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(67)  =   "Named:id=38:HighlightRow"
      _StyleDefs(68)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(69)  =   "Named:id=39:EvenRow"
      _StyleDefs(70)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(71)  =   "Named:id=40:OddRow"
      _StyleDefs(72)  =   ":id=40,.parent=33"
      _StyleDefs(73)  =   "Named:id=41:RecordSelector"
      _StyleDefs(74)  =   ":id=41,.parent=34"
      _StyleDefs(75)  =   "Named:id=42:FilterBar"
      _StyleDefs(76)  =   ":id=42,.parent=33"
   End
   Begin MSMask.MaskEdBox MskPcr 
      Height          =   330
      Left            =   1440
      TabIndex        =   4
      Top             =   240
      Width           =   855
      _ExtentX        =   1508
      _ExtentY        =   582
      _Version        =   393216
      MaxLength       =   20
      PromptChar      =   " "
   End
   Begin MSDataListLib.DataCombo CboPcr 
      Bindings        =   "FrmAssociaCRxCC.frx":0000
      DataSource      =   "DatPcr"
      Height          =   330
      Left            =   2400
      TabIndex        =   5
      Top             =   240
      Width           =   6075
      _ExtentX        =   10716
      _ExtentY        =   582
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "desccombo"
      BoundColumn     =   "cere_cd_Pcr"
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
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   120
      Top             =   8760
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
   Begin VB.Label LblPcr 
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
      Height          =   315
      Left            =   120
      TabIndex        =   6
      Top             =   300
      Width           =   1245
   End
End
Attribute VB_Name = "FrmAssociaCRxCC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Vetor1 As New XArray

Private Sub PopulaGrid()

    Dim XLO_VERIFICA As ADODB.Recordset
    
    FrmAssociaCRxCC.MousePointer = vbHourglass
    
    If CboPcr.Text <> "" Then
        DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
        If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
            MsgBox "Este item do Centro de Resultado não é analítico.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPcr.BoundText = MskPcr.Text
            CboPcr.SetFocus
            Exit Sub
        Else
            CmdImprimir.Enabled = True
            
            FrmAssociaCRxCC.MousePointer = vbHourglass
            MskPcr.PromptInclude = False
            MskPcr.Text = CboPcr.BoundText
            MskPcr.PromptInclude = True
            
            Dim Sql  As String
            Sql = "SELECT" & _
                  "      plco.plco_cd_Conta" & _
                  "     ,plco.plco_cd_Estruturado" & _
                  "     ,plco.plco_cd_CodReduzido" & _
                  "     ,plco.plco_tx_DescContabil" & _
                  "     ,1 AS plco_bl_Selecionado" & _
                  "     ,plco.empr_cd_Empresa" & _
                  "     ,cere.cere_cd_Pcr " & _
                  "FROM  PlanoContas plco " & _
                  "      INNER JOIN CR_CC ON CR_CC.plco_cd_Conta = plco.plco_cd_Conta AND CR_CC.empr_cd_Empresa = plco.empr_cd_Empresa " & _
                  "      INNER JOIN CentroResultados cere ON cere.cere_cd_Pcr = CR_CC.cere_cd_Pcr " & _
                  "WHERE plco.empr_cd_Empresa = " & PCodEmpresa & _
                  "  AND cere.cere_cd_Pcr = '" & MskPcr.Text & "'" & _
                  "  AND plco_tx_tipo = 'A' " & _
                  "  AND substring(plco_cd_Estruturado, 1, 1) in ('3', '4', '5') "
                  
                ' "  AND natu_cd_Natureza in (3, 4, 5) "

            Sql = Sql & "  Union  "

            Sql = Sql & _
                  "SELECT" & _
                  "      plco.plco_cd_Conta" & _
                  "     ,plco.plco_cd_Estruturado" & _
                  "     ,plco.plco_cd_CodReduzido" & _
                  "     ,plco.plco_tx_DescContabil" & _
                  "     ,0 AS plco_bl_Selecionado" & _
                  "     ,plco.empr_cd_Empresa" & _
                  "     ,cere.cere_cd_Pcr " & _
                  "FROM  PlanoContas plco " & _
                  "      LEFT JOIN Empresas empr ON plco.empr_cd_Empresa = empr.empr_cd_Empresa " & _
                  "      LEFT JOIN CentroResultados cere ON cere.empr_cd_Empresa = cere.empr_cd_Empresa " & _
                  "      LEFT JOIN CR_CC ON CR_CC.cere_cd_Pcr = cere.cere_cd_Pcr AND CR_CC.empr_cd_Empresa = empr.empr_cd_Empresa AND CR_CC.plco_cd_Conta = plco.plco_cd_Conta  " & _
                  "WHERE plco.empr_cd_Empresa = " & PCodEmpresa & _
                  "  AND cere.cere_cd_Pcr = '" & MskPcr.Text & "'" & _
                  "  AND CR_CC.empr_cd_Empresa IS NULL " & _
                  "  AND plco_tx_tipo = 'A' " & _
                  "  AND substring(plco_cd_Estruturado, 1, 1) in ('3', '4', '5') "

                ' "  AND natu_cd_Natureza in (3, 4, 5) "
                       
            Sql = Sql & "ORDER BY plco.plco_cd_Estruturado "
           
            SubQOpenRecordset XLO_VERIFICA, Sql, Estatico
            
            'Se possue conta Atrelada
            If Not (XLO_VERIFICA.EOF) Then
            
                 subCarregaVetor Sql, Array("plco_cd_Conta", "plco_cd_Estruturado", "plco_cd_CodReduzido", "plco_tx_DescContabil", _
                 "plco_bl_Selecionado"), Vetor1, TDBGrid1

            'Else
                ' Se não existe conta atrelada
            End If
             
            TDBGrid1.SetFocus
            TDBGrid1.Refresh
             
            If Vetor1(0, 0) = Empty Then
            
               CmdImprimir = False
               cmdGravar.Enabled = False
               CmdSair.Enabled = True
               
            Else
            
                TDBGrid1.MoveFirst
                
            End If
           
        End If
        
    End If
    
    FrmAssociaCRxCC.MousePointer = vbDefault

End Sub


Private Sub cmdGravar_Click()

    On Error GoTo TrataErro

    Me.MousePointer = vbHourglass
        
    Dim XFT_SQL As String
    Dim XLI_CONT As Integer
    
    CmdImprimir.Enabled = True
    TDBGrid1.MoveFirst
    
    If Not (TDBGrid1.EOF) Then
    
        ' Remove todos os vinculos entre contas para o CR definido
        ' ---------------------------------------------------------------------------
        XFT_SQL = "DELETE FROM CR_CC WHERE cere_cd_Pcr = '" & Trim(MskPcr.Text) & "' "
        
        Conexao.Execute (XFT_SQL)
        
        TDBGrid1.MoveFirst
        
        ' Adiciona os vinculos entre CR e Contas, para as contas marcadas no Grid
        ' ---------------------------------------------------------------------------
        For XLI_CONT = 0 To Vetor1.UpperBound(1)
        
            If TDBGrid1.Columns("Selecionar").Value <> "0" Then
        
               XFT_SQL = "INSERT INTO CR_CC (cere_cd_Pcr, plco_cd_Conta, empr_cd_Empresa) VALUES (" & _
               "'" & Trim(MskPcr.Text) & "', '" & Vetor1(TDBGrid1.Bookmark) & "', " & PCodEmpresa & ") "
        
               Conexao.Execute (XFT_SQL)
               
            End If
            
            TDBGrid1.MoveNext
            
        Next
    
        subLimpaVetor Vetor1, TDBGrid1
        
    End If
    
    CmdImprimir.Enabled = False
    Me.MousePointer = vbDefault
    PopulaGrid
    
    Exit Sub
    
   ' Me.MousePointer = vbDefault
    
TrataErro:
    funTrataErros (ComMensagem)

End Sub

Private Sub CmdImprimir_Click()
    ImprimeRelatorio ("SELECT * FROM ConsFinRelCr_CC WHERE cere_cd_Pcr = '" & Trim(MskPcr.Text) & "' AND empr_cd_empresa = " & PCodEmpresa & " ORDER BY plco_cd_Estruturado")
End Sub

Private Sub CmdSair_Click()
    Unload Me
End Sub

Private Sub Form_Load()
On Error GoTo TrataErro
    subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
Exit Sub

TrataErro:
    funTrataErros ComMensagem
End Sub

Private Sub MskPcr_GotFocus()
    Call subSelecionaMSK(MskPcr)
End Sub

Private Sub MskPcr_LostFocus()
'    MskPcr.PromptInclude = False
    If MskPcr.Text <> "" Then
'        If Len(MskPcr.Text) <> Len(pPCRmascara) And pPCRnivel = 1 Then
'            MskPcr.Text = funFormataCCusto(MskPcr.Text)
'        End If
    
'        MskPcr.Mask = pPCRmascara
'        MskPcr.PromptInclude = True
        CboPcr.BoundText = MskPcr.Text
        If CboPcr.Text = "" Then
            MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            If MskPcr.Visible = True Then MskPcr.SetFocus
        End If
    End If
    MskPcr.PromptInclude = True
End Sub

Private Sub CboPcr_Change()
    PopulaGrid
End Sub

Private Sub subHabilitaBotoes()
    cmdGravar.Enabled = True
    CmdSair.Enabled = True
End Sub

Private Sub ImprimeRelatorio(Comando As String)

    'Abre os recordsets e verifica se eles possuem dados
  
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(Comando)

    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & PCodEmpresa)
      
    'Carrega os relatórios
    FrmVisRelatorios.Caption = "Listagem de Vinculação CR - C/C"
    
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelAssociaCRxCC.rpt")

    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
    
    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("CR").Text = Chr(34) & Trim(Mid(CboPcr.Text, 1, Len(CboPcr.Text) - 8)) & Trim(Mid(CboPcr.Text, Len(CboPcr.Text) - 8, Len(CboPcr.Text))) & Chr(34)
    End With

    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    FrmAssociaCRxCC.MousePointer = vbDefault

End Sub

