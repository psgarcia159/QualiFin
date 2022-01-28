VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form TelaConcBancaria 
   Caption         =   "Conciliação Bancária"
   ClientHeight    =   4515
   ClientLeft      =   60
   ClientTop       =   1380
   ClientWidth     =   10575
   Icon            =   "TelaConcBancaria.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   4515
   ScaleWidth      =   10575
   WindowState     =   2  'Maximized
   Begin Threed.SSPanel PnlDados 
      Height          =   1305
      Left            =   120
      TabIndex        =   12
      Top             =   75
      Width           =   10425
      _Version        =   65536
      _ExtentX        =   18389
      _ExtentY        =   2302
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
      Begin VB.TextBox TxtCCorrente 
         Height          =   330
         Left            =   1500
         MaxLength       =   4
         TabIndex        =   5
         Top             =   855
         Width           =   450
      End
      Begin VB.Frame FraTipo 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   4440
         TabIndex        =   17
         Top             =   120
         Width           =   4095
         Begin VB.OptionButton OptAmbos 
            Caption         =   "Ambos"
            Height          =   200
            Left            =   3120
            TabIndex        =   4
            Top             =   240
            Width           =   855
         End
         Begin VB.OptionButton OptConciliado 
            Caption         =   "Conciliado"
            Height          =   200
            Left            =   120
            TabIndex        =   2
            Top             =   240
            Width           =   1095
         End
         Begin VB.OptionButton OptNaoConciliado 
            Caption         =   "Não Conciliado"
            Height          =   200
            Left            =   1440
            TabIndex        =   3
            Top             =   240
            Value           =   -1  'True
            Width           =   1455
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Período"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   240
         TabIndex        =   13
         Top             =   120
         Width           =   4095
         Begin MSComCtl2.DTPicker DtpInicio 
            Height          =   315
            Left            =   720
            TabIndex        =   0
            Top             =   225
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   153616385
            CurrentDate     =   37455
         End
         Begin MSComCtl2.DTPicker DtpFim 
            Height          =   315
            Left            =   2610
            TabIndex        =   1
            Top             =   225
            Width           =   1365
            _ExtentX        =   2408
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   153616385
            CurrentDate     =   37455
         End
         Begin VB.Label Lblinicio 
            Alignment       =   2  'Center
            Caption         =   "Início:"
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
            Left            =   60
            TabIndex        =   15
            Top             =   270
            Width           =   735
         End
         Begin VB.Label lblfim 
            Alignment       =   2  'Center
            Caption         =   "Fim:"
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
            Left            =   2205
            TabIndex        =   14
            Top             =   270
            Width           =   375
         End
      End
      Begin MSAdodcLib.Adodc DatContaCorrente 
         Height          =   330
         Left            =   2370
         Top             =   840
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
      Begin Threed.SSCommand CmdPesquisar 
         Height          =   330
         Left            =   9360
         TabIndex        =   7
         Top             =   855
         Width           =   915
         _Version        =   65536
         _ExtentX        =   1614
         _ExtentY        =   582
         _StockProps     =   78
         Caption         =   "&Pesquisar"
      End
      Begin MSDataListLib.DataCombo CboCCorrente 
         Bindings        =   "TelaConcBancaria.frx":0442
         Height          =   330
         Left            =   1995
         TabIndex        =   6
         Top             =   855
         Width           =   7290
         _ExtentX        =   12859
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
      Begin VB.Label Lblbanco 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BackStyle       =   0  'Transparent
         Caption         =   "Banco/Agência:"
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
         Left            =   60
         TabIndex        =   16
         Top             =   885
         Width           =   1425
      End
   End
   Begin TrueDBGrid70.TDBGrid TDBGrid1 
      Height          =   2625
      Left            =   120
      TabIndex        =   8
      Top             =   1440
      Width           =   10425
      _ExtentX        =   18389
      _ExtentY        =   4630
      _LayoutType     =   4
      _RowHeight      =   28
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Data Pag./Rec."
      Columns(0).DataField=   ""
      Columns(0).NumberFormat=   "dd/mm/yy"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Doc. Pag./Rec."
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "CodTipoPagRec"
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Tipo Pag./Rec."
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Tipo"
      Columns(4).DataField=   ""
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Valor"
      Columns(5).DataField=   ""
      Columns(5).NumberFormat=   "Standard"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   80
      Columns(6)._MaxComboItems=   5
      Columns(6).ValueItems(0)._DefaultItem=   0
      Columns(6).ValueItems(0).Value=   "N"
      Columns(6).ValueItems(0).Value.vt=   8
      Columns(6).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(6).ValueItems(0).DisplayValue(0)=   "bHQAACYEAABCTSYEAAAAAAAANgAAACgAAAASAAAAEgAAAAEAGAAAAAAA8AMAAAAAAAAAAAAAAAAA"
      Columns(6).ValueItems(0).DisplayValue(1)=   "AAAAAAD/////////////////////////////////////////////////////////////////////"
      Columns(6).ValueItems(0).DisplayValue(2)=   "//8AAP//////////////////////////////////////////////////////////////////////"
      Columns(6).ValueItems(0).DisplayValue(3)=   "/wAA////////////////////////////////////////////////////////////////////////"
      Columns(6).ValueItems(0).DisplayValue(4)=   "AAD///////////////////////////////////////////////////////////////////////8A"
      Columns(6).ValueItems(0).DisplayValue(5)=   "AP///////////4CAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgP///////////////wAA"
      Columns(6).ValueItems(0).DisplayValue(6)=   "////////////gICA////////////////////////////////////gICA////////////////AAD/"
      Columns(6).ValueItems(0).DisplayValue(7)=   "//////////+AgID///////////////////////////////////+AgID///////////////8AAP//"
      Columns(6).ValueItems(0).DisplayValue(8)=   "/////////4CAgP///////////////////////////////////4CAgP///////////////wAA////"
      Columns(6).ValueItems(0).DisplayValue(9)=   "////////gICA////////////////////////////////////gICA////////////////AAD/////"
      Columns(6).ValueItems(0).DisplayValue(10)=   "//////+AgID///////////////////////////////////+AgID///////////////8AAP//////"
      Columns(6).ValueItems(0).DisplayValue(11)=   "/////4CAgP///////////////////////////////////4CAgP///////////////wAA////////"
      Columns(6).ValueItems(0).DisplayValue(12)=   "////gICA////////////////////////////////////gICA////////////////AAD/////////"
      Columns(6).ValueItems(0).DisplayValue(13)=   "//+AgID///////////////////////////////////+AgID///////////////8AAP//////////"
      Columns(6).ValueItems(0).DisplayValue(14)=   "/4CAgP///////////////////////////////////4CAgP///////////////wAA////////////"
      Columns(6).ValueItems(0).DisplayValue(15)=   "gICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICA////////////////AAD/////////////"
      Columns(6).ValueItems(0).DisplayValue(16)=   "//////////////////////////////////////////////////////////8AAP//////////////"
      Columns(6).ValueItems(0).DisplayValue(17)=   "/////////////////////////////////////////////////////////wAA////////////////"
      Columns(6).ValueItems(0).DisplayValue(18)=   "////////////////////////////////////////////////////////AAA="
      Columns(6).ValueItems(0).DisplayValue.vt=   9
      Columns(6).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(1)._DefaultItem=   0
      Columns(6).ValueItems(1).Value=   "S"
      Columns(6).ValueItems(1).Value.vt=   8
      Columns(6).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(6).ValueItems(1).DisplayValue(0)=   "bHQAABIEAABCTRIEAAAAAAAANgAAACgAAAARAAAAEwAAAAEAGAAAAAAA3AMAAAAAAAAAAAAAAAAA"
      Columns(6).ValueItems(1).DisplayValue(1)=   "AAAAAAD///////////////////////////////////////////////////////////////////8A"
      Columns(6).ValueItems(1).DisplayValue(2)=   "////////////////////////////////////////////////////////////////////AP//////"
      Columns(6).ValueItems(1).DisplayValue(3)=   "/////////////////////////////////////////////////////////////wD/////////////"
      Columns(6).ValueItems(1).DisplayValue(4)=   "//////////////////////////////////////////////////////8A////////////gICAgICA"
      Columns(6).ValueItems(1).DisplayValue(5)=   "gICAgICAgICAgICAgICAgICAgICAgICAgICA////////////AP///////////4CAgP//////////"
      Columns(6).ValueItems(1).DisplayValue(6)=   "/////////////////////////4CAgP///////////wD///////////+AgID///////////8AAAD/"
      Columns(6).ValueItems(1).DisplayValue(7)=   "//////////////////+AgID///////////8A////////////gICA////////AAAAAAAAAAAA////"
      Columns(6).ValueItems(1).DisplayValue(8)=   "////////////gICA////////////AP///////////4CAgP///wAAAAAAAAAAAAAAAAAAAP//////"
      Columns(6).ValueItems(1).DisplayValue(9)=   "/////4CAgP///////////wD///////////+AgID///8AAAAAAAD///8AAAAAAAAAAAD///////+A"
      Columns(6).ValueItems(1).DisplayValue(10)=   "gID///////////8A////////////gICA////AAAA////////////AAAAAAAAAAAA////gICA////"
      Columns(6).ValueItems(1).DisplayValue(11)=   "////////AP///////////4CAgP///////////////////////wAAAAAAAP///4CAgP//////////"
      Columns(6).ValueItems(1).DisplayValue(12)=   "/wD///////////+AgID///////////////////////////8AAAD///+AgID///////////8A////"
      Columns(6).ValueItems(1).DisplayValue(13)=   "////////gICA////////////////////////////////////gICA////////////AP//////////"
      Columns(6).ValueItems(1).DisplayValue(14)=   "/4CAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgP///////////wD/////////////////"
      Columns(6).ValueItems(1).DisplayValue(15)=   "//////////////////////////////////////////////////8A////////////////////////"
      Columns(6).ValueItems(1).DisplayValue(16)=   "////////////////////////////////////////////AP//////////////////////////////"
      Columns(6).ValueItems(1).DisplayValue(17)=   "/////////////////////////////////////wD/////////////////////////////////////"
      Columns(6).ValueItems(1).DisplayValue(18)=   "//////////////////////////////8A"
      Columns(6).ValueItems(1).DisplayValue.vt=   9
      Columns(6).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems.Count=   2
      Columns(6).Caption=   "Selecionar"
      Columns(6).DataField=   ""
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Data Conciliação"
      Columns(7).DataField=   ""
      Columns(7).NumberFormat=   "dd/mm/yy"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   16
      Columns(8)._MaxComboItems=   5
      Columns(8).ValueItems(0)._DefaultItem=   0
      Columns(8).ValueItems(0).Value=   "S"
      Columns(8).ValueItems(0).Value.vt=   8
      Columns(8).ValueItems(0).DisplayValue=   "Sim"
      Columns(8).ValueItems(0).DisplayValue.vt=   8
      Columns(8).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems(1)._DefaultItem=   0
      Columns(8).ValueItems(1).Value=   "N"
      Columns(8).ValueItems(1).Value.vt=   8
      Columns(8).ValueItems(1).DisplayValue=   "Não"
      Columns(8).ValueItems(1).DisplayValue.vt=   8
      Columns(8).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems.Count=   2
      Columns(8).Caption=   "Estorno"
      Columns(8).DataField=   ""
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "Codigo"
      Columns(9).DataField=   ""
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   10
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   4
      Splits(0).RecordSelectorWidth=   503
      Splits(0).AllowColMove=   -1  'True
      Splits(0).FetchRowStyle=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=10"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=66065"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).AllowFocus=0"
      Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(9)=   "Column(0)._MinWidth=87714576"
      Splits(0)._ColumnProps(10)=   "Column(1).Width=2672"
      Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=2593"
      Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=66064"
      Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(16)=   "Column(1).AllowFocus=0"
      Splits(0)._ColumnProps(17)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(18)=   "Column(1)._MinWidth=86573636"
      Splits(0)._ColumnProps(19)=   "Column(2).Width=1376"
      Splits(0)._ColumnProps(20)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(21)=   "Column(2)._WidthInPix=1296"
      Splits(0)._ColumnProps(22)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(23)=   "Column(2).AllowSizing=0"
      Splits(0)._ColumnProps(24)=   "Column(2)._ColStyle=65808"
      Splits(0)._ColumnProps(25)=   "Column(2).Visible=0"
      Splits(0)._ColumnProps(26)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(27)=   "Column(2).AllowFocus=0"
      Splits(0)._ColumnProps(28)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(29)=   "Column(3).Width=2725"
      Splits(0)._ColumnProps(30)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(31)=   "Column(3)._WidthInPix=2646"
      Splits(0)._ColumnProps(32)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(33)=   "Column(3)._ColStyle=66064"
      Splits(0)._ColumnProps(34)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(35)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(36)=   "Column(4).Width=2778"
      Splits(0)._ColumnProps(37)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(38)=   "Column(4)._WidthInPix=2699"
      Splits(0)._ColumnProps(39)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(40)=   "Column(4)._ColStyle=66064"
      Splits(0)._ColumnProps(41)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(42)=   "Column(4).AllowFocus=0"
      Splits(0)._ColumnProps(43)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(44)=   "Column(5).Width=2672"
      Splits(0)._ColumnProps(45)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(46)=   "Column(5)._WidthInPix=2593"
      Splits(0)._ColumnProps(47)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(48)=   "Column(5)._ColStyle=66322"
      Splits(0)._ColumnProps(49)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(50)=   "Column(5).AllowFocus=0"
      Splits(0)._ColumnProps(51)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(52)=   "Column(6).Width=2566"
      Splits(0)._ColumnProps(53)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(54)=   "Column(6)._WidthInPix=2487"
      Splits(0)._ColumnProps(55)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(56)=   "Column(6)._ColStyle=66065"
      Splits(0)._ColumnProps(57)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(58)=   "Column(6).AllowFocus=0"
      Splits(0)._ColumnProps(59)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(60)=   "Column(7).Width=2064"
      Splits(0)._ColumnProps(61)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(62)=   "Column(7)._WidthInPix=1984"
      Splits(0)._ColumnProps(63)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(64)=   "Column(7)._ColStyle=66065"
      Splits(0)._ColumnProps(65)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(66)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(67)=   "Column(8).Width=1349"
      Splits(0)._ColumnProps(68)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(69)=   "Column(8)._WidthInPix=1270"
      Splits(0)._ColumnProps(70)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(71)=   "Column(8)._ColStyle=74000"
      Splits(0)._ColumnProps(72)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(73)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(74)=   "Column(9).Width=2725"
      Splits(0)._ColumnProps(75)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(76)=   "Column(9)._WidthInPix=2646"
      Splits(0)._ColumnProps(77)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(78)=   "Column(9)._ColStyle=74000"
      Splits(0)._ColumnProps(79)=   "Column(9).Visible=0"
      Splits(0)._ColumnProps(80)=   "Column(9).WrapText=1"
      Splits(0)._ColumnProps(81)=   "Column(9).Order=10"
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
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=28,.parent=43,.alignment=2,.valignment=2"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=44,.alignment=2"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=45"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=47"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=32,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=44,.alignment=2"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=45"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=47"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=20,.parent=43"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=17,.parent=44"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=18,.parent=45"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=19,.parent=47"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=16,.parent=43"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=13,.parent=44,.alignment=2"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=14,.parent=45"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=15,.parent=47"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=62,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=59,.parent=44,.alignment=2"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=60,.parent=45"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=61,.parent=47"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=66,.parent=43,.alignment=1,.valignment=2"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=63,.parent=44,.alignment=1"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=64,.parent=45"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=65,.parent=47"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=70,.parent=43,.alignment=2,.valignment=2"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=67,.parent=44,.alignment=2"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=68,.parent=45"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=69,.parent=47"
      _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=78,.parent=43,.alignment=2,.valignment=2"
      _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=75,.parent=44,.alignment=2"
      _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=76,.parent=45"
      _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=77,.parent=47"
      _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=24,.parent=43,.locked=-1"
      _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=21,.parent=44"
      _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=22,.parent=45"
      _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=23,.parent=47"
      _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=58,.parent=43,.locked=-1"
      _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=55,.parent=44"
      _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=56,.parent=45"
      _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=57,.parent=47"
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
   Begin Threed.SSPanel PanBotoes 
      Height          =   480
      Left            =   120
      TabIndex        =   11
      Top             =   4050
      Width           =   10455
      _Version        =   65536
      _ExtentX        =   18441
      _ExtentY        =   847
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
      BevelOuter      =   0
      Begin VB.CommandButton CmdLimparTudo 
         Caption         =   "Limpar Tudo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   4200
         TabIndex        =   20
         Top             =   0
         Width           =   1665
      End
      Begin VB.CommandButton CmdAssumirDataPagamento 
         Caption         =   "Assumir Data de Pagamento"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   2280
         TabIndex        =   19
         Top             =   0
         Width           =   1785
      End
      Begin VB.CommandButton CmdArquivo 
         Caption         =   "Arquivo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   120
         TabIndex        =   18
         Top             =   0
         Width           =   1545
      End
      Begin VB.CommandButton CmdGravar 
         Caption         =   "&Gravar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   6000
         TabIndex        =   9
         Top             =   0
         Width           =   1545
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
         Height          =   450
         Left            =   7680
         TabIndex        =   10
         Top             =   0
         Width           =   1065
      End
      Begin MSComDlg.CommonDialog dlgArquivo 
         Left            =   1680
         Top             =   0
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
   End
End
Attribute VB_Name = "TelaConcBancaria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Dim Vetor1 As New XArrayDB

Dim CarregouGrid As Boolean 'Indica se o grid já foi carregado ou não
Dim vazio As Boolean 'Verifica se o vetor está vazio
Dim NovaConciliacao As Boolean
'*****************************************************************************************
'Variaveis que guardarão valores específicos de cada formulário
Dim PrimeiraVez As Boolean

Dim FRM_ContFil As Integer ' Contador que armazena o número de filtros ativos
Dim FRM_Ordem As String ' Nome do Campo que tem a chave da Tabela ativa
Dim FRM_Campos_Obrig As String ' Lista dos campos que são obrigatórios na tabela
Dim FRM_TipoVar As String ' Tipo do campo a ser filtrado
Dim FRM_FiltroOrig As String ' Indica os filtros determinados pelo próprio sistema
Dim FRM_FiltroAtual As String ' Indica o filtro atual da tabela corrente
Dim FRM_filtra_especial As Integer ' Indica se a tabela utilizada possui filtros pré-definidos pelo sistema em FiltroOrig
Dim FRM_Tem_Filtro As Boolean ' Informa se já foi relizado um filtro na tabela pelo usuário
Dim FRM_ConTelaOrdem As Integer ' Indica o número de chaves utilizados para ordenação
Dim FRM_Quantid As Long  ' Quantidade de registros da tabela
Dim FRM_Filtrou As Boolean ' Informa se Algum campo foi filtrado
Dim FRM_Ordens() As Integer    ' Vetor que mantem a ordem dos campos
Dim FRM_Filtros() As String ' Array para armazenar os Filtros da Tabela

Dim FRM_BarraFerramentasPressionada As Boolean
Dim FRM_VariasVezes As Boolean    'Indica se vai executar a insercao na TelaPadrao varias ou uma vez
Dim FRM_XInserir As String        'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XOrigem As String         'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLAtivo As String        'Atualizar o SQL Ativo após modificações de filtro e ordem

Sub subAjustarTela()
    Formulario.Top = 0
    Formulario.Height = Resolucaoy - 1380
    Formulario.Width = ResolucaoX - 90
    Formulario.Left = 10
    Formulario.TDBGrid1.Top = Formulario.PnlDados.Top + Formulario.PnlDados.Height + 45
    Formulario.TDBGrid1.Left = 75
    Formulario.TDBGrid1.Width = Formulario.Width - 300
    Formulario.TDBGrid1.Height = Formulario.Height - Formulario.TDBGrid1.Top - Formulario.PanBotoes.Height - 450
    Formulario.PanBotoes.Top = Formulario.TDBGrid1.Top + Formulario.TDBGrid1.Height + 50
    Formulario.PanBotoes.Left = 75 + (Formulario.TDBGrid1.Width - Formulario.PanBotoes.Width) / 2
    Formulario.PnlDados.Left = 75
    Formulario.PnlDados.Width = Formulario.Width - 300
End Sub

Sub subTelaValoresGlobais(GuardaOUPegaValores As String)
    Dim Count As Integer, Count2 As Integer
    If GuardaOUPegaValores = "G" Then 'Guardando variáveis de definição da tela
        FRM_Campos_Obrig = Campos_Obrig
        FRM_TipoVar = TipoVar
        FRM_Quantid = Quantid
        FRM_BarraFerramentasPressionada = BarraFerramentasPressionada
        FRM_VariasVezes = VariasVezes
        FRM_XInserir = XInserir
        FRM_XOrigem = XOrigem
        FRM_SQLAtivo = SQLAtivo
    ElseIf GuardaOUPegaValores = "P" Then  'Regravando os valores relativos a tela atual variáveis de definição da tela
        Campos_Obrig = FRM_Campos_Obrig
        TipoVar = FRM_TipoVar
        Quantid = FRM_Quantid
        BarraFerramentasPressionada = FRM_BarraFerramentasPressionada
        VariasVezes = FRM_VariasVezes
        XInserir = FRM_XInserir
        XOrigem = FRM_XOrigem
        SQLAtivo = FRM_SQLAtivo
    End If
End Sub

Private Sub subHabilitaBotoes()
    Dim SN As Boolean
    If (TDBGrid1.BOF And TDBGrid1.EOF) Then
        SN = False
    Else
        SN = True
    End If
    'Objetivo: Habilita os Botões da Tela
    CmdGravar.Enabled = SN
End Sub

Private Sub CboCCorrente_Change()
    If CboCCorrente.Text <> "" Then
        DatContaCorrente.Recordset.Bookmark = CboCCorrente.SelectedItem
        CmdPesquisar.Enabled = True
        TxtCCorrente.Text = CboCCorrente.BoundText
    End If
End Sub

Private Sub Santander(Banco As String, Agencia As String, Conta As String)
 Dim xl As New Excel.Application
        Dim xlw As Excel.Workbook
        
        
        dlgArquivo.CancelError = False
        dlgArquivo.InitDir = "C:\"
        dlgArquivo.Filter = "Microsoft Office Excel (*.xls)|*.xls"
        dlgArquivo.ShowOpen
        
        If dlgArquivo.FileName = "" Then
            Exit Sub
        End If
        
        If dlgArquivo.FileName <> "" Then
            Set xlw = xl.Workbooks.Open(dlgArquivo.FileName)
        End If

        'Abrir o arquivo do Excel
        

        ' definir qual a planilha de trabalho
        xlw.Sheets("Extrato_Santander").Select
    
        'Exibe o conteúdo da célula na posição 2,3
        
        Dim XLI_I As Integer
        XLI_I = 2
        While xlw.Application.Cells(XLI_I, 1).Value <> ""
            
            TDBGrid1.MoveFirst
            While Not TDBGrid1.EOF
            
                If (TDBGrid1.Columns("Selecionar").Value = "N") Then
                    If IsNumeric(CStr(TDBGrid1.Columns("Doc. Pag./Rec."))) = True Then
                        XLT_DOC_FIN = CStr(CLng(TDBGrid1.Columns("Doc. Pag./Rec.")))
                    Else
                        XLT_DOC_FIN = CStr(TDBGrid1.Columns("Doc. Pag./Rec."))
                    End If
                    
                    If IsNumeric(CStr(xlw.Application.Cells(XLI_I, 3))) Then
                        XLT_DOC_ARQUIVO = CStr(CLng(xlw.Application.Cells(XLI_I, 3)))
                    Else
                        XLT_DOC_ARQUIVO = CStr(xlw.Application.Cells(XLI_I, 3))
                    End If
                    
                
                    If XLT_DOC_FIN = XLT_DOC_ARQUIVO And _
                        TDBGrid1.Columns("Valor") = Abs(CDbl(xlw.Application.Cells(XLI_I, 4))) _
                    Then
                    
                        TDBGrid1.Columns("Data Conciliação") = xlw.Application.Cells(XLI_I, 1)
                    
                        TDBGrid1.Columns("Selecionar").Value = "S"
                    
                        TDBGrid1.MoveLast
                        
                    End If
                End If
                TDBGrid1.MoveNext
            Wend
            
            XLI_I = XLI_I + 1
        Wend
    
        ' Fechar a planilha sem salvar alterações
        ' Para salvar mude False para True
    
        xlw.Close False
    
        ' Liberamos a memória
    
        Set xlw = Nothing
        Set xl = Nothing
        
        TDBGrid1.MoveFirst
End Sub

Private Sub BancoBrasil(Banco As String, Agencia As String, Conta As String)
        Dim XLV_DADOS As New XArrayDB
        
        Const ARQUIVO_Agencia As Integer = 0
        Const ARQUIVO_ContaCorrente As Integer = 1
        Const ARQUIVO_DataConciliacaoArquivo As Integer = 3
        Const ARQUIVO_DataArquivo As Integer = 4
        Const ARQUIVO_Documento As Integer = 7
        Const ARQUIVO_Valor  As Integer = 10

        Dim XLT_LINHA As String
        Dim XLT_FILE As String
        Dim XLI_FILE As Integer
       
        Dim XLI_COLUNA As Integer
        Dim XLI_LINHA As Integer
        XLI_LINHA = 1
        
        dlgArquivo.CancelError = False
        dlgArquivo.InitDir = "C:\"
        dlgArquivo.Filter = "Arquivo Banco do Brasil (*.bbt)|*.bbt"
        dlgArquivo.ShowOpen
        
        If dlgArquivo.FileName = "" Then
            Exit Sub
        End If

        If dlgArquivo.FileName <> "" Then
            XLT_FILE = dlgArquivo.FileName
        End If
                
        XLI_FILE = FreeFile
      
        Open XLT_FILE For Input Access Read As XLI_FILE
        
        Do Until EOF(XLI_FILE)
            Line Input #XLI_FILE, XLT_LINHA
                        
                TDBGrid1.MoveFirst
                While Not TDBGrid1.EOF
            
                    If (TDBGrid1.Columns("Selecionar").Value = "N") Then
                
                        If (XLT_AGENCIA = Split(XLT_LINHA, ";")(ARQUIVO_Agencia)) And _
                            (XLT_CONTACORRENTE = Trim(Str(Val((Split(XLT_LINHA, ";")(ARQUIVO_ContaCorrente)))))) Then
                                                                            
                            If IsNumeric(CStr(TDBGrid1.Columns("Doc. Pag./Rec."))) = True Then
                                XLT_DOC_FIN = CStr(CLng(TDBGrid1.Columns("Doc. Pag./Rec.")))
                            Else
                                XLT_DOC_FIN = CStr(TDBGrid1.Columns("Doc. Pag./Rec."))
                            End If
                                                                                
                            If IsNumeric(CStr(Split(XLT_LINHA, ";")(ARQUIVO_Documento))) Then
                                XLT_DOC_ARQUIVO = CStr(CLng(Split(XLT_LINHA, ";")(ARQUIVO_Documento)))
                            Else
                                XLT_DOC_ARQUIVO = CStr(Split(XLT_LINHA, ";")(ARQUIVO_Documento))
                            End If
                                                                                
                            XLT_DATA_FIN = Replace(Format(CStr(CDate(TDBGrid1.Columns("Data Pag./Rec."))), "dd/mm/yyyy"), "/", "")
                            XLT_DATA_ARQUIVO = Split(XLT_LINHA, ";")(ARQUIVO_DataArquivo)
                            
                            If XLT_DOC_FIN = XLT_DOC_ARQUIVO And XLT_DATA_FIN = XLT_DATA_ARQUIVO And _
                               Abs(CDbl(Replace(CStr(TDBGrid1.Columns("Valor")), ",", ""))) = Abs(CDbl(Split(XLT_LINHA, ";")(ARQUIVO_Valor))) Then '28042011
                                                                                                                                                  
                                TDBGrid1.Columns("Data Conciliação") = (Mid((Split(XLT_LINHA, ";")(ARQUIVO_DataConciliacaoArquivo)), 1, 2) & "/" & Mid((Split(XLT_LINHA, ";")(ARQUIVO_DataConciliacaoArquivo)), 3, 2) & "/" & Mid((Split(XLT_LINHA, ";")(ARQUIVO_DataConciliacaoArquivo)), 5, 4))
                                TDBGrid1.Columns("Selecionar").Value = "S"
                                TDBGrid1.MoveLast
                            End If
                        End If
                    End If
                    TDBGrid1.MoveNext
                Wend
        Loop
        Close #XLI_FILE
End Sub


Private Sub Bradesco(Banco As String, Agencia As String, Conta As String)
        Dim XLV_DADOS As New XArrayDB
        Dim XLT_BANCO As String
        Dim XLT_AGENCIA As String
        Dim XLT_CONTACORRENTE As String
        
        Dim XLD_DEBITO As Double
        Dim XLD_CREDITO As Double
        
        Const ARQUIVO_DataConciliacaoArquivo As Integer = 0
        Const ARQUIVO_Historico As Integer = 1
        Const ARQUIVO_Docto As Integer = 2
        Const ARQUIVO_Credito As Integer = 3
        Const ARQUIVO_Debito  As Integer = 4
        Const ARQUIVO_Saldo As Integer = 5

        Dim XLT_LINHA As String
        Dim XLT_FILE As String
        Dim XLI_FILE As Integer
       
        Dim XLI_COLUNA As Integer
        Dim XLI_LINHA As Integer
        XLI_LINHA = 1
        
        dlgArquivo.CancelError = False
        dlgArquivo.InitDir = "C:\"
        dlgArquivo.Filter = "Arquivo do Bradesco (*.csv)|*.csv"
        dlgArquivo.ShowOpen
        
        If dlgArquivo.FileName = "" Then
            Exit Sub
        End If

        If dlgArquivo.FileName <> "" Then
            XLT_FILE = dlgArquivo.FileName
        End If
                
        XLI_FILE = FreeFile
      
        Open XLT_FILE For Input Access Read As XLI_FILE
        
        Line Input #XLI_FILE, XLT_LINHA
        
        XLT_AGENCIA = Split(Split(Replace(Split(XLT_LINHA, ";")(1), """", ""), "  ")(0), ":")(1)
        XLT_CONTACORRENTE = Replace(Split(Split(Replace(Split(XLT_LINHA, ";")(1), """", ""), "  ")(1), ":")(1), "-", "")
        
        If (XLT_AGENCIA <> Mid(Agencia, 1, Len(Agencia) - 1) Or XLT_CONTACORRENTE <> Conta) Then
            Close #XLI_FILE
            MsgBox "Arquivo selecionado não é desta agência/conta-corrente", vbExclamation, "Aviso"
            Exit Sub
        End If
        
        'o sistema precisa ler uma linha em branco e titulos. O arquivo vem como o exemplo abaixo:
        ';"Agência:3326  Conta:12068-5"
        ';"MOVIMENTAÇÃO DO PERÍODO - CONTA CORRENTE"
        '
        'DATA;HISTÓRICO;DOCTO;CRÉDITO;DÉBITO;SALDO
        Line Input #XLI_FILE, XLT_LINHA
        Line Input #XLI_FILE, XLT_LINHA
        Line Input #XLI_FILE, XLT_LINHA
        
        
        Do Until EOF(XLI_FILE)
            Line Input #XLI_FILE, XLT_LINHA
                              
            XLT_LINHA = Replace(XLT_LINHA, """", "")
                              
            If XLT_LINHA = "" Then
                Exit Do
            End If
            
            If (Split(XLT_LINHA, ";")(ARQUIVO_DataConciliacaoArquivo) <> "") Then
                XLT_DATA_ARQUIVO = Split(XLT_LINHA, ";")(ARQUIVO_DataConciliacaoArquivo)
            End If
            
            If (Split(XLT_LINHA, ";")(ARQUIVO_Debito) <> "") Then
                XLD_DEBITO = Abs(CDbl(Split(XLT_LINHA, ";")(ARQUIVO_Debito)))
            Else
                XLD_DEBITO = 0
            End If
            
            If (Split(XLT_LINHA, ";")(ARQUIVO_Credito) <> "") Then
                XLD_CREDITO = Abs(CDbl(Split(XLT_LINHA, ";")(ARQUIVO_Credito)))
            Else
                XLD_CREDITO = 0
            End If
            
            If IsNumeric(CStr(Split(XLT_LINHA, ";")(ARQUIVO_Docto))) Then
                XLT_DOC_ARQUIVO = CStr(CLng(Split(XLT_LINHA, ";")(ARQUIVO_Docto)))
            Else
                XLT_DOC_ARQUIVO = CStr(Split(XLT_LINHA, ";")(ARQUIVO_Docto))
            End If
            
            TDBGrid1.MoveFirst
            While Not TDBGrid1.EOF
        
                If (TDBGrid1.Columns("Selecionar").Value = "N") Then
                                                      
                        If IsNumeric(CStr(TDBGrid1.Columns("Doc. Pag./Rec."))) = True Then
                            XLT_DOC_FIN = CStr(CLng(TDBGrid1.Columns("Doc. Pag./Rec.")))
                        Else
                            XLT_DOC_FIN = CStr(TDBGrid1.Columns("Doc. Pag./Rec."))
                        End If
                                                                            
                        XLT_DATA_FIN = Replace(Format(CStr(CDate(TDBGrid1.Columns("Data Pag./Rec."))), "dd/mm/yyyy"), "/", "")
                        
                        If _
                           (XLT_DOC_FIN = XLT_DOC_ARQUIVO And TDBGrid1.Columns("Tipo") = "A Pagar" And Abs(CDbl(TDBGrid1.Columns("Valor"))) = XLD_DEBITO) Or _
                           (XLT_DOC_FIN = XLT_DOC_ARQUIVO And TDBGrid1.Columns("Tipo") = "A Receber" And Abs(CDbl(TDBGrid1.Columns("Valor"))) = XLD_CREDITO) Then
                                                                                                                                              
                            TDBGrid1.Columns("Data Conciliação") = XLT_DATA_ARQUIVO
                            TDBGrid1.Columns("Selecionar").Value = "S"
                            TDBGrid1.MoveLast
                                                    
                        End If
                    
                End If
                TDBGrid1.MoveNext
            Wend
            
        Loop
        Close #XLI_FILE
End Sub

Private Sub CmdArquivo_Click()
    
    If FunObrigatorioCBO(CboCCorrente, "Informe o Banco/Agência!") Then Exit Sub
    
    Dim XLO_RS As ADODB.Recordset
    Dim XLT_BANCO As String
    Dim XLT_AGENCIA As String
    Dim XLT_CONTACORRENTE As String
    Dim XLT_DOC_ARQUIVO As String
    Dim XLT_DOC_FIN As String
    Dim XLT_DATA_FIN As String
    Dim XLT_DATA_ARQUIVO As String
    
    'Alteração filtro CC por CGC Raiz - Samuel 27/09/18
    If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
        SubQOpenRecordset XLO_RS, "select TOP 1 bancos.banc_cd_codigo, (ContasCorrente.coco_cd_agencia + ContasCorrente.coco_nr_Dag) as agencia, (ContasCorrente.coco_tx_conta + ContasCorrente.coco_nr_Dac) as conta from bancos inner join ContasCorrente on ContasCorrente.banc_cd_codigo = bancos.banc_cd_codigo  where ContasCorrente.coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "'  AND ContasCorrente.coco_cd_codigo  =  " & DatContaCorrente.Recordset("coco_cd_codigo").Value, Estatico
    Else
        SubQOpenRecordset XLO_RS, "select TOP 1 bancos.banc_cd_codigo, (ContasCorrente.coco_cd_agencia + ContasCorrente.coco_nr_Dag) as agencia, (ContasCorrente.coco_tx_conta + ContasCorrente.coco_nr_Dac) as conta from bancos inner join ContasCorrente on ContasCorrente.banc_cd_codigo = bancos.banc_cd_codigo  where ContasCorrente.empr_cd_empresa = " & CStr(PCodEmpresa) & "  AND ContasCorrente.coco_cd_codigo  =  " & DatContaCorrente.Recordset("coco_cd_codigo").Value, Estatico
    End If
    
    While Not XLO_RS.EOF
    
        XLT_BANCO = XLO_RS!banc_cd_codigo
        XLT_AGENCIA = XLO_RS!Agencia
        XLT_CONTACORRENTE = XLO_RS!Conta
            
        XLO_RS.MoveNext
    Wend
    XLO_RS.Close
    Set XLO_RS = Nothing
    
    
    If (XLT_BANCO = "33") Then 'SANTANDER
       Santander XLT_BANCO, XLT_AGENCIA, XLT_CONTACORRENTE
    ElseIf (XLT_BANCO = "1") Then 'BANCO DO BRASIL
        BancoBrasil XLT_BANCO, XLT_AGENCIA, XLT_CONTACORRENTE
    ElseIf (XLT_BANCO = "237") Then 'BRADESCO
        Bradesco XLT_BANCO, XLT_AGENCIA, XLT_CONTACORRENTE
       
    End If
End Sub





Private Sub CmdAssumirDataPagamento_Click()
    If FunObrigatorioCBO(CboCCorrente, "Informe o Banco/Agência!") Then Exit Sub
    
  
    TDBGrid1.MoveFirst
    While Not TDBGrid1.EOF
    
        If (TDBGrid1.Columns("Selecionar").Value = "N") Then
        
            TDBGrid1.Columns("Data Conciliação") = TDBGrid1.Columns("Data Pag./Rec.")
        
            TDBGrid1.Columns("Selecionar").Value = "S"
        
            
            
        
        End If
        TDBGrid1.MoveNext
    Wend
            
            
End Sub

Private Sub cmdGravar_Click()
    Dim XData As String
    
    On Erro GoTo TrataErro
    
    If Vetor1(0, 0) <> Empty Then
        TDBGrid1.MoveFirst
        Do While Not TDBGrid1.EOF
            If TDBGrid1.Columns("Selecionar").Value = "S" Then
                If TDBGrid1.Columns("Estorno") = "Sim" Then
                    Sql = "UPDATE Duplicatas " & _
                          "SET dupl_dt_concilia = " & FunNuloData(TDBGrid1.Columns("Data Conciliação"), NomeSgbd) & "" & _
                          " WHERE dupl_cd_duplicata = '" & TDBGrid1.Columns("Codigo") & "'"
                          
                    Conexao.Execute Sql
                    
                    Call subRegistraLog("TelaConciliacao", "1", "CONCILIOU A DUPLICATA: " & TDBGrid1.Columns("Doc. Pag./Rec.") & " VALOR: R$ " & Format(TDBGrid1.Columns("Valor"), "#.##"))
                Else
                    Sql = "UPDATE Duplicatas " & _
                          "SET dupl_dt_concilia = " & FunNuloData(TDBGrid1.Columns("Data Conciliação"), NomeSgbd) & "" & _
                          " WHERE dupl_tx_tipopagrec = '" & TDBGrid1.Columns("CodTipoPagRec") & "'" & _
                          " and dupl_tx_docpagrec = '" & TDBGrid1.Columns("Doc. Pag./Rec.") & "'" & _
                          " and dupl_dt_pagrec = " & FunNuloData(TDBGrid1.Columns("Data Pag./Rec."), NomeSgbd) & "" & _
                          " and coco_cd_codigo = " & CboCCorrente.BoundText & "" & _
                          " and (dupl_tx_Estorno <> 'S' Or (dupl_tx_Estorno is null))"
                    Conexao.Execute Sql
                    
                    Call subRegistraLog("TelaConciliacao", "1", "CONCILIOU A DUPLICATA: " & TDBGrid1.Columns("Doc. Pag./Rec.") & " VALOR: R$ " & Format(TDBGrid1.Columns("Valor"), "#.##"))
                End If
            ElseIf TDBGrid1.Columns("Selecionar").Value = "N" Then
                If TDBGrid1.Columns("Estorno") = "Sim" Then
                    XData = "Null "
                    Sql = "UPDATE Duplicatas " & _
                          "SET dupl_dt_concilia = " & XData & "" & _
                          " WHERE dupl_cd_duplicata = '" & TDBGrid1.Columns("Codigo") & "'"
                    Conexao.Execute Sql
                    
                    Call subRegistraLog("TelaConciliacao", "1", "CANCELOU A CONCILIAÇÃO DA DUPLICATA: " & TDBGrid1.Columns("Doc. Pag./Rec.") & " VALOR: R$ " & Format(TDBGrid1.Columns("Valor"), "#.##"))
                Else
                    XData = "Null "
                    Sql = "UPDATE Duplicatas " & _
                          "SET dupl_dt_concilia = " & XData & "" & _
                          " WHERE dupl_tx_tipopagrec = '" & TDBGrid1.Columns("CodTipoPagRec") & "'" & _
                          " AND dupl_tx_docpagrec = '" & TDBGrid1.Columns("Doc. Pag./Rec.") & "'" & _
                          " AND dupl_dt_pagrec = " & FunNuloData(TDBGrid1.Columns("Data Pag./Rec."), NomeSgbd) & "" & _
                          " AND coco_cd_codigo = " & CboCCorrente.BoundText & "" & _
                          " AND (dupl_tx_Estorno <> 'S' Or (dupl_tx_Estorno is null))"
                    Conexao.Execute Sql
                    
                    Call subRegistraLog("TelaConciliacao", "1", "CANCELOU A CONCILIAÇÃO DA DUPLICATA: " & TDBGrid1.Columns("Doc. Pag./Rec.") & " VALOR: R$ " & Format(TDBGrid1.Columns("Valor"), "#.##"))
                End If
            End If
            TDBGrid1.MoveNext
        Loop
    End If
    
    NovaConciliacao = True
    Exit Sub
    
ResumoDoErro:
    Unload Me
    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Resume ResumoDoErro
End Sub

Private Sub CmdLimparTudo_Click()

    TDBGrid1.MoveFirst
    While Not TDBGrid1.EOF
        TDBGrid1.Columns("Data Conciliação") = ""
        TDBGrid1.Columns("Selecionar").Value = "N"
        
        TDBGrid1.MoveNext
    Wend
End Sub

Private Sub CmdPesquisar_Click()
    Dim Sql As String
    
    If FunObrigatorioCBO(CboCCorrente, "Informe o Banco/Agência!") Then Exit Sub
    
    TelaConcBancaria.Caption = "Conciliação Bancária - Banco: " + CboCCorrente.Text
    If vazio = False And NovaConciliacao = False Then
        subLimpaVetor Vetor1, TDBGrid1
    End If
    
    If OptAmbos.Value = True Then
        If IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINConcBancariaUnion WHERE coco_cd_codigo = " & CboCCorrente.BoundText & " and dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " and dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " ORDER BY dupl_dt_pagrec "
        ElseIf IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINConcBancariaUnion WHERE coco_cd_codigo = " & CboCCorrente.BoundText & " and dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " ORDER BY dupl_dt_pagrec "
        ElseIf Not IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINConcBancariaUnion WHERE coco_cd_codigo = " & CboCCorrente.BoundText & " and dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " ORDER BY dupl_dt_pagrec "
        ElseIf Not IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINConcBancariaUnion WHERE coco_cd_codigo = " & CboCCorrente.BoundText & " and dupl_dt_pagrec <= " & FunNuloData(Now, NomeSgbd) & " ORDER BY dupl_dt_pagrec "
        End If
        
    ElseIf OptConciliado.Value = True Then
        If IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINConcBancariaUnion WHERE coco_cd_codigo = " & CboCCorrente.BoundText & " and dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " and dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " and dupl_dt_concilia is not null ORDER BY dupl_dt_concilia"
        ElseIf IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINConcBancariaUnion WHERE coco_cd_codigo = " & CboCCorrente.BoundText & " and dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " and dupl_dt_concilia is not null ORDER BY dupl_dt_concilia"
        ElseIf Not IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINConcBancariaUnion WHERE coco_cd_codigo = " & CboCCorrente.BoundText & " and dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " and dupl_dt_concilia is not null  ORDER BY dupl_dt_concilia"
        ElseIf Not IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINConcBancariaUnion WHERE coco_cd_codigo = " & CboCCorrente.BoundText & " and dupl_dt_pagrec <= " & FunNuloData(Now, NomeSgbd) & " and dupl_dt_concilia is not null ORDER BY dupl_dt_concilia"
        End If
        
    ElseIf OptNaoConciliado.Value = True Then
        If IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINConcBancariaUnion WHERE coco_cd_codigo = " & CboCCorrente.BoundText & " and dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " and dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " and dupl_dt_concilia is null ORDER BY dupl_dt_pagrec, valor "
        ElseIf IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINConcBancariaUnion WHERE coco_cd_codigo = " & CboCCorrente.BoundText & " and dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " and dupl_dt_concilia is null ORDER BY dupl_dt_pagrec, valor "
        ElseIf Not IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINConcBancariaUnion WHERE coco_cd_codigo = " & CboCCorrente.BoundText & " and dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " and dupl_dt_concilia is null ORDER BY dupl_dt_pagrec, valor "
        ElseIf Not IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINConcBancariaUnion WHERE coco_cd_codigo = " & CboCCorrente.BoundText & " and dupl_dt_pagrec <= " & FunNuloData(Now, NomeSgbd) & " and dupl_dt_concilia is null ORDER BY dupl_dt_pagrec, valor "
        End If
        
    End If
    
    subCarregaVetor Sql, Array("dupl_dt_pagrec", "dupl_tx_docpagrec", "dupl_tx_tipopagrec", "tipopagto", "debcred", "valor", "selecionar", "dupl_dt_concilia", "dupl_tx_estorno", "Codigo"), Vetor1, TDBGrid1
        
    If Vetor1(0, 0) = Empty Then
       vazio = True
       CmdGravar.Enabled = False
       CmdSair.Enabled = True
    Else
        vazio = False
        TDBGrid1.MoveFirst
        Do While Not TDBGrid1.EOF
           If IsDate(TDBGrid1.Columns("Data Conciliação")) Then
              TDBGrid1.Columns("Selecionar").Value = "S"
           Else
              TDBGrid1.Columns("Selecionar").Value = "N"
           End If
           TDBGrid1.MoveNext
        Loop
    End If
    
    TDBGrid1.SetFocus
    TDBGrid1.Refresh
    
    filtra_especial = True
    
    If Vetor1(0, 0) <> Empty Then
        subHabilitaBotoes
        TDBGrid1.MoveFirst
    End If
    
    CarregouGrid = True
    CmdPesquisar.Enabled = False
    
    Dim XLO_RS As ADODB.Recordset
     Dim XLT_BANCO As String
     
     'Alteração filtro CC por CGC Raiz - Samuel 27/09/18
     If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
        SubQOpenRecordset XLO_RS, "select TOP 1 bancos.banc_cd_codigo from bancos inner join ContasCorrente on ContasCorrente.banc_cd_codigo = bancos.banc_cd_codigo  where ContasCorrente.coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "'  AND ContasCorrente.coco_cd_codigo  =  " & DatContaCorrente.Recordset("coco_cd_codigo").Value, Estatico
     Else
        SubQOpenRecordset XLO_RS, "select TOP 1 bancos.banc_cd_codigo from bancos inner join ContasCorrente on ContasCorrente.banc_cd_codigo = bancos.banc_cd_codigo  where ContasCorrente.empr_cd_empresa = " & CStr(PCodEmpresa) & "  AND ContasCorrente.coco_cd_codigo  =  " & DatContaCorrente.Recordset("coco_cd_codigo").Value, Estatico
    End If
     While Not XLO_RS.EOF
     
         XLT_BANCO = XLO_RS!banc_cd_codigo
             
         XLO_RS.MoveNext
     Wend
     XLO_RS.Close
     Set XLO_RS = Nothing
     
     If (XLT_BANCO = "33") Then ' SANTANDER
         CmdArquivo.Enabled = True
     ElseIf (XLT_BANCO = "1") Then 'BANCO DO BRASIL
         CmdArquivo.Enabled = True
     ElseIf (XLT_BANCO = "237") Then 'BRADESCO
         CmdArquivo.Enabled = True
     Else
         CmdArquivo.Enabled = False
     End If
End Sub

Private Sub CmdSair_Click()
    Unload Me
End Sub

Private Sub DtpFim_Change()
    CmdPesquisar.Enabled = True
End Sub

Private Sub dtpInicio_Change()
    CmdPesquisar.Enabled = True
End Sub

Private Sub OptAmbos_Click()
    CmdPesquisar.Enabled = True
End Sub

Private Sub OptConciliado_Click()
    CmdPesquisar.Enabled = True
End Sub

Private Sub OptNaoConciliado_Click()
    CmdPesquisar.Enabled = True
End Sub

Private Sub TDBGrid1_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid70.StyleDisp)
    If TDBGrid1.Columns("Tipo").CellText(Bookmark) = "A Pagar" Then
        RowStyle.ForeColor = &HFF&
    End If
End Sub

Private Sub TDBGrid1_DblClick()
  If Not TDBGrid1.EOF And Not TDBGrid1.BOF Then
      If TDBGrid1.Columns("Selecionar").Value = "N" Then
         TDBGrid1.Columns("Selecionar").Value = "S"
         TDBGrid1.Columns("Data Conciliação") = Format(TDBGrid1.Columns("Data Pag./Rec."), "dd/mm/yy")
      Else
         TDBGrid1.Columns("Selecionar").Value = "N"
         TDBGrid1.Columns("Data Conciliação") = ""
      End If
      TDBGrid1.Refresh
  End If
End Sub

Private Sub TDBGrid1_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueDBGrid70.StyleDisp)
    If TDBGrid1.Columns("Tipo").CellText(Bookmark) = "A Pagar" Then
        RowStyle.ForeColor = &HFF&
    End If
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = 2 Then   'Verifica se o botão da direita foi pressionado
        MsgBox "Esta tela não pode ser filtrada."
    End If
    
    subHabilitaBotoes
End Sub

Private Sub Form_Activate()
    Set Formulario = TelaConcBancaria
    
    If CarregouGrid Then
        If Not PrimeiraVez Then
            subTelaValoresGlobais "P"
        End If

        PrimeiraVez = False
    End If
    dtpInicio.SetFocus
End Sub

Private Sub Form_Load()
    Set Formulario = TelaConcBancaria
    
    Call subAjustarTela
    
    subManutencaoJanelasAtivas "I", "TelaConcBancaria"
    'Alteração filtro CC por CGC Raiz - Samuel 27/09/18
    If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
        subConectarControleDadosNV DatContaCorrente, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' AND coco_tx_status = 'A' ORDER BY coco_tx_Descricao", Estatico
    Else
        subConectarControleDadosNV DatContaCorrente, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " AND coco_tx_status = 'A' ORDER BY coco_tx_Descricao", Estatico
    End If
    CmdGravar.Enabled = False
    NovaConciliacao = False
    vazio = True
End Sub

Private Sub Form_Unload(Cancel As Integer)
   subManutencaoJanelasAtivas "R", "TelaConcBancaria"
   Unload Me
End Sub

Private Sub TDBGrid1_SelChange(Cancel As Integer)
'Rotina para somar um conjunto de campos selecionados de uma coluna

Dim XLD_TOTALSELECAO As Variant
    Dim i As Integer

    i = 0
    
    XLD_TOTALSELECAO = 0
       
    If TDBGrid1.SelRange Then
        If TDBGrid1.SelStartCol = TDBGrid1.SelEndCol And (TDBGrid1.SelEndCol = 5) Then
        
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
        CboCCorrente.BoundText = TxtCCorrente.Text
        If CboCCorrente.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            TxtCCorrente.SetFocus
        End If
    End If
End Sub
