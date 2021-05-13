VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "TODG7.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form TelaExpBancaria 
   Caption         =   "Exportação Bancária"
   ClientHeight    =   4560
   ClientLeft      =   90
   ClientTop       =   1755
   ClientWidth     =   8910
   Icon            =   "TelaExpBancaria.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   4560
   ScaleWidth      =   8910
   WindowState     =   2  'Maximized
   Begin Threed.SSPanel PanPeriodo 
      Height          =   870
      Left            =   45
      TabIndex        =   3
      Top             =   30
      Width           =   8820
      _Version        =   65536
      _ExtentX        =   15557
      _ExtentY        =   1535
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
      Begin Threed.SSCommand CmdPesquisar 
         Height          =   330
         Left            =   7725
         TabIndex        =   4
         Top             =   465
         Width           =   1005
         _Version        =   65536
         _ExtentX        =   1773
         _ExtentY        =   582
         _StockProps     =   78
         Caption         =   "&Pesquisar"
      End
      Begin MSDataListLib.DataCombo CboCCorrente 
         Bindings        =   "TelaExpBancaria.frx":0442
         Height          =   330
         Left            =   1470
         TabIndex        =   7
         Top             =   60
         Width           =   7260
         _ExtentX        =   12806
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
      Begin Threed.SSPanel SSPanel1 
         Height          =   390
         Left            =   1470
         TabIndex        =   9
         Top             =   435
         Width           =   4680
         _Version        =   65536
         _ExtentX        =   8255
         _ExtentY        =   688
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
         Begin MSComCtl2.DTPicker dtpInicio 
            Height          =   300
            Left            =   840
            TabIndex        =   10
            Top             =   45
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   529
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   24707073
            CurrentDate     =   37455
         End
         Begin MSComCtl2.DTPicker dtpFim 
            Height          =   300
            Left            =   3000
            TabIndex        =   11
            Top             =   45
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   529
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   24707073
            CurrentDate     =   37455
         End
         Begin VB.Label Lblinicio 
            Alignment       =   2  'Center
            Caption         =   "Início:"
            Height          =   255
            Left            =   210
            TabIndex        =   13
            Top             =   75
            Width           =   735
         End
         Begin VB.Label Lblfim 
            Alignment       =   2  'Center
            Caption         =   "Fim:"
            Height          =   255
            Left            =   2610
            TabIndex        =   12
            Top             =   75
            Width           =   375
         End
      End
      Begin MSAdodcLib.Adodc DatContaCorrente 
         Height          =   330
         Left            =   1635
         Top             =   0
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
      Begin VB.Label Label1 
         Alignment       =   2  'Center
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
         Left            =   330
         TabIndex        =   14
         Top             =   510
         Width           =   1125
      End
      Begin VB.Label LblCCorrente 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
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
         Height          =   315
         Left            =   60
         TabIndex        =   8
         Top             =   105
         Width           =   1365
      End
   End
   Begin Threed.SSPanel PanBotoes 
      Height          =   450
      Left            =   90
      TabIndex        =   1
      Top             =   4080
      Width           =   8790
      _Version        =   65536
      _ExtentX        =   15505
      _ExtentY        =   794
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
      Begin VB.CommandButton Command1 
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
         Left            =   5298
         TabIndex        =   16
         Top             =   75
         Width           =   1600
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
         Left            =   1766
         TabIndex        =   15
         Top             =   75
         Width           =   1600
      End
      Begin VB.CommandButton CmdSelTodos 
         Caption         =   "Seleciona/&Limpa"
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
         Left            =   0
         TabIndex        =   5
         Top             =   75
         Width           =   1600
      End
      Begin VB.CommandButton CmdExportacao 
         Caption         =   "&Exportar"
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
         Left            =   3532
         TabIndex        =   2
         Top             =   75
         Width           =   1600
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
         Left            =   7065
         TabIndex        =   0
         Top             =   75
         Width           =   1600
      End
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaExpBancaria.frx":0461
      Height          =   3135
      Left            =   30
      TabIndex        =   6
      Top             =   930
      Width           =   8820
      _ExtentX        =   15558
      _ExtentY        =   5530
      _LayoutType     =   4
      _RowHeight      =   23
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Vencimento"
      Columns(0).DataField=   "dupl_dt_vencimento"
      Columns(0).NumberFormat=   "dd/mm/yy"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   80
      Columns(1)._MaxComboItems=   5
      Columns(1).ValueItems(0)._DefaultItem=   0
      Columns(1).ValueItems(0).Value=   "S"
      Columns(1).ValueItems(0).Value.vt=   8
      Columns(1).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(1).ValueItems(0).DisplayValue(0)=   "bHQAABIEAABCTRIEAAAAAAAANgAAACgAAAARAAAAEwAAAAEAGAAAAAAA3AMAAAAAAAAAAAAAAAAA"
      Columns(1).ValueItems(0).DisplayValue(1)=   "AAAAAAD///////////////////////////////////////////////////////////////////8A"
      Columns(1).ValueItems(0).DisplayValue(2)=   "////////////////////////////////////////////////////////////////////AP//////"
      Columns(1).ValueItems(0).DisplayValue(3)=   "/////////////////////////////////////////////////////////////wD/////////////"
      Columns(1).ValueItems(0).DisplayValue(4)=   "//////////////////////////////////////////////////////8A////////////gICAgICA"
      Columns(1).ValueItems(0).DisplayValue(5)=   "gICAgICAgICAgICAgICAgICAgICAgICAgICA////////////AP///////////4CAgP//////////"
      Columns(1).ValueItems(0).DisplayValue(6)=   "/////////////////////////4CAgP///////////wD///////////+AgID///////////8AAAD/"
      Columns(1).ValueItems(0).DisplayValue(7)=   "//////////////////+AgID///////////8A////////////gICA////////AAAAAAAAAAAA////"
      Columns(1).ValueItems(0).DisplayValue(8)=   "////////////gICA////////////AP///////////4CAgP///wAAAAAAAAAAAAAAAAAAAP//////"
      Columns(1).ValueItems(0).DisplayValue(9)=   "/////4CAgP///////////wD///////////+AgID///8AAAAAAAD///8AAAAAAAAAAAD///////+A"
      Columns(1).ValueItems(0).DisplayValue(10)=   "gID///////////8A////////////gICA////AAAA////////////AAAAAAAAAAAA////gICA////"
      Columns(1).ValueItems(0).DisplayValue(11)=   "////////AP///////////4CAgP///////////////////////wAAAAAAAP///4CAgP//////////"
      Columns(1).ValueItems(0).DisplayValue(12)=   "/wD///////////+AgID///////////////////////////8AAAD///+AgID///////////8A////"
      Columns(1).ValueItems(0).DisplayValue(13)=   "////////gICA////////////////////////////////////gICA////////////AP//////////"
      Columns(1).ValueItems(0).DisplayValue(14)=   "/4CAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgP///////////wD/////////////////"
      Columns(1).ValueItems(0).DisplayValue(15)=   "//////////////////////////////////////////////////8A////////////////////////"
      Columns(1).ValueItems(0).DisplayValue(16)=   "////////////////////////////////////////////AP//////////////////////////////"
      Columns(1).ValueItems(0).DisplayValue(17)=   "/////////////////////////////////////wD/////////////////////////////////////"
      Columns(1).ValueItems(0).DisplayValue(18)=   "//////////////////////////////8A"
      Columns(1).ValueItems(0).DisplayValue.vt=   9
      Columns(1).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(1).ValueItems(1)._DefaultItem=   0
      Columns(1).ValueItems(1).Value=   "N"
      Columns(1).ValueItems(1).Value.vt=   8
      Columns(1).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(1).ValueItems(1).DisplayValue(0)=   "bHQAACYEAABCTSYEAAAAAAAANgAAACgAAAASAAAAEgAAAAEAGAAAAAAA8AMAAAAAAAAAAAAAAAAA"
      Columns(1).ValueItems(1).DisplayValue(1)=   "AAAAAAD/////////////////////////////////////////////////////////////////////"
      Columns(1).ValueItems(1).DisplayValue(2)=   "//8AAP//////////////////////////////////////////////////////////////////////"
      Columns(1).ValueItems(1).DisplayValue(3)=   "/wAA////////////////////////////////////////////////////////////////////////"
      Columns(1).ValueItems(1).DisplayValue(4)=   "AAD///////////////////////////////////////////////////////////////////////8A"
      Columns(1).ValueItems(1).DisplayValue(5)=   "AP///////////4CAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgP///////////////wAA"
      Columns(1).ValueItems(1).DisplayValue(6)=   "////////////gICA////////////////////////////////////gICA////////////////AAD/"
      Columns(1).ValueItems(1).DisplayValue(7)=   "//////////+AgID///////////////////////////////////+AgID///////////////8AAP//"
      Columns(1).ValueItems(1).DisplayValue(8)=   "/////////4CAgP///////////////////////////////////4CAgP///////////////wAA////"
      Columns(1).ValueItems(1).DisplayValue(9)=   "////////gICA////////////////////////////////////gICA////////////////AAD/////"
      Columns(1).ValueItems(1).DisplayValue(10)=   "//////+AgID///////////////////////////////////+AgID///////////////8AAP//////"
      Columns(1).ValueItems(1).DisplayValue(11)=   "/////4CAgP///////////////////////////////////4CAgP///////////////wAA////////"
      Columns(1).ValueItems(1).DisplayValue(12)=   "////gICA////////////////////////////////////gICA////////////////AAD/////////"
      Columns(1).ValueItems(1).DisplayValue(13)=   "//+AgID///////////////////////////////////+AgID///////////////8AAP//////////"
      Columns(1).ValueItems(1).DisplayValue(14)=   "/4CAgP///////////////////////////////////4CAgP///////////////wAA////////////"
      Columns(1).ValueItems(1).DisplayValue(15)=   "gICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICA////////////////AAD/////////////"
      Columns(1).ValueItems(1).DisplayValue(16)=   "//////////////////////////////////////////////////////////8AAP//////////////"
      Columns(1).ValueItems(1).DisplayValue(17)=   "/////////////////////////////////////////////////////////wAA////////////////"
      Columns(1).ValueItems(1).DisplayValue(18)=   "////////////////////////////////////////////////////////AAA="
      Columns(1).ValueItems(1).DisplayValue.vt=   9
      Columns(1).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(1).ValueItems.Count=   2
      Columns(1).Caption=   "Exportar"
      Columns(1).DataField=   "dupl_tx_ExpBanco"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Proc. Pagto."
      Columns(2).DataField=   "ProcPagto"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Fornecedor/Cliente"
      Columns(3).DataField=   "focl_tx_RazaoSocial"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Valor"
      Columns(4).DataField=   "dupl_vl_valor"
      Columns(4).NumberFormat=   "Standard"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Desc./Acrésc."
      Columns(5).DataField=   "DA"
      Columns(5).NumberFormat=   "Standard"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Forma Pagto"
      Columns(6).DataField=   "FORMAPAGTO"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Aviso"
      Columns(7).DataField=   "AVISO"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Nº Bloqueto"
      Columns(8).DataField=   "dupl_dt_vencimento"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   9
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=9"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1905"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1826"
      Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=1"
      Splits(0)._ColumnProps(5)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(0)._MinWidth=49"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=1402"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=1323"
      Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=1"
      Splits(0)._ColumnProps(12)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(13)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(14)=   "Column(2).Width=1191"
      Splits(0)._ColumnProps(15)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(16)=   "Column(2)._WidthInPix=1111"
      Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=1"
      Splits(0)._ColumnProps(18)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(19)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(20)=   "Column(2)._MinWidth=2097151"
      Splits(0)._ColumnProps(21)=   "Column(3).Width=3069"
      Splits(0)._ColumnProps(22)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(23)=   "Column(3)._WidthInPix=2990"
      Splits(0)._ColumnProps(24)=   "Column(3)._ColStyle=512"
      Splits(0)._ColumnProps(25)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(26)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(27)=   "Column(4).Width=2143"
      Splits(0)._ColumnProps(28)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(29)=   "Column(4)._WidthInPix=2064"
      Splits(0)._ColumnProps(30)=   "Column(4)._ColStyle=2"
      Splits(0)._ColumnProps(31)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(32)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(33)=   "Column(5).Width=1296"
      Splits(0)._ColumnProps(34)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(35)=   "Column(5)._WidthInPix=1217"
      Splits(0)._ColumnProps(36)=   "Column(5)._ColStyle=2"
      Splits(0)._ColumnProps(37)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(38)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(39)=   "Column(6).Width=1746"
      Splits(0)._ColumnProps(40)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(41)=   "Column(6)._WidthInPix=1667"
      Splits(0)._ColumnProps(42)=   "Column(6)._ColStyle=512"
      Splits(0)._ColumnProps(43)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(44)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(45)=   "Column(7).Width=1640"
      Splits(0)._ColumnProps(46)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(47)=   "Column(7)._WidthInPix=1561"
      Splits(0)._ColumnProps(48)=   "Column(7)._ColStyle=512"
      Splits(0)._ColumnProps(49)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(50)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(51)=   "Column(8).Width=1905"
      Splits(0)._ColumnProps(52)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(53)=   "Column(8)._WidthInPix=1826"
      Splits(0)._ColumnProps(54)=   "Column(8)._ColStyle=512"
      Splits(0)._ColumnProps(55)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(56)=   "Column(8).Order=9"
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
      MultipleLines   =   0
      CellTipsWidth   =   0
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
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=236,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33"
      _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=34"
      _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=35"
      _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
      _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(16)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(17)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
      _StyleDefs(18)  =   "Splits(0).Style:id=13,.parent=1,.wraptext=-1"
      _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
      _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=14,.parent=2,.bold=-1,.fontsize=825,.italic=0"
      _StyleDefs(21)  =   ":id=14,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(22)  =   ":id=14,.fontname=MS Sans Serif"
      _StyleDefs(23)  =   "Splits(0).FooterStyle:id=15,.parent=3"
      _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
      _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
      _StyleDefs(26)  =   "Splits(0).EditorStyle:id=17,.parent=7"
      _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
      _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
      _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
      _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
      _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.alignment=2"
      _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=32,.parent=13,.alignment=2"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=46,.parent=13,.alignment=2"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=50,.parent=13,.alignment=0"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=14,.alignment=2"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=62,.parent=13,.alignment=1"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=59,.parent=14"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=60,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=61,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=66,.parent=13,.alignment=1"
      _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=63,.parent=14"
      _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=64,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=65,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=70,.parent=13,.alignment=0"
      _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=67,.parent=14,.alignment=2"
      _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=68,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=69,.parent=17"
      _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=74,.parent=13,.alignment=0"
      _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=71,.parent=14,.alignment=2"
      _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=72,.parent=15"
      _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=73,.parent=17"
      _StyleDefs(64)  =   "Splits(0).Columns(8).Style:id=78,.parent=13,.alignment=0"
      _StyleDefs(65)  =   "Splits(0).Columns(8).HeadingStyle:id=75,.parent=14,.alignment=2"
      _StyleDefs(66)  =   "Splits(0).Columns(8).FooterStyle:id=76,.parent=15"
      _StyleDefs(67)  =   "Splits(0).Columns(8).EditorStyle:id=77,.parent=17"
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
      _StyleDefs(80)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(81)  =   "Named:id=39:EvenRow"
      _StyleDefs(82)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(83)  =   "Named:id=40:OddRow"
      _StyleDefs(84)  =   ":id=40,.parent=33"
      _StyleDefs(85)  =   "Named:id=41:RecordSelector"
      _StyleDefs(86)  =   ":id=41,.parent=34"
      _StyleDefs(87)  =   "Named:id=42:FilterBar"
      _StyleDefs(88)  =   ":id=42,.parent=33"
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   0
      Top             =   0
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
      Caption         =   "Adodc1"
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
Attribute VB_Name = "TelaExpBancaria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Dim Vetor1 As New XArray
Dim CarregouGrid As Boolean 'Indica se o grid já foi carregado ou não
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

Dim ExpTexto As Collection   'Vetor com indice Alfanumérico para compor a coluna de marcação
Dim ExpTexto2 As Collection   'Vetor com indice Alfanumérico para compor a coluna de marcação do 2º grid
Dim XTipoExportacao As String 'Variável de teste para informar o tipo de exportação
Dim XControle As String
Dim XMovimentou As Boolean  'Gerou Movimentacao contabil

Sub AjustaTela()
    'Ajustar a Tela à resolução do monitor
    Formulario.Top = 0
    Formulario.Height = Resolucaoy - 1380
    Formulario.Width = ResolucaoX - 60
    Formulario.Left = 5
    Formulario.PanPeriodo.Top = 45
    Formulario.PanPeriodo.Left = 75
    Formulario.TDBGrid1.Top = Formulario.PanPeriodo.Top + Formulario.PanPeriodo.Height + 45
    Formulario.TDBGrid1.Left = 75
    Formulario.TDBGrid1.Width = Formulario.Width - 150
    Formulario.TDBGrid1.Height = Formulario.Height - Formulario.TDBGrid1.Top - Formulario.PanBotoes.Height - 50
    Formulario.PanBotoes.Top = Formulario.TDBGrid1.Top + Formulario.TDBGrid1.Height + 50
    Formulario.PanBotoes.Left = 75 + (Formulario.TDBGrid1.Width - Formulario.PanBotoes.Width) / 2
    'Formulario.PanPeriodo.Left = 75 + (Formulario.TabExpContabilidade.Width - Formulario.PanPeriodo.Width) / 2
    Formulario.PanPeriodo.Width = Formulario.Width - 150

End Sub

Sub TelaValoresGlobais(GuardaOUPegaValores As String)
    Dim Count As Integer, Count2 As Integer
    If GuardaOUPegaValores = "G" Then 'Guardando variáveis de definição da tela
        'FRM_ContFil = ContFil
        'FRM_Ordem = Ordem
        FRM_Campos_Obrig = Campos_Obrig
        FRM_TipoVar = TipoVar
        'FRM_FiltroOrig = FiltroOrig
        'FRM_FiltroAtual = FiltroAtual
        'FRM_filtra_especial = filtra_especial
        'FRM_Tem_Filtro = Tem_Filtro
        'FRM_ConTelaOrdem = ConTelaOrdem
        FRM_Quantid = Quantid
        'FRM_Filtrou = Filtrou
        FRM_BarraFerramentasPressionada = BarraFerramentasPressionada
        FRM_VariasVezes = VariasVezes
        FRM_XInserir = XInserir
        FRM_XOrigem = XOrigem
        FRM_SQLAtivo = SQLAtivo
        
        'ReDim FRM_Filtros(UBound(Filtros, 1), UBound(Filtros, 2))
        'ReDim FRM_Ordens(UBound(Ordens, 1)) As Integer
        
        'For Count = LBound(Filtros, 1) To UBound(Filtros, 1)
        '    For Count2 = LBound(Filtros, 2) To UBound(Filtros, 2)
        '        FRM_Filtros(Count, Count2) = Filtros(Count, Count2)
        '    Next Count2
        'Next Count
        'For Count = LBound(Ordens) To UBound(Ordens)
        '    FRM_Ordens(Count) = Ordens(Count)
        'Next Count
    ElseIf GuardaOUPegaValores = "P" Then  'Regravando os valores relativos a tela atual variáveis de definição da tela
        'ContFil = FRM_ContFil
        'Ordem = FRM_Ordem
        Campos_Obrig = FRM_Campos_Obrig
        TipoVar = FRM_TipoVar
        'FiltroOrig = FRM_FiltroOrig
        'FiltroAtual = FRM_FiltroAtual
        'filtra_especial = FRM_filtra_especial
        'Tem_Filtro = FRM_Tem_Filtro
        'ConTelaOrdem = FRM_ConTelaOrdem
        Quantid = FRM_Quantid
        'Filtrou = FRM_Filtrou
        BarraFerramentasPressionada = FRM_BarraFerramentasPressionada
        VariasVezes = FRM_VariasVezes
        XInserir = FRM_XInserir
        XOrigem = FRM_XOrigem
        SQLAtivo = FRM_SQLAtivo

        'ReDim Filtros(UBound(FRM_Filtros, 1), UBound(FRM_Filtros, 2))
        'ReDim Ordens(UBound(FRM_Ordens, 1))
        
        'For Count = LBound(FRM_Filtros, 1) To UBound(FRM_Filtros, 1)
        '    For Count2 = LBound(FRM_Filtros, 2) To UBound(FRM_Filtros, 2)
        '        Filtros(Count, Count2) = FRM_Filtros(Count, Count2)
        '    Next Count2
        'Next Count
        'For Count = LBound(FRM_Ordens) To UBound(FRM_Ordens)
        '    Ordens(Count) = FRM_Ordens(Count)
        'Next Count
    End If
End Sub

Private Sub HabilitaBotoes()
    Dim SN As Boolean
    If (TDBGrid1.BOF And TDBGrid1.EOF) Then
        SN = False
    Else
        SN = True
    End If
  
End Sub



Private Sub CmdExportacao_Click()
    On Error GoTo RotuloErro
    
    Shell App.Path + "\ExpItau\ExpItau.exe", vbNormalFocus
    
RotuloErro:
    funTrataErros (ComMensagem)
    Resume Next
End Sub



Private Sub CmdImprimir_Click()
    Call subImprimeListagemGRID(2, TDBGrid1.PrintInfo, "Listagem de Contas a Pagar")
End Sub

Private Sub CmdPesquisar_Click()
    Dim XLT_SQL As String       'Prepara Select
    Dim XLT_CONDICAO As String  'Armazena condiçõe para o filtro
        
    If FunObrigatorioCBO(CboCCorrente, "Selecione uma Conta Corrente.") Then Exit Sub
        
    If IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
        XLT_CONDICAO = " (dupl_dt_vencimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ""
        XLT_CONDICAO = Condicao + " AND dupl_dt_vencimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
    ElseIf IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
        XLT_CONDICAO = " (dupl_dt_vencimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ")"
    ElseIf Not IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
        XLT_CONDICAO = " (dupl_dt_vencimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
    End If
        
    If XLT_CONDICAO = "" Then
        XLT_SQL = "SELECT *, (Acrescimo+Desconto) as DA FROM ConsFINExpBanco ORDER BY dupl_dt_vencimento"
    Else
        XLT_SQL = "SELECT *, (Acrescimo+Desconto) as DA FROM ConsFINExpBanco WHERE " & XLT_CONDICAO & " ORDER BY dupl_dt_vencimento"
    End If
    subCarregaDadosNV Adodc1, "ConsFINExpBanco", "", "", XLT_SQL

    'Pré-selecionar os registros
    TDBGrid1.MoveFirst
    If Not TDBGrid1.EOF And Not TDBGrid1.BOF Then
        While Not TDBGrid1.EOF
            TDBGrid1.Columns("Exportar").Value = "S"
            TDBGrid1.Refresh
            TDBGrid1.MoveNext
        Wend
    End If
    TDBGrid1.MoveFirst
    
    CmdExportacao.Enabled = True
    filtra_especial = True
End Sub

Private Sub CmdSair_Click()
    If XControle <> "" Then
        Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
        Conexao.Execute Sql
    End If
    Unload Me
End Sub





Private Sub CmdSelTodos_Click()
    If TabExpContabilidade.Tab = 0 Then
        TDBGrid1.MoveFirst
        If Not TDBGrid1.EOF And Not TDBGrid1.BOF Then
           While Not TDBGrid1.EOF
              If TDBGrid1.Columns("Exportar").Value = "N" Then
                  TDBGrid1.Columns("Exportar").Value = "S"
               Else
                   TDBGrid1.Columns("Exportar").Value = "N"
               End If
               TDBGrid1.Refresh
               TDBGrid1.MoveNext
           Wend
        End If
        TDBGrid1.MoveFirst
    Else
        TDBGrid2.MoveFirst
        If Not TDBGrid2.EOF And Not TDBGrid2.BOF Then
           While Not TDBGrid2.EOF
              If TDBGrid2.Columns("Exportar").Value = "N" Then
                  TDBGrid2.Columns("Exportar").Value = "S"
               Else
                   TDBGrid2.Columns("Exportar").Value = "N"
               End If
               TDBGrid2.Refresh
               TDBGrid2.MoveNext
           Wend
        End If
        TDBGrid2.MoveFirst
    End If
'  If CmdSelTodos.Caption = "Seleciona &Todos" Then
'    CmdSelTodos.Caption = "Limpa &Todos"
'  Else
'    CmdSelTodos.Caption = "Seleciona &Todos"
'  End If
End Sub


Private Sub TDBGrid1_AfterColUpdate(ByVal ColIndex As Integer)
    If ColIndex = 18 Then
        If TDBGrid1.Columns(18).Value = "S" Then
            TDBGrid1.Columns(18).Value = "N"
        Else
            TDBGrid1.Columns(18).Value = "S"
        End If
    End If
    If XMovimentou Then XMovimentou = False
End Sub

Private Sub TDBGrid1_DblClick()
'  If Not TDBGrid1.EOF And Not TDBGrid1.BOF Then
'      If TDBGrid1.Columns("Exportar").Value = "N" Then
'         TDBGrid1.Columns("Exportar").Value = "S"
'      Else
'         TDBGrid1.Columns("Exportar").Value = "N"
'      End If
'      TDBGrid1.Refresh
'  End If
End Sub

Private Sub TDBGrid1_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueOleDBGrid70.StyleDisp)
    If TDBGrid1.Columns("Tipo").CellText(Bookmark) = "A Pagar" Then
        RowStyle.ForeColor = &HFF&
    End If
End Sub


Private Sub TDBGrid1_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueOleDBGrid70.StyleDisp)
    If TDBGrid1.Columns("Tipo").CellText(Bookmark) = "A Pagar" Then
        RowStyle.ForeColor = &HFF&
    End If
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = 2 Then   'Verifica se o botão da direita foi pressionado
        MsgBox "Esta tela não pode ser filtrada."
'        Set Formulario = TelaCheques
'        TelaValoresGlobais "P"
'        ExecutaFiltro Adodc1, TDBGrid1, X
'        TelaValoresGlobais "G"
    End If
    
    HabilitaBotoes

End Sub


Private Sub Form_Activate()
    Set Formulario = TelaExpBancaria
    
    'Call AjustarTela

    If CarregouGrid Then
        If Not PrimeiraVez Then
            TelaValoresGlobais "P"
        End If

        PrimeiraVez = False
    End If
    
    XTipoExportacao = "Provisao"
    dtpInicio.SetFocus
End Sub

Private Sub Form_Load()
    
    Set Formulario = TelaExpBancaria
    
    Call AjustaTela
    
    subManutencaoJanelasAtivas "I", "TelaExpBancaria"
                    
    subConectarControleDadosNV DatContaCorrente, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
End Sub

Private Sub Form_Unload(Cancel As Integer)
   subManutencaoJanelasAtivas "R", "TelaExpBancaria"
   Unload Me
End Sub



