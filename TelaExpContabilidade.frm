VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "TDBG7.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "TODG7.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form TelaExpContabilidade 
   Caption         =   "Exportação para Contabilidade"
   ClientHeight    =   4560
   ClientLeft      =   90
   ClientTop       =   1755
   ClientWidth     =   8910
   Icon            =   "TelaExpContabilidade.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   4560
   ScaleWidth      =   8910
   WindowState     =   2  'Maximized
   Begin Threed.SSPanel PanPeriodo 
      Height          =   825
      Left            =   45
      TabIndex        =   14
      Top             =   45
      Width           =   8820
      _Version        =   65536
      _ExtentX        =   15557
      _ExtentY        =   1455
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
      Begin VB.Frame FraPeriodo 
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
         Left            =   225
         TabIndex        =   15
         Top             =   75
         Width           =   4830
         Begin MSComCtl2.DTPicker dtpInicio 
            Height          =   315
            Left            =   1035
            TabIndex        =   25
            Top             =   195
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   24576001
            CurrentDate     =   37455
         End
         Begin MSComCtl2.DTPicker dtpFim 
            Height          =   315
            Left            =   3165
            TabIndex        =   26
            Top             =   195
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   24576001
            CurrentDate     =   37455
         End
         Begin VB.Label Lblfim 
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
            Left            =   2775
            TabIndex        =   17
            Top             =   240
            Width           =   375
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
            Left            =   360
            TabIndex        =   16
            Top             =   240
            Width           =   735
         End
      End
      Begin Threed.SSCommand CmdPesquisar 
         Height          =   330
         Left            =   5490
         TabIndex        =   18
         Top             =   375
         Width           =   1005
         _Version        =   65536
         _ExtentX        =   1773
         _ExtentY        =   582
         _StockProps     =   78
         Caption         =   "&Pesquisar"
      End
   End
   Begin Threed.SSPanel PanBotoes 
      Height          =   450
      Left            =   90
      TabIndex        =   2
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
      Begin VB.CommandButton CmdDistribuicao 
         Caption         =   "&Distribuição"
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
         Left            =   3555
         TabIndex        =   20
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
         Left            =   5310
         TabIndex        =   19
         Top             =   75
         Width           =   1600
      End
      Begin VB.CommandButton CmdExportacao 
         Caption         =   "&Exportação"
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
         Left            =   1800
         TabIndex        =   3
         Top             =   75
         Width           =   1600
      End
      Begin VB.CommandButton CmdMovimentacao 
         Caption         =   "&Movimentação"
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
         Left            =   45
         TabIndex        =   0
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
         TabIndex        =   1
         Top             =   75
         Width           =   1600
      End
   End
   Begin TabDlg.SSTab TabExpContabilidade 
      Height          =   3120
      Left            =   30
      TabIndex        =   11
      Top             =   945
      Width           =   8835
      _ExtentX        =   15584
      _ExtentY        =   5503
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "Base Caixa"
      TabPicture(0)   =   "TelaExpContabilidade.frx":0442
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Adodc1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "TDBGrid1"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "Base Provisão"
      TabPicture(1)   =   "TelaExpContabilidade.frx":045E
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "TDBGrid2"
      Tab(1).Control(1)=   "Adodc2"
      Tab(1).ControlCount=   2
      Begin TrueOleDBGrid70.TDBGrid TDBGrid2 
         Bindings        =   "TelaExpContabilidade.frx":047A
         Height          =   2655
         Left            =   -74925
         TabIndex        =   13
         Top             =   390
         Width           =   8670
         _ExtentX        =   15293
         _ExtentY        =   4683
         _LayoutType     =   4
         _RowHeight      =   23
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Competência"
         Columns(0).DataField=   "nofi_dt_entrada"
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
         Columns(1).DataField=   "nofi_tx_Contabil"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Tipo"
         Columns(2).DataField=   "nofi_tx_tipomov"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Fornecedor/Cliente"
         Columns(3).DataField=   "focl_tx_fantasia"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Tipo Doc."
         Columns(4).DataField=   "tido_tx_descricao"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Sigla"
         Columns(5).DataField=   "tido_tx_sigla"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Valor"
         Columns(6).DataField=   "nofi_vl_valor"
         Columns(6).NumberFormat=   "Standard"
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Nº Doc."
         Columns(7).DataField=   "nofi_nr_documento"
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "Emissão"
         Columns(8).DataField=   "nofi_dt_emissao"
         Columns(8).NumberFormat=   "dd/mm/yy"
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "Histórico"
         Columns(9).DataField=   "nofi_tx_historico"
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   0
         Columns(10)._MaxComboItems=   5
         Columns(10).Caption=   "Codigo"
         Columns(10).DataField=   "nofi_cd_notafiscal"
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   0
         Columns(11)._MaxComboItems=   5
         Columns(11).Caption=   "Fatura"
         Columns(11).DataField=   "nofi_nr_fatura"
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(12)._VlistStyle=   0
         Columns(12)._MaxComboItems=   5
         Columns(12).Caption=   "Controle"
         Columns(12).DataField=   "controle"
         Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(13)._VlistStyle=   0
         Columns(13)._MaxComboItems=   5
         Columns(13).Caption=   "Marca"
         Columns(13).DataField=   ""
         Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   14
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).RecordSelectorWidth=   503
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=14"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2117"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2037"
         Splits(0)._ColumnProps(4)=   "Column(0).WrapText=1"
         Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(6)=   "Column(0)._MinWidth=49"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=1402"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=1323"
         Splits(0)._ColumnProps(10)=   "Column(1)._ColStyle=1"
         Splits(0)._ColumnProps(11)=   "Column(1).WrapText=1"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=820"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=741"
         Splits(0)._ColumnProps(16)=   "Column(2).WrapText=1"
         Splits(0)._ColumnProps(17)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(18)=   "Column(2)._MinWidth=2097151"
         Splits(0)._ColumnProps(19)=   "Column(3).Width=3069"
         Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=2990"
         Splits(0)._ColumnProps(22)=   "Column(3).WrapText=1"
         Splits(0)._ColumnProps(23)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(24)=   "Column(4).Width=2858"
         Splits(0)._ColumnProps(25)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(26)=   "Column(4)._WidthInPix=2778"
         Splits(0)._ColumnProps(27)=   "Column(4).WrapText=1"
         Splits(0)._ColumnProps(28)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(29)=   "Column(5).Width=1879"
         Splits(0)._ColumnProps(30)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(31)=   "Column(5)._WidthInPix=1799"
         Splits(0)._ColumnProps(32)=   "Column(5).Visible=0"
         Splits(0)._ColumnProps(33)=   "Column(5).WrapText=1"
         Splits(0)._ColumnProps(34)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(35)=   "Column(6).Width=1852"
         Splits(0)._ColumnProps(36)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(37)=   "Column(6)._WidthInPix=1773"
         Splits(0)._ColumnProps(38)=   "Column(6)._ColStyle=2"
         Splits(0)._ColumnProps(39)=   "Column(6).WrapText=1"
         Splits(0)._ColumnProps(40)=   "Column(6).Order=7"
         Splits(0)._ColumnProps(41)=   "Column(7).Width=1746"
         Splits(0)._ColumnProps(42)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(43)=   "Column(7)._WidthInPix=1667"
         Splits(0)._ColumnProps(44)=   "Column(7).WrapText=1"
         Splits(0)._ColumnProps(45)=   "Column(7).Order=8"
         Splits(0)._ColumnProps(46)=   "Column(8).Width=1640"
         Splits(0)._ColumnProps(47)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(48)=   "Column(8)._WidthInPix=1561"
         Splits(0)._ColumnProps(49)=   "Column(8).WrapText=1"
         Splits(0)._ColumnProps(50)=   "Column(8).Order=9"
         Splits(0)._ColumnProps(51)=   "Column(9).Width=2725"
         Splits(0)._ColumnProps(52)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(53)=   "Column(9)._WidthInPix=2646"
         Splits(0)._ColumnProps(54)=   "Column(9).WrapText=1"
         Splits(0)._ColumnProps(55)=   "Column(9).Order=10"
         Splits(0)._ColumnProps(56)=   "Column(10).Width=2725"
         Splits(0)._ColumnProps(57)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(58)=   "Column(10)._WidthInPix=2646"
         Splits(0)._ColumnProps(59)=   "Column(10).Visible=0"
         Splits(0)._ColumnProps(60)=   "Column(10).WrapText=1"
         Splits(0)._ColumnProps(61)=   "Column(10).Order=11"
         Splits(0)._ColumnProps(62)=   "Column(11).Width=2725"
         Splits(0)._ColumnProps(63)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(64)=   "Column(11)._WidthInPix=2646"
         Splits(0)._ColumnProps(65)=   "Column(11).Visible=0"
         Splits(0)._ColumnProps(66)=   "Column(11).WrapText=1"
         Splits(0)._ColumnProps(67)=   "Column(11).Order=12"
         Splits(0)._ColumnProps(68)=   "Column(12).Width=2725"
         Splits(0)._ColumnProps(69)=   "Column(12).DividerColor=0"
         Splits(0)._ColumnProps(70)=   "Column(12)._WidthInPix=2646"
         Splits(0)._ColumnProps(71)=   "Column(12).Visible=0"
         Splits(0)._ColumnProps(72)=   "Column(12).WrapText=1"
         Splits(0)._ColumnProps(73)=   "Column(12).Order=13"
         Splits(0)._ColumnProps(74)=   "Column(12)._MinWidth=85801180"
         Splits(0)._ColumnProps(75)=   "Column(13).Width=2725"
         Splits(0)._ColumnProps(76)=   "Column(13).DividerColor=0"
         Splits(0)._ColumnProps(77)=   "Column(13)._WidthInPix=2646"
         Splits(0)._ColumnProps(78)=   "Column(13).Visible=0"
         Splits(0)._ColumnProps(79)=   "Column(13).WrapText=1"
         Splits(0)._ColumnProps(80)=   "Column(13).Order=14"
         Splits(0)._ColumnProps(81)=   "Column(13)._MinWidth=85840864"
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
         _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=28,.parent=13"
         _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
         _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
         _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
         _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=32,.parent=13,.alignment=2"
         _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
         _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
         _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
         _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=46,.parent=13"
         _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14"
         _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
         _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
         _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=50,.parent=13"
         _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=14"
         _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=15"
         _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=17"
         _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=54,.parent=13"
         _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=51,.parent=14"
         _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=52,.parent=15"
         _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=53,.parent=17"
         _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=58,.parent=13"
         _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=55,.parent=14"
         _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=56,.parent=15"
         _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=57,.parent=17"
         _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=62,.parent=13,.alignment=1"
         _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=59,.parent=14"
         _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=60,.parent=15"
         _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=61,.parent=17"
         _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=70,.parent=13"
         _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=67,.parent=14"
         _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=68,.parent=15"
         _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=69,.parent=17"
         _StyleDefs(64)  =   "Splits(0).Columns(8).Style:id=74,.parent=13"
         _StyleDefs(65)  =   "Splits(0).Columns(8).HeadingStyle:id=71,.parent=14"
         _StyleDefs(66)  =   "Splits(0).Columns(8).FooterStyle:id=72,.parent=15"
         _StyleDefs(67)  =   "Splits(0).Columns(8).EditorStyle:id=73,.parent=17"
         _StyleDefs(68)  =   "Splits(0).Columns(9).Style:id=114,.parent=13"
         _StyleDefs(69)  =   "Splits(0).Columns(9).HeadingStyle:id=111,.parent=14"
         _StyleDefs(70)  =   "Splits(0).Columns(9).FooterStyle:id=112,.parent=15"
         _StyleDefs(71)  =   "Splits(0).Columns(9).EditorStyle:id=113,.parent=17"
         _StyleDefs(72)  =   "Splits(0).Columns(10).Style:id=90,.parent=13"
         _StyleDefs(73)  =   "Splits(0).Columns(10).HeadingStyle:id=87,.parent=14"
         _StyleDefs(74)  =   "Splits(0).Columns(10).FooterStyle:id=88,.parent=15"
         _StyleDefs(75)  =   "Splits(0).Columns(10).EditorStyle:id=89,.parent=17"
         _StyleDefs(76)  =   "Splits(0).Columns(11).Style:id=94,.parent=13"
         _StyleDefs(77)  =   "Splits(0).Columns(11).HeadingStyle:id=91,.parent=14"
         _StyleDefs(78)  =   "Splits(0).Columns(11).FooterStyle:id=92,.parent=15"
         _StyleDefs(79)  =   "Splits(0).Columns(11).EditorStyle:id=93,.parent=17"
         _StyleDefs(80)  =   "Splits(0).Columns(12).Style:id=102,.parent=13"
         _StyleDefs(81)  =   "Splits(0).Columns(12).HeadingStyle:id=99,.parent=14"
         _StyleDefs(82)  =   "Splits(0).Columns(12).FooterStyle:id=100,.parent=15"
         _StyleDefs(83)  =   "Splits(0).Columns(12).EditorStyle:id=101,.parent=17"
         _StyleDefs(84)  =   "Splits(0).Columns(13).Style:id=110,.parent=13"
         _StyleDefs(85)  =   "Splits(0).Columns(13).HeadingStyle:id=107,.parent=14"
         _StyleDefs(86)  =   "Splits(0).Columns(13).FooterStyle:id=108,.parent=15"
         _StyleDefs(87)  =   "Splits(0).Columns(13).EditorStyle:id=109,.parent=17"
         _StyleDefs(88)  =   "Named:id=33:Normal"
         _StyleDefs(89)  =   ":id=33,.parent=0"
         _StyleDefs(90)  =   "Named:id=34:Heading"
         _StyleDefs(91)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(92)  =   ":id=34,.wraptext=-1"
         _StyleDefs(93)  =   "Named:id=35:Footing"
         _StyleDefs(94)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(95)  =   "Named:id=36:Selected"
         _StyleDefs(96)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(97)  =   "Named:id=37:Caption"
         _StyleDefs(98)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(99)  =   "Named:id=38:HighlightRow"
         _StyleDefs(100) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(101) =   "Named:id=39:EvenRow"
         _StyleDefs(102) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(103) =   "Named:id=40:OddRow"
         _StyleDefs(104) =   ":id=40,.parent=33"
         _StyleDefs(105) =   "Named:id=41:RecordSelector"
         _StyleDefs(106) =   ":id=41,.parent=34"
         _StyleDefs(107) =   "Named:id=42:FilterBar"
         _StyleDefs(108) =   ":id=42,.parent=33"
      End
      Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
         Bindings        =   "TelaExpContabilidade.frx":048F
         Height          =   2655
         Left            =   75
         TabIndex        =   12
         Top             =   390
         Width           =   8670
         _ExtentX        =   15293
         _ExtentY        =   4683
         _LayoutType     =   4
         _RowHeight      =   23
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Pag./Rec."
         Columns(0).DataField=   "dupl_dt_pagrec"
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
         Columns(1).DataField=   "dupl_tx_ExportaContabilidade"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Tipo"
         Columns(2).DataField=   "dupl_tx_debcred"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Fornecedor/Cliente"
         Columns(3).DataField=   "focl_tx_fantasia"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Tipo Doc."
         Columns(4).DataField=   "tido_tx_descricao"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Sigla"
         Columns(5).DataField=   "tido_tx_sigla"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Valor"
         Columns(6).DataField=   "dupl_vl_valor"
         Columns(6).NumberFormat=   "Standard"
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Desc./Acrésc."
         Columns(7).DataField=   "DA"
         Columns(7).NumberFormat=   "Standard"
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "Nº Doc."
         Columns(8).DataField=   "NumDocumento"
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "Entrada"
         Columns(9).DataField=   "DtEntrada"
         Columns(9).NumberFormat=   "dd/mm/yy"
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   0
         Columns(10)._MaxComboItems=   5
         Columns(10).Caption=   "Vencimento"
         Columns(10).DataField=   "dupl_dt_vencimento"
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   80
         Columns(11)._MaxComboItems=   5
         Columns(11).ValueItems(0)._DefaultItem=   0
         Columns(11).ValueItems(0).Value=   "1"
         Columns(11).ValueItems(0).Value.vt=   8
         Columns(11).ValueItems(0).DisplayValue=   "Cheque"
         Columns(11).ValueItems(0).DisplayValue.vt=   8
         Columns(11).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(1)._DefaultItem=   0
         Columns(11).ValueItems(1).Value=   "2"
         Columns(11).ValueItems(1).Value.vt=   8
         Columns(11).ValueItems(1).DisplayValue=   "Borderô 1"
         Columns(11).ValueItems(1).DisplayValue.vt=   8
         Columns(11).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(2)._DefaultItem=   0
         Columns(11).ValueItems(2).Value=   "3"
         Columns(11).ValueItems(2).Value.vt=   8
         Columns(11).ValueItems(2).DisplayValue=   "Borderô 2"
         Columns(11).ValueItems(2).DisplayValue.vt=   8
         Columns(11).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(3)._DefaultItem=   0
         Columns(11).ValueItems(3).Value=   "4"
         Columns(11).ValueItems(3).Value.vt=   8
         Columns(11).ValueItems(3).DisplayValue=   "Débito em Conta"
         Columns(11).ValueItems(3).DisplayValue.vt=   8
         Columns(11).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(4)._DefaultItem=   0
         Columns(11).ValueItems(4).Value=   "5"
         Columns(11).ValueItems(4).Value.vt=   8
         Columns(11).ValueItems(4).DisplayValue=   "Crédito em Conta"
         Columns(11).ValueItems(4).DisplayValue.vt=   8
         Columns(11).ValueItems(4)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems(5)._DefaultItem=   0
         Columns(11).ValueItems(5).Value=   "6"
         Columns(11).ValueItems(5).Value.vt=   8
         Columns(11).ValueItems(5).DisplayValue=   "Dinheiro"
         Columns(11).ValueItems(5).DisplayValue.vt=   8
         Columns(11).ValueItems(5)._PropDict=   "_DefaultItem,517,2"
         Columns(11).ValueItems.Count=   6
         Columns(11).Caption=   "Tipo Pagto."
         Columns(11).DataField=   "dupl_tx_tipopagrec"
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(12)._VlistStyle=   0
         Columns(12)._MaxComboItems=   5
         Columns(12).Caption=   "Doc. Pag./Rec."
         Columns(12).DataField=   "dupl_tx_docpagrec"
         Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(13)._VlistStyle=   0
         Columns(13)._MaxComboItems=   5
         Columns(13).Caption=   "Codigo"
         Columns(13).DataField=   "dupl_cd_duplicata"
         Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(14)._VlistStyle=   0
         Columns(14)._MaxComboItems=   5
         Columns(14).Caption=   "Fatura"
         Columns(14).DataField=   "dupl_nr_fatura"
         Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(15)._VlistStyle=   0
         Columns(15)._MaxComboItems=   5
         Columns(15).Caption=   "Parcela"
         Columns(15).DataField=   "dupl_nr_duplicata"
         Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(16)._VlistStyle=   0
         Columns(16)._MaxComboItems=   5
         Columns(16).Caption=   "Controle"
         Columns(16).DataField=   "controle"
         Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(17)._VlistStyle=   0
         Columns(17)._MaxComboItems=   5
         Columns(17).Caption=   "CodCCorrente"
         Columns(17).DataField=   "coco_cd_codigo"
         Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(18)._VlistStyle=   0
         Columns(18)._MaxComboItems=   5
         Columns(18).Caption=   "Marca"
         Columns(18).DataField=   ""
         Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   19
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).RecordSelectorWidth=   503
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=19"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1720"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1640"
         Splits(0)._ColumnProps(4)=   "Column(0).WrapText=1"
         Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(6)=   "Column(0)._MinWidth=49"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=1402"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=1323"
         Splits(0)._ColumnProps(10)=   "Column(1)._ColStyle=1"
         Splits(0)._ColumnProps(11)=   "Column(1).WrapText=1"
         Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(13)=   "Column(2).Width=820"
         Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=741"
         Splits(0)._ColumnProps(16)=   "Column(2).WrapText=1"
         Splits(0)._ColumnProps(17)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(18)=   "Column(2)._MinWidth=2097151"
         Splits(0)._ColumnProps(19)=   "Column(3).Width=3069"
         Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=2990"
         Splits(0)._ColumnProps(22)=   "Column(3).WrapText=1"
         Splits(0)._ColumnProps(23)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(24)=   "Column(4).Width=2858"
         Splits(0)._ColumnProps(25)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(26)=   "Column(4)._WidthInPix=2778"
         Splits(0)._ColumnProps(27)=   "Column(4).WrapText=1"
         Splits(0)._ColumnProps(28)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(29)=   "Column(5).Width=1879"
         Splits(0)._ColumnProps(30)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(31)=   "Column(5)._WidthInPix=1799"
         Splits(0)._ColumnProps(32)=   "Column(5).Visible=0"
         Splits(0)._ColumnProps(33)=   "Column(5).WrapText=1"
         Splits(0)._ColumnProps(34)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(35)=   "Column(6).Width=1852"
         Splits(0)._ColumnProps(36)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(37)=   "Column(6)._WidthInPix=1773"
         Splits(0)._ColumnProps(38)=   "Column(6)._ColStyle=2"
         Splits(0)._ColumnProps(39)=   "Column(6).WrapText=1"
         Splits(0)._ColumnProps(40)=   "Column(6).Order=7"
         Splits(0)._ColumnProps(41)=   "Column(7).Width=1296"
         Splits(0)._ColumnProps(42)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(43)=   "Column(7)._WidthInPix=1217"
         Splits(0)._ColumnProps(44)=   "Column(7)._ColStyle=2"
         Splits(0)._ColumnProps(45)=   "Column(7).WrapText=1"
         Splits(0)._ColumnProps(46)=   "Column(7).Order=8"
         Splits(0)._ColumnProps(47)=   "Column(8).Width=1746"
         Splits(0)._ColumnProps(48)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(49)=   "Column(8)._WidthInPix=1667"
         Splits(0)._ColumnProps(50)=   "Column(8).WrapText=1"
         Splits(0)._ColumnProps(51)=   "Column(8).Order=9"
         Splits(0)._ColumnProps(52)=   "Column(9).Width=1640"
         Splits(0)._ColumnProps(53)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(54)=   "Column(9)._WidthInPix=1561"
         Splits(0)._ColumnProps(55)=   "Column(9).WrapText=1"
         Splits(0)._ColumnProps(56)=   "Column(9).Order=10"
         Splits(0)._ColumnProps(57)=   "Column(10).Width=1905"
         Splits(0)._ColumnProps(58)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(59)=   "Column(10)._WidthInPix=1826"
         Splits(0)._ColumnProps(60)=   "Column(10).WrapText=1"
         Splits(0)._ColumnProps(61)=   "Column(10).Order=11"
         Splits(0)._ColumnProps(62)=   "Column(11).Width=2117"
         Splits(0)._ColumnProps(63)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(64)=   "Column(11)._WidthInPix=2037"
         Splits(0)._ColumnProps(65)=   "Column(11).WrapText=1"
         Splits(0)._ColumnProps(66)=   "Column(11).Order=12"
         Splits(0)._ColumnProps(67)=   "Column(12).Width=2090"
         Splits(0)._ColumnProps(68)=   "Column(12).DividerColor=0"
         Splits(0)._ColumnProps(69)=   "Column(12)._WidthInPix=2011"
         Splits(0)._ColumnProps(70)=   "Column(12).WrapText=1"
         Splits(0)._ColumnProps(71)=   "Column(12).Order=13"
         Splits(0)._ColumnProps(72)=   "Column(13).Width=2725"
         Splits(0)._ColumnProps(73)=   "Column(13).DividerColor=0"
         Splits(0)._ColumnProps(74)=   "Column(13)._WidthInPix=2646"
         Splits(0)._ColumnProps(75)=   "Column(13).Visible=0"
         Splits(0)._ColumnProps(76)=   "Column(13).WrapText=1"
         Splits(0)._ColumnProps(77)=   "Column(13).Order=14"
         Splits(0)._ColumnProps(78)=   "Column(14).Width=2725"
         Splits(0)._ColumnProps(79)=   "Column(14).DividerColor=0"
         Splits(0)._ColumnProps(80)=   "Column(14)._WidthInPix=2646"
         Splits(0)._ColumnProps(81)=   "Column(14).Visible=0"
         Splits(0)._ColumnProps(82)=   "Column(14).WrapText=1"
         Splits(0)._ColumnProps(83)=   "Column(14).Order=15"
         Splits(0)._ColumnProps(84)=   "Column(15).Width=2725"
         Splits(0)._ColumnProps(85)=   "Column(15).DividerColor=0"
         Splits(0)._ColumnProps(86)=   "Column(15)._WidthInPix=2646"
         Splits(0)._ColumnProps(87)=   "Column(15).Visible=0"
         Splits(0)._ColumnProps(88)=   "Column(15).WrapText=1"
         Splits(0)._ColumnProps(89)=   "Column(15).Order=16"
         Splits(0)._ColumnProps(90)=   "Column(16).Width=2725"
         Splits(0)._ColumnProps(91)=   "Column(16).DividerColor=0"
         Splits(0)._ColumnProps(92)=   "Column(16)._WidthInPix=2646"
         Splits(0)._ColumnProps(93)=   "Column(16).Visible=0"
         Splits(0)._ColumnProps(94)=   "Column(16).WrapText=1"
         Splits(0)._ColumnProps(95)=   "Column(16).Order=17"
         Splits(0)._ColumnProps(96)=   "Column(16)._MinWidth=85801180"
         Splits(0)._ColumnProps(97)=   "Column(17).Width=2725"
         Splits(0)._ColumnProps(98)=   "Column(17).DividerColor=0"
         Splits(0)._ColumnProps(99)=   "Column(17)._WidthInPix=2646"
         Splits(0)._ColumnProps(100)=   "Column(17).Visible=0"
         Splits(0)._ColumnProps(101)=   "Column(17).WrapText=1"
         Splits(0)._ColumnProps(102)=   "Column(17).Order=18"
         Splits(0)._ColumnProps(103)=   "Column(17)._MinWidth=15"
         Splits(0)._ColumnProps(104)=   "Column(18).Width=2725"
         Splits(0)._ColumnProps(105)=   "Column(18).DividerColor=0"
         Splits(0)._ColumnProps(106)=   "Column(18)._WidthInPix=2646"
         Splits(0)._ColumnProps(107)=   "Column(18).Visible=0"
         Splits(0)._ColumnProps(108)=   "Column(18).WrapText=1"
         Splits(0)._ColumnProps(109)=   "Column(18).Order=19"
         Splits(0)._ColumnProps(110)=   "Column(18)._MinWidth=85840864"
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
         _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=28,.parent=13"
         _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
         _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
         _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
         _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=32,.parent=13,.alignment=2"
         _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
         _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
         _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
         _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=46,.parent=13"
         _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14"
         _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
         _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
         _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=50,.parent=13"
         _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=14"
         _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=15"
         _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=17"
         _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=54,.parent=13"
         _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=51,.parent=14"
         _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=52,.parent=15"
         _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=53,.parent=17"
         _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=58,.parent=13"
         _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=55,.parent=14"
         _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=56,.parent=15"
         _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=57,.parent=17"
         _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=62,.parent=13,.alignment=1"
         _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=59,.parent=14"
         _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=60,.parent=15"
         _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=61,.parent=17"
         _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=66,.parent=13,.alignment=1"
         _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=63,.parent=14"
         _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=64,.parent=15"
         _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=65,.parent=17"
         _StyleDefs(64)  =   "Splits(0).Columns(8).Style:id=70,.parent=13"
         _StyleDefs(65)  =   "Splits(0).Columns(8).HeadingStyle:id=67,.parent=14"
         _StyleDefs(66)  =   "Splits(0).Columns(8).FooterStyle:id=68,.parent=15"
         _StyleDefs(67)  =   "Splits(0).Columns(8).EditorStyle:id=69,.parent=17"
         _StyleDefs(68)  =   "Splits(0).Columns(9).Style:id=74,.parent=13"
         _StyleDefs(69)  =   "Splits(0).Columns(9).HeadingStyle:id=71,.parent=14"
         _StyleDefs(70)  =   "Splits(0).Columns(9).FooterStyle:id=72,.parent=15"
         _StyleDefs(71)  =   "Splits(0).Columns(9).EditorStyle:id=73,.parent=17"
         _StyleDefs(72)  =   "Splits(0).Columns(10).Style:id=78,.parent=13"
         _StyleDefs(73)  =   "Splits(0).Columns(10).HeadingStyle:id=75,.parent=14"
         _StyleDefs(74)  =   "Splits(0).Columns(10).FooterStyle:id=76,.parent=15"
         _StyleDefs(75)  =   "Splits(0).Columns(10).EditorStyle:id=77,.parent=17"
         _StyleDefs(76)  =   "Splits(0).Columns(11).Style:id=82,.parent=13"
         _StyleDefs(77)  =   "Splits(0).Columns(11).HeadingStyle:id=79,.parent=14"
         _StyleDefs(78)  =   "Splits(0).Columns(11).FooterStyle:id=80,.parent=15"
         _StyleDefs(79)  =   "Splits(0).Columns(11).EditorStyle:id=81,.parent=17"
         _StyleDefs(80)  =   "Splits(0).Columns(12).Style:id=86,.parent=13"
         _StyleDefs(81)  =   "Splits(0).Columns(12).HeadingStyle:id=83,.parent=14"
         _StyleDefs(82)  =   "Splits(0).Columns(12).FooterStyle:id=84,.parent=15"
         _StyleDefs(83)  =   "Splits(0).Columns(12).EditorStyle:id=85,.parent=17"
         _StyleDefs(84)  =   "Splits(0).Columns(13).Style:id=90,.parent=13"
         _StyleDefs(85)  =   "Splits(0).Columns(13).HeadingStyle:id=87,.parent=14"
         _StyleDefs(86)  =   "Splits(0).Columns(13).FooterStyle:id=88,.parent=15"
         _StyleDefs(87)  =   "Splits(0).Columns(13).EditorStyle:id=89,.parent=17"
         _StyleDefs(88)  =   "Splits(0).Columns(14).Style:id=94,.parent=13"
         _StyleDefs(89)  =   "Splits(0).Columns(14).HeadingStyle:id=91,.parent=14"
         _StyleDefs(90)  =   "Splits(0).Columns(14).FooterStyle:id=92,.parent=15"
         _StyleDefs(91)  =   "Splits(0).Columns(14).EditorStyle:id=93,.parent=17"
         _StyleDefs(92)  =   "Splits(0).Columns(15).Style:id=98,.parent=13"
         _StyleDefs(93)  =   "Splits(0).Columns(15).HeadingStyle:id=95,.parent=14"
         _StyleDefs(94)  =   "Splits(0).Columns(15).FooterStyle:id=96,.parent=15"
         _StyleDefs(95)  =   "Splits(0).Columns(15).EditorStyle:id=97,.parent=17"
         _StyleDefs(96)  =   "Splits(0).Columns(16).Style:id=102,.parent=13"
         _StyleDefs(97)  =   "Splits(0).Columns(16).HeadingStyle:id=99,.parent=14"
         _StyleDefs(98)  =   "Splits(0).Columns(16).FooterStyle:id=100,.parent=15"
         _StyleDefs(99)  =   "Splits(0).Columns(16).EditorStyle:id=101,.parent=17"
         _StyleDefs(100) =   "Splits(0).Columns(17).Style:id=106,.parent=13"
         _StyleDefs(101) =   "Splits(0).Columns(17).HeadingStyle:id=103,.parent=14"
         _StyleDefs(102) =   "Splits(0).Columns(17).FooterStyle:id=104,.parent=15"
         _StyleDefs(103) =   "Splits(0).Columns(17).EditorStyle:id=105,.parent=17"
         _StyleDefs(104) =   "Splits(0).Columns(18).Style:id=110,.parent=13"
         _StyleDefs(105) =   "Splits(0).Columns(18).HeadingStyle:id=107,.parent=14"
         _StyleDefs(106) =   "Splits(0).Columns(18).FooterStyle:id=108,.parent=15"
         _StyleDefs(107) =   "Splits(0).Columns(18).EditorStyle:id=109,.parent=17"
         _StyleDefs(108) =   "Named:id=33:Normal"
         _StyleDefs(109) =   ":id=33,.parent=0"
         _StyleDefs(110) =   "Named:id=34:Heading"
         _StyleDefs(111) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(112) =   ":id=34,.wraptext=-1"
         _StyleDefs(113) =   "Named:id=35:Footing"
         _StyleDefs(114) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(115) =   "Named:id=36:Selected"
         _StyleDefs(116) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(117) =   "Named:id=37:Caption"
         _StyleDefs(118) =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(119) =   "Named:id=38:HighlightRow"
         _StyleDefs(120) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(121) =   "Named:id=39:EvenRow"
         _StyleDefs(122) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(123) =   "Named:id=40:OddRow"
         _StyleDefs(124) =   ":id=40,.parent=33"
         _StyleDefs(125) =   "Named:id=41:RecordSelector"
         _StyleDefs(126) =   ":id=41,.parent=34"
         _StyleDefs(127) =   "Named:id=42:FilterBar"
         _StyleDefs(128) =   ":id=42,.parent=33"
      End
      Begin MSAdodcLib.Adodc Adodc1 
         Height          =   345
         Left            =   -210
         Top             =   45
         Visible         =   0   'False
         Width           =   1845
         _ExtentX        =   3254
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
      Begin MSAdodcLib.Adodc Adodc2 
         Height          =   345
         Left            =   -67710
         Top             =   30
         Visible         =   0   'False
         Width           =   1875
         _ExtentX        =   3307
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
         Caption         =   "Adodc2"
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
   Begin Threed.SSPanel PanDistribuicao 
      Height          =   2655
      Left            =   1395
      TabIndex        =   21
      Top             =   1335
      Visible         =   0   'False
      Width           =   6180
      _Version        =   65536
      _ExtentX        =   10901
      _ExtentY        =   4683
      _StockProps     =   15
      Caption         =   "Distribuição"
      ForeColor       =   0
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelInner      =   1
      Alignment       =   0
      Enabled         =   0   'False
      Begin VB.CommandButton Command2 
         BackColor       =   &H00000000&
         Caption         =   "&Retornar"
         Height          =   285
         Left            =   4965
         TabIndex        =   22
         Top             =   2250
         Width           =   1080
      End
      Begin TrueDBGrid70.TDBGrid TDBGrid3 
         Height          =   1875
         Left            =   150
         TabIndex        =   23
         Top             =   315
         Width           =   5895
         _ExtentX        =   10398
         _ExtentY        =   3307
         _LayoutType     =   4
         _RowHeight      =   12
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Centro Custo"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Conta Contábil"
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Valor"
         Columns(2).DataField=   ""
         Columns(2).NumberFormat=   "Standard"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   3
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   503
         Splits(0).AllowColMove=   -1  'True
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=3"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=3307"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=3228"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1049104"
         Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
         Splits(0)._ColumnProps(7)=   "Column(0).AllowFocus=0"
         Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(9)=   "Column(0)._MinWidth=33"
         Splits(0)._ColumnProps(10)=   "Column(1).Width=3334"
         Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=3254"
         Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=1049104"
         Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
         Splits(0)._ColumnProps(16)=   "Column(1).AllowFocus=0"
         Splits(0)._ColumnProps(17)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(18)=   "Column(1)._MinWidth=86574240"
         Splits(0)._ColumnProps(19)=   "Column(2).Width=3043"
         Splits(0)._ColumnProps(20)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(2)._WidthInPix=2963"
         Splits(0)._ColumnProps(22)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(23)=   "Column(2)._ColStyle=1049362"
         Splits(0)._ColumnProps(24)=   "Column(2).WrapText=1"
         Splits(0)._ColumnProps(25)=   "Column(2).AllowFocus=0"
         Splits(0)._ColumnProps(26)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(27)=   "Column(2)._MinWidth=86573588"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bgcolor=&HFFFFFF&"
         _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
         _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bgcolor=&HC0C0C0&"
         _StyleDefs(9)   =   ":id=2,.fgcolor=&H80000012&"
         _StyleDefs(10)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bgcolor=&H8000000F&"
         _StyleDefs(11)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(12)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
         _StyleDefs(13)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(14)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
         _StyleDefs(15)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
         _StyleDefs(16)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
         _StyleDefs(17)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
         _StyleDefs(18)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
         _StyleDefs(19)  =   "Splits(0).Style:id=43,.parent=1,.valignment=2,.wraptext=-1"
         _StyleDefs(20)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
         _StyleDefs(21)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
         _StyleDefs(22)  =   "Splits(0).FooterStyle:id=45,.parent=3"
         _StyleDefs(23)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
         _StyleDefs(24)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
         _StyleDefs(25)  =   "Splits(0).EditorStyle:id=47,.parent=7"
         _StyleDefs(26)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
         _StyleDefs(27)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
         _StyleDefs(28)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
         _StyleDefs(29)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
         _StyleDefs(30)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
         _StyleDefs(31)  =   "Splits(0).Columns(0).Style:id=28,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(32)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=44,.alignment=2"
         _StyleDefs(33)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=45"
         _StyleDefs(34)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=47"
         _StyleDefs(35)  =   "Splits(0).Columns(1).Style:id=32,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(36)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=44,.alignment=2"
         _StyleDefs(37)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=45"
         _StyleDefs(38)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=47"
         _StyleDefs(39)  =   "Splits(0).Columns(2).Style:id=58,.parent=43,.alignment=1,.valignment=2"
         _StyleDefs(40)  =   "Splits(0).Columns(2).HeadingStyle:id=55,.parent=44,.alignment=1"
         _StyleDefs(41)  =   "Splits(0).Columns(2).FooterStyle:id=56,.parent=45"
         _StyleDefs(42)  =   "Splits(0).Columns(2).EditorStyle:id=57,.parent=47"
         _StyleDefs(43)  =   "Named:id=33:Normal"
         _StyleDefs(44)  =   ":id=33,.parent=0"
         _StyleDefs(45)  =   "Named:id=34:Heading"
         _StyleDefs(46)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(47)  =   ":id=34,.wraptext=-1"
         _StyleDefs(48)  =   "Named:id=35:Footing"
         _StyleDefs(49)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(50)  =   "Named:id=36:Selected"
         _StyleDefs(51)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(52)  =   "Named:id=37:Caption"
         _StyleDefs(53)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(54)  =   "Named:id=38:HighlightRow"
         _StyleDefs(55)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(56)  =   "Named:id=39:EvenRow"
         _StyleDefs(57)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(58)  =   "Named:id=40:OddRow"
         _StyleDefs(59)  =   ":id=40,.parent=33"
         _StyleDefs(60)  =   "Named:id=41:RecordSelector"
         _StyleDefs(61)  =   ":id=41,.parent=34"
         _StyleDefs(62)  =   "Named:id=42:FilterBar"
         _StyleDefs(63)  =   ":id=42,.parent=33"
      End
   End
   Begin Threed.SSPanel PanExportacao 
      Height          =   1305
      Left            =   3930
      TabIndex        =   4
      Top             =   1710
      Visible         =   0   'False
      Width           =   3000
      _Version        =   65536
      _ExtentX        =   5292
      _ExtentY        =   2302
      _StockProps     =   15
      ForeColor       =   16711680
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
      Alignment       =   0
      Enabled         =   0   'False
      Begin VB.CommandButton CmdConfirmaExp 
         BackColor       =   &H00000000&
         Caption         =   "&Confirmar"
         Height          =   255
         Left            =   1275
         TabIndex        =   6
         Top             =   945
         Width           =   780
      End
      Begin VB.CommandButton CmdSairExp 
         BackColor       =   &H00000000&
         Caption         =   "&Retornar"
         Height          =   255
         Left            =   2100
         TabIndex        =   5
         Top             =   945
         Width           =   780
      End
      Begin Threed.SSPanel SSPanel3 
         Height          =   795
         Left            =   90
         TabIndex        =   7
         Top             =   75
         Width           =   2805
         _Version        =   65536
         _ExtentX        =   4948
         _ExtentY        =   1402
         _StockProps     =   15
         BackColor       =   14737632
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.OptionButton OptXTDC 
            BackColor       =   &H00E0E0E0&
            Caption         =   "XTDC"
            Height          =   255
            Left            =   1635
            TabIndex        =   24
            Top             =   435
            Width           =   1065
         End
         Begin VB.OptionButton OptRMCont 
            BackColor       =   &H00E0E0E0&
            Caption         =   "RM CONT"
            Height          =   255
            Left            =   210
            TabIndex        =   10
            Top             =   120
            Value           =   -1  'True
            Width           =   1155
         End
         Begin VB.OptionButton OptHercules 
            BackColor       =   &H00E0E0E0&
            Caption         =   "HÉRCULES"
            Height          =   255
            Left            =   225
            TabIndex        =   9
            Top             =   435
            Width           =   1290
         End
         Begin VB.OptionButton OptPC 
            BackColor       =   &H00E0E0E0&
            Caption         =   "PC D/C"
            Height          =   255
            Left            =   1635
            TabIndex        =   8
            Top             =   120
            Width           =   1065
         End
      End
   End
End
Attribute VB_Name = "TelaExpContabilidade"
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
    Formulario.TabExpContabilidade.Top = Formulario.PanPeriodo.Top + Formulario.PanPeriodo.Height + 45
    Formulario.TabExpContabilidade.Left = 75
    Formulario.TabExpContabilidade.Width = Formulario.Width - 150
    Formulario.TDBGrid1.Width = Formulario.TabExpContabilidade.Width - 150
    Formulario.TDBGrid2.Width = Formulario.TabExpContabilidade.Width - 150
    Formulario.TabExpContabilidade.Height = Formulario.Height - Formulario.TabExpContabilidade.Top - Formulario.PanBotoes.Height - 50
    Formulario.TDBGrid1.Height = Formulario.TabExpContabilidade.Height - 470
    Formulario.TDBGrid2.Height = Formulario.TabExpContabilidade.Height - 470
    Formulario.PanBotoes.Top = Formulario.TabExpContabilidade.Top + Formulario.TabExpContabilidade.Height + 50
    Formulario.PanBotoes.Left = 75 + (Formulario.TabExpContabilidade.Width - Formulario.PanBotoes.Width) / 2
    'Formulario.PanPeriodo.Left = 75 + (Formulario.TabExpContabilidade.Width - Formulario.PanPeriodo.Width) / 2
    Formulario.PanPeriodo.Width = Formulario.Width - 150

End Sub

Sub SubGravaCaixa()
    Dim ResParcela As Object
    Dim Cont As Integer, XFat As Integer, XLancamento As Integer
    Dim ChConsolidado As Boolean
    Dim XPosicao As Variant
    Dim Sql As String, XCCorrente As String
    Dim XData As String, NroCheque As String, XTipoPagto As String
    Dim XPcrDebito As String, XPcrCredito As String
    Dim XContaDebito As String, XContaCredito As String
    Dim XContaDebitoCC As String, XContaCreditoCC As String
    Dim Xhistorico As String, Xdebcred As String, Xtipo As String
    Dim XValorDebito As String, XValorCredito As String, XValorBanco As String
    Dim XValorDesc As String, XValorDupl As String, XValorChCons As String
        
    On erro GoTo TrataErro
    
    TelaExpContabilidade.MousePointer = vbHourglass
    
    XLancamento = 0
    If Not FunTabelaVazia(Adodc1) Then
        TDBGrid1.MoveFirst
        While Not TDBGrid1.EOF
            Xtipo = TDBGrid1.Columns("Tipo")
            If TDBGrid1.Columns("Exportar").Value = "S" Then
                XLancamento = XLancamento + 1
                XTipoPagto = TDBGrid1.Columns("Tipo Pagto.").Value
                If XTipoPagto = "1" And TDBGrid1.Columns("CodCCorrente") <> "" And TDBGrid1.Columns("Doc. Pag./Rec.") <> "" Then
                    'VERIFICAR SE É CH. CONSOLIDADO
                    SubQOpenRecordset ResParcela, "SELECT sum(dupl_vl_valor) as ValorChCons, count(dupl_cd_duplicata) as TotalCheques FROM Duplicatas where dupl_tx_tipopagrec ='1' and coco_cd_codigo = " & TDBGrid1.Columns("CodCCorrente") & " and dupl_tx_docpagrec= '" & TDBGrid1.Columns("Doc. Pag./Rec.") & "'", Estatico
                    If ResParcela!TotalCheques > 1 Then
                        ChConsolidado = True
                        XValorChCons = ResParcela!ValorChCons
                    Else
                        ChConsolidado = False
                    End If
                    ResParcela.Close
                End If
                
                XFat = CInt(TDBGrid1.Columns("fatura"))
                'Preencher a tabela temporária com os dados da exportação
                If TDBGrid1.Columns("Sigla").Value <> "TB" And TDBGrid1.Columns("Sigla").Value <> "PC" And TDBGrid1.Columns("Sigla").Value <> "DEV" And TDBGrid1.Columns("Sigla").Value <> "RA" And TDBGrid1.Columns("Sigla").Value <> "REST" And TDBGrid1.Columns("Sigla").Value <> "NP" Then
                    'PEGA VALOR DOS DESCONTOS
                    XValorDesc = "0"
                    If TDBGrid1.Columns("Parcela").Value = "U" Or TDBGrid1.Columns("Parcela").Value = "A" Then
                        Sql = "SELECT sum(deen_vl_valor) as Valor FROM ConsFINExpDescontosNF WHERE deen_nr_fatura = " & XFat & " and empr_cd_empresa = " & PCodEmpresa & ""
                        SubQOpenRecordset ResParcela, Sql, Estatico
                        If Not IsNull(ResParcela!Valor) Then XValorDesc = CStr(ResParcela!Valor)
                        ResParcela.Close
                    End If
                    
                    Xvalor = "0"
                    Sql = "SELECT * FROM ConsFINExpContabilidade2 WHERE dupl_cd_duplicata = " & TDBGrid1.Columns("Codigo") & " and empr_cd_empresa = " & PCodEmpresa & ""
                    SubQOpenRecordset ResParcela, Sql, Estatico
                    Cont = ResParcela.RecordCount
                    XValorDesc = (CDbl(XValorDesc) / Cont)
                    
                    XValorBanco = "0"
                    XLancamento = XLancamento - 1
                    While Not ResParcela.EOF
                        XLancamento = XLancamento + 1
                        XData = ResParcela!dupl_dt_pagrec
                        Xhistorico = Mid(ResParcela!nofi_tx_historico + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                        'XValorDupl = CStr(CDbl(XValorDesc) + ResParcela!distvalor)
                        If Xtipo = "D" Then
                            XValorDebito = CStr(CDbl(XValorDesc) + ResParcela!distvalor)
                            XValorCredito = 0
                            If TDBGrid1.Columns("Valor").Value > 0 Then
                                XPcrDebito = ResParcela!cere_cd_estruturado
                                XContaDebito = ResParcela!codredrecdesp
                                XContaCredito = ""
                                XContaCreditoCC = ResParcela!codCCorrente
                            Else
                                XPcrCredito = ResParcela!cere_cd_estruturado
                                XContaCredito = ResParcela!codredrecdesp
                                XContaDebito = ""
                                XContaDebitoCC = ResParcela!codCCorrente
                            End If
                        Else
                            XValorCredito = CStr(CDbl(XValorDesc) + ResParcela!distvalor)
                            XValorDebito = 0
                            If TDBGrid1.Columns("Valor").Value > 0 Then
                                XPcrCredito = ResParcela!cere_cd_estruturado
                                XContaCredito = ResParcela!codredrecdesp
                                XContaDebito = ""
                                XContaDebitoCC = ResParcela!codCCorrente
                            Else
                                XPcrDebito = ResParcela!cere_cd_estruturado
                                XContaDebito = ResParcela!codredrecdesp
                                XContaCredito = ""
                                XContaCreditoCC = ResParcela!codCCorrente
                            End If
                        End If
                        
                        Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                            " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorCredito)) & "," & FunNuloVal(FunTrataFloat(XValorDebito)) & ")"
                        Conexao.Execute Sql
                        XValorBanco = CStr((CDbl(XValorBanco) + ((CDbl(XValorDebito) + CDbl(XValorCredito)) - CDbl(XValorDesc))))
                        XValorDebito = 0
                        XValorCredito = 0
                        ResParcela.MoveNext
                    Wend
                    ResParcela.Close
                    
'                    'BANCO
'                    If XTipoPagto <> "1" Or Not ChConsolidado Then
'                        'TDBGrid1.Columns("Marca") = "S"
'                        If Cont = 1 Then
'                            'ATUALIZAR TABELA COM A CONTA BANCO
'                            If XContaCreditoCC <> "" Then
'                                sql = "UPDATE ExpContabilidade_Temp SET plco_cd_contaCredito='" & funNulo(XContaCreditoCC) & "',expc_vl_valorcredito=" & funNuloVal(funTrataFloat(XValorBanco)) & " WHERE expc_cd_codigo='" & Format$(XLancamento, "00000") & "'"
'                                Conexao.Execute sql
'                            Else
'                                sql = "UPDATE ExpContabilidade_Temp SET plco_cd_contaDebito='" & funNulo(XContaDebitoCC) & "',expc_vl_valordebito=" & funNuloVal(funTrataFloat(XValorBanco)) & " WHERE expc_cd_codigo='" & Format$(XLancamento, "00000") & "'"
'                                Conexao.Execute sql
'                            End If
'                            XContaCreditoCC = ""
'                            XContaDebitoCC = ""
'                        Else
'                            'GRAVA REGISTRO DO BANCO
'                            XLancamento = XLancamento + 1
'                            If XContaCreditoCC <> "" Then
'                                sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito)" & _
'                                " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & funNuloData(XData, NomeSgbd) & ",'" & funNulo(XPcrCredito) & "','" & funNulo(XPcrDebito) & "','" & funNulo(XContaCreditoCC) & "','" & funNulo(XContaDebitoCC) & "','" & funNulo(Xhistorico) & "'," & funNuloVal(funTrataFloat(XValorBanco)) & ")"
'                                Conexao.Execute sql
'                            Else
'                                sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valordebito)" & _
'                                " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & funNuloData(XData, NomeSgbd) & ",'" & funNulo(XPcrCredito) & "','" & funNulo(XPcrDebito) & "','" & funNulo(XContaCreditoCC) & "','" & funNulo(XContaDebitoCC) & "','" & funNulo(Xhistorico) & "'," & funNuloVal(funTrataFloat(XValorBanco)) & ")"
'                                Conexao.Execute sql
'                            End If
'                        End If
'                    'Else
''                        'GRAVA REGISTRO DO BANCO
''                        sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valor)" & _
''                        " VALUES ('" & XControle & "'," & funNuloData(XData, NomeSgbd) & ",'" & funNulo(XPcrCredito) & "','" & funNulo(XPcrDebito) & "','" & funNulo(XContaCredito) & "','" & funNulo(XContaDebito) & "','" & funNulo(Xhistorico) & "'," & funNuloVal(funTrataFloat(xvalor)) & ")"
''                        Conexao.Execute sql
'                    End If
                    
                    'DESCONTOS SOBRE NOTA FISCAL
                    If TDBGrid1.Columns("Parcela").Value = "U" Or TDBGrid1.Columns("Parcela").Value = "A" Then
                        Sql = "SELECT * FROM ConsFINExpDescontosNF WHERE deen_nr_fatura = " & XFat & " and empr_cd_empresa = " & PCodEmpresa & ""
                        SubQOpenRecordset ResParcela, Sql, Estatico
                        
                        While Not ResParcela.EOF
                            XLancamento = XLancamento + 1
                            Xhistorico = Mid("Retenção ref. a " + ResParcela!desc_tx_descricao + "-Fornecedor: " + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                            'XValorDesc = ResParcela!deen_vl_valor
                            If Xtipo = "D" Then 'Contas a Pagar
                                If (ResParcela!desc_tx_tipo = "DA" And IsNull(ResParcela!Contaforn)) Or (ResParcela!desc_tx_tipo <> "DA" And IsNull(ResParcela!ContaDescImp)) Then
                                    MsgBox "Não existe Conta Contábil para o Desconto '" + ResParcela!desc_tx_descricao + "'.", vbCritical, "ATENÇÃO"
                                    Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
                                    Conexao.Execute Sql
                                    Exit Sub
                                End If
                                XValorCredito = ResParcela!deen_vl_valor
                                XValorDebito = 0
                                If ResParcela!desc_tx_tipo = "DA" Then 'Desconto Adiantamento
                                    Xhistorico = Mid("Desconto Adiantamento" + "-" + ResParcela!focl_tx_fantasia + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                                    XContaCredito = ResParcela!ContaContaForn
                                Else
                                    XContaCredito = ResParcela!ContaDescImp
                                End If
                                XContaDebito = ""
                                XPcrDebito = ""
                                Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                                    " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorCredito)) & "," & FunNuloVal(FunTrataFloat(XValorDebito)) & ")"
                                Conexao.Execute Sql
                            Else 'Contas a Receber
                                If IsNull(ResParcela!ContaDescImp) Then
                                    MsgBox "Não existe Conta Contábil para o Imposto '" + ResParcela!desc_tx_descricao + "'.", vbCritical, "ATENÇÃO"
                                    Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
                                    Conexao.Execute Sql
                                    Exit Sub
                                End If
                                XValorCredito = 0
                                XValorDebito = ResParcela!deen_vl_valor
                                XContaDebito = ResParcela!ContaDescImp
                                XContaCredito = ""
                                XPcrCredito = ""
                                Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valordebito,expc_vl_valorcredito)" & _
                                    " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorDebito)) & "," & FunNuloVal(FunTrataFloat(XValorCredito)) & ")"
                                Conexao.Execute Sql
                            End If
                            
                            ResParcela.MoveNext
                        Wend
                        ResParcela.Close
                    End If
                                        
                    'DESCONTOS/ACRÉSCIMOS
                    'Se existir atualizar o valor da duplicata e gravar o registro do desconto/acrescimo
                    XValorDesc = 0
                    If (TDBGrid1.Columns("Desc./Acrésc.") <> "0") Then
                        Sql = "SELECT * FROM ConsFINExpDescacresc WHERE dupl_cd_duplicata = " & TDBGrid1.Columns("Codigo") & " and empr_cd_empresa = " & PCodEmpresa & ""
                        SubQOpenRecordset ResParcela, Sql, Estatico
                        
                        While Not ResParcela.EOF
                            XLancamento = XLancamento + 1
                            Xhistorico = Mid(ResParcela!deac_tx_descricao + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                            If Xtipo = "D" Then
                                If ResParcela!deac_tx_tipo = "A" Then 'Acréscimo
                                    XValorDesc = XValorDesc + ResParcela!dude_vl_descacresc
                                    XValorCredito = 0
                                    XValorDebito = ResParcela!dude_vl_descacresc
                                    If Not IsNull(ResParcela!plco_cd_codreduzido) Then
                                        XContaDebito = ResParcela!plco_cd_codreduzido
                                    Else
                                        MsgBox "Não existe Conta Contábil para o Acréscimo '" + ResParcela!deac_tx_descricao + "'.", vbCritical, "ATENÇÃO"
                                        Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
                                        Conexao.Execute Sql
                                        Exit Sub
                                    End If
                                    XPcrCredito = ""
                                    XContaCredito = ""
                                    
                                    Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valordebito,expc_vl_valorcredito)" & _
                                        " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorDebito)) & "," & FunNuloVal(FunTrataFloat(XValorCredito)) & ")"
                                    Conexao.Execute Sql
                                Else 'Desconto
                                    XValorDesc = XValorDesc - ResParcela!dude_vl_descacresc
                                    XValorCredito = ResParcela!dude_vl_descacresc
                                    XValorDebito = 0
                                    If Not IsNull(ResParcela!plco_cd_codreduzido) Then
                                        XContaCredito = ResParcela!plco_cd_codreduzido
                                    Else
                                        MsgBox "Não existe Conta Contábil para o Desconto '" + ResParcela!deac_tx_descricao + "'.", vbCritical, "ATENÇÃO"
                                        Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
                                        Conexao.Execute Sql
                                        Exit Sub
                                    End If
                                    XPcrDebito = ""
                                    XContaDebito = ""
                                    
                                    Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                                        " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorCredito)) & "," & FunNuloVal(FunTrataFloat(XValorDebito)) & ")"
                                    Conexao.Execute Sql
                                End If
                            Else
                                If ResParcela!deac_tx_tipo = "A" Then 'Acréscimo
                                    XValorDesc = XValorDesc + ResParcela!dude_vl_descacresc
                                    XValorCredito = ResParcela!dude_vl_descacresc
                                    XValorDebito = 0
                                    If Not IsNull(ResParcela!plco_cd_codreduzido) Then
                                        XContaCredito = ResParcela!plco_cd_codreduzido
                                    Else
                                        MsgBox "Não existe Conta Contábil para o Acréscimo '" + ResParcela!deac_tx_descricao + "'.", vbCritical, "ATENÇÃO"
                                        Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
                                        Conexao.Execute Sql
                                        Exit Sub
                                    End If
                                    XPcrDebito = ""
                                    XContaDebito = ""
                                    
                                    Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                                        " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorCredito)) & "," & FunNuloVal(FunTrataFloat(XValorDebito)) & ")"
                                    Conexao.Execute Sql
                                Else 'Desconto
                                    XValorDesc = XValorDesc - ResParcela!dude_vl_descacresc
                                    XValorCredito = 0
                                    XValorDebito = ResParcela!dude_vl_descacresc
                                    If Not IsNull(ResParcela!plco_cd_codreduzido) Then
                                        XContaDebito = ResParcela!plco_cd_codreduzido
                                    Else
                                        MsgBox "Não existe Conta Contábil para o Desconto '" + ResParcela!deac_tx_descricao + "'.", vbCritical, "ATENÇÃO"
                                        Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
                                        Conexao.Execute Sql
                                        Exit Sub
                                    End If
                                    XPcrCredito = ""
                                    XContaCredito = ""
                                    
                                    Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valordebito,expc_vl_valorcredito)" & _
                                        " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorDebito)) & "," & FunNuloVal(FunTrataFloat(XValorCredito)) & ")"
                                    Conexao.Execute Sql
                                End If
                            End If
                            
                            ResParcela.MoveNext
                        Wend
                    End If
                    
                    'BANCO
                    If XTipoPagto <> "1" Or Not ChConsolidado Then
                        'TDBGrid1.Columns("Marca") = "S"
                        If Cont = 1 And (TDBGrid1.Columns("Desc./Acrésc.") = "0") Then
                            'ATUALIZAR TABELA COM A CONTA BANCO
                            If XContaCreditoCC <> "" Then
                                Sql = "UPDATE ExpContabilidade_Temp SET plco_cd_contaCredito='" & FunNulo(XContaCreditoCC) & "',expc_vl_valorcredito=" & FunNuloVal(FunTrataFloat(XValorBanco)) & " WHERE expc_cd_codigo='" & Format$(XLancamento, "00000") & "'"
                                Conexao.Execute Sql
                            Else
                                Sql = "UPDATE ExpContabilidade_Temp SET plco_cd_contaDebito='" & FunNulo(XContaDebitoCC) & "',expc_vl_valordebito=" & FunNuloVal(FunTrataFloat(XValorBanco)) & " WHERE expc_cd_codigo='" & Format$(XLancamento, "00000") & "'"
                                Conexao.Execute Sql
                            End If
                            XContaCreditoCC = ""
                            XContaDebitoCC = ""
                        Else
                            'GRAVA REGISTRO DO BANCO
                            XValorBanco = XValorBanco + XValorDesc
                            XLancamento = XLancamento + 1
                            If XContaCreditoCC <> "" Then
                                Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito)" & _
                                " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCreditoCC) & "','" & FunNulo(XContaDebitoCC) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorBanco)) & ")"
                                Conexao.Execute Sql
                            Else
                                Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valordebito)" & _
                                " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCreditoCC) & "','" & FunNulo(XContaDebitoCC) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorBanco)) & ")"
                                Conexao.Execute Sql
                            End If
                        End If
                    'Else
'                        'GRAVA REGISTRO DO BANCO
'                        sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valor)" & _
'                        " VALUES ('" & XControle & "'," & funNuloData(XData, NomeSgbd) & ",'" & funNulo(XPcrCredito) & "','" & funNulo(XPcrDebito) & "','" & funNulo(XContaCredito) & "','" & funNulo(XContaDebito) & "','" & funNulo(Xhistorico) & "'," & funNuloVal(funTrataFloat(xvalor)) & ")"
'                        Conexao.Execute sql
                    End If

                ElseIf TDBGrid1.Columns("Sigla").Value = "TB" And ExpTexto(TDBGrid1.Columns("Codigo")) = "N" Then
                    Dim XControleTransf As String
                    'TRANSFERÊNCIA BANCÁRIA
                    Sql = "SELECT * FROM ConsFINExpContabilidade2 WHERE nofi_tx_controle = '" & TDBGrid1.Columns("Controle") & "'  and empr_cd_empresa = " & PCodEmpresa & ""
                    SubQOpenRecordset ResParcela, Sql, Estatico
                    XLancamento = XLancamento - 1
                    While Not ResParcela.EOF
                        XLancamento = XLancamento + 1
                        Xhistorico = Mid(ResParcela!nofi_tx_historico + " - Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                        XValorDesc = ResParcela!Desconto + ResParcela!Acrescimo
                        XValorDupl = CStr(CDbl(XValorDesc) + ResParcela!distvalor)
                        'XValorDupl = ResParcela!dupl_vl_valor
                        XData = ResParcela!dupl_dt_pagrec
                        If ResParcela!codredrecdesp = ResParcela!codCCorrente Then
                            If ResParcela!dupl_tx_debcred = "D" Then
                            'If Xtipo = "D" Then
                                XPcrCredito = ResParcela!cere_cd_estruturado
                                XContaCredito = ResParcela!codCCorrente
                            Else
                                XPcrDebito = ResParcela!cere_cd_estruturado
                                XContaDebito = ResParcela!codCCorrente
                            End If
                        Else 'É um complemento
                            If ResParcela!dupl_tx_debcred = "D" Then
                                XPcrDebito = ResParcela!cere_cd_estruturado
                                XContaDebito = ResParcela!codredrecdesp
                                XPcrCredito = ""
                                XContaCredito = ""
                            Else
                                XPcrCredito = ResParcela!cere_cd_estruturado
                                XContaCredito = ResParcela!codredrecdesp
                                XPcrDebito = ""
                                XContaDebito = ""
                            End If
                        End If
                        
                        ResParcela.MoveNext
                    Wend
                    ResParcela.Close
                    
                    Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                            " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorDupl)) & "," & FunNuloVal(FunTrataFloat(XValorDupl)) & ")"
                    Conexao.Execute Sql
                        
                    XControleTransf = TDBGrid1.Columns("Controle").Value
                    XPosicao = ""
                    While Not TDBGrid1.EOF
                        If TDBGrid1.Columns("Exportar").Value = "S" And TDBGrid1.Columns("Controle").Value = XControleTransf Then
                            If XPosicao = "" Then XPosicao = TDBGrid1.Bookmark
                            ExpTexto.Remove TDBGrid1.Columns("Codigo")
                            ExpTexto.Add "S", TDBGrid1.Columns("Codigo")
                        End If
                        TDBGrid1.MoveNext
                    Wend
                    TDBGrid1.Bookmark = XPosicao
                ElseIf TDBGrid1.Columns("Sigla").Value = "PC" Then
                    
                    'PRESTAÇÃO DE CONTAS
                    Sql = "SELECT * FROM ConsFINExpcontabilidade2 WHERE nofi_nr_fatura = " & TDBGrid1.Columns("fatura") & "  and empr_cd_empresa = " & PCodEmpresa & ""
                    SubQOpenRecordset ResParcela, Sql, Estatico
                    
                    XData = ResParcela!dupl_dt_pagrec
                    XValorDupl = ResParcela!dupl_vl_valor
                    XPcrDebito = ResParcela!cere_cd_estruturado
                    XContaDebito = ResParcela!codredrecdesp 'Debitar na conta da despesa
                    XPcrCredito = ""
                    'XContaCredito = ResParcela!ContaForn 'Creditar na conta do fornecedor
                    If IsNull(ResParcela!ContaProvAdiant) Then
                        MsgBox "Não existe Conta Adiantamento para o Fornecedor '" + TDBGrid1.Columns("Fornecedor/Cliente") + "'.", vbCritical, "ATENÇÃO"
                        Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
                        Conexao.Execute Sql
                        Exit Sub
                    Else
                        XContaCredito = ResParcela!ContaProvAdiant 'Creditar na conta Adiant. do fornecedor
                    End If
                    Xhistorico = Mid(ResParcela!nofi_tx_historico + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                    XValorDesc = ResParcela!Desconto + ResParcela!Acrescimo
                    XValorDupl = CStr(CDbl(XValorDesc) + ResParcela!distvalor)
                    
                    ResParcela.Close
                    
                    Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                        " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorDupl)) & "," & FunNuloVal(FunTrataFloat(XValorDupl)) & ")"
                    Conexao.Execute Sql
                ElseIf TDBGrid1.Columns("Sigla").Value = "DEV" Then
                    
                    'DEVOLUÇÃO DE ADIANTAMENTO
                    Sql = "SELECT * FROM ConsFINExpcontabilidade2 WHERE nofi_nr_fatura = " & TDBGrid1.Columns("fatura") & "  and empr_cd_empresa = " & PCodEmpresa & ""
                    SubQOpenRecordset ResParcela, Sql, Estatico
                    
                    XPcrDebito = ResParcela!cere_cd_estruturado
                    XContaDebito = ResParcela!codCCorrente 'Debitar no Banco
                    XPcrCredito = ""
                    'XContaCredito = ResParcela!ContaForn 'Creditar na Conta do fornecedor
                    If IsNull(ResParcela!ContaProvAdiant) Then
                        MsgBox "Não existe Conta Adiantamento para o Fornecedor '" + TDBGrid1.Columns("Fornecedor/Cliente") + "'.", vbCritical, "ATENÇÃO"
                        Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
                        Conexao.Execute Sql
                        Exit Sub
                    Else
                        XContaCredito = ResParcela!ContaProvAdiant 'Creditar na conta Adiant. do fornecedor
                    End If
                    Xhistorico = Mid(ResParcela!nofi_tx_historico + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                    XValorDesc = ResParcela!Desconto + ResParcela!Acrescimo
                    XValorDupl = CStr(CDbl(XValorDesc) + ResParcela!distvalor)
                    
                    ResParcela.Close
                    
                    Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                        " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorDupl)) & "," & FunNuloVal(FunTrataFloat(XValorDupl)) & ")"
                    Conexao.Execute Sql
                ElseIf TDBGrid1.Columns("Sigla").Value = "REST" Then
                    
                    'RESTITUIÇÃO DE ADIANTAMENTO
                    Sql = "SELECT * FROM ConsFINExpcontabilidade2 WHERE nofi_nr_fatura = " & TDBGrid1.Columns("fatura") & "  and empr_cd_empresa = " & PCodEmpresa & ""
                    SubQOpenRecordset ResParcela, Sql, Estatico
                    
                    XPcrDebito = ResParcela!cere_cd_estruturado
                    'XContaDebito = ResParcela!ContaForn 'Debitar Fornecedor
                    If IsNull(ResParcela!ContaProvAdiant) Then
                        MsgBox "Não existe Conta Adiantamento para o Fornecedor '" + TDBGrid1.Columns("Fornecedor/Cliente") + "'.", vbCritical, "ATENÇÃO"
                        Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
                        Conexao.Execute Sql
                        Exit Sub
                    Else
                        XContaDebito = ResParcela!ContaProvAdiant 'Debitar na conta Adiant. do fornecedor
                    End If
                    XPcrCredito = ""
                    XContaCredito = ResParcela!codCCorrente 'Creditar no Banco
                    Xhistorico = Mid(ResParcela!nofi_tx_historico + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                    XValorDesc = ResParcela!Desconto + ResParcela!Acrescimo
                    XValorDupl = CStr(CDbl(XValorDesc) + ResParcela!distvalor)
                    
                    ResParcela.Close
                    
                    Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                        " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorDupl)) & "," & FunNuloVal(FunTrataFloat(XValorDupl)) & ")"
                    Conexao.Execute Sql
                ElseIf TDBGrid1.Columns("Sigla").Value = "RA" Then
                    
                    'RECIBO DE ADIANTAMENTO
                    Sql = "SELECT * FROM ConsFINExpcontabilidade2 WHERE nofi_nr_fatura = " & TDBGrid1.Columns("fatura") & "  and empr_cd_empresa = " & PCodEmpresa & ""
                    SubQOpenRecordset ResParcela, Sql, Estatico
                    
                    XPcrDebito = ResParcela!cere_cd_estruturado
                    If IsNull(ResParcela!ContaProvAdiant) Then
                        MsgBox "Não existe Conta Adiantamento para o Fornecedor '" + TDBGrid1.Columns("Fornecedor/Cliente") + "'.", vbCritical, "ATENÇÃO"
                        Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
                        Conexao.Execute Sql
                        Exit Sub
                    Else
                        XContaDebito = ResParcela!ContaProvAdiant 'Debitar na conta Adiant. do fornecedor
                    End If
                    XPcrCredito = ""
                    XContaCredito = ResParcela!codCCorrente 'Creditar no Banco
                    Xhistorico = Mid(ResParcela!nofi_tx_historico + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                    XValorDesc = ResParcela!Desconto + ResParcela!Acrescimo
                    XValorDupl = CStr(CDbl(XValorDesc) + ResParcela!distvalor)
                    
                    ResParcela.Close
                    
                    Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                        " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorDupl)) & "," & FunNuloVal(FunTrataFloat(XValorDupl)) & ")"
                    Conexao.Execute Sql
                ElseIf TDBGrid1.Columns("Sigla").Value = "NP" Then
    
                    'NOTA PROMISSÓRIA
                    Sql = "SELECT * FROM ConsFINExpcontabilidade2 WHERE nofi_nr_fatura = " & TDBGrid1.Columns("fatura") & "  and empr_cd_empresa = " & PCodEmpresa & ""
                    SubQOpenRecordset ResParcela, Sql, Estatico
                                       
                    XPcrCredito = ResParcela!cere_cd_estruturado
                    XContaCredito = ResParcela!codredrecdesp
                    XPcrDebito = ""
                    XContaDebito = "" 'Debitar depois a soma total do dia
                    Xhistorico = Mid(ResParcela!nofi_tx_historico + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                    XData = ResParcela!dupl_dt_pagrec
                    XValorDesc = ResParcela!Desconto + ResParcela!Acrescimo
                    XValorDupl = CStr(CDbl(XValorDesc) + ResParcela!distvalor)
                    XValorBanco = ""
                    
                    ResParcela.Close
                    
                    Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                        " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorDupl)) & "," & FunNuloVal(FunTrataFloat(XValorBanco)) & ")"
                    Conexao.Execute Sql
                End If
            End If
            If ChConsolidado = False And TDBGrid1.Columns("Sigla").Value <> "NP" Then
                'TDBGrid1.Columns("Marca") = "S"
                ExpTexto.Remove TDBGrid1.Columns("Codigo")
                ExpTexto.Add "S", TDBGrid1.Columns("Codigo")
            End If
            TDBGrid1.MoveNext
        Wend
            
        'PARTE DO BANCO DA NOTA PROMISSÓRIA
        Dim XDataNP As String, XValorNP As String
        Dim XCodCCNP As Integer
        
        XValorNP = 0
        TDBGrid1.MoveFirst
        XPosicao = ""
        Xhistorico = ""
        While Not TDBGrid1.EOF
            If TDBGrid1.Columns("Exportar").Value = "S" And ExpTexto(TDBGrid1.Columns("Codigo")) = "N" And TDBGrid1.Columns("Sigla").Value = "NP" Then
                If XPosicao = "" Then XPosicao = TDBGrid1.Bookmark
                'XValorNP = CStr(CDbl(XValorNP) + CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("Desc./Acrésc.").Value))
                XDataNP = TDBGrid1.Columns("Pag./Rec.").Value
                XCodCCNP = TDBGrid1.Columns("CodCCorrente").Value
                Xhistorico = Xhistorico + "-" + TDBGrid1.Columns("Nº Doc.")
                
                If TDBGrid1.Columns("Pag./Rec.").Value = XDataNP And TDBGrid1.Columns("CodCCorrente").Value = XCodCCNP Then
                    XValorNP = CStr(CDbl(XValorNP) + (CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("Desc./Acrésc.").Value)))
                    ExpTexto.Remove TDBGrid1.Columns("Codigo")
                    ExpTexto.Add "S", TDBGrid1.Columns("Codigo")
                End If
                            
                TDBGrid1.Bookmark = XPosicao
            End If
            TDBGrid1.MoveNext
        Wend
        
        If CDbl(XValorNP) > 0 Then
            Sql = "SELECT codCCorrente FROM ConsFINExpContabilidade2 WHERE coco_cd_codigo = " & XCodCCNP & "  and empr_cd_empresa = " & PCodEmpresa & ""
            SubQOpenRecordset ResParcela, Sql, Estatico
    
            Xhistorico = Mid("Total diário de Notas Promissória" + Xhistorico, 1, 60)
            XContaDebito = ResParcela!codCCorrente
            XContaCredito = ""
            XPcrCredito = ""
            XPcrDebito = ""
            XValorBanco = ""
            XLancamento = XLancamento + 1
            'Gravar o Banco com o valor da soma diária das notas promissórias
            Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valordebito,expc_vl_valorcredito)" & _
                " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XDataNP, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorNP)) & "," & FunNuloVal(FunTrataFloat(XValorBanco)) & ")"
            Conexao.Execute Sql
        End If
                
        'CHEQUES CONSOLIDADOS
        TDBGrid1.MoveFirst
        XPosicao = ""
        While Not TDBGrid1.EOF
            If TDBGrid1.Columns("Exportar").Value = "S" And ExpTexto(TDBGrid1.Columns("Codigo")) = "N" And TDBGrid1.Columns("Tipo Pagto.").Value = "1" And TDBGrid1.Columns("CodCCorrente") <> "" And TDBGrid1.Columns("Doc. Pag./Rec.") <> "" Then
                SubQOpenRecordset ResParcela, "SELECT sum(dupl_vl_valor) as ValorChCons, count(dupl_cd_duplicata) as TotalCheques FROM Duplicatas where dupl_tx_tipopagrec ='1' and coco_cd_codigo = " & TDBGrid1.Columns("CodCCorrente") & " and dupl_tx_docpagrec= '" & TDBGrid1.Columns("Doc. Pag./Rec.") & "'", Estatico
                If ResParcela!TotalCheques > 1 Then
                    ChConsolidado = True
                    XValorChCons = ResParcela!ValorChCons
                    XValorBanco = ""
                Else
                    ChConsolidado = False
                End If
                ResParcela.Close
                
                If ChConsolidado Then
                    Sql = "SELECT codCCorrente FROM ConsFINExpContabilidade2 WHERE coco_cd_codigo = " & CInt(TDBGrid1.Columns("CodCCorrente")) & "  and empr_cd_empresa = " & PCodEmpresa & ""
                    SubQOpenRecordset ResParcela, Sql, Estatico
            
                    If Xtipo = "D" Then
                        If CDbl(TDBGrid1.Columns("Valor").Value > 0) Then
                            XContaCredito = ResParcela!codCCorrente
                            XContaDebito = ""
                        Else
                            XContaCredito = ""
                            XContaDebito = ResParcela!codCCorrente
                        End If
                    Else
                        If CDbl(TDBGrid1.Columns("Valor").Value > 0) Then
                            XContaCredito = ""
                            XContaDebito = ResParcela!codCCorrente
                        Else
                            XContaDebito = ""
                            XContaCredito = ResParcela!codCCorrente
                        End If
                    End If
                    XPcrCredito = ""
                    XPcrDebito = ""
                    NroCheque = TDBGrid1.Columns("Doc. Pag./Rec.")
                    XCCorrente = TDBGrid1.Columns("CodCCorrente")
                    Xhistorico = Mid("Total do cheque consolidado nº: " + NroCheque + "C/C: ", 1, 60)
                                           
                    If XPosicao = "" Then XPosicao = TDBGrid1.Bookmark
                    ExpTexto.Remove TDBGrid1.Columns("Codigo")
                    ExpTexto.Add "S", TDBGrid1.Columns("Codigo")
                            
                    TDBGrid1.MoveNext
                    While Not TDBGrid1.EOF
                        If NroCheque = TDBGrid1.Columns("Doc. Pag./Rec.") And XCCorrente = TDBGrid1.Columns("CodCCorrente") Then
                            'xvalor = CDbl(xvalor) + (CDbl(TDBGrid1.Columns("valor")) + CDbl(TDBGrid1.Columns("Desc./Acrésc.")))
                            'TDBGrid1.Columns("Marca") = "S"
                            ExpTexto.Remove TDBGrid1.Columns("Codigo")
                            ExpTexto.Add "S", TDBGrid1.Columns("Codigo")
                        End If
                        TDBGrid1.MoveNext
                    Wend
                    
                    'Gravar o Banco com o valor do ch. consolidado
                    XLancamento = XLancamento + 1
                    If Xtipo = "D" Then
                        Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                            " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorChCons)) & "," & FunNuloVal(FunTrataFloat(XValorBanco)) & ")"
                    Else
                        Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valordebito,expc_vl_valorcredito)" & _
                            " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorChCons)) & "," & FunNuloVal(FunTrataFloat(XValorBanco)) & ")"
                    End If
                    Conexao.Execute Sql

                    TDBGrid1.Bookmark = XPosicao
                End If
            End If
            TDBGrid1.MoveNext
        Wend
    End If
    
ResumoDoErro:
    Unload Me
    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Resume ResumoDoErro
End Sub

Sub SubGravaProvisao()
    Dim ResParcela As Object
    Dim Cont As Integer, XFat As Integer, XLancamento As Integer
    Dim ChConsolidado As Boolean, Provisionado As Boolean, XExisteNP As Boolean
    Dim XPosicao As Variant
    Dim Sql As String, XCCorrente As String, XHistBanco As String
    Dim XData As String, NroCheque As String, XTipoPagto As String
    Dim XPcrDebito As String, XPcrCredito As String, XLancDuplicata As String
    Dim XContaDebito As String, XContaCredito As String
    Dim XContaDebitoCC As String, XContaCreditoCC As String
    Dim Xhistorico As String, Xdebcred As String, Xtipo As String
    Dim XValorDebito As String, XValorCredito As String, XValorBanco As String
    Dim XValorDesc As String, XValorDupl As String, XValorChCons As String
    Dim XTotDebito As Double, XTotCredito As Double
        
    '*****************CAIXA*******************
    XLancamento = 0
    If Not FunTabelaVazia(Adodc1) Then
        TDBGrid1.MoveFirst
        While Not TDBGrid1.EOF
            If TDBGrid1.Columns("Exportar").Value = "S" Then
                Xtipo = TDBGrid1.Columns("Tipo")
                XLancamento = XLancamento + 1
                XTipoPagto = TDBGrid1.Columns("Tipo Pagto.").Value
                ChConsolidado = False
                If XTipoPagto = "1" And TDBGrid1.Columns("CodCCorrente") <> "" And TDBGrid1.Columns("Doc. Pag./Rec.") <> "" Then
                    'VERIFICAR SE É CH. CONSOLIDADO
                    SubQOpenRecordset ResParcela, "SELECT sum(dupl_vl_valor) as ValorChCons, count(dupl_cd_duplicata) as TotalCheques FROM Duplicatas where dupl_tx_tipopagrec ='1' and coco_cd_codigo = " & TDBGrid1.Columns("CodCCorrente") & " and dupl_tx_docpagrec= '" & TDBGrid1.Columns("Doc. Pag./Rec.") & "'", Estatico
                    If ResParcela!TotalCheques > 1 Then
                        ChConsolidado = True
                        XValorChCons = ResParcela!ValorChCons
                    Else
                        ChConsolidado = False
                    End If
                    ResParcela.Close
                End If
                
                XFat = CInt(TDBGrid1.Columns("fatura"))
                'Preencher a tabela temporária com os dados da exportação
                If TDBGrid1.Columns("Sigla").Value <> "TB" And TDBGrid1.Columns("Sigla").Value <> "PC" And TDBGrid1.Columns("Sigla").Value <> "DEV" And TDBGrid1.Columns("Sigla").Value <> "RA" And TDBGrid1.Columns("Sigla").Value <> "REST" And TDBGrid1.Columns("Sigla").Value <> "NP" Then
                    'PEGA VALOR DOS DESCONTOS
                    XValorDesc = "0"
                    If TDBGrid1.Columns("Parcela").Value = "U" Or TDBGrid1.Columns("Parcela").Value = "A" Then
                        Sql = "SELECT sum(deen_vl_valor) as Valor FROM ConsFINExpDescontosNF WHERE deen_nr_fatura = " & XFat & " and empr_cd_empresa = " & PCodEmpresa & ""
                        SubQOpenRecordset ResParcela, Sql, Estatico
                        If Not IsNull(ResParcela!Valor) Then XValorDesc = CStr(ResParcela!Valor)
                        ResParcela.Close
                    End If
                    
                    Xvalor = "0"
                    Sql = "SELECT * FROM ConsFINExpContabilidade2 WHERE dupl_cd_duplicata = " & TDBGrid1.Columns("Codigo") & " and empr_cd_empresa = " & PCodEmpresa & ""
                    SubQOpenRecordset ResParcela, Sql, Estatico
                    Cont = ResParcela.RecordCount

                    XValorDesc = (CDbl(XValorDesc) / Cont)

                    XValorBanco = "0"
                    XLancamento = XLancamento - 1
                    While Not ResParcela.EOF
                        XLancamento = XLancamento + 1
                        XData = ResParcela!dupl_dt_pagrec
                        'Xhistorico = Mid(ResParcela!nofi_tx_historico + "-Fornecedor: " + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                    
                        If Xtipo = "D" Then
                            If TDBGrid1.Columns("Valor").Value > 0 Then
                                XPcrDebito = ResParcela!cere_cd_estruturado
                                'If (Month(ResParcela!dupl_dt_pagrec) = Month(ResParcela!nofi_dt_entrada)) Or (TDBGrid1.Columns("Sigla").Value = "DAM") Or (TDBGrid1.Columns("Sigla").Value = "DARF") Or (TDBGrid1.Columns("Sigla").Value = "INSS") Then
                                'A linha comentada acima foi tirada qdo. decidiu não provisionar apenas os pag/rec à vista. Acima não provisionava tudo que fosse realizado dentro do mês
                                If (ResParcela!dupl_dt_pagrec = ResParcela!nofi_dt_entrada) Or (TDBGrid1.Columns("Sigla").Value = "DAM") Or (TDBGrid1.Columns("Sigla").Value = "DARF") Or (TDBGrid1.Columns("Sigla").Value = "INSS") Then
                                    'Não existe provisão. Contabilizar Despesa contra Banco.
                                    XContaDebito = ResParcela!codredrecdesp
                                    Provisionado = False
                                Else
                                    'Foi provisionado anteriormente. Contabilizar Fornecedor contra Banco.
                                    If IsNull(ResParcela!Contaforn) Then
                                        MsgBox "Não existe Conta Contábil para o Fornecedor '" + TDBGrid1.Columns("Fornecedor/Cliente") + "'.", vbCritical, "ATENÇÃO"
                                        Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
                                        Conexao.Execute Sql
                                        Exit Sub
                                    Else
                                        XContaDebito = ResParcela!Contaforn
                                    End If
                                    XValorDesc = "0"
                                    Provisionado = True
                                End If
                                XContaCredito = ""
                                XContaCreditoCC = ResParcela!codCCorrente
                                XValorDebito = CStr(CDbl(XValorDesc) + ResParcela!distvalor)
                                XValorCredito = 0
                                If XTipoPagto = "1" Then 'Cheque
                                    Xhistorico = Mid("PAGTO. CHQ. Nº " + TDBGrid1.Columns("Doc. Pag./Rec.") + " " + ResParcela!nofi_tx_historico + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                                ElseIf XTipoPagto = "2" Or XTipoPagto = "3" Then 'Borderô
                                    Xhistorico = Mid("PAGTO. BORDERÔ Nº " + TDBGrid1.Columns("Doc. Pag./Rec.") + " " + ResParcela!nofi_tx_historico + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                                Else
                                    Xhistorico = Mid("PAGTO. " + TDBGrid1.Columns("Doc. Pag./Rec.") + ResParcela!nofi_tx_historico + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                                End If
                           Else
                                XPcrCredito = ResParcela!cere_cd_estruturado
                                'If (Month(ResParcela!dupl_dt_pagrec) = Month(ResParcela!nofi_dt_entrada)) Or (TDBGrid1.Columns("Sigla").Value = "DAM") Or (TDBGrid1.Columns("Sigla").Value = "DARF") Or (TDBGrid1.Columns("Sigla").Value = "INSS") Then
                                'A linha comentada acima foi tirada qdo. decidiu não provisionar apenas os pag/rec à vista. Acima não provisionava tudo que fosse realizado dentro do mês
                                If (ResParcela!dupl_dt_pagrec = ResParcela!nofi_dt_entrada) Or (TDBGrid1.Columns("Sigla").Value = "DAM") Or (TDBGrid1.Columns("Sigla").Value = "DARF") Or (TDBGrid1.Columns("Sigla").Value = "INSS") Then
                                    'Não existe provisão. Contabilizar Despesa contra Banco.
                                    XContaCredito = ResParcela!codredrecdesp
                                    Provisionado = False
                                Else
                                    'Foi provisionado anteriormente. Contabilizar Fornecedor contra Banco.
                                    XContaCredito = ResParcela!Contaforn
                                    XValorDesc = "0"
                                    Provisionado = True
                                End If
                                XContaDebito = ""
                                XContaDebitoCC = ResParcela!codCCorrente
                                XContaCreditoCC = ""
                                XValorDebito = 0
                                XValorCredito = CStr(CDbl(XValorDesc) + ResParcela!distvalor)
                                If XTipoPagto = "1" Then 'Cheque
                                    Xhistorico = Mid("ESTORNO REF. A PAGTO. CHQ. Nº " + TDBGrid1.Columns("Doc. Pag./Rec.") + " " + ResParcela!nofi_tx_historico + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                                ElseIf XTipoPagto = "2" Or XTipoPagto = "3" Then 'Borderô
                                    Xhistorico = Mid("ESTORNO REF. A PAGTO. BORDERÔ Nº " + TDBGrid1.Columns("Doc. Pag./Rec.") + " " + ResParcela!nofi_tx_historico + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                                End If
                            End If
                        Else
                            XValorCredito = CStr(CDbl(XValorDesc) + ResParcela!distvalor)
                            XValorDebito = 0
                            If TDBGrid1.Columns("Valor").Value > 0 Then
                                XPcrCredito = ResParcela!cere_cd_estruturado
                                'If (Month(ResParcela!dupl_dt_pagrec) = Month(ResParcela!nofi_dt_entrada)) Or (TDBGrid1.Columns("Sigla").Value = "DAM") Or (TDBGrid1.Columns("Sigla").Value = "DARF") Or (TDBGrid1.Columns("Sigla").Value = "INSS") Then
                                'A linha comentada acima foi tirada qdo. decidiu não provisionar apenas os pag/rec à vista. Acima não provisionava tudo que fosse realizado dentro do mês
                                If (ResParcela!dupl_dt_pagrec = ResParcela!nofi_dt_entrada) Or (TDBGrid1.Columns("Sigla").Value = "DAM") Or (TDBGrid1.Columns("Sigla").Value = "DARF") Or (TDBGrid1.Columns("Sigla").Value = "INSS") Then
                                    'Não existe provisão. Contabilizar Despesa contra Banco.
                                    XContaCredito = ResParcela!codredrecdesp
                                    Provisionado = False
                                Else
                                    'Foi provisionado anteriormente. Contabilizar Fornecedor contra Banco.
                                    XContaCredito = ResParcela!Contaforn
                                    XValorDesc = "0"
                                    Provisionado = True
                                End If
                                XContaDebito = ""
                                XContaDebitoCC = ResParcela!codCCorrente
                                XContaCreditoCC = ""
                                XValorDebito = 0
                                XValorCredito = CStr(CDbl(XValorDesc) + ResParcela!distvalor)
                                Xhistorico = Mid("RECEB. DE " + ResParcela!nofi_tx_historico + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                            Else
                                XPcrDebito = ResParcela!cere_cd_estruturado
                                'If (Month(ResParcela!dupl_dt_pagrec) = Month(ResParcela!nofi_dt_entrada)) Or (TDBGrid1.Columns("Sigla").Value = "DAM") Or (TDBGrid1.Columns("Sigla").Value = "DARF") Or (TDBGrid1.Columns("Sigla").Value = "INSS") Then
                                'A linha comentada acima foi tirada qdo. decidiu não provisionar apenas os pag/rec à vista. Acima não provisionava tudo que fosse realizado dentro do mês
                                If (ResParcela!dupl_dt_pagrec = ResParcela!nofi_dt_entrada) Or (TDBGrid1.Columns("Sigla").Value = "DAM") Or (TDBGrid1.Columns("Sigla").Value = "DARF") Or (TDBGrid1.Columns("Sigla").Value = "INSS") Then
                                    'Não existe provisão. Contabilizar Despesa contra Banco.
                                    XContaDebito = ResParcela!codredrecdesp
                                    Provisionado = False
                                Else
                                    'Foi provisionado anteriormente. Contabilizar Fornecedor contra Banco.
                                    XContaDebito = ResParcela!Contaforn
                                    XValorDesc = "0"
                                    Provisionado = True
                                End If
                                XContaCredito = ""
                                XContaCreditoCC = ResParcela!codCCorrente
                                XValorDebito = CStr(CDbl(XValorDesc) + ResParcela!distvalor)
                                XValorCredito = 0
                                Xhistorico = Mid("ESTORNO REF. A RECEB. DE " + ResParcela!nofi_tx_historico + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                            End If
                        End If

                        Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                            " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorCredito)) & "," & FunNuloVal(FunTrataFloat(XValorDebito)) & ")"
                        Conexao.Execute Sql
                        XTotDebito = XTotDebito + CDbl(XValorDebito)
                        XTotCredito = XTotCredito + CDbl(XValorDebito)
                        XValorBanco = CStr((CDbl(XValorBanco) + ((CDbl(XValorDebito) + CDbl(XValorCredito)) - CDbl(XValorDesc))))
                        XHistBanco = Xhistorico
                        XLancDuplicata = XLancamento
                        XValorDebito = 0
                        XValorCredito = 0
                        ResParcela.MoveNext
                    Wend
                    ResParcela.Close
                                                            
                    'DESCONTOS SOBRE NOTA FISCAL
                    If Not Provisionado And (TDBGrid1.Columns("Parcela").Value = "U" Or TDBGrid1.Columns("Parcela").Value = "A") Then
                        Sql = "SELECT * FROM ConsFINExpDescontosNF WHERE deen_nr_fatura = " & XFat & " and empr_cd_empresa = " & PCodEmpresa & ""
                        SubQOpenRecordset ResParcela, Sql, Estatico
                        While Not ResParcela.EOF
                            XLancamento = XLancamento + 1
                            'XValorDesc = CStr(CDbl(XValorDesc) + ResParcela!deen_vl_valor)
                            If Xtipo = "D" Then 'Contas a Pagar
                                If (ResParcela!desc_tx_tipo = "DA" And IsNull(ResParcela!Contaforn)) Or (ResParcela!desc_tx_tipo <> "DA" And IsNull(ResParcela!ContaDescImp)) Then
                                    MsgBox "Não existe Conta Contábil para o Desconto '" + ResParcela!desc_tx_descricao + "'.", vbCritical, "ATENÇÃO"
                                    Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
                                    Conexao.Execute Sql
                                    Exit Sub
                                End If

                                XValorCredito = ResParcela!deen_vl_valor
                                XValorDebito = 0
                                If ResParcela!desc_tx_tipo = "DA" Then 'Desconto Adiantamento
                                    Xhistorico = Mid("DESCONTO DE ADIANTAMENTO REF. A " + ResParcela!focl_tx_fantasia + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                                    XContaCredito = ResParcela!Contaforn
                                Else
                                    XContaCredito = ResParcela!ContaDescImp
                                    If IsNull(ResParcela!desc_tx_tipobase) Then
                                        Xhistorico = Mid(ResParcela!desc_tx_descricao + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                                    Else
                                        Xhistorico = Mid("RETENÇÃO REF. A " + ResParcela!desc_tx_descricao + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                                    End If
                                End If
                                XContaDebito = ""
                                XPcrDebito = ""
                                Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                                    " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorCredito)) & "," & FunNuloVal(FunTrataFloat(XValorDebito)) & ")"
                                Conexao.Execute Sql
                            Else 'Contas a Receber
                                If IsNull(ResParcela!ContaDescImp) Then
                                    MsgBox "Não existe Conta Contábil para o Imposto '" + ResParcela!desc_tx_descricao + "'.", vbCritical, "ATENÇÃO"
                                    Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
                                    Conexao.Execute Sql
                                    Exit Sub
                                End If
                                Xhistorico = Mid("DESCONTO REF. A " + ResParcela!desc_tx_descricao + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                                XValorCredito = 0
                                XValorDebito = ResParcela!deen_vl_valor
                                XContaDebito = ResParcela!ContaDescImp
                                XContaCredito = ""
                                XPcrCredito = ""
                                Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valordebito,expc_vl_valorcredito)" & _
                                    " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorDebito)) & "," & FunNuloVal(FunTrataFloat(XValorCredito)) & ")"
                                Conexao.Execute Sql
                            End If
                            
                            ResParcela.MoveNext
                            XTotDebito = XTotDebito + CDbl(XValorDebito)
                            XTotCredito = XTotCredito + CDbl(XValorDebito)
                        Wend
                        ResParcela.Close
                    End If
                    
                    'DESCONTOS/ACRÉSCIMOS
                    'Se existir atualizar o valor da duplicata e gravar o registro do desconto/acrescimo
                    'XValorDesc = 0
                    If (TDBGrid1.Columns("Desc./Acrésc.") <> "0,00") And (TDBGrid1.Columns("Desc./Acrésc.") <> "") Then
'                        'GRAVA REGISTRO DO BANCO
'                        XValorBanco = CStr(CDbl(XValorBanco) + CDbl(TDBGrid1.Columns("Desc./Acrésc.")))
'                        XLancamento = XLancamento + 1
'                        If XContaCreditoCC <> "" Then
'                            sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito)" & _
'                            " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & funNuloData(XData, NomeSgbd) & ",'" & funNulo(XPcrCredito) & "','" & funNulo(XPcrDebito) & "','" & funNulo(XContaCreditoCC) & "','" & funNulo(XContaDebitoCC) & "','" & funNulo(Xhistorico) & "'," & funNuloVal(funTrataFloat(XValorBanco)) & ")"
'                            Conexao.Execute sql
'                            XTotCredito = XTotCredito + CDbl(XValorBanco)
'                        Else
'                            sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valordebito)" & _
'                            " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & funNuloData(XData, NomeSgbd) & ",'" & funNulo(XPcrCredito) & "','" & funNulo(XPcrDebito) & "','" & funNulo(XContaCreditoCC) & "','" & funNulo(XContaDebitoCC) & "','" & funNulo(Xhistorico) & "'," & funNuloVal(funTrataFloat(XValorBanco)) & ")"
'                            Conexao.Execute sql
'                            XTotDebito = XTotDebito + CDbl(XValorBanco)
'                        End If
'
                        Sql = "SELECT * FROM ConsFINExpDescacresc WHERE dupl_cd_duplicata = " & TDBGrid1.Columns("Codigo") & " and empr_cd_empresa = " & PCodEmpresa & ""
                        SubQOpenRecordset ResParcela, Sql, Estatico
                        
                        While Not ResParcela.EOF
                            XLancamento = XLancamento + 1
                            Xhistorico = Mid(ResParcela!deac_tx_descricao + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                            If Xtipo = "D" Then
                                If ResParcela!deac_tx_tipo = "A" Then 'Acréscimo
                                    'XValorDesc = CStr(CDbl(XValorDesc) + ResParcela!dude_vl_descacresc)
                                    XValorCredito = 0
                                    XValorDebito = ResParcela!dude_vl_descacresc
                                    If Not IsNull(ResParcela!plco_cd_codreduzido) Then
                                        XContaDebito = ResParcela!plco_cd_codreduzido
                                    Else
                                        MsgBox "Não existe Conta Contábil para o Acréscimo '" + ResParcela!deac_tx_descricao + "'.", vbCritical, "ATENÇÃO"
                                        Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
                                        Conexao.Execute Sql
                                        Exit Sub
                                    End If
                                    XPcrCredito = ""
                                    XContaCredito = ""
                                    
                                    Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valordebito,expc_vl_valorcredito)" & _
                                        " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorDebito)) & "," & FunNuloVal(FunTrataFloat(XValorCredito)) & ")"
                                    Conexao.Execute Sql
                                Else 'Desconto
                                    'XValorDesc = CStr(CDbl(XValorDesc) - ResParcela!dude_vl_descacresc)
                                    XValorCredito = ResParcela!dude_vl_descacresc
                                    XValorDebito = 0
                                    If Not IsNull(ResParcela!plco_cd_codreduzido) Then
                                        XContaCredito = ResParcela!plco_cd_codreduzido
                                    Else
                                        MsgBox "Não existe Conta Contábil para o Desconto '" + ResParcela!deac_tx_descricao + "'.", vbCritical, "ATENÇÃO"
                                        Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
                                        Conexao.Execute Sql
                                        Exit Sub
                                    End If
                                    XPcrDebito = ""
                                    XContaDebito = ""
                                    
                                    Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                                        " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorCredito)) & "," & FunNuloVal(FunTrataFloat(XValorDebito)) & ")"
                                    Conexao.Execute Sql
                                End If
                            Else
                                If ResParcela!deac_tx_tipo = "A" Then 'Acréscimo
                                    'XValorDesc = XValorDesc + ResParcela!dude_vl_descacresc
                                    XValorCredito = ResParcela!dude_vl_descacresc
                                    XValorDebito = 0
                                    If Not IsNull(ResParcela!plco_cd_codreduzido) Then
                                        XContaCredito = ResParcela!plco_cd_codreduzido
                                    Else
                                        MsgBox "Não existe Conta Contábil para o Acréscimo '" + ResParcela!deac_tx_descricao + "'.", vbCritical, "ATENÇÃO"
                                        Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
                                        Conexao.Execute Sql
                                        Exit Sub
                                    End If
                                    XPcrDebito = ""
                                    XContaDebito = ""
                                    
                                    Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                                        " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorCredito)) & "," & FunNuloVal(FunTrataFloat(XValorDebito)) & ")"
                                    Conexao.Execute Sql
                                Else 'Desconto
                                    'XValorDesc = XValorDesc - ResParcela!dude_vl_descacresc
                                    XValorCredito = 0
                                    XValorDebito = ResParcela!dude_vl_descacresc
                                    If Not IsNull(ResParcela!plco_cd_codreduzido) Then
                                        XContaDebito = ResParcela!plco_cd_codreduzido
                                    Else
                                        MsgBox "Não existe Conta Contábil para o Desconto '" + ResParcela!deac_tx_descricao + "'.", vbCritical, "ATENÇÃO"
                                        Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
                                        Conexao.Execute Sql
                                        Exit Sub
                                    End If
                                    XPcrCredito = ""
                                    XContaCredito = ""
                                    
                                    Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valordebito,expc_vl_valorcredito)" & _
                                        " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorDebito)) & "," & FunNuloVal(FunTrataFloat(XValorCredito)) & ")"
                                    Conexao.Execute Sql
                                End If
                            End If
                            
                            ResParcela.MoveNext
                            XTotDebito = XTotDebito + CDbl(XValorDebito)
                            XTotCredito = XTotCredito + CDbl(XValorDebito)
                        Wend
                    End If
                    
                    'BANCO
                    If (XTipoPagto <> "1" Or Not ChConsolidado) Then
                        If Cont = 1 And (TDBGrid1.Columns("Desc./Acrésc.") = "0,00" Or TDBGrid1.Columns("Desc./Acrésc.") = "") And XValorDesc = "0" Then
                            'ATUALIZAR TABELA COM A CONTA BANCO
                            If XContaCreditoCC <> "" Then
                                Sql = "UPDATE ExpContabilidade_Temp SET plco_cd_contaCredito='" & FunNulo(XContaCreditoCC) & "',expc_vl_valorcredito=" & FunNuloVal(FunTrataFloat(XValorBanco)) & " WHERE expc_cd_codigo='" & Format$(XLancDuplicata, "00000") & "'"
                                Conexao.Execute Sql
                            Else
                                Sql = "UPDATE ExpContabilidade_Temp SET plco_cd_contaDebito='" & FunNulo(XContaDebitoCC) & "',expc_vl_valordebito=" & FunNuloVal(FunTrataFloat(XValorBanco)) & " WHERE expc_cd_codigo='" & Format$(XLancDuplicata, "00000") & "'"
                                Conexao.Execute Sql
                            End If
                            XContaCreditoCC = ""
                            XContaDebitoCC = ""
                        Else
                            'GRAVA REGISTRO DO BANCO
                            If TDBGrid1.Columns("Desc./Acrésc.") <> "" Then XValorBanco = CStr(CDbl(XValorBanco) + CDbl(TDBGrid1.Columns("Desc./Acrésc.")))
                            XLancamento = XLancamento + 1
                            If XContaCreditoCC <> "" Then
                                Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito)" & _
                                " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCreditoCC) & "','" & FunNulo(XContaDebitoCC) & "','" & FunNulo(XHistBanco) & "'," & FunNuloVal(FunTrataFloat(XValorBanco)) & ")"
                                Conexao.Execute Sql
                                XTotCredito = XTotCredito + CDbl(XValorBanco)
                            Else
                                Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valordebito)" & _
                                " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCreditoCC) & "','" & FunNulo(XContaDebitoCC) & "','" & FunNulo(XHistBanco) & "'," & FunNuloVal(FunTrataFloat(XValorBanco)) & ")"
                                Conexao.Execute Sql
                                XTotDebito = XTotDebito + CDbl(XValorBanco)
                            End If
                        End If
                        XValorBanco = 0
                    End If

                ElseIf TDBGrid1.Columns("Sigla").Value = "TB" And ExpTexto(TDBGrid1.Columns("Codigo")) = "N" Then
                    Dim XControleTransf As String
                    Dim XPartes As Integer
                    'TRANSFERÊNCIA BANCÁRIA
                    Sql = "SELECT * FROM ConsFINExpContabilidade2 WHERE nofi_tx_controle = '" & TDBGrid1.Columns("Controle") & "'  and empr_cd_empresa = " & PCodEmpresa & ""
                    SubQOpenRecordset ResParcela, Sql, Estatico
                    XPartes = ResParcela.RecordCount
                    XValorDupl = 0
                    'XLancamento = XLancamento + 1
                    While Not ResParcela.EOF
                        'XLancamento = XLancamento + 1
                        If XTipoPagto = "1" Then 'Cheque
                            Xhistorico = Mid("PAGTO. CHQ. Nº " + TDBGrid1.Columns("Doc. Pag./Rec.") + " " + ResParcela!nofi_tx_historico + " - Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                        Else
                            Xhistorico = Mid(ResParcela!nofi_tx_historico + " - Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                        End If
                        If Not IsNull(ResParcela!Desconto) Then XValorDesc = ResParcela!Desconto
                        If Not IsNull(ResParcela!Acrescimo) Then XValorDesc = CStr(CDbl(XValorDesc) + ResParcela!Acrescimo)
                        'XValorDupl = CStr(CDbl(XValorDesc) + ResParcela!distvalor)
                        XData = ResParcela!dupl_dt_pagrec
                        If ResParcela!codredrecdesp = ResParcela!codCCorrente Then
                            If ResParcela!dupl_tx_debcred = "D" Then
                                XPcrCredito = ResParcela!cere_cd_estruturado
                                If ChConsolidado = False Then
                                    XContaCredito = ResParcela!codCCorrente
                                    XValorCredito = CStr(CDbl(XValorDesc) + ResParcela!distvalor)
                                Else
                                    XContaCredito = ""
                                    XValorCredito = 0
                                End If
                                XTotCredito = XTotCredito + CDbl(XValorCredito)
                            Else
                                XPcrDebito = ResParcela!cere_cd_estruturado
                                XContaDebito = ResParcela!codCCorrente
                                XValorDebito = CStr(CDbl(XValorDesc) + ResParcela!distvalor)
                                XTotDebito = XTotDebito + CDbl(XValorDebito)
                            End If
                        Else 'É um complemento 'Testar valor do complemento
                            If ResParcela!dupl_tx_debcred = "D" Then
                                XTotDebito = XTotDebito + CDbl(XValorDupl)
                                XPcrDebito = ResParcela!cere_cd_estruturado
                                XContaDebito = ResParcela!codredrecdesp
                                XPcrCredito = ""
                                XContaCredito = ""
                            Else
                                XTotCredito = XTotCredito + CDbl(XValorDdupl)
                                XPcrCredito = ResParcela!cere_cd_estruturado
                                XContaCredito = ResParcela!codredrecdesp
                                XPcrDebito = ""
                                XContaDebito = ""
                            End If
                        End If
                        
                        ResParcela.MoveNext
                    Wend
                    ResParcela.Close
                    
                    Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                            " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorCredito)) & "," & FunNuloVal(FunTrataFloat(XValorDebito)) & ")"
                    Conexao.Execute Sql
                     
                    'XLancamento = ((XLancamento - XPartes) + 1)
                    XControleTransf = TDBGrid1.Columns("Controle").Value
                    XPosicao = ""
                    While Not TDBGrid1.EOF
                        If TDBGrid1.Columns("Exportar").Value = "S" And TDBGrid1.Columns("Controle").Value = XControleTransf Then
                            If XPosicao = "" Then XPosicao = TDBGrid1.Bookmark
                            ExpTexto.Remove TDBGrid1.Columns("Codigo")
                            ExpTexto.Add "S", TDBGrid1.Columns("Codigo")
                        End If
                        TDBGrid1.MoveNext
                    Wend
                    TDBGrid1.Bookmark = XPosicao
                    
                ElseIf TDBGrid1.Columns("Sigla").Value = "PC" Then
                    
                    'PRESTAÇÃO DE CONTAS
                    Sql = "SELECT * FROM ConsFINExpcontabilidade2 WHERE nofi_nr_fatura = " & TDBGrid1.Columns("fatura") & "  and empr_cd_empresa = " & PCodEmpresa & ""
                    SubQOpenRecordset ResParcela, Sql, Estatico
                    
                    XData = ResParcela!dupl_dt_pagrec
                    XValorDupl = ResParcela!dupl_vl_valor
                    XPcrDebito = ResParcela!cere_cd_estruturado
                    XContaDebito = ResParcela!codredrecdesp 'Debitar na conta da despesa
                    XPcrCredito = ""
                    'XContaCredito = ResParcela!ContaForn 'Creditar na conta do fornecedor
                    If IsNull(ResParcela!ContaProvAdiant) Then
                        MsgBox "Não existe Conta Adiantamento para o Fornecedor '" + TDBGrid1.Columns("Fornecedor/Cliente") + "'.", vbCritical, "ATENÇÃO"
                        Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
                        Conexao.Execute Sql
                        Exit Sub
                    Else
                        XContaCredito = ResParcela!ContaProvAdiant 'Creditar na conta Adiant. do fornecedor
                    End If
                    'Xhistorico = Mid(ResParcela!nofi_tx_historico + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                    Xhistorico = Mid("PRESTAÇÃO DE CONTAS - " + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                    XValorDesc = ResParcela!Desconto + ResParcela!Acrescimo
                    XValorDupl = CStr(CDbl(XValorDesc) + ResParcela!distvalor)
                    
                    ResParcela.Close
                    
                    Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                        " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorDupl)) & "," & FunNuloVal(FunTrataFloat(XValorDupl)) & ")"
                    Conexao.Execute Sql
                    XTotDebito = XTotDebito + CDbl(XValorDupl)
                    XTotCredito = XTotCredito + CDbl(XValorDupl)
                                
                ElseIf TDBGrid1.Columns("Sigla").Value = "DEV" Then
                    
                    'DEVOLUÇÃO DE ADIANTAMENTO
                    Sql = "SELECT * FROM ConsFINExpcontabilidade2 WHERE nofi_nr_fatura = " & TDBGrid1.Columns("fatura") & "  and empr_cd_empresa = " & PCodEmpresa & ""
                    SubQOpenRecordset ResParcela, Sql, Estatico
                    
                    XPcrDebito = ResParcela!cere_cd_estruturado
                    XContaDebito = ResParcela!codCCorrente 'Debitar no Banco
                    XPcrCredito = ""
                    'XContaCredito = ResParcela!ContaForn 'Creditar na Conta do fornecedor
                    If IsNull(ResParcela!ContaProvAdiant) Then
                        MsgBox "Não existe Conta Adiantamento para o Fornecedor '" + TDBGrid1.Columns("Fornecedor/Cliente") + "'.", vbCritical, "ATENÇÃO"
                        Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
                        Conexao.Execute Sql
                        Exit Sub
                    Else
                        XContaCredito = ResParcela!ContaProvAdiant 'Creditar na conta Adiant. do fornecedor
                    End If
                    'Xhistorico = Mid(ResParcela!nofi_tx_historico + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                    Xhistorico = Mid("DEVOLUÇÃO DE ADIANTAMENTO - " + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                    XValorDesc = ResParcela!Desconto + ResParcela!Acrescimo
                    XValorDupl = CStr(CDbl(XValorDesc) + ResParcela!distvalor)
                    
                    ResParcela.Close
                    
                    Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                        " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorDupl)) & "," & FunNuloVal(FunTrataFloat(XValorDupl)) & ")"
                    Conexao.Execute Sql
                    XTotDebito = XTotDebito + CDbl(XValorDupl)
                    XTotCredito = XTotCredito + CDbl(XValorDupl)
                
                ElseIf TDBGrid1.Columns("Sigla").Value = "REST" Then
                    
                    'RESTITUIÇÃO DE ADIANTAMENTO
                    Sql = "SELECT * FROM ConsFINExpcontabilidade2 WHERE nofi_nr_fatura = " & TDBGrid1.Columns("fatura") & "  and empr_cd_empresa = " & PCodEmpresa & ""
                    SubQOpenRecordset ResParcela, Sql, Estatico
                    
                    XPcrDebito = ResParcela!cere_cd_estruturado
                    'XContaDebito = ResParcela!ContaForn 'Debitar Fornecedor
                    XPcrCredito = ""
                    XContaCredito = ResParcela!codCCorrente 'Creditar no Banco
                    If IsNull(ResParcela!ContaProvAdiant) Then
                        MsgBox "Não existe Conta Adiantamento para o Fornecedor '" + TDBGrid1.Columns("Fornecedor/Cliente") + "'.", vbCritical, "ATENÇÃO"
                        Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
                        Conexao.Execute Sql
                        Exit Sub
                    Else
                        XContaDebito = ResParcela!ContaProvAdiant 'Debitar na conta Adiant. do fornecedor
                    End If
                    If XTipoPagto = "1" Then 'Cheque
                        Xhistorico = Mid("PAGTO. CHQ. Nº " + TDBGrid1.Columns("Doc. Pag./Rec.") + " REF. A RESTITUIÇÃO DE DESPESAS - " + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                    Else
                        Xhistorico = Mid("PAGTO. " + TDBGrid1.Columns("Doc. Pag./Rec.") + " REF. A RESTITUIÇÃO DE DESPESAS - " + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                    End If
                    XValorDesc = ResParcela!Desconto + ResParcela!Acrescimo
                    XValorDupl = CStr(CDbl(XValorDesc) + ResParcela!distvalor)
                    
                    ResParcela.Close
                    
                    Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                        " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorDupl)) & "," & FunNuloVal(FunTrataFloat(XValorDupl)) & ")"
                    Conexao.Execute Sql
                    XTotDebito = XTotDebito + CDbl(XValorDupl)
                    XTotCredito = XTotCredito + CDbl(XValorDupl)
                    
                ElseIf TDBGrid1.Columns("Sigla").Value = "RA" Then
                    
                    'RECIBO DE ADIANTAMENTO
                    Sql = "SELECT * FROM ConsFINExpcontabilidade2 WHERE nofi_nr_fatura = " & TDBGrid1.Columns("fatura") & "  and empr_cd_empresa = " & PCodEmpresa & ""
                    SubQOpenRecordset ResParcela, Sql, Estatico
                    
                    XPcrDebito = ResParcela!cere_cd_estruturado
                    If IsNull(ResParcela!ContaProvAdiant) Then
                        MsgBox "Não existe Conta Adiantamento para o Fornecedor '" + TDBGrid1.Columns("Fornecedor/Cliente") + "'.", vbCritical, "ATENÇÃO"
                        Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
                        Conexao.Execute Sql
                        Exit Sub
                    Else
                        XContaDebito = ResParcela!ContaProvAdiant 'Debitar na conta Adiant. do fornecedor
                    End If
                    XPcrCredito = ""
                    XContaCredito = ResParcela!codCCorrente 'Creditar no Banco
                    Xhistorico = Mid("PAGTO. CHQ. Nº " + TDBGrid1.Columns("Doc. Pag./Rec.") + " REF. A ADIANTAMENTO - " + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                    XValorDesc = ResParcela!Desconto + ResParcela!Acrescimo
                    XValorDupl = CStr(CDbl(XValorDesc) + ResParcela!distvalor)
                    
                    ResParcela.Close
                    
                    Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                        " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorDupl)) & "," & FunNuloVal(FunTrataFloat(XValorDupl)) & ")"
                    Conexao.Execute Sql
                    XTotDebito = XTotDebito + CDbl(XValorDupl)
                    XTotCredito = XTotCredito + CDbl(XValorDupl)
                                
                ElseIf TDBGrid1.Columns("Sigla").Value = "NP" Then
                    
                    'NOTA PROMISSÓRIA
                    XExisteNP = True
                    Sql = "SELECT * FROM ConsFINExpcontabilidade2 WHERE nofi_nr_fatura = " & TDBGrid1.Columns("fatura") & "  and empr_cd_empresa = " & PCodEmpresa & ""
                    SubQOpenRecordset ResParcela, Sql, Estatico
                                       
                    XPcrCredito = ResParcela!cere_cd_estruturado
                    XContaCredito = ResParcela!codredrecdesp
                    XPcrDebito = ""
                    XContaDebito = "" 'Debitar depois a soma total do dia
                    Xhistorico = Mid(ResParcela!nofi_tx_historico + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                    XData = ResParcela!dupl_dt_pagrec
                    XValorDesc = ResParcela!Desconto + ResParcela!Acrescimo
                    XValorDupl = CStr(CDbl(XValorDesc) + ResParcela!distvalor)
                    XValorBanco = ""
                    
                    ResParcela.Close
                    
                    Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                        " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorDupl)) & "," & FunNuloVal(FunTrataFloat(XValorBanco)) & ")"
                    Conexao.Execute Sql
                    XTotCredito = XTotCredito + CDbl(XValorDupl)
                                
                End If
                If ChConsolidado = False And TDBGrid1.Columns("Sigla").Value <> "NP" Then
                    ExpTexto.Remove TDBGrid1.Columns("Codigo")
                    ExpTexto.Add "S", TDBGrid1.Columns("Codigo")
                End If
            End If
            TDBGrid1.MoveNext
        Wend
            
        'PARTE DO BANCO DA NOTA PROMISSÓRIA
        If XExisteNP Then
            Dim XDataNP As String, XValorNP As String
            Dim XCodCCNP As Integer
            
            TDBGrid1.MoveFirst
            XValorNP = 0
            XPosicao = ""
            Xhistorico = ""
            While Not TDBGrid1.EOF
                If TDBGrid1.Columns("Exportar").Value = "S" And ExpTexto(TDBGrid1.Columns("Codigo")) = "N" And TDBGrid1.Columns("Sigla").Value = "NP" Then
                    If XPosicao = "" Then XPosicao = TDBGrid1.Bookmark
                    XDataNP = TDBGrid1.Columns("Pag./Rec.").Value
                    XCodCCNP = TDBGrid1.Columns("CodCCorrente").Value
                    Xhistorico = Xhistorico + "-" + TDBGrid1.Columns("Nº Doc.")
                    
                    If TDBGrid1.Columns("Pag./Rec.").Value = XDataNP And TDBGrid1.Columns("CodCCorrente").Value = XCodCCNP Then
                        XValorNP = CStr(CDbl(XValorNP) + (CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("Desc./Acrésc.").Value)))
                        ExpTexto.Remove TDBGrid1.Columns("Codigo")
                        ExpTexto.Add "S", TDBGrid1.Columns("Codigo")
                    End If
                                
                    TDBGrid1.Bookmark = XPosicao
                End If
                TDBGrid1.MoveNext
            Wend
            
            If CDbl(XValorNP) > 0 Then
                Sql = "SELECT codCCorrente FROM ConsFINExpContabilidade2 WHERE coco_cd_codigo = " & XCodCCNP & "  and empr_cd_empresa = " & PCodEmpresa & ""
                SubQOpenRecordset ResParcela, Sql, Estatico
             
                Xhistorico = Mid("Total diário de Notas Promissória" + Xhistorico, 1, 60)
                XContaDebito = ResParcela!codCCorrente
                XContaCredito = ""
                XPcrCredito = ""
                XPcrDebito = ""
                XValorBanco = ""
                XLancamento = XLancamento + 1
                'Gravar o Banco com o valor da soma diária das notas promissórias
                Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valordebito,expc_vl_valorcredito)" & _
                    " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XDataNP, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorNP)) & "," & FunNuloVal(FunTrataFloat(XValorBanco)) & ")"
                Conexao.Execute Sql
                XTotDebito = XTotDebito + CDbl(XValorNP)
            End If
        End If
           
        'CHEQUES CONSOLIDADOS
        TDBGrid1.MoveFirst
        XPosicao = ""
        While Not TDBGrid1.EOF
            If TDBGrid1.Columns("Exportar").Value = "S" And ExpTexto(TDBGrid1.Columns("Codigo")) = "N" And TDBGrid1.Columns("Tipo Pagto.").Value = "1" And TDBGrid1.Columns("CodCCorrente") <> "" And TDBGrid1.Columns("Doc. Pag./Rec.") <> "" Then
                Xtipo = TDBGrid1.Columns("Tipo")
                SubQOpenRecordset ResParcela, "SELECT sum(dupl_vl_valor) as ValorChCons, count(dupl_cd_duplicata) as TotalCheques FROM Duplicatas where dupl_tx_debcred = 'D' and dupl_tx_tipopagrec ='1' and coco_cd_codigo = " & TDBGrid1.Columns("CodCCorrente") & " and dupl_tx_docpagrec= '" & TDBGrid1.Columns("Doc. Pag./Rec.") & "'", Estatico
                XData = TDBGrid1.Columns("Pag./Rec.")
                If ResParcela!TotalCheques > 1 Then
                    ChConsolidado = True
                    XValorChCons = ResParcela!ValorChCons
                    XValorBanco = ""
                Else
                    ChConsolidado = False
                End If
                ResParcela.Close
                
                If ChConsolidado Then
                    Sql = "SELECT codCCorrente FROM ConsFINExpContabilidade2 WHERE coco_cd_codigo = " & CInt(TDBGrid1.Columns("CodCCorrente")) & "  and empr_cd_empresa = " & PCodEmpresa & ""
                    SubQOpenRecordset ResParcela, Sql, Estatico
            
                    If Xtipo = "D" Then
                        If CDbl(TDBGrid1.Columns("Valor").Value > 0) Then
                            XContaCredito = ResParcela!codCCorrente
                            XContaDebito = ""
                        Else
                            XContaCredito = ""
                            XContaDebito = ResParcela!codCCorrente
                        End If
                        XTotCredito = XTotCredito + CDbl(XValorChCons)
                    Else
                        If CDbl(TDBGrid1.Columns("Valor").Value > 0) Then
                            XContaCredito = ""
                            XContaDebito = ResParcela!codCCorrente
                        Else
                            XContaDebito = ""
                            XContaCredito = ResParcela!codCCorrente
                        End If
                        XTotDebito = XTotDebito + CDbl(XValorChCons)
                    End If
                    XPcrCredito = ""
                    XPcrDebito = ""
                    NroCheque = TDBGrid1.Columns("Doc. Pag./Rec.")
                    XCCorrente = TDBGrid1.Columns("CodCCorrente")
                    Xhistorico = Mid("Total do cheque consolidado nº: " + NroCheque + "C/C: ", 1, 60)
                    
                    If XPosicao = "" Then XPosicao = TDBGrid1.Bookmark
                    ExpTexto.Remove TDBGrid1.Columns("Codigo")
                    ExpTexto.Add "S", TDBGrid1.Columns("Codigo")
                            
                    TDBGrid1.MoveNext
                    While Not TDBGrid1.EOF
                        If NroCheque = TDBGrid1.Columns("Doc. Pag./Rec.") And XCCorrente = TDBGrid1.Columns("CodCCorrente") Then
                            ExpTexto.Remove TDBGrid1.Columns("Codigo")
                            ExpTexto.Add "S", TDBGrid1.Columns("Codigo")
                        End If
                        TDBGrid1.MoveNext
                    Wend
                    
                    'Gravar o Banco com o valor do ch. consolidado
                    XLancamento = XLancamento + 1
                    If Xtipo = "D" Then
                        Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                            " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorChCons)) & "," & FunNuloVal(FunTrataFloat(XValorBanco)) & ")"
                    Else
                        Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valordebito,expc_vl_valorcredito)" & _
                            " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorChCons)) & "," & FunNuloVal(FunTrataFloat(XValorBanco)) & ")"
                    End If
                    Conexao.Execute Sql

                    TDBGrid1.Bookmark = XPosicao
                End If
            End If
            TDBGrid1.MoveNext
        Wend
    End If

    '***************PROVISÃO*******************
    If Not FunTabelaVazia(Adodc2) Then
        TDBGrid2.MoveFirst
        While Not TDBGrid2.EOF
            If TDBGrid2.Columns("Exportar").Value = "S" And TDBGrid2.Columns("Sigla").Value <> "TB" And TDBGrid2.Columns("Sigla").Value <> "PC" And TDBGrid2.Columns("Sigla").Value <> "DEV" And TDBGrid2.Columns("Sigla").Value <> "REST" And TDBGrid2.Columns("Sigla").Value <> "RA" And TDBGrid2.Columns("Sigla").Value <> "NP" Then
                Xtipo = TDBGrid2.Columns("Tipo")
                'Preencher a tabela temporária com os dados da exportação
                'XLancamento = XLancamento + 1
                XFat = CInt(TDBGrid2.Columns("fatura"))
            
                'DESCONTOS SOBRE NOTA FISCAL
                XValorDesc = 0
                Sql = "SELECT * FROM ConsFINExpDescontosNF WHERE deen_nr_fatura = " & XFat & " and empr_cd_empresa = " & PCodEmpresa & ""
                SubQOpenRecordset ResParcela, Sql, Estatico
                While Not ResParcela.EOF
                    If (ResParcela!dupl_dt_pagrec <> ResParcela!nofi_dt_entrada) Then
                        XLancamento = XLancamento + 1
                        'Xhistorico = Mid("Retenção ref. a " + ResParcela!desc_tx_descricao + "-" + TDBGrid2.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid2.Columns("Nº Doc."), 1, 60)
                        XValorDesc = CStr(CDbl(XValorDesc) + ResParcela!deen_vl_valor)
                        XValorBanco = ""
                        If Xtipo = "S" Then
                            If (ResParcela!desc_tx_tipo = "DA" And IsNull(ResParcela!Contaforn)) Or (ResParcela!desc_tx_tipo <> "DA" And IsNull(ResParcela!ContaDescImp)) Then
                                MsgBox "Não existe Conta Contábil para o Desconto '" + ResParcela!desc_tx_descricao + "'.", vbCritical, "ATENÇÃO"
                                Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
                                Conexao.Execute Sql
                                Exit Sub
                            End If
                            XValorCredito = ResParcela!deen_vl_valor
                            XValorDebito = 0
                                            
                            If ResParcela!desc_tx_tipo = "DA" Then 'Desconto Adiantamento
                                Xhistorico = Mid("DESCONTO DE ADIANTAMENTO REF. A " + ResParcela!focl_tx_fantasia + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                                XContaCredito = ResParcela!Contaforn
                            Else
                                XContaCredito = ResParcela!ContaDescImp
                                If IsNull(ResParcela!desc_tx_tipobase) Then
                                    Xhistorico = Mid(ResParcela!desc_tx_descricao + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                                Else
                                    Xhistorico = Mid("RETENÇÃO REF. A " + ResParcela!desc_tx_descricao + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                                End If
                            End If
                            XContaDebito = ""
                            XPcrDebito = ""
                            Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                                " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorCredito)) & "," & FunNuloVal(FunTrataFloat(XValorDebito)) & ")"
                            Conexao.Execute Sql
                        Else 'Contas a Receber
                            If IsNull(ResParcela!ContaDescImp) Then
                                MsgBox "Não existe Conta Contábil para o Imposto '" + ResParcela!desc_tx_descricao + "'.", vbCritical, "ATENÇÃO"
                                Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
                                Conexao.Execute Sql
                                Exit Sub
                            End If
                            Xhistorico = Mid("DESCONTO REF. A " + ResParcela!desc_tx_descricao + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                            XValorCredito = 0
                            XValorDebito = ResParcela!deen_vl_valor
                            XContaDebito = ResParcela!ContaDescImp
                            XContaCredito = ""
                            XPcrCredito = ""
                            Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valordebito,expc_vl_valorcredito)" & _
                                " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorDebito)) & "," & FunNuloVal(FunTrataFloat(XValorCredito)) & ")"
                            Conexao.Execute Sql
                        End If
                        ResParcela.MoveNext
                        XTotDebito = XTotDebito + CDbl(XValorDebito)
                        XTotCredito = XTotCredito + CDbl(XValorDebito)
                    End If
                Wend
                ResParcela.Close
  
                'NOTA FISCAL
                Xvalor = 0
                XValorDebito = 0
                XValorCredito = 0
                XContaDebitoCC = ""
                XContaCreditoCC = ""
                Sql = "SELECT * FROM ConsFINExpContabProvisao2 WHERE nofi_cd_notafiscal = " & TDBGrid2.Columns("Codigo") & " and empr_cd_empresa = " & PCodEmpresa & ""
                SubQOpenRecordset ResParcela, Sql, Estatico
                Cont = ResParcela.RecordCount
                XValorDesc = (CDbl(XValorDesc) / Cont)
                XValorBanco = 0
                'XLancamento = XLancamento - 1
                While Not ResParcela.EOF
                    If (ResParcela!dupl_dt_pagrec <> ResParcela!nofi_dt_entrada) Then
                        XLancamento = XLancamento + 1
                        XData = ResParcela!nofi_dt_entrada
                        Xhistorico = Mid(ResParcela!nofi_tx_historico + "-" + TDBGrid2.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid2.Columns("Nº Doc."), 1, 60)
                        
                        If Xtipo = "S" Then
                            XValorDebito = CStr(CDbl(XValorDesc) + ResParcela!dist_vl_valor)
                            'XValorDebito = CStr(ResParcela!nofi_vl_valor)
                            If TDBGrid2.Columns("Valor").Value > 0 Then
                                XPcrDebito = ResParcela!cere_cd_estruturado
                                XContaDebito = ResParcela!plco_cd_codreduzido
                                XContaCredito = ""
                                XContaCreditoCC = ResParcela!Contaforn
                            Else
                                XPcrCredito = ResParcela!cere_cd_estruturado
                                XContaCredito = ResParcela!plco_cd_codreduzido
                                XContaDebito = ""
                                XContaDebitoCC = ResParcela!Contaforn
                            End If
                        Else
                            XValorCredito = CStr(CDbl(XValorDesc) + ResParcela!dist_vl_valor)
                            'XValorCredito = CStr(ResParcela!nofi_vl_valor)
                            If TDBGrid2.Columns("Valor").Value > 0 Then
                                XPcrCredito = ResParcela!cere_cd_estruturado
                                XContaCredito = ResParcela!plco_cd_codreduzido
                                XContaDebito = ""
                                XContaDebitoCC = ResParcela!Contaforn
                            Else
                                XPcrDebito = ResParcela!cere_cd_estruturado
                                XContaDebito = ResParcela!plco_cd_codreduzido
                                XContaCredito = ""
                                XContaCreditoCC = ResParcela!Contaforn
                            End If
                        End If
                        
                        Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito,expc_vl_valordebito)" & _
                            " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorCredito)) & "," & FunNuloVal(FunTrataFloat(XValorDebito)) & ")"
                        Conexao.Execute Sql
                        XValorBanco = CStr((CDbl(XValorBanco) + ((CDbl(XValorDebito) + CDbl(XValorCredito)) - CDbl(XValorDesc))))
                        XTotDebito = XTotDebito + CDbl(XValorDebito)
                        XTotCredito = XTotCredito + CDbl(XValorDebito)
                        XValorDebito = 0
                        XValorCredito = 0
                    End If
                    ResParcela.MoveNext
                Wend
                ResParcela.Close
                
                'FORNECEDOR/CLIENTE
                If Cont = 1 And XValorDesc = "0" Then
                    'ATUALIZAR TABELA COM A CONTA FORNECEDOR/CLIENTE
                    If XContaCreditoCC <> "" Then 'Crédito
                        Sql = "UPDATE ExpContabilidade_Temp SET plco_cd_contaCredito='" & FunNulo(XContaCreditoCC) & "',expc_vl_valorcredito=" & FunNuloVal(FunTrataFloat(XValorBanco)) & " WHERE expc_cd_codigo='" & Format$(XLancamento, "00000") & "'"
                        Conexao.Execute Sql
                    Else 'Débito
                        Sql = "UPDATE ExpContabilidade_Temp SET plco_cd_contaDebito='" & FunNulo(XContaDebitoCC) & "',expc_vl_valordebito=" & FunNuloVal(FunTrataFloat(XValorBanco)) & " WHERE expc_cd_codigo='" & Format$(XLancamento, "00000") & "'"
                        Conexao.Execute Sql
                    End If
                    XContaCreditoCC = ""
                    XContaDebitoCC = ""
                Else
                    'GRAVA REGISTRO COM A CONTA FORNECEDOR/CLIENTE
                    XLancamento = XLancamento + 1
                    If XContaCreditoCC <> "" Then 'Crédito
                        Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valorcredito)" & _
                        " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCreditoCC) & "','" & FunNulo(XContaDebitoCC) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorBanco)) & ")"
                        Conexao.Execute Sql
                    Else 'Débito
                        Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valordebito)" & _
                        " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XData, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCreditoCC) & "','" & FunNulo(XContaDebitoCC) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorBanco)) & ")"
                        Conexao.Execute Sql
                    End If
                End If
            End If
            TDBGrid2.MoveNext
        Wend
    End If
    
'ResumoDoErro:
'    Unload Me
'    Exit Sub
'
'TrataErro:
'    funTrataErros (ComMensagem)
'    Resume ResumoDoErro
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


Sub CarregaVetorGrid(Sql As String, VetorCampos As Variant, Vetor As XArray, Grid As TDBGrid)   'Carrega o vetores
    Dim ResAvaliacao As Object
    Dim Cont As Integer
    Dim x As Integer
    
    'Carrega os valores no vetor
    
    'sql - string sql com a tabela ou consulta para carregar o vetor e o grid
    'VetorCampos - vetor simples com os campos na respectiva ordem do grid
    'Vetor - vetor que será preenchido
    'Grid - grid que será preenchido
    
    SubQOpenRecordset ResAvaliacao, Sql, Estatico

    Grid.Array = Vetor
    If Not (ResAvaliacao.EOF And ResAvaliacao.BOF) Then
        ResAvaliacao.MoveFirst
        Do While Not ResAvaliacao.EOF
            If Vetor.UpperBound(1) <> 0 Or Vetor(0, 0) <> Empty Then
                Vetor.Insert 1, Vetor.UpperBound(1) + 1
            End If
            Cont = Vetor.UpperBound(1)
            For x = 0 To Grid.Columns.Count - 2
                subSetaVal Vetor, Cont, x, FunNulo(ResAvaliacao(VetorCampos(x)))
            Next
            ResAvaliacao.MoveNext
        Loop
        
        With Grid
            .ReBind
        End With
        
    End If
    ResAvaliacao.Close
End Sub

Private Sub CmdConfirmaExp_Click()
    Dim Sql As String
    Dim ResExporta As Object
    Dim Xtexto As String, xregistro As String, XCCDebito As String
    Dim XNumArq As String, XData As String, XCCCredito As String
    Dim XLocalArq As String, xdebito As String, Xvalor As String
    Dim xcredito As String, xcc As String, xdescricao As String

    Sql = "SELECT * FROM ExpContabilidade_Temp"
    SubQOpenRecordset ResExporta, Sql, Estatico

    XNumArq = "ExpCont"
    XLocalArq = App.Path & "\"
    Open XLocalArq + XNumArq + ".txt" For Output As #1
    
    While Not ResExporta.EOF
        
        'RM CONT
        If OptRMCont.Value = True Then
            XData = Format(ResExporta!expc_dt_data, "DDMMYYYY")
            If Not IsNull(ResExporta!plco_cd_contaDebito) Then
                xdebito = Space(20 - Len(ResExporta!plco_cd_contaDebito)) + Trim(ResExporta!plco_cd_contaDebito)
            Else
                xdebito = Space(20)
            End If
            If Not IsNull(ResExporta!plco_cd_contacredito) Then
                xcredito = Space(20 - Len(ResExporta!plco_cd_contacredito)) + Trim(ResExporta!plco_cd_contacredito)
            Else
                xcredito = Space(20)
            End If
            If Not IsNull(ResExporta!cere_cd_pcrCredito) Then
                XCCDebito = Trim(ResExporta!plco_cd_contaDebito) + Space(4)
            Else
                XCCDebito = Space(8)
            End If
            If Not IsNull(ResExporta!cere_cd_pcrCredito) Then
                XCCCredito = Trim(ResExporta!cere_cd_pcrCredito) + Space(4)
            Else
                XCCCredito = Space(8)
            End If
            xdescricao = ResExporta!expc_tx_historico + Space(66)
            Xvalor = Space(18 - Len(ResExporta!expc_vl_valor)) + Trim(ResExporta!expc_vl_valor)
            Xtexto = XData + Space(8) + xdebito + xcredito + Space(32) + Xvalor + Space(8) + xdescricao + Space(3) + XCCCredito
            Print #1, Xtexto
            
        ElseIf OptHercules.Value = True Or OptPC.Value = True Then
            XData = Format(ResExporta!expc_dt_data, "DDMMYY")
            If Not IsNull(ResExporta!plco_cd_contaDebito) And ResExporta!plco_cd_contaDebito <> "" Then
                xdebito = ResExporta!plco_cd_contaDebito
            Else
                xdebito = "0"
            End If
            If Not IsNull(ResExporta!plco_cd_contacredito) And ResExporta!plco_cd_contacredito <> "" Then
                xcredito = ResExporta!plco_cd_contacredito
            Else
                xcredito = "0"
            End If
            If OptPC.Value = True Then
                xdescricao = Mid(ResExporta!expc_tx_historico, 1, 70)
            Else
                xdescricao = ResExporta!expc_tx_historico
            End If
            If Not IsNull(ResExporta!expc_vl_valorcredito) Then
                Xvalor = FunTrataFloat(ResExporta!expc_vl_valorcredito)
            Else
                Xvalor = FunTrataFloat(ResExporta!expc_vl_valordebito)
            End If
            Xtexto = XData + "," + xdebito + "," + xcredito + "," + Xvalor + "," + "0" + "," + Chr(34) + xdescricao + Chr(34)
            Print #1, Xtexto
        Else 'XTDC
            XData = Format(ResExporta!expc_dt_data, "DDMMYY")
            If Not IsNull(ResExporta!plco_cd_contaDebito) And ResExporta!plco_cd_contaDebito <> "" Then
                xdebito = Right(ResExporta!plco_cd_contaDebito, 5)
            Else
                xdebito = "0"
            End If
            If Not IsNull(ResExporta!plco_cd_contacredito) And ResExporta!plco_cd_contacredito <> "" Then
                xcredito = Right(ResExporta!plco_cd_contacredito, 5)
            Else
                xcredito = "0"
            End If
            xdescricao = ResExporta!expc_tx_historico
            'If Not IsNull(ResExporta!expc_vl_valorcredito) Then
            If ResExporta!expc_vl_valorcredito <> 0 Then
                Xvalor = Trim(FunTrataFloat(ResExporta!expc_vl_valorcredito))
            Else
                Xvalor = Trim(FunTrataFloat(ResExporta!expc_vl_valordebito))
            End If
            Xtexto = XData + "," + xdebito + "," + xcredito + "," + Xvalor + "," + "0" + "," + Chr(34) + xdescricao + Chr(34)
            Print #1, Xtexto
        End If
        ResExporta.MoveNext
    Wend
    Close #1
    ResExporta.Close
       
    TDBGrid1.MoveFirst
    While Not TDBGrid1.EOF
        If TDBGrid1.Columns("Exportar").Value = "S" Then
            Sql = "UPDATE Duplicatas " & _
                "SET dupl_tx_exportacontabilidade = 'S' " & _
                "WHERE dupl_cd_duplicata = " & TDBGrid1.Columns("Codigo")
            Conexao.Execute Sql
            TDBGrid1.MoveNext
        End If
    Wend
    
    TDBGrid2.MoveFirst
    While Not TDBGrid2.EOF
        If TDBGrid2.Columns("Exportar").Value = "S" Then
            Sql = "UPDATE NotasFiscais " & _
                "SET nofi_tx_contabil = 'S' " & _
                "WHERE nofi_cd_notafiscal = " & TDBGrid2.Columns("Codigo")
            Conexao.Execute Sql
            TDBGrid2.MoveNext
        End If
    Wend

    PanExportacao.Visible = False
    PanExportacao.Enabled = False
    TDBGrid1.Enabled = True
    MsgBox "Exportação realizada com sucesso!", vbInformation + vbOKOnly, "ATENÇÃO"
    
    Exit Sub
End Sub

Private Sub CmdDistribuicao_Click()
    Dim Vetor3 As New XArray
    Dim Sql As String
    
    If TabExpContabilidade.Tab = 0 Then
        Sql = "SELECT * FROM ConsFINExpContabilidade2 WHERE dupl_cd_duplicata = " & TDBGrid1.Columns("Codigo") & " and empr_cd_empresa = " & PCodEmpresa & ""
    Else
        Sql = "SELECT * FROM ConsFINExpContabilidade2 WHERE dupl_cd_duplicata = " & TDBGrid2.Columns("Codigo") & " and empr_cd_empresa = " & PCodEmpresa & ""
    End If
    subCarregaVetor Sql, Array("cere_cd_estruturado", "codredrecdesp", "distvalor"), Vetor3, TDBGrid3
    PanDistribuicao.Enabled = True
    PanDistribuicao.Left = (TabExpContabilidade.Width - PanDistribuicao.Width) / 2
    PanDistribuicao.Top = ((TabExpContabilidade.Height + PanPeriodo.Height) - PanDistribuicao.Height) / 2
    PanDistribuicao.Visible = True
End Sub

Private Sub CmdExportacao_Click()
    If Not XMovimentou Then
        MsgBox "Houve alterações na seleção dos registros. Efetue nova Movimentação Contábil!", vbCritical, "ATENÇÃO"
        Exit Sub
    End If
    PanExportacao.Visible = True
    PanExportacao.Enabled = True
    PanExportacao.Left = (TabExpContabilidade.Width - PanExportacao.Width) / 2
    PanExportacao.Top = (TabExpContabilidade.Height - PanExportacao.Height) / 2
End Sub

Private Sub CmdMovimentacao_Click()
  Dim Sql As String, XTitulo As String, FiltroPeriodo As String
    
  On erro GoTo TrataErro
  
  TelaExpContabilidade.MousePointer = vbHourglass
  
  Set ExpTexto = New Collection
  If Not TDBGrid1.EOF Then TDBGrid1.MoveFirst
  Do While Not TDBGrid1.EOF
    ExpTexto.Add "N", TDBGrid1.Columns("Codigo")
    TDBGrid1.MoveNext
  Loop
  Set ExpTexto2 = New Collection
  If Not TDBGrid2.EOF Then TDBGrid2.MoveFirst
  Do While Not TDBGrid2.EOF
    ExpTexto2.Add "N", TDBGrid2.Columns("Codigo")
    TDBGrid2.MoveNext
  Loop
  
  If XControle <> "" Then
    Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
    Conexao.Execute Sql
  End If
  XControle = Trim(CStr(Cod_Operador)) + CStr(Date) + CStr(Time())
  
  If XTipoExportacao = "Provisao" Then
    SubGravaProvisao
    XTitulo = "Movimentação Contábil (Base Provisão/Base Caixa)"
  Else
    SubGravaCaixa
    XTitulo = "Movimentação Contábil (Base Caixa)"
  End If
  
  If IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
    FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
  ElseIf IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
    FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
  ElseIf Not IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
    FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "dd/mm/yy")
  Else
    FiltroPeriodo = "Período: Geral"
  End If
  
  'Abre o recordset do relatório
  Set XLA_RsRelatorio = Conexao.Execute("SELECT * FROM ExpContabilidade_Temp")
  
  'Abre o relatório
  FrmVisRelatorios.Caption = "Movimentação Contábil"
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelMovContabil.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa os Relatórios
  XGR_RELATORIO.FormulaFields.GetItemByName("Titulo").Text = Chr(34) + XTitulo + Chr(34)
  XGR_RELATORIO.FormulaFields.GetItemByName("FiltroPeriodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
  TelaExpContabilidade.MousePointer = vbDefault
  
  CmdExportacao.Enabled = True
  XMovimentou = True
  CmdMovimentacao.Enabled = False
  Exit Sub
  
ResumoDoErro:
  Unload Me
  Exit Sub
  
TrataErro:
  funTrataErros (ComMensagem)
  Resume ResumoDoErro
End Sub
Private Sub CmdPesquisar_Click()
Dim Sql As String, Condicao As String, CondicaoProvisao As String
    
    Vetor1.ReDim 0, 0, 0, TDBGrid1.Columns.Count - 1
        
    If XControle <> "" Then
        Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
        Conexao.Execute Sql
    End If
    XControle = Trim(CStr(func_cd_operador)) + CStr(Date) + CStr(Time())

    'Preenche o vetor com os dados da duplicata
    If IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
        Condicao = " and (dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ""
        Condicao = Condicao + " AND dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
        CondicaoProvisao = " and (nofi_dt_entrada >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ""
        CondicaoProvisao = CondicaoProvisao + " AND nofi_dt_entrada <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
    ElseIf IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
        Condicao = " and (dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ")"
        CondicaoProvisao = " and (nofi_dt_entrada >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ")"
    ElseIf Not IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
        Condicao = " and (dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
        CondicaoProvisao = " and (nofi_dt_entrada <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
    End If
    
    'No Grid seram apresentadas as parcelas com os desc/acréscimos,
    'as provisões de descontosNF não serão apresentadas, mas serão exportadas junto à 1ª ou única parcela da duplicata
    'sql = "SELECT *, (Acrescimo+Desconto) as DA FROM ConsExpContabilidade WHERE exportado='N' and dupl_tx_status = 'R' and tido_tx_NEC='0'" & Condicao
    'CarregaVetorGrid sql, Array("dupl_dt_pagrec", "exportado", "dupl_tx_debcred", "focl_tx_fantasia", "tido_tx_descricao", "tido_tx_sigla", "dupl_vl_valor", "DA", "NumDocumento", "DtEntrada", "dupl_dt_vencimento", "dupl_tx_tipopagrec", "dupl_tx_docpagrec", "dupl_cd_duplicata", "dupl_nr_fatura", "dupl_nr_duplicata", "controle", "coco_cd_codigo"), Vetor1, TDBGrid1
    
    'Carrega o grid com Base Caixa
    Sql = "SELECT *, (Acrescimo+Desconto) as DA FROM ConsFINExpContabilidade WHERE (dupl_tx_exportacontabilidade is null) and dupl_tx_status = 'R' and tido_tx_NEC='0' " & Condicao & " ORDER BY dupl_dt_pagrec, dupl_nr_fatura"
    subCarregaDadosNV Adodc1, "ConsFINExpContabilidade", "", _
                            "", Sql

    'Carrega o grid com Base Provisao
    'Sql = "SELECT * FROM ConsFINExpContabProvisao WHERE (nofi_tx_contabil is null) and nofi_tx_status = 'C' and tido_tx_NEC='0' " & CondicaoProvisao & " ORDER BY nofi_dt_entrada,nofi_nr_fatura"
    Sql = "SELECT * FROM ConsFINExpContabProvisao WHERE (nofi_tx_contabil is null) and nofi_tx_status <> 'P' and tido_tx_NEC='0' " & CondicaoProvisao & " ORDER BY nofi_dt_entrada,nofi_nr_fatura"
    subCarregaDadosNV Adodc2, "ConsFINExpContabProvisao", "", _
                            "", Sql
    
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
    TDBGrid2.MoveFirst
    If Not TDBGrid2.EOF And Not TDBGrid2.BOF Then
        While Not TDBGrid2.EOF
            TDBGrid2.Columns("Exportar").Value = "S"
            TDBGrid2.Refresh
            TDBGrid2.MoveNext
        Wend
    End If
    TDBGrid2.MoveFirst
    
    If Vetor1(0, 0) = Empty Then
       CmdSair.Enabled = True
    Else
        TDBGrid1.MoveFirst
        Do While Not TDBGrid1.EOF
           TDBGrid1.Columns("Exportar").Value = "S"
           TDBGrid1.MoveNext
        Loop
    End If
    
    'TDBGrid1.SetFocus
    TDBGrid1.Refresh
    
    filtra_especial = True
    
    If Vetor1(0, 0) <> Empty Then
        HabilitaBotoes
        TDBGrid1.MoveFirst
    End If
        
'    TelaValoresGlobais "G"
'    PrimeiraVez = True
    
    CarregouGrid = True
    XMovimentou = False
    CmdMovimentacao.Enabled = True
End Sub

Private Sub CmdSair_Click()
    If XControle <> "" Then
        Sql = "DELETE FROM ExpContabilidade_Temp WHERE expc_cd_controle = '" & XControle & "'"
        Conexao.Execute Sql
    End If
    Unload Me
End Sub





Private Sub CmdSairExp_Click()
    PanExportacao.Visible = False
    PanExportacao.Enabled = False
    TDBGrid1.Enabled = True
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


Private Sub Command2_Click()
    PanDistribuicao.Enabled = False
    PanDistribuicao.Visible = False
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
    Set Formulario = TelaExpContabilidade
    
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
    
    Set Formulario = TelaExpContabilidade
    
    Call AjustaTela
    
    subManutencaoJanelasAtivas "I", "TelaExpContabilidade"
                    
    XExportou = True
End Sub

Private Sub Form_Unload(Cancel As Integer)
   subManutencaoJanelasAtivas "R", "TelaExpContabilidade"
   Unload Me
End Sub

Private Sub TDBGrid2_AfterColUpdate(ByVal ColIndex As Integer)
    If ColIndex = 13 Then
        If TDBGrid1.Columns(13).Value = "S" Then
            TDBGrid1.Columns(13).Value = "N"
        Else
            TDBGrid1.Columns(13).Value = "S"
        End If
    End If
End Sub

