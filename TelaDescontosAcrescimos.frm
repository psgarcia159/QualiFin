VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form TelaDescontosAcrescimos 
   Caption         =   "Tabela de Descontos/Acréscimos sobre Duplicatas"
   ClientHeight    =   4545
   ClientLeft      =   60
   ClientTop       =   1245
   ClientWidth     =   8910
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   4545
   ScaleWidth      =   8910
   WindowState     =   2  'Maximized
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   8400
      Top             =   2520
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin Threed.SSPanel PanDesconto 
      Height          =   2460
      Left            =   120
      TabIndex        =   8
      Top             =   840
      Visible         =   0   'False
      Width           =   8580
      _Version        =   65536
      _ExtentX        =   15134
      _ExtentY        =   4339
      _StockProps     =   15
      Caption         =   " Cadastro de Descontos/Acréscimos"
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
      Begin VB.Frame FraStatus 
         BackColor       =   &H00E0E0E0&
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
         Height          =   525
         Left            =   4320
         TabIndex        =   25
         Top             =   405
         Width           =   2295
         Begin VB.OptionButton OptAtivo 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Ativo"
            Height          =   255
            Left            =   120
            TabIndex        =   27
            Top             =   195
            Value           =   -1  'True
            Width           =   750
         End
         Begin VB.OptionButton OptInativo 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Inativo"
            Height          =   255
            Left            =   1320
            TabIndex        =   26
            Top             =   195
            Width           =   855
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Tipo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   315
         TabIndex        =   20
         Top             =   405
         Width           =   3810
         Begin VB.OptionButton OptTipo 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Acréscimo"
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
            Index           =   0
            Left            =   825
            TabIndex        =   9
            Top             =   195
            Value           =   -1  'True
            Width           =   1215
         End
         Begin VB.OptionButton OptTipo 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Desconto"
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
            Index           =   1
            Left            =   2265
            TabIndex        =   10
            Top             =   195
            Width           =   1215
         End
      End
      Begin VB.CommandButton CmdCancelar 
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
         Height          =   375
         Left            =   7485
         TabIndex        =   16
         Top             =   1950
         Width           =   975
      End
      Begin VB.CommandButton CmdConfirmar 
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
         Height          =   375
         Left            =   6420
         TabIndex        =   15
         Top             =   1950
         Width           =   975
      End
      Begin VB.TextBox TxtTaxa 
         Height          =   330
         Left            =   7380
         MaxLength       =   5
         TabIndex        =   12
         Top             =   1050
         Width           =   870
      End
      Begin VB.TextBox TxtDescricao 
         Height          =   330
         Left            =   1425
         MaxLength       =   30
         TabIndex        =   11
         Top             =   1050
         Width           =   5295
      End
      Begin MSDataListLib.DataCombo cboPlanoContas 
         Bindings        =   "TelaDescontosAcrescimos.frx":0000
         Height          =   330
         Left            =   2325
         TabIndex        =   14
         Top             =   1470
         Width           =   6045
         _ExtentX        =   10663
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
      Begin MSMask.MaskEdBox MskConta 
         Height          =   330
         Left            =   1425
         TabIndex        =   13
         Top             =   1470
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         PromptChar      =   " "
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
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
         Height          =   255
         Index           =   0
         Left            =   75
         TabIndex        =   19
         Top             =   1515
         Width           =   1350
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Taxa:"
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
         Index           =   3
         Left            =   6825
         TabIndex        =   18
         Top             =   1095
         Width           =   525
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Descrição:"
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
         Index           =   1
         Left            =   420
         TabIndex        =   17
         Top             =   1110
         Width           =   990
      End
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaDescontosAcrescimos.frx":0017
      Height          =   3690
      Left            =   60
      TabIndex        =   21
      Top             =   0
      Width           =   8745
      _ExtentX        =   15425
      _ExtentY        =   6509
      _LayoutType     =   4
      _RowHeight      =   25
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Descrição"
      Columns(0).DataField=   "deac_tx_descricao"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   16
      Columns(1)._MaxComboItems=   5
      Columns(1).ValueItems(0)._DefaultItem=   0
      Columns(1).ValueItems(0).Value=   "A"
      Columns(1).ValueItems(0).Value.vt=   8
      Columns(1).ValueItems(0).DisplayValue=   "Acréscimo"
      Columns(1).ValueItems(0).DisplayValue.vt=   8
      Columns(1).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(1).ValueItems(1)._DefaultItem=   0
      Columns(1).ValueItems(1).Value=   "D"
      Columns(1).ValueItems(1).Value.vt=   8
      Columns(1).ValueItems(1).DisplayValue=   "Desconto"
      Columns(1).ValueItems(1).DisplayValue.vt=   8
      Columns(1).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(1).ValueItems.Count=   2
      Columns(1).Caption=   "Tipo"
      Columns(1).DataField=   "deac_tx_tipo"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Taxa (%)"
      Columns(2).DataField=   "deac_vl_taxa"
      Columns(2).NumberFormat=   "Standard"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Conta Contábil"
      Columns(3).DataField=   "plco_tx_DescContabil"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Status"
      Columns(4).DataField=   "deac_tx_status"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   5
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=5"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=7805"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=7726"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=528"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).AllowFocus=0"
      Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(9)=   "Column(1).Width=2619"
      Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=2540"
      Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(13)=   "Column(1)._ColStyle=528"
      Splits(0)._ColumnProps(14)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(15)=   "Column(1).AllowFocus=0"
      Splits(0)._ColumnProps(16)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(17)=   "Column(1)._MinWidth=80505852"
      Splits(0)._ColumnProps(18)=   "Column(2).Width=1693"
      Splits(0)._ColumnProps(19)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(20)=   "Column(2)._WidthInPix=1614"
      Splits(0)._ColumnProps(21)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(22)=   "Column(2)._ColStyle=530"
      Splits(0)._ColumnProps(23)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(24)=   "Column(2).AllowFocus=0"
      Splits(0)._ColumnProps(25)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(26)=   "Column(3).Width=2884"
      Splits(0)._ColumnProps(27)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(28)=   "Column(3)._WidthInPix=2805"
      Splits(0)._ColumnProps(29)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(30)=   "Column(3)._ColStyle=528"
      Splits(0)._ColumnProps(31)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(32)=   "Column(3).AllowFocus=0"
      Splits(0)._ColumnProps(33)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(34)=   "Column(4).Width=2725"
      Splits(0)._ColumnProps(35)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(36)=   "Column(4)._WidthInPix=2646"
      Splits(0)._ColumnProps(37)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(38)=   "Column(4)._ColStyle=20"
      Splits(0)._ColumnProps(39)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(40)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(41)=   "Column(4)._MinWidth=87663776"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   3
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
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33"
      _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=-1,.fontsize=825,.italic=0"
      _StyleDefs(9)   =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(10)  =   ":id=2,.fontname=MS Sans Serif"
      _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=35"
      _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
      _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(18)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(19)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
      _StyleDefs(20)  =   "Splits(0).Style:id=13,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
      _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
      _StyleDefs(23)  =   "Splits(0).FooterStyle:id=15,.parent=3"
      _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
      _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
      _StyleDefs(26)  =   "Splits(0).EditorStyle:id=17,.parent=7"
      _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
      _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
      _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
      _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
      _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.alignment=0"
      _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14,.alignment=2"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=32,.parent=13,.alignment=0"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14,.alignment=2"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=46,.parent=13,.alignment=1"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14,.alignment=2"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=50,.parent=13,.alignment=0"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=14,.alignment=2"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=54,.parent=13"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=51,.parent=14"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=52,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=53,.parent=17"
      _StyleDefs(52)  =   "Named:id=33:Normal"
      _StyleDefs(53)  =   ":id=33,.parent=0"
      _StyleDefs(54)  =   "Named:id=34:Heading"
      _StyleDefs(55)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(56)  =   ":id=34,.wraptext=-1"
      _StyleDefs(57)  =   "Named:id=35:Footing"
      _StyleDefs(58)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(59)  =   "Named:id=36:Selected"
      _StyleDefs(60)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(61)  =   "Named:id=37:Caption"
      _StyleDefs(62)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(63)  =   "Named:id=38:HighlightRow"
      _StyleDefs(64)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(65)  =   "Named:id=39:EvenRow"
      _StyleDefs(66)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(67)  =   "Named:id=40:OddRow"
      _StyleDefs(68)  =   ":id=40,.parent=33"
      _StyleDefs(69)  =   "Named:id=41:RecordSelector"
      _StyleDefs(70)  =   ":id=41,.parent=34"
      _StyleDefs(71)  =   "Named:id=42:FilterBar"
      _StyleDefs(72)  =   ":id=42,.parent=33"
   End
   Begin MSAdodcLib.Adodc DatConta 
      Height          =   330
      Left            =   6540
      Top             =   3315
      Visible         =   0   'False
      Width           =   1965
      _ExtentX        =   3466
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
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   345
      Left            =   4260
      Top             =   3315
      Visible         =   0   'False
      Width           =   1965
      _ExtentX        =   3466
      _ExtentY        =   609
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   2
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
   Begin Threed.SSPanel PanBotoes 
      Height          =   360
      Left            =   120
      TabIndex        =   0
      Top             =   4125
      Width           =   8640
      _Version        =   65536
      _ExtentX        =   15240
      _ExtentY        =   635
      _StockProps     =   15
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelOuter      =   0
      Begin VB.CommandButton cmdExport 
         Height          =   330
         Left            =   8160
         Picture         =   "TelaDescontosAcrescimos.frx":002C
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   0
         Width           =   375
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
         Left            =   7080
         TabIndex        =   7
         Top             =   15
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
         Left            =   6015
         TabIndex        =   6
         Top             =   15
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
         Left            =   4920
         TabIndex        =   5
         Top             =   15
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
         Left            =   3810
         TabIndex        =   4
         Top             =   15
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
         Left            =   2700
         TabIndex        =   3
         Top             =   15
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
         Left            =   495
         TabIndex        =   1
         Top             =   15
         Width           =   975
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
         Left            =   1605
         TabIndex        =   2
         Top             =   15
         Width           =   975
      End
   End
   Begin MSDataListLib.DataCombo cboLocalizar 
      Bindings        =   "TelaDescontosAcrescimos.frx":01DB
      Height          =   315
      Left            =   2760
      TabIndex        =   22
      Top             =   3750
      Width           =   5160
      _ExtentX        =   9102
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "deac_tx_descricao"
      BoundColumn     =   "deac_cd_descacresc"
      Text            =   ""
   End
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      Caption         =   "Localizar Descrição:"
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   0
      TabIndex        =   23
      Top             =   3780
      Width           =   2670
   End
End
Attribute VB_Name = "TelaDescontosAcrescimos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'*****************************************************************************************
'Variaveis que guardarão valores específicos de cada formulário
Dim PrimeiraVez As Boolean
Dim ERRLOOP As ADODB.Error
Dim STRERROR As String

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

Sub subTelaValoresGlobais(GuardaOUPegaValores As String)
    Dim Count As Integer, Count2 As Integer
    If GuardaOUPegaValores = "G" Then 'Guardando variáveis de definição da tela
        FRM_ContFil = ContFil
        FRM_Ordem = Ordem
        FRM_Campos_Obrig = Campos_Obrig
        FRM_TipoVar = TipoVar
        FRM_FiltroOrig = FiltroOrig
        FRM_FiltroAtual = FiltroAtual
        FRM_filtra_especial = filtra_especial
        FRM_Tem_Filtro = Tem_Filtro
        FRM_ConTelaOrdem = ConTelaOrdem
        FRM_Quantid = Quantid
        FRM_Filtrou = Filtrou
        FRM_BarraFerramentasPressionada = BarraFerramentasPressionada
        FRM_VariasVezes = VariasVezes
        FRM_XInserir = XInserir
        FRM_XOrigem = XOrigem
        FRM_SQLAtivo = SQLAtivo
        
        ReDim FRM_Filtros(UBound(Filtros, 1), UBound(Filtros, 2))
        ReDim FRM_Ordens(UBound(Ordens, 1)) As Integer
        
        For Count = LBound(Filtros, 1) To UBound(Filtros, 1)
            For Count2 = LBound(Filtros, 2) To UBound(Filtros, 2)
                FRM_Filtros(Count, Count2) = Filtros(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(Ordens) To UBound(Ordens)
            FRM_Ordens(Count) = Ordens(Count)
        Next Count
    ElseIf GuardaOUPegaValores = "P" Then  'Regravando os valores relativos a tela atual variáveis de definição da tela
        ContFil = FRM_ContFil
        Ordem = FRM_Ordem
        Campos_Obrig = FRM_Campos_Obrig
        TipoVar = FRM_TipoVar
        FiltroOrig = FRM_FiltroOrig
        FiltroAtual = FRM_FiltroAtual
        filtra_especial = FRM_filtra_especial
        Tem_Filtro = FRM_Tem_Filtro
        ConTelaOrdem = FRM_ConTelaOrdem
        Quantid = FRM_Quantid
        Filtrou = FRM_Filtrou
        BarraFerramentasPressionada = FRM_BarraFerramentasPressionada
        VariasVezes = FRM_VariasVezes
        XInserir = FRM_XInserir
        XOrigem = FRM_XOrigem
        SQLAtivo = FRM_SQLAtivo

        ReDim Filtros(UBound(FRM_Filtros, 1), UBound(FRM_Filtros, 2))
        ReDim Ordens(UBound(FRM_Ordens, 1))
        
        For Count = LBound(FRM_Filtros, 1) To UBound(FRM_Filtros, 1)
            For Count2 = LBound(FRM_Filtros, 2) To UBound(FRM_Filtros, 2)
                Filtros(Count, Count2) = FRM_Filtros(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(FRM_Ordens) To UBound(FRM_Ordens)
            Ordens(Count) = FRM_Ordens(Count)
        Next Count
    End If
End Sub

Private Sub subDesabilitaBotoes()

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

Sub subPrepararInsercao()
    
    Mskconta.Mask = ""
    Mskconta.Text = ""
    CboPlanoContas.BoundText = ""
    
    OptTipo(0).Value = True
    
    TxtDescricao.Text = ""
    TxtTaxa.Text = ""
End Sub

Private Sub Adodc1_Error(ByVal ErrorNumber As Long, Description As String, ByVal Scode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, fCancelDisplay As Boolean)
    Select Case funTrataErros(ComMensagem)
        Case ErrChaveDuplicada
            fCancelDisplay = False
        Case ErrRegistroExcluido
            fCancelDisplay = False
            Adodc1.Refresh
            CmdInserir.Caption = "&Inserir"
            CmdExcluir.Caption = "&Excluir"
            subDesabilitaBotoes
        Case ErrExclusaoRelacionamento
            fCancelDisplay = False
    End Select
End Sub

Private Sub Botao_Fil_Click()
    Dim Fil As Integer
    subDesabilitaBotoes
    
    Set Formulario = TelaDescontosAcrescimos
    subTelaValoresGlobais "P"
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    subTelaValoresGlobais "G"

    If Filtrou = True Then
        Fil = ContFil
        'Adodc1.Refresh TesteSubrecarregadadosNV
        subContaReg Adodc1
        subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
        ContFil = Fil
    End If
    
    subDesabilitaBotoes
    
    If FunTabelaVazia(Adodc1) Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False
       CmdOrdem.Enabled = False
       CmdImprimir.Enabled = False
    End If
    
    TDBGrid1.SetFocus

End Sub

Private Sub Botao_Fil_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Mostra os filtros ativos da tabela"
End Sub

Private Sub cboPlanoContas_Change()
    If CboPlanoContas.Text <> "" Then
        DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
        If DatConta.Recordset.Fields("plco_tx_tipo") <> "A" Then
            MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a um Desconto/Acréscimo.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPlanoContas.BoundText = Mskconta.Text
            CboPlanoContas.SetFocus
            Exit Sub
        End If
        Mskconta.Text = CboPlanoContas.BoundText
    End If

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
    
    TDBGrid1.ExportToDelimitedFile tmpFile, , ";"
 
    Close tmpFile
    
    'Now use this to add the Headers (to a new file)
    Open tmpFile For Input As #1
    Open outFile For Output As #2
 
    'Write Headers
    For i = 0 To TDBGrid1.Columns.Count - 1
         If i = 0 And TDBGrid1.Columns(i).Visible Then
             sLine = Chr(34) & TDBGrid1.Columns(i).Caption & Chr(34)
         ElseIf TDBGrid1.Columns(i).Visible Then
             sLine = sLine & ";" & Chr(34) & TDBGrid1.Columns(i).Caption & Chr(34)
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
    
    MsgBox "Total exportado: " & Adodc1.Recordset.RecordCount & " registros", vbInformation, "Informação"
End Sub

Private Sub CmdImprimir_Click()
    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem de Descontos/Acréscimos sobre Duplicatas")
End Sub

Private Sub CmdAlterar_Click()
    If Not FunVerifica_Permissao("TelaDescontosAcrescimos", "3") Then
        Exit Sub
    End If
    
    PanBotoes.Enabled = False
    PanDesconto.Visible = True
    PanDesconto.Enabled = True
    PanDesconto.Caption = " Alteração de Desconto/Acréscimo"
    PanDesconto.Top = (TDBGrid1.Height - PanDesconto.Height) / 2
    PanDesconto.Left = (TDBGrid1.Width - PanDesconto.Width) / 2
    PanDesconto.Tag = Adodc1.Recordset.Fields("deac_cd_descacresc")
    subDesabilitaBotoes
    TDBGrid1.Enabled = False
    If Adodc1.Recordset.Fields("deac_tx_tipo") = "A" Then
        OptTipo(0).Value = True
        OptTipo(0).SetFocus
    Else
        OptTipo(1).Value = True
        OptTipo(1).SetFocus
    End If
    
    If Not IsNull(Adodc1.Recordset.Fields("plco_cd_codreduzido")) Then
        Mskconta.Text = Adodc1.Recordset.Fields("plco_cd_codreduzido")
        mskConta_LostFocus
    Else
        Mskconta.Text = ""
        CboPlanoContas.Text = ""
    End If
    
    TxtDescricao.Text = Adodc1.Recordset.Fields("deac_tx_descricao")

    If TxtDescricao.Text = "Multa por Atraso - Fornecedor" _
        Or TxtDescricao.Text = "Multa por Atraso - Cliente" _
        Or TxtDescricao.Text = "Juros por Atraso - Fornecedor" _
        Or TxtDescricao.Text = "Juros por Atraso - Cliente" _
        Or TxtDescricao.Text = "Outros - Fornecedor" _
        Or TxtDescricao.Text = "Outros - Cliente" _
        Or TxtDescricao.Text = "Descontos - Fornecedor" _
        Or TxtDescricao.Text = "Descontos - Cliente" _
        Or TxtDescricao.Text = "Seguro - Cliente" _
        Or TxtDescricao.Text = "Deságio - Cliente" Then
    
        TxtDescricao.Enabled = False
    End If
    
    TxtTaxa.Text = FunNulo(Adodc1.Recordset.Fields("deac_vl_taxa"))
    
'    'Status - Ativo e Inativo - Daniel Coelho 08/04/2011
'    If Adodc1.Recordset.Fields("deac_tx_status") = "Ativo" Then
'        OptAtivo.Value = True
'    ElseIf Adodc1.Recordset.Fields("deac_tx_status") = "Inativo" Then
'         OptInativo.Value = True
'    End If
'    'Fim
        
End Sub

Private Sub CmdCancelar_Click()
    PanBotoes.Enabled = True
    PanDesconto.Visible = False
    subDesabilitaBotoes
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
End Sub

Private Sub CmdConfirmar_Click()
    Dim Sql As String
    Dim XTipo As String
    Dim XConta As String
    Dim Chave As Integer, XCodEmpresa As Integer
    Dim ResFormulario As Object, ResPadrao As Object
    Dim XStatus As String
    
    If funChecarCampos Then Exit Sub
    On Error GoTo MostraErro
    
    'Função para verificar preenchimento dos campos obrigatórios
    
    If OptTipo(0).Value Then
        XTipo = "A"
    Else
        XTipo = "D"
    End If
    
    'Status - Ativo e Inativo - Daniel Coelho 07/04/2011
    If OptAtivo Then
        XStatus = "A"
    Else
        XStatus = "I"
    End If
    'Fim
        
    Conexao.BeginTrans
    If PanDesconto.Tag = "I" Then
        'sql = "INSERT INTO DescontosAcrescimos (plco_cd_conta, deac_tx_tipo, deac_tx_descricao, deac_vl_taxa) " & _
              "VALUES ('" & MskConta.Text & "','" & Xtipo & "','" & TxtDescricao.Text & "'," & xTaxa & ")"
        'Conexao.Execute sql
         
        'Abre o banco de Dados
        SubQOpenRecordset ResFormulario, "SELECT * FROM DescontosAcrescimos WHERE deac_cd_descacresc = -1", Dinamico
        ResFormulario.AddNew
    Else    'Alteração
        SubQOpenRecordset ResFormulario, "SELECT * FROM DescontosAcrescimos WHERE deac_cd_descacresc = " & PanDesconto.Tag, Dinamico
    End If
    
    ResFormulario!deac_tx_tipo = XTipo
    ResFormulario!deac_tx_descricao = TxtDescricao.Text
    ResFormulario!deac_vl_taxa = TxtTaxa.Text
    ResFormulario!desc_tx_status = XStatus
    ResFormulario.Update

    Chave = ResFormulario!deac_cd_descacresc
    
    ResFormulario.Close

    DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
    XConta = DatConta.Recordset.Fields("plco_cd_conta")

    If PanDesconto.Tag = "I" Then
        Sql = "INSERT INTO PlCDescontosAcrescimos (plco_cd_conta, deac_cd_descacresc,empr_cd_empresa) " & _
              "VALUES ('" & XConta & "'," & Chave & ", " & PCodEmpresa & ")"
        Conexao.Execute Sql
    
        'Prepara o novo Desconto/acrescimo para ser acessado por todas as empresas
        'Copia tabela de relacionamento PlCCustoFornCli atualizando os códigos para a nova empresa
        SubQOpenRecordset ResPadrao, "SELECT * FROM Empresas where empr_cd_empresa <>" & PCodEmpresa, Estatico
                    
        While Not ResPadrao.EOF
            XCodEmpresa = ResPadrao!empr_cd_empresa
            
            Sql = "INSERT INTO PlCDescontosAcrescimos(deac_cd_descacresc, empr_cd_empresa) " & _
                  "VALUES (" & Chave & "," & XCodEmpresa & ")"
            
                    Conexao.Execute Sql
                    ResPadrao.MoveNext
        Wend
        ResPadrao.Close
        
        MdiPrincipal.BarraStatus.Panels(3).Text = CStr((Adodc1.Recordset.RecordCount + 1)) + "/" + CStr((Adodc1.Recordset.RecordCount + 1))
    Else
        SubQOpenRecordset ResFormulario, "SELECT * FROM PlCDescontosAcrescimos WHERE empr_cd_empresa = " & PCodEmpresa & " and deac_cd_DescAcresc = " & Chave, Dinamico
        
        If Not ResFormulario.EOF Then
            ResFormulario!plco_cd_conta = XConta
            ResFormulario.Update
        Else
            Sql = "INSERT INTO PlCDescontosAcrescimos (plco_cd_conta, deac_cd_descacresc,empr_cd_empresa) " & _
                  "VALUES ('" & XConta & "'," & Chave & ", " & PCodEmpresa & ")"
            Conexao.Execute Sql
        End If
        ResFormulario.Close
    End If
    

'      'Alteração

    Conexao.CommitTrans
    
    PanDesconto.Visible = False
    PanBotoes.Enabled = True
    subDesabilitaBotoes
    
    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    'Adodc1.Refresh  TesteSubrecarregadadosNV
    TDBGrid1.Enabled = True
    If PanDesconto.Tag <> "I" Then
        'subLocalizaData Adodc1, "deac_cd_descacresc", CLng(PanDesconto.Tag)
        cboLocalizar.BoundText = PanDesconto.Tag
        If Not IsNull(cboLocalizar.SelectedItem) Then
            Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
        End If
    End If
    
    TDBGrid1.SetFocus
    Exit Sub
    
MostraErro:

   ' Enumera a coleção de erros e apresenta
   ' as propriedades de cada erro ocorrido
   For Each ERRLOOP In Conexao.Errors
      STRERROR = "Error #" & ERRLOOP.Number & vbCr & _
         "   " & ERRLOOP.Description & vbCr & _
         "   (Source: " & ERRLOOP.Source & ")" & vbCr & _
         "   (SQL State: " & ERRLOOP.SQLState & ")" & vbCr & _
         "   (NativeError: " & ERRLOOP.NativeError & ")" & vbCr

   MsgBox STRERROR, vbCritical + vbOKOnly, "ATENÇÃO !!!"
   Next

   Resume Next
    
    
'--------------------------
    Dim CodigoDocumento As Variant
    
    CodigoDocumento = Chave
    If funChecarCampos Then Exit Sub
    
    Mskconta.PromptInclude = True
    Adodc1.Recordset.Fields("plco_cd_conta") = Mskconta.Text
    Mskconta.PromptInclude = False
    
    If OptTipo(0).Value Then
        Adodc1.Recordset.Fields("deac_tx_tipo") = "A"
    Else
        Adodc1.Recordset.Fields("deac_tx_tipo") = "D"
    End If
    
    Adodc1.Recordset.Fields("deac_tx_descricao") = TxtDescricao.Text
    
    If TxtTaxa.Text <> "" Then
        Adodc1.Recordset.Fields("deac_vl_taxa") = CDbl(TxtTaxa.Text)
    Else
        Adodc1.Recordset.Fields("deac_vl_taxa") = Null
    End If
    
    Adodc1.Recordset.Update
    subConectarControleDadosNV Adodc1, FRM_FiltroAtual, "Estatico"
    Adodc1.Refresh
    
    If XInserir = "A" Then
        'subLocalizaData Adodc1, "deac_cd_descacresc", CodigoDocumento
        cboLocalizar.BoundText = PanDesconto.Tag
        If Not IsNull(cboLocalizar.SelectedItem) Then
            Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
        End If
    End If
    
    PanBotoes.Enabled = True
    PanDesconto.Visible = False
    PanDesconto.Enabled = False
    subDesabilitaBotoes
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
End Sub
Function funChecarCampos() As Boolean
    funChecarCampos = True
    
    If FunObrigatorioTXT(TxtDescricao, "Descrição é Obrigatória") Then Exit Function
    If FunObrigatorioTXT(TxtTaxa, "A taxa é Obrigatória") Then Exit Function
    If FunObrigatorioMSK(Mskconta, "Conta Contábil é Obrigatória") Then Exit Function
    
    funChecarCampos = False
End Function


Private Sub CmdImprimir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Imprime os dados da tabela"
End Sub
Private Sub CmdSair_Click()
    MdiPrincipal.BarraStatus.Panels(3).Text = ""
    MdiPrincipal.BarraStatus.Panels(1).Text = ""
    'MdiPrincipal.MousePointer = vbDefault
    Unload Me
End Sub

Private Sub CmdSair_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Retorna à tela principal"
End Sub
Private Sub CmdOrdem_Click()
    
    subDesabilitaBotoes
    Set Formulario = TelaDescontosAcrescimos
    subTelaValoresGlobais "P"
    TelaOrdem.Show 1
    subTelaValoresGlobais "G"
    subDesabilitaBotoes
    TDBGrid1.SetFocus
    
End Sub

Private Sub CmdOrdem_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Ordena os registros atuais da tabela"
End Sub

Private Sub CmdExcluir_Click()
    
   Dim opcao As Integer
   Dim Houve_Erro As Integer
   Dim ResReg As Object
   Dim Sql As String

    If Not FunVerifica_Permissao("TelaDescontosAcrescimos", "4") Then
        Exit Sub
    End If

    Houve_Erro = False
    
    subDesabilitaBotoes
    
    'Se o Desc/Acresc for = a um dos tipos abaixo não pode ser excluido pois é tipo fixo
    If TxtDescricao.Text = "Multa por Atraso - Fornecedor" _
        Or TxtDescricao.Text = "Multa por Atraso - Cliente" _
        Or TxtDescricao.Text = "Juros por Atraso - Fornecedor" _
        Or TxtDescricao.Text = "Juros por Atraso - Cliente" _
        Or TxtDescricao.Text = "Outros - Fornecedor" _
        Or TxtDescricao.Text = "Outros - Cliente" _
        Or TxtDescricao.Text = "Descontos - Fornecedor" _
        Or TxtDescricao.Text = "Descontos - Cliente" _
        Or TxtDescricao.Text = "Seguro - Cliente" _
        Or TxtDescricao.Text = "Deságio - Cliente" Then

        MsgBox "Esse Desconto/Acréscimo é definido pelo sistema e não pode ser excluído.", vbCritical + vbOKOnly, "ATENÇÃO"
        Exit Sub
    End If
    
    opcao = MsgBox("Confirma Remoção do Registro ?", 273, "CUIDADO")
        
    If opcao = 1 Then  'Confirma exclusão
       On Error GoTo RotuloErro
       Conexao.BeginTrans
       
       'Verificar se possui duplicatas
       SubQOpenRecordset ResReg, "SELECT * FROM dupldescacresc WHERE deac_cd_descacresc =" & Adodc1.Recordset.Fields("deac_cd_descacresc"), Estatico
       If Not ResReg.EOF Then
            MsgBox "O Desconto/Acréscimo não pode ser excluído, pois existem Duplicatas relacionadas a ele.", vbCritical + vbOKOnly, "ATENÇÃO"
            Exit Sub
       End If
       ResReg.Close
       
       'Verificar se existe DescontosAcrescimos para outra empresa
        SubQOpenRecordset ResReg, "SELECT * FROM ConsFINPlCDescAcresc WHERE deac_cd_descacresc =" & Adodc1.Recordset.Fields("deac_cd_descacresc") & " and empr_cd_empresa <>" & PCodEmpresa, Estatico
        If Not ResReg.EOF Then
            'Se exitir apaga os registros da tabela de relacionamento PlCDescontosAcrecimos, mas não apaga o registo da tabela DescontosAcrescimos
            'Conexao.Execute "DELETE FROM PlCDescontosAcrescimos WHERE deac_cd_descacresc =" & Adodc1.Recordset.Fields("deac_cd_descacresc") & " and empr_cd_empresa =" & PCodEmpresa
            'MsgBox "Apenas a Conta Contábil foi excluída, pois o Desconto/Acréscimo está sendo utilizado por outra empresa.", vbCritical + vbOKOnly, "ATENÇÃO"
            
            Dim XConta As String
    
            XConta = ""

            Sql = "UPDATE PlCDescontosAcrescimos " & _
                    "SET plco_cd_Conta = '" & FunNulo(XConta) & "'" & _
                    " WHERE deac_cd_descacresc =" & Adodc1.Recordset.Fields("deac_cd_descacresc") & " and empr_cd_empresa =" & PCodEmpresa
            Conexao.Execute Sql
        
            'MsgBox "Apenas a Conta Contábil foi excluída, pois o Desconto/Acréscimo está sendo utilizado por outra empresa.", vbCritical + vbOKOnly, "ATENÇÃO"
            opcao = MsgBox("Apenas a Conta Contábil foi excluída, pois o Desconto/Acréscimo está sendo utilizado por outra empresa. Deseja excluir, permanentemente, o Desconto/Acréscimo ?", 273, "CUIDADO")
            If opcao = 1 Then  'Confirma exclusão
                Conexao.Execute "DELETE FROM PlCDescontosAcrescimos WHERE deac_cd_descacresc =" & Adodc1.Recordset.Fields("deac_cd_descacresc")
                Conexao.Execute "DELETE FROM DescontosAcrescimos WHERE deac_cd_descacresc =" & Adodc1.Recordset.Fields("deac_cd_descacresc")
            End If
        Else
            'Se não existir apaga os registros da tabela de relacionamento PlCDescontosAcrecimos e apaga o registo da tabela DescontosAcrescimos
            Conexao.Execute "DELETE FROM PlCDescontosAcrescimos WHERE deac_cd_descacresc =" & Adodc1.Recordset.Fields("deac_cd_descacresc")
            Conexao.Execute "DELETE FROM DescontosAcrescimos WHERE deac_cd_descacresc =" & Adodc1.Recordset.Fields("deac_cd_descacresc")
        End If
        ResReg.Close
        
       'Adodc1.Recordset.Delete
       Conexao.CommitTrans
       If Houve_Erro = False Then
          subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
          'Adodc1.Refresh  TesteSubrecarregadadosNV
          'DataGrid1.Refresh
          'Quantid = Quantid - 1
          'MdiPrincipal.BarraStatus.Panels(3).Text = Str(Quantid) + "/" + Str(Quantid)
          MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
          If ContFil <> 0 Then
             subContaReg Adodc1
          End If
       End If
       
       subDesabilitaBotoes
       
       If FunTabelaVazia(Adodc1) = True Then
          CmdAlterar.Enabled = False
          CmdExcluir.Enabled = False
          CmdImprimir.Enabled = False
          CmdOrdem.Enabled = False
       End If
       
    Else
       subDesabilitaBotoes
    End If

    
    TDBGrid1.AllowAddNew = False
    TDBGrid1.SetFocus
    TDBGrid1.Col = 0
    
    Exit Sub
    
RotuloErro:
    Houve_Erro = True
    funTrataErros (ComMensagem)
    Resume Next
End Sub

Private Sub CmdExcluir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    If CmdInserir.Caption = "&Gravar" Then
       MdiPrincipal.BarraStatus.Panels(1).Text = "Cancela as novas informações"
    Else
       MdiPrincipal.BarraStatus.Panels(1).Text = "Remove da tabela o registro selecionado"
    End If
End Sub

Private Sub CmdInserir_Click()
    If Not FunVerifica_Permissao("TelaDescontosAcrescimos", "2") Then
        Exit Sub
    End If
    TxtDescricao.Enabled = True
    PanBotoes.Enabled = False
    PanDesconto.Visible = True
    PanDesconto.Enabled = True
    PanDesconto.Caption = " Inserção de Desconto/Acréscimo"
    PanDesconto.Top = (TDBGrid1.Height - PanDesconto.Height) / 2
    PanDesconto.Left = (TDBGrid1.Width - PanDesconto.Width) / 2
    PanDesconto.Tag = "I"
    subPrepararInsercao
    OptTipo(0).SetFocus
    subDesabilitaBotoes
    TDBGrid1.Enabled = False
End Sub
Private Sub CmdInserir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    If CmdInserir.Caption = "&Gravar" Then
       MdiPrincipal.BarraStatus.Panels(1).Text = "Grava na tabela as novas informações"
    Else
       MdiPrincipal.BarraStatus.Panels(1).Text = "Insere um novo registro na tabela"
    End If
End Sub



Private Sub TDBGrid1_DblClick()
    If Adodc1.Recordset.RecordCount <> 0 Then
         CmdAlterar_Click
    End If
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    cboLocalizar.Text = ""
    If Button = 2 Then  'Verifica se o botão da direita foi pressionado
        Set Formulario = TelaDescontosAcrescimos
        subTelaValoresGlobais "P"
        FunExecutaFiltro Adodc1, Formulario, x
        subTelaValoresGlobais "G"
    End If
    
    subDesabilitaBotoes
    
    If FunTabelaVazia(Adodc1) = True Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False 'Desabilita o botão Excluir
       CmdImprimir.Enabled = False
       CmdOrdem.Enabled = False
    End If
End Sub


Private Sub Form_Activate()
    Set Formulario = TelaDescontosAcrescimos

    If Not PrimeiraVez Then
        subTelaValoresGlobais "P"
    End If
    
    PrimeiraVez = False
    
    MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
End Sub

Private Sub Form_Load()
    Set Formulario = TelaDescontosAcrescimos
    
    Call subAjustaTelaLoc
    
    subManutencaoJanelasAtivas "I", "TelaDescontosAcrescimos"
    
    'Associa um banco de dados à tabela
    'subCarregaDados Adodc1, "", "deac_cd_descacresc", _
                            "", "Select DescontosAcrescimos.*, planocontas.plco_tx_desccontabil from DescontosAcrescimos LEFT JOIN PlanoContas on DescontosAcrescimos.plco_cd_conta = planocontas.plco_cd_conta"
    subCarregaDadosNV Adodc1, "", "deac_cd_descacresc", "", "Select * from ConsFINPlCDescAcresc WHERE (empr_cd_empresa = " & PCodEmpresa & " or empr_cd_empresa is null)"
    'Inicializar Controle de Dados do GrdConta
    
    subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
    
    subDesabilitaBotoes
    
    filtra_especial = True
    
    subTelaValoresGlobais "G"
    PrimeiraVez = True
    
    If FunTabelaVazia(Adodc1) Then
        CmdAlterar.Enabled = False
        CmdExcluir.Enabled = False
        CmdImprimir.Enabled = False
        CmdOrdem.Enabled = False
    End If

End Sub

Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "U", "TelaDescontosAcrescimos"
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




Private Sub TxtTaxa_KeyPress(KeyAscii As Integer)
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub TxtTaxa_LostFocus()
    If IsNumeric(TxtTaxa.Text) Then
        TxtTaxa.Text = Format$(Trim(TxtTaxa.Text), "##,##0.00")
    Else
        TxtTaxa.Text = ""
    End If
End Sub


