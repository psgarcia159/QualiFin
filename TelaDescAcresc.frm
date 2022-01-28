VERSION 5.00
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form TelaDescAcresc 
   Caption         =   "Desconto/Acréscimo da Duplicata"
   ClientHeight    =   5025
   ClientLeft      =   90
   ClientTop       =   1035
   ClientWidth     =   9540
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   5025
   ScaleWidth      =   9540
   Begin MSAdodcLib.Adodc DatDescAcresc 
      Height          =   345
      Left            =   7785
      Top             =   4665
      Visible         =   0   'False
      Width           =   1785
      _ExtentX        =   3149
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
      Enabled         =   0
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "DatDescAcresc"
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
   Begin Threed.SSFrame FraGridDescAcresc 
      Height          =   4365
      Left            =   75
      TabIndex        =   0
      Top             =   105
      Width           =   9300
      _Version        =   65536
      _ExtentX        =   16404
      _ExtentY        =   7699
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ShadowStyle     =   1
      Begin Threed.SSPanel PanDescAcresc 
         Height          =   1680
         Left            =   645
         TabIndex        =   4
         Top             =   1230
         Visible         =   0   'False
         Width           =   6855
         _Version        =   65536
         _ExtentX        =   12091
         _ExtentY        =   2963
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
         Begin VB.TextBox TxtTaxa 
            Enabled         =   0   'False
            Height          =   315
            Left            =   1185
            TabIndex        =   6
            Top             =   705
            Width           =   1050
         End
         Begin VB.TextBox TxtValor 
            Height          =   315
            Left            =   3345
            TabIndex        =   7
            Top             =   705
            Width           =   1050
         End
         Begin VB.CommandButton CmdSairDesconto 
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
            Left            =   5535
            TabIndex        =   9
            Top             =   1200
            Width           =   1140
         End
         Begin VB.CommandButton CmdConfirmaDesconto 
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
            Left            =   4320
            TabIndex        =   8
            Top             =   1200
            Width           =   1140
         End
         Begin MSDataListLib.DataCombo CboDescAcresc 
            Bindings        =   "TelaDescAcresc.frx":0000
            Height          =   330
            Left            =   1200
            TabIndex        =   5
            Top             =   240
            Width           =   5505
            _ExtentX        =   9710
            _ExtentY        =   582
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "deac_cd_descacresc"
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
            Height          =   225
            Left            =   615
            TabIndex        =   15
            Top             =   750
            Width           =   540
         End
         Begin VB.Label LblValor 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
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
            Height          =   225
            Left            =   2775
            TabIndex        =   14
            Top             =   735
            Width           =   540
         End
         Begin VB.Label LblDescricao 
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
            Height          =   225
            Left            =   210
            TabIndex        =   13
            Top             =   285
            Width           =   945
         End
      End
      Begin VB.CommandButton CmdInserir 
         Caption         =   "&Inserir"
         Height          =   315
         Left            =   8085
         TabIndex        =   1
         Top             =   225
         Width           =   990
      End
      Begin VB.CommandButton CmdAlterar 
         Caption         =   "&Alterar"
         Height          =   315
         Left            =   8085
         TabIndex        =   2
         Top             =   630
         Width           =   990
      End
      Begin VB.CommandButton CmdExcluir 
         Caption         =   "&Excluir"
         Height          =   315
         Left            =   8085
         TabIndex        =   3
         Top             =   1035
         Width           =   990
      End
      Begin TrueDBGrid70.TDBGrid TDBGrid1 
         Height          =   3960
         Left            =   210
         TabIndex        =   12
         Top             =   240
         Width           =   7680
         _ExtentX        =   13547
         _ExtentY        =   6985
         _LayoutType     =   4
         _RowHeight      =   12
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Codigo"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).ValueItems(0)._DefaultItem=   0
         Columns(1).ValueItems(0).Value=   ""
         Columns(1).ValueItems(0).Value.vt=   8
         Columns(1).ValueItems(0).DisplayValue=   ""
         Columns(1).ValueItems(0).DisplayValue.vt=   8
         Columns(1).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(1).ValueItems.Count=   1
         Columns(1).Caption=   "Descrição"
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Valor"
         Columns(2).DataField=   ""
         Columns(2).NumberFormat=   "Standard"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Tipo"
         Columns(3).DataField=   ""
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   4
         Splits(0)._UserFlags=   0
         Splits(0).Locked=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   503
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=4"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=65808"
         Splits(0)._ColumnProps(6)=   "Column(0).Visible=0"
         Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(8)=   "Column(0)._MinWidth=32"
         Splits(0)._ColumnProps(9)=   "Column(1).Width=7567"
         Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=7488"
         Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(13)=   "Column(1)._ColStyle=74000"
         Splits(0)._ColumnProps(14)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(15)=   "Column(1)._MinWidth=70364288"
         Splits(0)._ColumnProps(16)=   "Column(2).Width=2858"
         Splits(0)._ColumnProps(17)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(18)=   "Column(2)._WidthInPix=2778"
         Splits(0)._ColumnProps(19)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(20)=   "Column(2)._ColStyle=65808"
         Splits(0)._ColumnProps(21)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(22)=   "Column(2)._MinWidth=1129262647"
         Splits(0)._ColumnProps(23)=   "Column(3).Width=2778"
         Splits(0)._ColumnProps(24)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(25)=   "Column(3)._WidthInPix=2699"
         Splits(0)._ColumnProps(26)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(27)=   "Column(3)._ColStyle=65808"
         Splits(0)._ColumnProps(28)=   "Column(3).Order=4"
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
         _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=128,.bold=0,.fontsize=825,.italic=0"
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
         _StyleDefs(18)  =   "Splits(0).Style:id=43,.parent=1"
         _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
         _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
         _StyleDefs(21)  =   "Splits(0).FooterStyle:id=45,.parent=3"
         _StyleDefs(22)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
         _StyleDefs(23)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
         _StyleDefs(24)  =   "Splits(0).EditorStyle:id=47,.parent=7"
         _StyleDefs(25)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
         _StyleDefs(26)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
         _StyleDefs(27)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=28,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=44"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=45"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=47"
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=32,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(35)  =   ":id=32,.locked=-1"
         _StyleDefs(36)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=44"
         _StyleDefs(37)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=45"
         _StyleDefs(38)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=47"
         _StyleDefs(39)  =   "Splits(0).Columns(2).Style:id=58,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(40)  =   "Splits(0).Columns(2).HeadingStyle:id=55,.parent=44"
         _StyleDefs(41)  =   "Splits(0).Columns(2).FooterStyle:id=56,.parent=45"
         _StyleDefs(42)  =   "Splits(0).Columns(2).EditorStyle:id=57,.parent=47"
         _StyleDefs(43)  =   "Splits(0).Columns(3).Style:id=62,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(44)  =   "Splits(0).Columns(3).HeadingStyle:id=59,.parent=44"
         _StyleDefs(45)  =   "Splits(0).Columns(3).FooterStyle:id=60,.parent=45"
         _StyleDefs(46)  =   "Splits(0).Columns(3).EditorStyle:id=61,.parent=47"
         _StyleDefs(47)  =   "Named:id=33:Normal"
         _StyleDefs(48)  =   ":id=33,.parent=0"
         _StyleDefs(49)  =   "Named:id=34:Heading"
         _StyleDefs(50)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(51)  =   ":id=34,.wraptext=-1"
         _StyleDefs(52)  =   "Named:id=35:Footing"
         _StyleDefs(53)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(54)  =   "Named:id=36:Selected"
         _StyleDefs(55)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(56)  =   "Named:id=37:Caption"
         _StyleDefs(57)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(58)  =   "Named:id=38:HighlightRow"
         _StyleDefs(59)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(60)  =   "Named:id=39:EvenRow"
         _StyleDefs(61)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(62)  =   "Named:id=40:OddRow"
         _StyleDefs(63)  =   ":id=40,.parent=33"
         _StyleDefs(64)  =   "Named:id=41:RecordSelector"
         _StyleDefs(65)  =   ":id=41,.parent=34"
         _StyleDefs(66)  =   "Named:id=42:FilterBar"
         _StyleDefs(67)  =   ":id=42,.parent=33"
      End
   End
   Begin Threed.SSCommand CmdGravar 
      Height          =   330
      Left            =   2580
      TabIndex        =   10
      Top             =   4650
      Width           =   1365
      _Version        =   65536
      _ExtentX        =   2413
      _ExtentY        =   593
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
   End
   Begin Threed.SSCommand CmdSair 
      Height          =   330
      Left            =   5040
      TabIndex        =   11
      Top             =   4650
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
End
Attribute VB_Name = "TelaDescAcresc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim XInsereDescAcresc As String
Dim Vetor1 As New XArrayDB
Dim xcod As String
Dim xcont As Integer

Private Sub subDesabilitaBotoes()
    'Objetivo: Desabilita os Botões da Tela
     CmdAlterar.Enabled = False
     CmdExcluir.Enabled = False
End Sub

Sub subPreparaCampos()
    'Limpa os campos do painel
    CboDescAcresc.Text = ""
    TxtTaxa.Text = ""
    TxtValor.Text = ""
End Sub

Private Sub CboDescAcresc_LostFocus()
    If Not IsNull(CboDescAcresc.SelectedItem) Then
        DatDescAcresc.Recordset.Bookmark = CboDescAcresc.SelectedItem
        If Not IsNull(DatDescAcresc.Recordset.Fields("deac_vl_taxa")) Then
            TxtTaxa.Text = Format$((DatDescAcresc.Recordset.Fields("deac_vl_taxa") / 100), "percent")
            TxtValor.Text = Format$(((TelaDuplicatas.Adodc1.Recordset.Fields("valor") * DatDescAcresc.Recordset.Fields("deac_vl_taxa")) / 100), "standard")
        End If
    End If
End Sub

Private Sub CmdAlterar_Click()
 
    PanDescAcresc.Tag = "A"
    PanDescAcresc.Top = 1230
    PanDescAcresc.Left = 645
    PanDescAcresc.Visible = True
    PanDescAcresc.Enabled = True
    
    CmdAlterar.Enabled = True
    CmdExcluir.Enabled = False
    
    'Preenche os campos do painel
    CboDescAcresc.BoundText = TDBGrid1.Columns("codigo")
    xcod = CboDescAcresc.BoundText
    DatDescAcresc.Recordset.Bookmark = CboDescAcresc.SelectedItem
    If Not IsNull(DatDescAcresc.Recordset.Fields("deac_vl_taxa")) Then
        TxtTaxa.Text = DatDescAcresc.Recordset.Fields("deac_vl_taxa")
    End If
    TxtValor.Text = Format$(TDBGrid1.Columns("valor"), "standard")
End Sub

Private Sub CmdConfirmaDesconto_Click()
    Dim XTipo As String
    Dim xdescricao As String
    Dim XLO_DESCONTO As Object
    Dim XLT_SQL As String
    
    If FunObrigatorioCBO(CboDescAcresc, "O Desconto/Acréscimo é Obrigatório!") Then
        CboDescAcresc.SetFocus
        Exit Sub
    End If
    If FunObrigatorioTXT(TxtValor, "O Valor é Obrigatório!") Then
        TxtValor.SetFocus
        Exit Sub
    End If
    
    DatDescAcresc.Recordset.Bookmark = CboDescAcresc.SelectedItem
    xdescricao = DatDescAcresc.Recordset.Fields("deac_tx_descricao")
    If DatDescAcresc.Recordset.Fields("deac_tx_tipo") = "A" Then
        XTipo = "Acréscimo"
    Else
        XTipo = "Desconto"
    End If
    
    '*******Verificar se o Desconto/Acréscimo possui conta contábil***********
    XLT_SQL = "SELECT plco_cd_conta FROM plcDescontosAcrescimos " & _
            " WHERE deac_cd_descacresc = " & CboDescAcresc.BoundText & "" & _
            " AND empr_cd_empresa = " & PCodEmpresa & ""
    SubQOpenRecordset XLO_DESCONTO, XLT_SQL, Estatico
    If Not XLO_DESCONTO.EOF Then
        If IsNull(XLO_DESCONTO!plco_cd_conta) Or XLO_DESCONTO!plco_cd_conta = "" Then
            MsgBox "O Desconto/Acréscimo não possui conta contábil.", vbCritical, "ATENÇÃO!"
            Exit Sub
        End If
    Else
        MsgBox "O Desconto/Acréscimo não possui conta contábil.", vbCritical, "ATENÇÃO!"
        Exit Sub
    End If
    XLO_DESCONTO.Close
    '*************************************************************************
    
    If (xcod = CboDescAcresc.BoundText) Then
        If PanDescAcresc.Tag = "I" Then
            subInsereRegistroVetor Array(CboDescAcresc.BoundText, xdescricao, TxtValor.Text, XTipo), Vetor1, TDBGrid1
            
            '****************REGISTRA LOG DA OPERAÇÃO***********************
            ReDim XGM_MATRIZLOG(4, 2) As Variant
            XGM_MATRIZLOG(0, 0) = "Código"
            XGM_MATRIZLOG(0, 1) = CboDescAcresc.BoundText
            XGM_MATRIZLOG(1, 0) = "Descrição" 'Número do processo de pagamento: identificação da duplicata.
            XGM_MATRIZLOG(1, 1) = xdescricao
            XGM_MATRIZLOG(2, 0) = "Valor" 'Campo fatura da duplicata.
            XGM_MATRIZLOG(2, 1) = TxtValor.Text
            XGM_MATRIZLOG(3, 0) = "Tipo" 'Campo fatura da duplicata.
            XGM_MATRIZLOG(3, 1) = XTipo
            Call subRegistraLog("TelaDuplicatas", "1", funCriaDescricaoLog(XGM_MATRIZLOG, CADASTRAR, Imposto))
            '****************FIM***********************
        ElseIf PanDescAcresc.Tag = "A" Then
        
            '****************REGISTRA LOG DA OPERAÇÃO***********************
            ReDim XGM_MATRIZLOG(4, 2) As Variant
            XGM_MATRIZLOG(0, 0) = "Código"
            XGM_MATRIZLOG(0, 1) = TDBGrid1.Columns("codigo").Text
            XGM_MATRIZLOG(0, 2) = CboDescAcresc.BoundText
            XGM_MATRIZLOG(1, 0) = "Descrição" 'Número do processo de pagamento: identificação da duplicata.
            XGM_MATRIZLOG(1, 1) = TDBGrid1.Columns("Descrição").Text
            XGM_MATRIZLOG(1, 2) = xdescricao
            XGM_MATRIZLOG(2, 0) = "Valor" 'Campo fatura da duplicata.
            XGM_MATRIZLOG(2, 1) = TDBGrid1.Columns("Valor").Text
            XGM_MATRIZLOG(2, 2) = TxtValor.Text
            XGM_MATRIZLOG(3, 0) = "Tipo" 'Campo fatura da duplicata.
            XGM_MATRIZLOG(3, 1) = TDBGrid1.Columns("tipo").Text
            XGM_MATRIZLOG(3, 2) = XTipo
            Call subRegistraLog("TelaDuplicatas", "1", funCriaDescricaoLog(XGM_MATRIZLOG, ALTERAR, Imposto))
             '****************FIM***********************
            
            TDBGrid1.Columns("codigo").Text = CboDescAcresc.BoundText
            TDBGrid1.Columns("Descrição").Text = xdescricao
            TDBGrid1.Columns("Valor").Text = TxtValor.Text
            TDBGrid1.Columns("tipo").Text = XTipo
            TDBGrid1.Update
        End If
    Else
        If funExisteChave(1, Array(0), Array(CboDescAcresc.BoundText), Vetor1, TDBGrid1) Then
            MsgBox "Esse desconto/acréscimo já foi cadastrado!", vbCritical, "ATENÇÃO!"
            If PanDescAcresc.Tag = "I" Then
              TxtValor.SetFocus
              CmdInserir_Click
            ElseIf PanDescAcresc.Tag = "A" Then
                CboDescAcresc.SetFocus
                Exit Sub
            End If
        Else
            If PanDescAcresc.Tag = "I" Then
                subInsereRegistroVetor Array(CboDescAcresc.BoundText, xdescricao, TxtValor.Text, XTipo), Vetor1, TDBGrid1
                 
                '****************REGISTRA LOG DA OPERAÇÃO***********************
                ReDim XGM_MATRIZLOG(4, 2) As Variant
                XGM_MATRIZLOG(0, 0) = "Código"
                XGM_MATRIZLOG(0, 1) = CboDescAcresc.BoundText
                XGM_MATRIZLOG(1, 0) = "Descrição" 'Número do processo de pagamento: identificação da duplicata.
                XGM_MATRIZLOG(1, 1) = xdescricao
                XGM_MATRIZLOG(2, 0) = "Valor" 'Campo fatura da duplicata.
                XGM_MATRIZLOG(2, 1) = TxtValor.Text
                XGM_MATRIZLOG(3, 0) = "Tipo" 'Campo fatura da duplicata.
                XGM_MATRIZLOG(3, 1) = XTipo
                Call subRegistraLog("TelaDuplicatas", "1", funCriaDescricaoLog(XGM_MATRIZLOG, CADASTRAR, Imposto))
                '****************FIM***********************
            ElseIf PanDescAcresc.Tag = "A" Then
                    
                '****************REGISTRA LOG DA OPERAÇÃO***********************
                ReDim XGM_MATRIZLOG(4, 2) As Variant
                XGM_MATRIZLOG(0, 0) = "Código"
                XGM_MATRIZLOG(0, 1) = TDBGrid1.Columns("codigo").Text
                XGM_MATRIZLOG(0, 2) = CboDescAcresc.BoundText
                XGM_MATRIZLOG(1, 0) = "Descrição" 'Número do processo de pagamento: identificação da duplicata.
                XGM_MATRIZLOG(1, 1) = TDBGrid1.Columns("Descrição").Text
                XGM_MATRIZLOG(1, 2) = xdescricao
                XGM_MATRIZLOG(2, 0) = "Valor" 'Campo fatura da duplicata.
                XGM_MATRIZLOG(2, 1) = TDBGrid1.Columns("Valor").Text
                XGM_MATRIZLOG(2, 2) = TxtValor.Text
                XGM_MATRIZLOG(3, 0) = "Tipo" 'Campo fatura da duplicata.
                XGM_MATRIZLOG(3, 1) = TDBGrid1.Columns("tipo").Text
                XGM_MATRIZLOG(3, 2) = XTipo
                Call subRegistraLog("TelaDuplicatas", "1", funCriaDescricaoLog(XGM_MATRIZLOG, ALTERAR, Imposto))
                 '****************FIM***********************
                
                TDBGrid1.Columns("codigo").Text = CboDescAcresc.BoundText
                TDBGrid1.Columns("Descrição").Text = xdescricao
                TDBGrid1.Columns("Valor").Text = TxtValor.Text
                TDBGrid1.Columns("tipo").Text = XTipo
                TDBGrid1.Update
            End If
        End If
    End If
            
    PanDescAcresc.Visible = False
    PanDescAcresc.Enabled = False
    
    If Vetor1(0, 0) <> Empty Then
       subHabilitaBotoes
    Else
        CmdInserir.Enabled = True
    End If
    
    TDBGrid1.Enabled = True

End Sub

Private Sub CmdExcluir_Click()
   Dim Houve_Erro As Integer

   Houve_Erro = False
       
   subDesabilitaBotoes
   TDBGrid1.Enabled = False
   If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
      subRemoveRegistroVetor Vetor1, TDBGrid1
      If Vetor1(0, 0) <> Empty Then
        subHabilitaBotoes
      Else
        CmdInserir.Enabled = True
      End If
      TDBGrid1.Enabled = True
   Else
       subHabilitaBotoes
       TDBGrid1.Enabled = True
   End If
   Exit Sub
    
RotuloErro:
    Houve_Erro = True
    funTrataErros (ComMensagem)
    Resume Next
End Sub
    
Private Sub cmdGravar_Click()
    On Error GoTo TrataErro
    
    If XInsereDescAcresc = "A" Then
        Conexao.Execute "DELETE from DuplDescAcresc WHERE dupl_cd_duplicata = " & Chave
    End If
    If Vetor1(0, 0) <> Empty Then
        subGravaVetor "DuplDescAcresc", "deac_cd_descacresc,dude_vl_descacresc,dupl_cd_duplicata", Array("N", "N", "N"), 2, Array(0, 2), "" & Chave & "", Vetor1, TDBGrid1
    End If

    Unload Me
    Exit Sub

ResumoDoErro:
    Unload Me
    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Resume ResumoDoErro
End Sub

Private Sub CmdInserir_Click()
    
    On Error GoTo TrataErro
       
    Call subPreparaCampos
    
    PanDescAcresc.Tag = "I"
    PanDescAcresc.Top = 1230
    PanDescAcresc.Left = 645
    PanDescAcresc.Visible = True
    PanDescAcresc.Enabled = True
    
    CmdAlterar.Enabled = True
    CmdExcluir.Enabled = False
    xcod = ""
    
    Exit Sub
    
Exit Sub
ResumoDoErro:
    Unload Me
    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Conexao.Rollback
    Resume ResumoDoErro

End Sub

Private Sub CmdSair_Click()
    Unload Me
    TelaDuplicatas.TDBGrid1.Enabled = True
    TelaDuplicatas.PanBotoes.Enabled = True
End Sub


Private Sub CmdSairDesconto_Click()
    PanDescAcresc.Visible = False
    PanDescAcresc.Enabled = False
       
    TDBGrid1.Enabled = True
    
    If Vetor1(0, 0) <> Empty Then
       subHabilitaBotoes
    Else
       CmdInserir.Enabled = True
    End If

End Sub

Private Sub Form_Activate()
    Set Formulario = TelaDescAcresc
    
    TelaDescAcresc.Caption = "Desconto/Acréscimo da Duplicata Nº " & UCase(TelaDuplicatas.Adodc1.Recordset.Fields("parcela"))
    
End Sub
Private Sub subHabilitaBotoes()

    'Objetivo: Habilita os Botões da Tela
     CmdAlterar.Enabled = True
     CmdExcluir.Enabled = True
    
End Sub

Private Sub Form_Load()
    Dim Sql As String
    
    'subCarregaDados Adodc1, "ConsFINDescAcresc", "deac_tx_descricao", "", "SELECT * FROM ConsFINDescAcresc WHERE dupl_cd_duplicata = " & Chave
    'subConectarControleDados DatDescAcresc, "SELECT * FROM DescontosAcrescimos ORDER BY deac_cd_descacresc", Estatico
    
    subConectarControleDadosNV DatDescAcresc, "SELECT * FROM ConsFINDACombo ORDER BY deac_tx_tipo", Estatico
    
    Sql = "SELECT * FROM ConsFINDescAcresc WHERE dupl_cd_duplicata = " & Chave
    subCarregaVetor Sql, Array("deac_cd_descacresc", "deac_tx_descricao", "dude_vl_descacresc", "TipoDescAcresc"), Vetor1, TDBGrid1
    
    'Se o pagamento já tiver sido realizado, permite apenas visualizar os descontos/acréscimos
    If Vetor1(0, 0) = Empty Or Not IsNull(TelaDuplicatas.Adodc1.Recordset.Fields("dupl_dt_pagrec")) Then
        subDesabilitaBotoes
        XInsereDescAcresc = "I"
        If Not IsNull(TelaDuplicatas.Adodc1.Recordset.Fields("dupl_dt_pagrec")) Then
            CmdInserir.Enabled = False
        End If
    Else
        XInsereDescAcresc = "A"
        subHabilitaBotoes
    End If
    
End Sub


Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaDescAcresc"
End Sub

Private Sub txtValor_KeyPress(KeyAscii As Integer)
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 8 And KeyAscii <> 44 Then
        KeyAscii = 13
    End If
End Sub


Private Sub txtValor_LostFocus()
    If TxtValor.Text <> "" Then
        TxtValor.Text = Format$(TxtValor.Text, "Standard")
    End If
End Sub


