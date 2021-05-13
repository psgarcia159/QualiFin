VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmDistribuicaoTarifas 
   Caption         =   "Distribuição de Tarifas sobre o Faturamento"
   ClientHeight    =   8235
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10230
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8235
   ScaleWidth      =   10230
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDistribuir 
      Caption         =   "&Distribuir"
      Height          =   495
      Left            =   7320
      TabIndex        =   6
      Top             =   7560
      Width           =   1335
   End
   Begin VB.CommandButton cmdSair 
      Caption         =   "&Sair"
      Height          =   495
      Left            =   8760
      TabIndex        =   5
      Top             =   7560
      Width           =   1335
   End
   Begin MSAdodcLib.Adodc adoDistribuicaoTarifas 
      Height          =   375
      Left            =   240
      Top             =   10440
      Visible         =   0   'False
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   661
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
      Caption         =   ""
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
   Begin TrueOleDBGrid70.TDBGrid tdbgDistribuicaoTarifas 
      Bindings        =   "FrmDistribuicaoTarifas.frx":0000
      Height          =   5295
      Left            =   120
      TabIndex        =   4
      Top             =   1200
      Width           =   9975
      _ExtentX        =   17595
      _ExtentY        =   9340
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Centro Resultado"
      Columns(0).DataField=   "cere_tx_Descricao"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Código Estruturado"
      Columns(1).DataField=   "cere_cd_Estruturado"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Faturamento"
      Columns(2).DataField=   "Faturamento"
      Columns(2).NumberFormat=   "Standard"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Percentual"
      Columns(3).DataField=   "Distribuicao"
      Columns(3).NumberFormat=   "Standard"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   4
      Splits(0)._UserFlags=   0
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).DividerColor=   13160660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=4"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=8811"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=8731"
      Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=512"
      Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(6)=   "Column(0)._MinWidth=33"
      Splits(0)._ColumnProps(7)=   "Column(1).Width=2725"
      Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=2646"
      Splits(0)._ColumnProps(10)=   "Column(1)._ColStyle=513"
      Splits(0)._ColumnProps(11)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(12)=   "Column(2).Width=2725"
      Splits(0)._ColumnProps(13)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(14)=   "Column(2)._WidthInPix=2646"
      Splits(0)._ColumnProps(15)=   "Column(2)._ColStyle=514"
      Splits(0)._ColumnProps(16)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(17)=   "Column(3).Width=2725"
      Splits(0)._ColumnProps(18)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(19)=   "Column(3)._WidthInPix=2646"
      Splits(0)._ColumnProps(20)=   "Column(3)._ColStyle=514"
      Splits(0)._ColumnProps(21)=   "Column(3).Order=4"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      DefColWidth     =   0
      HeadLines       =   1
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      MultiSelect     =   0
      DeadAreaBackColor=   13160660
      RowDividerColor =   13160660
      RowSubDividerColor=   13160660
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
      _StyleDefs(18)  =   "Splits(0).Style:id=13,.parent=1"
      _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
      _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
      _StyleDefs(21)  =   "Splits(0).FooterStyle:id=15,.parent=3"
      _StyleDefs(22)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
      _StyleDefs(23)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
      _StyleDefs(24)  =   "Splits(0).EditorStyle:id=17,.parent=7"
      _StyleDefs(25)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
      _StyleDefs(26)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
      _StyleDefs(27)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
      _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
      _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
      _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.alignment=0"
      _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14,.alignment=2"
      _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=32,.parent=13,.alignment=2"
      _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14,.alignment=2"
      _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
      _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
      _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=46,.parent=13,.alignment=1"
      _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14,.alignment=2"
      _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
      _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
      _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=50,.parent=13,.alignment=1"
      _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=14,.alignment=2"
      _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=15"
      _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=17"
      _StyleDefs(46)  =   "Named:id=33:Normal"
      _StyleDefs(47)  =   ":id=33,.parent=0"
      _StyleDefs(48)  =   "Named:id=34:Heading"
      _StyleDefs(49)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(50)  =   ":id=34,.wraptext=-1"
      _StyleDefs(51)  =   "Named:id=35:Footing"
      _StyleDefs(52)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(53)  =   "Named:id=36:Selected"
      _StyleDefs(54)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(55)  =   "Named:id=37:Caption"
      _StyleDefs(56)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(57)  =   "Named:id=38:HighlightRow"
      _StyleDefs(58)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(59)  =   "Named:id=39:EvenRow"
      _StyleDefs(60)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(61)  =   "Named:id=40:OddRow"
      _StyleDefs(62)  =   ":id=40,.parent=33"
      _StyleDefs(63)  =   "Named:id=41:RecordSelector"
      _StyleDefs(64)  =   ":id=41,.parent=34"
      _StyleDefs(65)  =   "Named:id=42:FilterBar"
      _StyleDefs(66)  =   ":id=42,.parent=33"
   End
   Begin VB.CommandButton cmdPesquisar 
      Caption         =   "&Pesquisar"
      Height          =   495
      Left            =   2160
      TabIndex        =   3
      Top             =   600
      Width           =   1335
   End
   Begin VB.Frame FraPeriodo 
      Caption         =   "Período"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   120
      TabIndex        =   0
      Top             =   360
      Width           =   1890
      Begin MSComCtl2.DTPicker dtpPeriodo 
         Height          =   315
         Left            =   660
         TabIndex        =   1
         Top             =   300
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MM/yyyy"
         Format          =   125304835
         CurrentDate     =   40742.7886342593
      End
      Begin VB.Label LblMes 
         Alignment       =   1  'Right Justify
         Caption         =   "Mês:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   2
         Top             =   345
         Width           =   495
      End
   End
   Begin MSMask.MaskEdBox Mskconta 
      Height          =   315
      Left            =   1560
      TabIndex        =   11
      Top             =   7080
      Width           =   855
      _ExtentX        =   1508
      _ExtentY        =   556
      _Version        =   393216
      PromptInclude   =   0   'False
      MaxLength       =   7
      PromptChar      =   "_"
   End
   Begin MSDataListLib.DataCombo CboPlanoContas 
      Bindings        =   "FrmDistribuicaoTarifas.frx":0025
      Height          =   330
      Left            =   2520
      TabIndex        =   12
      Top             =   7080
      Width           =   7100
      _ExtentX        =   12515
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
   Begin Threed.SSCommand CmdLimparCC 
      Height          =   330
      Left            =   9740
      TabIndex        =   13
      Top             =   7080
      Width           =   360
      _Version        =   65536
      _ExtentX        =   635
      _ExtentY        =   582
      _StockProps     =   78
      MouseIcon       =   "FrmDistribuicaoTarifas.frx":003C
      Picture         =   "FrmDistribuicaoTarifas.frx":048E
   End
   Begin MSAdodcLib.Adodc adoConta 
      Height          =   330
      Left            =   2520
      Top             =   7680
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
      Caption         =   ""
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
   Begin VB.Label LblConta 
      Alignment       =   1  'Right Justify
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
      Height          =   195
      Left            =   70
      TabIndex        =   14
      Top             =   7125
      Width           =   1365
   End
   Begin VB.Label lblPercentual 
      Caption         =   "0%"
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
      Left            =   9120
      TabIndex        =   10
      Top             =   6720
      Width           =   975
   End
   Begin VB.Label Label2 
      Caption         =   "Percentual:"
      Height          =   255
      Left            =   8205
      TabIndex        =   9
      Top             =   6720
      Width           =   855
   End
   Begin VB.Label lblFaturamentoTotal 
      Caption         =   "0,00"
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
      Left            =   6240
      TabIndex        =   8
      Top             =   6720
      Width           =   1935
   End
   Begin VB.Label Label1 
      Caption         =   "Faturamento Total:"
      Height          =   255
      Left            =   4800
      TabIndex        =   7
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "FrmDistribuicaoTarifas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdDistribuir_Click()
     Dim ResExiste As New ADODB.Recordset
    
    If tdbgDistribuicaoTarifas.ApproxCount = 0 Then
        MsgBox "Não há registros a serem distribuídos.", vbInformation + vbOKOnly, "INFORMAÇÃO"
        Exit Sub
    End If
    
    If CboPlanoContas.Text = "" Then
        MsgBox "É obrigatório informar uma Conta Contábil.", vbInformation + vbOKOnly, "INFORMAÇÃO"
        Exit Sub
    End If
    
    SubQOpenRecordset ResExiste, "SELECT count(cere_cd_Pcr) as Registros FROM ComposicaoCriteriosDistribuicao WHERE crdi_cd_criteriodistribuicao = " & TelaCRDistribuicao.Adodc1.Recordset.Fields("crdi_cd_criteriodistribuicao") & "", "Dinamico"
    If (ResExiste!Registros > 0) Then
        MsgBox "Já existem registros de distribuição para o critério " & TelaCRDistribuicao.Adodc1.Recordset.Fields("crdi_tx_descricao") & ".", vbInformation + vbOKOnly, "INFORMAÇÃO"
        ResExiste.Close
        Exit Sub
    End If
    ResExiste.Close
    
    adoDistribuicaoTarifas.Recordset.MoveFirst
    Conexao.BeginTrans
    While Not adoDistribuicaoTarifas.Recordset.EOF
        
        XGT_SQL = "INSERT INTO ComposicaoCriteriosDistribuicao (crdi_cd_criteriodistribuicao, cere_cd_Pcr, " & _
                  "plco_cd_Conta, cocd_vl_percentual) " & _
                  "VALUES (" & Str(TelaCRDistribuicao.Adodc1.Recordset.Fields("crdi_cd_criteriodistribuicao")) & _
                  ",'" & adoDistribuicaoTarifas.Recordset.Fields("cere_cd_Pcr") & "','" & adoConta.Recordset.Fields("plco_cd_conta") & "', " & FunTrataFloat(Format(adoDistribuicaoTarifas.Recordset.Fields("Distribuicao"), "##,##0.00")) & ")"
        Conexao.Execute XGT_SQL
        adoDistribuicaoTarifas.Recordset.MoveNext
        
    Wend
     
    Conexao.CommitTrans
    
    subCarregaDadosNV TelaCRComposicao.Adodc1, "", "cocd_vl_percentual", "", "SELECT CentroResultados.cere_cd_Estruturado,CentroResultados.cere_tx_Descricao, PlanoContas.plco_cd_CodReduzido,PlanoContas.plco_tx_DescContabil, ComposicaoCriteriosDistribuicao.cocd_vl_percentual, ComposicaoCriteriosDistribuicao.cere_cd_Pcr, ComposicaoCriteriosDistribuicao.plco_cd_Conta " & _
        " FROM ComposicaoCriteriosDistribuicao JOIN CentroResultados ON (ComposicaoCriteriosDistribuicao.cere_cd_Pcr = CentroResultados.cere_cd_Pcr) JOIN PlanoContas ON (ComposicaoCriteriosDistribuicao.plco_cd_Conta = PlanoContas.plco_cd_Conta) " & _
        " WHERE ComposicaoCriteriosDistribuicao.crdi_cd_criteriodistribuicao = " & CStr(TelaCRDistribuicao.Adodc1.Recordset.Fields("crdi_cd_criteriodistribuicao"))
    
    TelaCRComposicao.SomaPercentual
    
    Unload Me
    
   

End Sub

Private Sub CmdPesquisar_Click()
    Dim XLD_FATURAMENTO As Double
    Dim XLD_PERCENTUAL As Double
        
    subCarregaDadosNV adoDistribuicaoTarifas, "", "", "", "EXEC sp_sel_faturamentoDistribuido @empresa = " & CStr(PCodEmpresa) & ", @dataInicio = " & FunNuloData(CDate("01/" & Format(dtpPeriodo.Value, "MM/yyyy")), "Sql Server")
    
    If Not adoDistribuicaoTarifas.Recordset.EOF And Not adoDistribuicaoTarifas.Recordset.BOF Then
        adoDistribuicaoTarifas.Recordset.MoveFirst
    End If

    XLD_FATURAMENTO = 0
    XLD_PERCENTUAL = 0
    While Not adoDistribuicaoTarifas.Recordset.EOF
        XLD_FATURAMENTO = XLD_FATURAMENTO + CDbl(adoDistribuicaoTarifas.Recordset("Faturamento"))
        XLD_PERCENTUAL = XLD_PERCENTUAL + CDbl(adoDistribuicaoTarifas.Recordset("Distribuicao"))
        adoDistribuicaoTarifas.Recordset.MoveNext
    Wend
    
    lblFaturamentoTotal.Caption = Format(XLD_FATURAMENTO, "standard")
    LblPercentual.Caption = Format(XLD_PERCENTUAL, "standard") & "%"
    
End Sub

Private Sub CmdSair_Click()
    Unload Me
End Sub

Private Sub Command1_Click()

End Sub

Private Sub Form_Load()
    dtpPeriodo.Value = Format(Now, "dd/MM/yyyy")
    subConectarControleDadosNV adoConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' and (plco_tx_recdesp= 'D' or plco_tx_recdesp= 'G') ORDER BY plco_tx_desccontabil", Estatico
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

Private Sub cmdLimparCC_Click()
    Mskconta.Text = ""
    CboPlanoContas.BoundText = 0
    CboPlanoContas.Text = ""
End Sub

Private Sub cboPlanoContas_Change()
    Dim XLO_CHECAR As ADODB.Recordset
    If CboPlanoContas.Text <> "" Then
        adoConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
        If adoConta.Recordset.Fields("plco_tx_tipo") <> "A" Then
            MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPlanoContas.BoundText = Mskconta.Text
            CboPlanoContas.SetFocus
            Exit Sub
        End If
        Mskconta.Text = CboPlanoContas.BoundText
    End If
End Sub
