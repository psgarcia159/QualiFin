VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form TelaExpBancaria 
   Caption         =   "Exportação Bancária - REAL S/A"
   ClientHeight    =   4560
   ClientLeft      =   2010
   ClientTop       =   3975
   ClientWidth     =   9060
   Icon            =   "TelaExpBancaria.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4560
   ScaleWidth      =   9060
   WindowState     =   2  'Maximized
   Begin Threed.SSPanel PanPeriodo 
      Height          =   1035
      Left            =   45
      TabIndex        =   3
      Top             =   30
      Width           =   8820
      _Version        =   65536
      _ExtentX        =   15557
      _ExtentY        =   1826
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.OptionButton optFornecedor 
         Caption         =   "Ord. Forn."
         Height          =   255
         Left            =   6000
         TabIndex        =   20
         Top             =   720
         Width           =   1095
      End
      Begin VB.OptionButton optVencimento 
         Caption         =   "Ord. Venc."
         Height          =   195
         Left            =   6000
         TabIndex        =   19
         Top             =   480
         Value           =   -1  'True
         Width           =   1215
      End
      Begin MSAdodcLib.Adodc DatContaCorrente 
         Height          =   330
         Left            =   1635
         Top             =   0
         Visible         =   0   'False
         Width           =   1860
         _ExtentX        =   3281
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
      Begin VB.TextBox TxtCCorrente2 
         Height          =   330
         Left            =   1485
         MaxLength       =   4
         TabIndex        =   17
         Top             =   60
         Width           =   450
      End
      Begin VB.CommandButton CmdPesquisar 
         Caption         =   "&Pesquisar"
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
         Left            =   7560
         TabIndex        =   16
         Top             =   480
         Width           =   1155
      End
      Begin Threed.SSPanel SSPanel1 
         Height          =   390
         Left            =   1470
         TabIndex        =   6
         Top             =   450
         Width           =   4425
         _Version        =   65536
         _ExtentX        =   7805
         _ExtentY        =   688
         _StockProps     =   15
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
            Left            =   720
            TabIndex        =   7
            Top             =   45
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   529
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   108920833
            CurrentDate     =   37455
         End
         Begin MSComCtl2.DTPicker dtpFim 
            Height          =   300
            Left            =   2640
            TabIndex        =   8
            Top             =   45
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   529
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   108920833
            CurrentDate     =   37455
         End
         Begin VB.Label Lblinicio 
            Alignment       =   2  'Center
            Caption         =   "Início:"
            Height          =   255
            Left            =   120
            TabIndex        =   10
            Top             =   75
            Width           =   735
         End
         Begin VB.Label Lblfim 
            Alignment       =   2  'Center
            Caption         =   "Fim:"
            Height          =   255
            Left            =   2280
            TabIndex        =   9
            Top             =   75
            Width           =   375
         End
      End
      Begin MSDataListLib.DataCombo CboCCorrente 
         Bindings        =   "TelaExpBancaria.frx":08CA
         Height          =   330
         Left            =   1965
         TabIndex        =   4
         Top             =   60
         Width           =   6765
         _ExtentX        =   11933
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
         TabIndex        =   11
         Top             =   525
         Width           =   1125
      End
      Begin VB.Label LblCCorrente 
         Alignment       =   1  'Right Justify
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
         TabIndex        =   5
         Top             =   105
         Width           =   1365
      End
   End
   Begin Threed.SSPanel PanBotoes 
      Height          =   450
      Left            =   -120
      TabIndex        =   1
      Top             =   4080
      Width           =   9195
      _Version        =   65536
      _ExtentX        =   16219
      _ExtentY        =   794
      _StockProps     =   15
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
      Begin VB.CommandButton CmdDesmarcar 
         Caption         =   "&Desmarcar Todos"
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
         Left            =   1545
         TabIndex        =   15
         Top             =   75
         Width           =   1680
      End
      Begin VB.CommandButton CmdMarcar 
         Caption         =   "&Marcar Todos"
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
         Left            =   120
         TabIndex        =   14
         Top             =   75
         Width           =   1350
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
         Left            =   6180
         TabIndex        =   13
         Top             =   75
         Width           =   1350
      End
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "&Seleções"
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
         Left            =   3315
         TabIndex        =   12
         Top             =   75
         Width           =   1350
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
         Left            =   4740
         TabIndex        =   2
         Top             =   75
         Width           =   1350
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
         Left            =   7605
         TabIndex        =   0
         Top             =   75
         Width           =   1350
      End
   End
   Begin MSComDlg.CommonDialog CdbImpressora 
      Left            =   0
      Top             =   1320
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSComDlg.CommonDialog DlgSalvar 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin TrueDBGrid70.TDBGrid TDBGrid1 
      Height          =   2970
      Left            =   0
      TabIndex        =   18
      Top             =   1080
      Width           =   8850
      _ExtentX        =   15610
      _ExtentY        =   5239
      _LayoutType     =   4
      _RowHeight      =   42
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Venc."
      Columns(0).FooterText=   "D"
      Columns(0).DataField=   "dupl_dt_Vencimento"
      Columns(0).NumberFormat=   "dd/MM/yy"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   68
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Exp."
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Proc. Pagto."
      Columns(2).FooterText=   "T"
      Columns(2).DataField=   "Parcela"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Fornecedor"
      Columns(3).FooterText=   "T"
      Columns(3).DataField=   "focl_tx_RazaoSocial"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Valor"
      Columns(4).FooterText=   "N"
      Columns(4).DataField=   "dupl_vl_Valor"
      Columns(4).NumberFormat=   "Standard"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Desc./Acrésc."
      Columns(5).FooterText=   "N"
      Columns(5).DataField=   "DA"
      Columns(5).NumberFormat=   "Standard"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   1
      Columns(6)._MaxComboItems=   5
      Columns(6).ValueItems(0)._DefaultItem=   0
      Columns(6).ValueItems(0).Value=   "01 - CRÉDITO EM CONTA CORRENTE NO REAL"
      Columns(6).ValueItems(0).Value.vt=   8
      Columns(6).ValueItems(0).DisplayValue=   "01 - CRÉDITO EM CONTA CORRENTE NO ITAÚ"
      Columns(6).ValueItems(0).DisplayValue.vt=   8
      Columns(6).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(1)._DefaultItem=   0
      Columns(6).ValueItems(1).Value=   "02 - CHEQUE PAGAMENTO/ADMINISTRATIVO"
      Columns(6).ValueItems(1).Value.vt=   8
      Columns(6).ValueItems(1).DisplayValue=   "02 - CHEQUE PAGAMENTO/ADMINISTRATIVO"
      Columns(6).ValueItems(1).DisplayValue.vt=   8
      Columns(6).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(2)._DefaultItem=   0
      Columns(6).ValueItems(2).Value=   "03 - DOC (C/D)/ TED"
      Columns(6).ValueItems(2).Value.vt=   8
      Columns(6).ValueItems(2).DisplayValue=   "03 - DOC C"
      Columns(6).ValueItems(2).DisplayValue.vt=   8
      Columns(6).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(3)._DefaultItem=   0
      Columns(6).ValueItems(3).Value=   "10 - RECIBO (OP À DISPOSIÇÃO)"
      Columns(6).ValueItems(3).Value.vt=   8
      Columns(6).ValueItems(3).DisplayValue=   "06 - CRÉDITO EM CONTA POUPANÇA DE MESMA TITULARIDADE"
      Columns(6).ValueItems(3).DisplayValue.vt=   8
      Columns(6).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(4)._DefaultItem=   0
      Columns(6).ValueItems(4).Value=   "11 - PAGTO DE CONTAS COM COD. BARRAS"
      Columns(6).ValueItems(4).Value.vt=   8
      Columns(6).ValueItems(4).DisplayValue=   "07 - DOC ""D"""
      Columns(6).ValueItems(4).DisplayValue.vt=   8
      Columns(6).ValueItems(4)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(5)._DefaultItem=   0
      Columns(6).ValueItems(5).Value=   "20- PAGTO COM AUTENTICAÇÃO"
      Columns(6).ValueItems(5).Value.vt=   8
      Columns(6).ValueItems(5).DisplayValue=   "31 - PAGTO DE TÍTULOS EM COBRANÇA EM OUTROS "
      Columns(6).ValueItems(5).DisplayValue.vt=   8
      Columns(6).ValueItems(5)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(6)._DefaultItem=   0
      Columns(6).ValueItems(6).Value=   "30 - PAGTO DE TÍTULOS DO REAL"
      Columns(6).ValueItems(6).Value.vt=   8
      Columns(6).ValueItems(6).DisplayValue=   "30 - PAGTO DE TÍTULOS DO REAL"
      Columns(6).ValueItems(6).DisplayValue.vt=   8
      Columns(6).ValueItems(6)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(7)._DefaultItem=   0
      Columns(6).ValueItems(7).Value=   "31- PAGTO DE TÍTULOS EM COBRANÇA EM OUTROS BANCOS"
      Columns(6).ValueItems(7).Value.vt=   8
      Columns(6).ValueItems(7).DisplayValue=   "31- PAGTO DE TÍTULOS EM COBRANÇA EM OUTROS BANCOS"
      Columns(6).ValueItems(7).DisplayValue.vt=   8
      Columns(6).ValueItems(7)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems.Count=   8
      Columns(6).Caption=   "Forma Pagto."
      Columns(6).FooterText=   "T"
      Columns(6).DataField=   "FORMAPAGTO"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   1
      Columns(7)._MaxComboItems=   5
      Columns(7).ValueItems(0)._DefaultItem=   0
      Columns(7).ValueItems(0).Value=   "0 - NÃO EMITE AVISO"
      Columns(7).ValueItems(0).Value.vt=   8
      Columns(7).ValueItems(0).DisplayValue=   "0 - TESTE1"
      Columns(7).ValueItems(0).DisplayValue.vt=   8
      Columns(7).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(1)._DefaultItem=   0
      Columns(7).ValueItems(1).Value=   "2 - EMITE AVISO SOMENTE PARA O REMETENTE"
      Columns(7).ValueItems(1).Value.vt=   8
      Columns(7).ValueItems(1).DisplayValue=   "1 - TESTE2"
      Columns(7).ValueItems(1).DisplayValue.vt=   8
      Columns(7).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(2)._DefaultItem=   0
      Columns(7).ValueItems(2).Value=   "3 - EMITE AVISO SOMENTE AO FAVORECIDO"
      Columns(7).ValueItems(2).Value.vt=   8
      Columns(7).ValueItems(2).DisplayValue=   "5 - EMITE AVISO AO FAVORECIDO APÓS PAGAMENTO"
      Columns(7).ValueItems(2).DisplayValue.vt=   8
      Columns(7).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(3)._DefaultItem=   0
      Columns(7).ValueItems(3).Value=   "6 - EMITE AVISO PARA O REMETENTE E FAVORECIDO"
      Columns(7).ValueItems(3).Value.vt=   8
      Columns(7).ValueItems(3).DisplayValue=   "9 - EMITE AVISO AO FAVORECIDO NO AGENDAMENTO E PAGAMENTO"
      Columns(7).ValueItems(3).DisplayValue.vt=   8
      Columns(7).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(4)._DefaultItem=   0
      Columns(7).ValueItems(4).Value=   "7 - EMITE 01 VIA DO AVISO PARA O FAVORECIDO E 02 PARA O REMETENTE"
      Columns(7).ValueItems(4).Value.vt=   8
      Columns(7).ValueItems(4).DisplayValue=   "7 - EMITE 01 VIA DO AVISO PARA O FAVORECIDO E 02 PARA O REMETENTE"
      Columns(7).ValueItems(4).DisplayValue.vt=   8
      Columns(7).ValueItems(4)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems.Count=   5
      Columns(7).Caption=   "Aviso"
      Columns(7).FooterText=   "T"
      Columns(7).DataField=   "AVISO"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Nº Bloqueto"
      Columns(8).DataField=   ""
      Columns(8).DataWidth=   44
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "Marca"
      Columns(9).DataField=   ""
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "Código"
      Columns(10).DataField=   ""
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "Banco"
      Columns(11).DataField=   ""
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "Agência"
      Columns(12).DataField=   ""
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "Conta"
      Columns(13).DataField=   ""
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(14)._VlistStyle=   0
      Columns(14)._MaxComboItems=   5
      Columns(14).Caption=   "DAC"
      Columns(14).DataField=   ""
      Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(15)._VlistStyle=   0
      Columns(15)._MaxComboItems=   5
      Columns(15).Caption=   "TipoForn"
      Columns(15).DataField=   ""
      Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(16)._VlistStyle=   0
      Columns(16)._MaxComboItems=   5
      Columns(16).Caption=   "CGC_CPF"
      Columns(16).DataField=   ""
      Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(17)._VlistStyle=   0
      Columns(17)._MaxComboItems=   5
      Columns(17).Caption=   "CodForn"
      Columns(17).DataField=   ""
      Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(18)._VlistStyle=   0
      Columns(18)._MaxComboItems=   5
      Columns(18).Caption=   "Dag"
      Columns(18).DataField=   "bafo_nr_Dag"
      Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(19)._VlistStyle=   0
      Columns(19)._MaxComboItems=   5
      Columns(19).Caption=   "Pagamento"
      Columns(19).DataField=   ""
      Columns(19).DataWidth=   10
      Columns(19)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   20
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   4
      Splits(0).RecordSelectorWidth=   503
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=20"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1482"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1402"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=8721"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=847"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=767"
      Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=529"
      Splits(0)._ColumnProps(13)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(14)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(15)=   "Column(2).Width=1138"
      Splits(0)._ColumnProps(16)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(17)=   "Column(2)._WidthInPix=1058"
      Splits(0)._ColumnProps(18)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._ColStyle=8721"
      Splits(0)._ColumnProps(20)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(21)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(22)=   "Column(3).Width=2646"
      Splits(0)._ColumnProps(23)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(24)=   "Column(3)._WidthInPix=2566"
      Splits(0)._ColumnProps(25)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(26)=   "Column(3)._ColStyle=528"
      Splits(0)._ColumnProps(27)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(28)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(29)=   "Column(4).Width=2037"
      Splits(0)._ColumnProps(30)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(31)=   "Column(4)._WidthInPix=1958"
      Splits(0)._ColumnProps(32)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(33)=   "Column(4)._ColStyle=8978"
      Splits(0)._ColumnProps(34)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(35)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(36)=   "Column(5).Width=1323"
      Splits(0)._ColumnProps(37)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(38)=   "Column(5)._WidthInPix=1244"
      Splits(0)._ColumnProps(39)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(40)=   "Column(5)._ColStyle=8978"
      Splits(0)._ColumnProps(41)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(42)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(43)=   "Column(6).Width=3704"
      Splits(0)._ColumnProps(44)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(45)=   "Column(6)._WidthInPix=3625"
      Splits(0)._ColumnProps(46)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(47)=   "Column(6)._ColStyle=528"
      Splits(0)._ColumnProps(48)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(49)=   "Column(6).Button=1"
      Splits(0)._ColumnProps(50)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(51)=   "Column(7).Width=3228"
      Splits(0)._ColumnProps(52)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(53)=   "Column(7)._WidthInPix=3149"
      Splits(0)._ColumnProps(54)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(55)=   "Column(7)._ColStyle=528"
      Splits(0)._ColumnProps(56)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(57)=   "Column(7).Button=1"
      Splits(0)._ColumnProps(58)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(59)=   "Column(8).Width=3784"
      Splits(0)._ColumnProps(60)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(61)=   "Column(8)._WidthInPix=3704"
      Splits(0)._ColumnProps(62)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(63)=   "Column(8)._ColStyle=528"
      Splits(0)._ColumnProps(64)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(65)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(66)=   "Column(9).Width=3254"
      Splits(0)._ColumnProps(67)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(68)=   "Column(9)._WidthInPix=3175"
      Splits(0)._ColumnProps(69)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(70)=   "Column(9).AllowSizing=0"
      Splits(0)._ColumnProps(71)=   "Column(9)._ColStyle=8720"
      Splits(0)._ColumnProps(72)=   "Column(9).Visible=0"
      Splits(0)._ColumnProps(73)=   "Column(9).WrapText=1"
      Splits(0)._ColumnProps(74)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(75)=   "Column(10).Width=3254"
      Splits(0)._ColumnProps(76)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(77)=   "Column(10)._WidthInPix=3175"
      Splits(0)._ColumnProps(78)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(79)=   "Column(10).AllowSizing=0"
      Splits(0)._ColumnProps(80)=   "Column(10)._ColStyle=20"
      Splits(0)._ColumnProps(81)=   "Column(10).Visible=0"
      Splits(0)._ColumnProps(82)=   "Column(10).WrapText=1"
      Splits(0)._ColumnProps(83)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(84)=   "Column(11).Width=1111"
      Splits(0)._ColumnProps(85)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(86)=   "Column(11)._WidthInPix=1032"
      Splits(0)._ColumnProps(87)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(88)=   "Column(11).AllowSizing=0"
      Splits(0)._ColumnProps(89)=   "Column(11)._ColStyle=530"
      Splits(0)._ColumnProps(90)=   "Column(11).WrapText=1"
      Splits(0)._ColumnProps(91)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(92)=   "Column(12).Width=1376"
      Splits(0)._ColumnProps(93)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(94)=   "Column(12)._WidthInPix=1296"
      Splits(0)._ColumnProps(95)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(96)=   "Column(12).AllowSizing=0"
      Splits(0)._ColumnProps(97)=   "Column(12)._ColStyle=530"
      Splits(0)._ColumnProps(98)=   "Column(12).WrapText=1"
      Splits(0)._ColumnProps(99)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(100)=   "Column(13).Width=1032"
      Splits(0)._ColumnProps(101)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(102)=   "Column(13)._WidthInPix=953"
      Splits(0)._ColumnProps(103)=   "Column(13)._EditAlways=0"
      Splits(0)._ColumnProps(104)=   "Column(13).AllowSizing=0"
      Splits(0)._ColumnProps(105)=   "Column(13)._ColStyle=530"
      Splits(0)._ColumnProps(106)=   "Column(13).WrapText=1"
      Splits(0)._ColumnProps(107)=   "Column(13).Order=14"
      Splits(0)._ColumnProps(108)=   "Column(14).Width=979"
      Splits(0)._ColumnProps(109)=   "Column(14).DividerColor=0"
      Splits(0)._ColumnProps(110)=   "Column(14)._WidthInPix=900"
      Splits(0)._ColumnProps(111)=   "Column(14)._EditAlways=0"
      Splits(0)._ColumnProps(112)=   "Column(14).AllowSizing=0"
      Splits(0)._ColumnProps(113)=   "Column(14)._ColStyle=530"
      Splits(0)._ColumnProps(114)=   "Column(14).WrapText=1"
      Splits(0)._ColumnProps(115)=   "Column(14).Order=15"
      Splits(0)._ColumnProps(116)=   "Column(15).Width=2725"
      Splits(0)._ColumnProps(117)=   "Column(15).DividerColor=0"
      Splits(0)._ColumnProps(118)=   "Column(15)._WidthInPix=2646"
      Splits(0)._ColumnProps(119)=   "Column(15)._EditAlways=0"
      Splits(0)._ColumnProps(120)=   "Column(15).AllowSizing=0"
      Splits(0)._ColumnProps(121)=   "Column(15)._ColStyle=20"
      Splits(0)._ColumnProps(122)=   "Column(15).Visible=0"
      Splits(0)._ColumnProps(123)=   "Column(15).WrapText=1"
      Splits(0)._ColumnProps(124)=   "Column(15).Order=16"
      Splits(0)._ColumnProps(125)=   "Column(16).Width=2725"
      Splits(0)._ColumnProps(126)=   "Column(16).DividerColor=0"
      Splits(0)._ColumnProps(127)=   "Column(16)._WidthInPix=2646"
      Splits(0)._ColumnProps(128)=   "Column(16)._EditAlways=0"
      Splits(0)._ColumnProps(129)=   "Column(16).AllowSizing=0"
      Splits(0)._ColumnProps(130)=   "Column(16)._ColStyle=20"
      Splits(0)._ColumnProps(131)=   "Column(16).Visible=0"
      Splits(0)._ColumnProps(132)=   "Column(16).WrapText=1"
      Splits(0)._ColumnProps(133)=   "Column(16).Order=17"
      Splits(0)._ColumnProps(134)=   "Column(17).Width=2725"
      Splits(0)._ColumnProps(135)=   "Column(17).DividerColor=0"
      Splits(0)._ColumnProps(136)=   "Column(17)._WidthInPix=2646"
      Splits(0)._ColumnProps(137)=   "Column(17)._EditAlways=0"
      Splits(0)._ColumnProps(138)=   "Column(17).AllowSizing=0"
      Splits(0)._ColumnProps(139)=   "Column(17)._ColStyle=20"
      Splits(0)._ColumnProps(140)=   "Column(17).Visible=0"
      Splits(0)._ColumnProps(141)=   "Column(17).WrapText=1"
      Splits(0)._ColumnProps(142)=   "Column(17).Order=18"
      Splits(0)._ColumnProps(143)=   "Column(18).Width=2725"
      Splits(0)._ColumnProps(144)=   "Column(18).DividerColor=0"
      Splits(0)._ColumnProps(145)=   "Column(18)._WidthInPix=2646"
      Splits(0)._ColumnProps(146)=   "Column(18)._EditAlways=0"
      Splits(0)._ColumnProps(147)=   "Column(18)._ColStyle=20"
      Splits(0)._ColumnProps(148)=   "Column(18).WrapText=1"
      Splits(0)._ColumnProps(149)=   "Column(18).Order=19"
      Splits(0)._ColumnProps(150)=   "Column(19).Width=2725"
      Splits(0)._ColumnProps(151)=   "Column(19).DividerColor=0"
      Splits(0)._ColumnProps(152)=   "Column(19)._WidthInPix=2646"
      Splits(0)._ColumnProps(153)=   "Column(19)._EditAlways=0"
      Splits(0)._ColumnProps(154)=   "Column(19)._ColStyle=20"
      Splits(0)._ColumnProps(155)=   "Column(19).WrapText=1"
      Splits(0)._ColumnProps(156)=   "Column(19).Order=20"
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
      HeadLines       =   2
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   12632256
      RowDividerColor =   12632256
      RowSubDividerColor=   12632256
      DirectionAfterEnter=   1
      MaxRows         =   250000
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
      _StyleDefs(24)  =   "Splits(0).Style:id=107,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=116,.parent=4"
      _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=108,.parent=2"
      _StyleDefs(27)  =   "Splits(0).FooterStyle:id=109,.parent=3"
      _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=110,.parent=5"
      _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=112,.parent=6"
      _StyleDefs(30)  =   "Splits(0).EditorStyle:id=111,.parent=7"
      _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=113,.parent=8,.bgcolor=&H0&"
      _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=114,.parent=9"
      _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=115,.parent=10"
      _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=117,.parent=11"
      _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=118,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=122,.parent=107,.alignment=2,.locked=-1"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=119,.parent=108,.alignment=2"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=120,.parent=109"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=121,.parent=111"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=126,.parent=107,.alignment=2"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=123,.parent=108,.alignment=2"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=124,.parent=109"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=125,.parent=111"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=130,.parent=107,.alignment=2,.locked=-1"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=127,.parent=108,.alignment=2"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=128,.parent=109"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=129,.parent=111"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=134,.parent=107,.alignment=0,.locked=0"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=131,.parent=108,.alignment=2"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=132,.parent=109"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=133,.parent=111"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=138,.parent=107,.alignment=1,.locked=-1"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=135,.parent=108,.alignment=1"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=136,.parent=109"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=137,.parent=111"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=142,.parent=107,.alignment=1,.locked=-1"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=139,.parent=108,.alignment=1"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=140,.parent=109"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=141,.parent=111"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=146,.parent=107,.alignment=0,.locked=0"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=143,.parent=108,.alignment=2"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=144,.parent=109"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=145,.parent=111"
      _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=150,.parent=107,.alignment=0,.locked=0"
      _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=147,.parent=108,.alignment=2"
      _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=148,.parent=109"
      _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=149,.parent=111"
      _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=154,.parent=107,.alignment=0,.locked=0"
      _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=151,.parent=108,.alignment=2"
      _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=152,.parent=109"
      _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=153,.parent=111"
      _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=158,.parent=107,.alignment=0,.locked=-1"
      _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=155,.parent=108,.alignment=2"
      _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=156,.parent=109"
      _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=157,.parent=111"
      _StyleDefs(76)  =   "Splits(0).Columns(10).Style:id=162,.parent=107"
      _StyleDefs(77)  =   "Splits(0).Columns(10).HeadingStyle:id=159,.parent=108"
      _StyleDefs(78)  =   "Splits(0).Columns(10).FooterStyle:id=160,.parent=109"
      _StyleDefs(79)  =   "Splits(0).Columns(10).EditorStyle:id=161,.parent=111"
      _StyleDefs(80)  =   "Splits(0).Columns(11).Style:id=166,.parent=107,.alignment=1"
      _StyleDefs(81)  =   "Splits(0).Columns(11).HeadingStyle:id=163,.parent=108,.alignment=2"
      _StyleDefs(82)  =   "Splits(0).Columns(11).FooterStyle:id=164,.parent=109"
      _StyleDefs(83)  =   "Splits(0).Columns(11).EditorStyle:id=165,.parent=111"
      _StyleDefs(84)  =   "Splits(0).Columns(12).Style:id=170,.parent=107,.alignment=1"
      _StyleDefs(85)  =   "Splits(0).Columns(12).HeadingStyle:id=167,.parent=108,.alignment=2"
      _StyleDefs(86)  =   "Splits(0).Columns(12).FooterStyle:id=168,.parent=109"
      _StyleDefs(87)  =   "Splits(0).Columns(12).EditorStyle:id=169,.parent=111"
      _StyleDefs(88)  =   "Splits(0).Columns(13).Style:id=174,.parent=107,.alignment=1"
      _StyleDefs(89)  =   "Splits(0).Columns(13).HeadingStyle:id=171,.parent=108,.alignment=2"
      _StyleDefs(90)  =   "Splits(0).Columns(13).FooterStyle:id=172,.parent=109"
      _StyleDefs(91)  =   "Splits(0).Columns(13).EditorStyle:id=173,.parent=111"
      _StyleDefs(92)  =   "Splits(0).Columns(14).Style:id=178,.parent=107,.alignment=1"
      _StyleDefs(93)  =   "Splits(0).Columns(14).HeadingStyle:id=175,.parent=108,.alignment=2"
      _StyleDefs(94)  =   "Splits(0).Columns(14).FooterStyle:id=176,.parent=109"
      _StyleDefs(95)  =   "Splits(0).Columns(14).EditorStyle:id=177,.parent=111"
      _StyleDefs(96)  =   "Splits(0).Columns(15).Style:id=182,.parent=107"
      _StyleDefs(97)  =   "Splits(0).Columns(15).HeadingStyle:id=179,.parent=108"
      _StyleDefs(98)  =   "Splits(0).Columns(15).FooterStyle:id=180,.parent=109"
      _StyleDefs(99)  =   "Splits(0).Columns(15).EditorStyle:id=181,.parent=111"
      _StyleDefs(100) =   "Splits(0).Columns(16).Style:id=186,.parent=107"
      _StyleDefs(101) =   "Splits(0).Columns(16).HeadingStyle:id=183,.parent=108"
      _StyleDefs(102) =   "Splits(0).Columns(16).FooterStyle:id=184,.parent=109"
      _StyleDefs(103) =   "Splits(0).Columns(16).EditorStyle:id=185,.parent=111"
      _StyleDefs(104) =   "Splits(0).Columns(17).Style:id=190,.parent=107"
      _StyleDefs(105) =   "Splits(0).Columns(17).HeadingStyle:id=187,.parent=108"
      _StyleDefs(106) =   "Splits(0).Columns(17).FooterStyle:id=188,.parent=109"
      _StyleDefs(107) =   "Splits(0).Columns(17).EditorStyle:id=189,.parent=111"
      _StyleDefs(108) =   "Splits(0).Columns(18).Style:id=16,.parent=107"
      _StyleDefs(109) =   "Splits(0).Columns(18).HeadingStyle:id=13,.parent=108"
      _StyleDefs(110) =   "Splits(0).Columns(18).FooterStyle:id=14,.parent=109"
      _StyleDefs(111) =   "Splits(0).Columns(18).EditorStyle:id=15,.parent=111"
      _StyleDefs(112) =   "Splits(0).Columns(19).Style:id=20,.parent=107"
      _StyleDefs(113) =   "Splits(0).Columns(19).HeadingStyle:id=17,.parent=108"
      _StyleDefs(114) =   "Splits(0).Columns(19).FooterStyle:id=18,.parent=109"
      _StyleDefs(115) =   "Splits(0).Columns(19).EditorStyle:id=19,.parent=111"
      _StyleDefs(116) =   "Named:id=33:Normal"
      _StyleDefs(117) =   ":id=33,.parent=0"
      _StyleDefs(118) =   "Named:id=34:Heading"
      _StyleDefs(119) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(120) =   ":id=34,.wraptext=-1"
      _StyleDefs(121) =   "Named:id=35:Footing"
      _StyleDefs(122) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(123) =   "Named:id=36:Selected"
      _StyleDefs(124) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(125) =   "Named:id=37:Caption"
      _StyleDefs(126) =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(127) =   "Named:id=38:HighlightRow"
      _StyleDefs(128) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(129) =   "Named:id=39:EvenRow"
      _StyleDefs(130) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(131) =   "Named:id=40:OddRow"
      _StyleDefs(132) =   ":id=40,.parent=33"
      _StyleDefs(133) =   "Named:id=41:RecordSelector"
      _StyleDefs(134) =   ":id=41,.parent=34"
      _StyleDefs(135) =   "Named:id=42:FilterBar"
      _StyleDefs(136) =   ":id=42,.parent=33"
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

Dim FRM_XInserir As String        'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XOrigem As String         'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLAtivo As String        'Atualizar o SQL Ativo após modificações de filtro e ordem

Dim XFT_SQL As String       'Prepara Select

Sub AjustaTela()
    'Ajustar a Tela à resolução do monitor
    Formulario.Top = 0
    Formulario.Height = Resolucaoy - 500
    Formulario.Width = ResolucaoX - 60
    Formulario.Left = 5
    Formulario.PanPeriodo.Top = 100 '45
    Formulario.PanPeriodo.Left = 75
    Formulario.TDBGrid1.Top = Formulario.PanPeriodo.Top + Formulario.PanPeriodo.Height + 100 '45
    Formulario.TDBGrid1.Left = 75
    Formulario.TDBGrid1.Width = Formulario.Width - 150
    Formulario.TDBGrid1.Height = Formulario.Height - Formulario.TDBGrid1.Top - Formulario.PanBotoes.Height - 50
    Formulario.PanBotoes.Top = Formulario.TDBGrid1.Top + Formulario.TDBGrid1.Height + 50
    Formulario.PanBotoes.Left = 75 + (Formulario.TDBGrid1.Width - Formulario.PanBotoes.Width) / 2
    Formulario.PanPeriodo.Width = Formulario.Width - 150
End Sub

Sub subTelaValoresGlobais(GuardaOUPegaValores As String)
    Dim Count As Integer, Count2 As Integer
    If GuardaOUPegaValores = "G" Then 'Guardando variáveis de definição da tela
        FRM_ContFil = ContFil
        FRM_Ordem = Ordem
        FRM_Campos_Obrig = Campos_Obrig
        FRM_TipoVar = XGT_CAMPOFILTRO
        FRM_FiltroOrig = FiltroOrig
        FRM_FiltroAtual = FiltroAtual
        FRM_filtra_especial = filtra_especial
        FRM_Tem_Filtro = Tem_Filtro
        FRM_ConTelaOrdem = ConTelaOrdem
        FRM_Quantid = Quantid
        FRM_Filtrou = Filtrou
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
        XGT_CAMPOFILTRO = FRM_TipoVar
        FiltroOrig = FRM_FiltroOrig
        FiltroAtual = FRM_FiltroAtual
        filtra_especial = FRM_filtra_especial
        Tem_Filtro = FRM_Tem_Filtro
        ConTelaOrdem = FRM_ConTelaOrdem
        Quantid = FRM_Quantid
        Filtrou = FRM_Filtrou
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

Private Sub subHabilitaBotoes()
    CmdDesmarcar.Enabled = True
    CmdMarcar.Enabled = True
    CmdExportacao.Enabled = True
    CmdImprimir.Enabled = True
    
    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       CmdFiltro.Enabled = False
    Else
       CmdFiltro.Enabled = True
    End If
End Sub

Private Sub subDesabilitaBotoes()
    CmdDesmarcar.Enabled = False
    CmdMarcar.Enabled = False
    CmdExportacao.Enabled = False
    CmdImprimir.Enabled = False
    CmdFiltro.Enabled = False
End Sub

Private Sub CboCCorrente_Change()
    If CboCCorrente.Text <> "" Then
        DatContaCorrente.Recordset.Bookmark = CboCCorrente.SelectedItem
        TxtCCorrente2.Text = CboCCorrente.BoundText
    End If
End Sub

Private Sub ChkFornecedor_Click()
ChkVencimento.Value = 0
End Sub

Private Sub ChkVencimento_Click()
ChkFornecedor.Value = 0
End Sub

Private Sub CmdMarcar_Click()
    'Pré-selecionar os registros
    TDBGrid1.MoveFirst
    While (XLT_CONT < TDBGrid1.ApproxCount)
      Vetor1(XLT_CONT, 1) = "-1"
      XLT_CONT = XLT_CONT + 1
    Wend
    TDBGrid1.Refresh
    TDBGrid1.MoveFirst
End Sub

Private Sub CmdDesmarcar_Click()
    Dim XLT_CONT As Integer
    'Desmarcar os registros
    TDBGrid1.MoveFirst
    While (XLT_CONT < TDBGrid1.ApproxCount)
      Vetor1(XLT_CONT, 1) = "0"
      XLT_CONT = XLT_CONT + 1
    Wend
    TDBGrid1.Refresh
    TDBGrid1.MoveFirst
End Sub

Private Sub CmdExportacao_Click()
    Dim XFT_SQL As String           'Prepara Select
    Dim XLT_TEXTO As String         'Prepara Texto para gerar o arquivo
    Dim XLT_CGC As String           'CGC sem máscara
    Dim XLV_POSICAO As Variant      'Posição do grid
    Dim XLI_QTDREGARQ As Integer    'Qtd. de registros do arquivo
    Dim XLI_QTDREGLOTE As Integer   'Qtd. de registros do Lote
    Dim XLI_NUMREG As Integer       'Nº do registro
    Dim XLI_LOTE As Integer         'Nº do lote
    Dim XLT_FORMAPAGTO As String    'Forma de Pagto. P/ garantir que os lotes serão por Forma de pagto
    Dim XLT_CEP As String           'Cep sem máscara
    Dim XLF_TOTALLOTE As Double     'Valor total dos registros por lote
    Dim XLF_VALOR As Double         'Valor do registro
    Dim XLT_TIPOFORN As String      'Tipo do Fornecedor (Jurídica/Física)
    Dim XLT_CONTCPFCGC As String
    Dim XLT_AGENCONTA As String
    Dim XLB_SELECIONADO As Boolean  'Indica se foi ou não selecionado algum registro
    Dim XLT_CONVENIO As String
    Dim XLT_TEDDOC As String
    Dim XLT_TIPOSERVICO As String
    
    'Formas de Lancamento
    ' 03. DOC C - Transferência para a mesma titularidade
    ' 03. DOC D - Transferência para titularidades distintas
    ' 20. PAG COM AUTENTICAÇÃO - O beneficiário receberá o pagamento somento nos caixas do banco onde este receberá um recibo no momento do pagamento.
    
    If FunObrigatorioCBO(CboCCorrente, "Selecione uma Conta Corrente.") Then Exit Sub
    
    DatContaCorrente.Recordset.Bookmark = CboCCorrente.SelectedItem
    
    XLB_SELECIONADO = False
    TDBGrid1.MoveFirst
    
    While Not TDBGrid1.EOF
        If TDBGrid1.Columns("Exp.").Value <> "0" _
           And Val(Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2)) < 16 And Val(Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2)) <> 11 Then
            'Verificar se os dados bancários dos fornecedores estão completos
            'CodBancoForn/CodAgBancoForn/CodCCBancoForn/CodDacBancoForn
            If TDBGrid1.Columns("Banco").Value = "" _
                Or TDBGrid1.Columns("Agência").Value = "" _
                Or TDBGrid1.Columns("Conta").Value = "" _
                Or TDBGrid1.Columns("Dac").Value = "" Then
                MsgBox "Dados Bancários incompletos para o fornecedor: " + TDBGrid1.Columns("Fornecedor").Value, vbInformation + vbOKOnly, "ATENÇÃO"
                Exit Sub
            End If
            XLB_SELECIONADO = True
        ElseIf TDBGrid1.Columns("Exp.").Value <> "0" And ((Val(Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2)) = 11) Or _
            ((Val(Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2)) > 15) And (Val(Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2)) <> 20))) Then
            If TDBGrid1.Columns("Nº Bloqueto").Value = "" Then
                MsgBox "Nº Bloqueto não definido p/ Proc. Pagto.: " + TDBGrid1.Columns("Proc. Pagto.").Value, vbInformation + vbOKOnly, "ATENÇÃO"
                Exit Sub
            End If
            XLB_SELECIONADO = True
        End If
        TDBGrid1.MoveNext
    Wend
    
    If Not XLB_SELECIONADO Then
        MsgBox "Não existem pagamentos selecionados.", vbCritical, "ATENÇÃO"
        Exit Sub
    End If
    
    DlgSalvar.DialogTitle = "Arquivo de Exportação do Real"
    DlgSalvar.DefaultExt = "txt"
    DlgSalvar.InitDir = XGT_LOCALARQ
    DlgSalvar.CancelError = False
    DlgSalvar.ShowSave
    
    If DlgSalvar.FileName = "" Then
        Exit Sub
    End If
    
    If DlgSalvar.FileName <> "" Then
        XGT_LOCALARQ = DlgSalvar.FileName
        XGT_ARQUIVO = DlgSalvar.FileTitle
    End If
    
    Open XGT_LOCALARQ For Output As #1
    
    Conexao.BeginTrans
    
    '**********HEADER DE ARQUIVO**********
    XLT_CGC = Mid(XGT_CGC, 1, 2) + Mid(XGT_CGC, 4, 3) + Mid(XGT_CGC, 8, 3) + Mid(XGT_CGC, 12, 4) + Mid(XGT_CGC, 17, 2)
    XLT_CONVENIO = Format(DatContaCorrente.Recordset.Fields!coco_cd_agencia, "0000") & Format(DatContaCorrente.Recordset.Fields!coco_tx_conta, "0000000") + "PG"
    '356 - Banco Real
    '****************Header de Arquivo - Início*****************************
    XLT_TEXTO = "356" & _
                "0000" & _
                "0" & _
                Space(9) & _
                "2" & _
                XLT_CGC & _
                XLT_CONVENIO & Space(20 - Len(Mid(XLT_CONVENIO, 1, 20))) & _
                Format(DatContaCorrente.Recordset.Fields!coco_cd_agencia, "00000") & _
                Space(1) & _
                Format(DatContaCorrente.Recordset.Fields!coco_tx_conta, "000000000000") & _
                Space(1) & _
                Format(Right(FunNuloVal(DatContaCorrente.Recordset.Fields!coco_nr_Dac), 1), "0") & _
                Mid(PEmpresa, 1, 30) & Space(30 - Len(Mid(PEmpresa, 1, 30))) & _
                "BANCO REAL" & Space(30 - Len(Mid("BANCO REAL", 1, 30))) & _
                Space(10) & _
                "1" & _
                Format(Now, "ddMMyyyy") & _
                Format(Time, "HHMMSS") & _
                "000000040" & _
                "00000" & _
                Space(69)
    Print #1, funTiraAcento(XLT_TEXTO, True)
    '****************Header de Arquivo - Fim*****************************
    
    XLI_QTDREGARQ = 1
    XLI_LOTE = 0
    TDBGrid1.MoveFirst

    XLV_POSICAO = TDBGrid1.Bookmark
    
    While Not TDBGrid1.EOF
        XLF_VALTOTLOTE = 0
        XLT_CGC = Mid(XGT_CGC, 1, 2) + Mid(XGT_CGC, 4, 3) + Mid(XGT_CGC, 8, 3) + Mid(XGT_CGC, 12, 4) + Mid(XGT_CGC, 17, 2)
        
        If TDBGrid1.Columns("Exp.").Value <> "0" And TDBGrid1.Columns("Marca").Value = "N" Then
            'Verificando o tamanho do campo "Agência do fornecedor" para continuar a exportação
            If Len(Format(TDBGrid1.Columns("Agência").Value, "00000")) > 5 Then
                MsgBox "A agência do fornecedor deve conter 05 dígitos." & Chr(10) & _
                        "A agência do fornecedor " & Mid(TDBGrid1.Columns("Fornecedor").Value, 1, 30) & " possui " & Len(Format(TDBGrid1.Columns("Agência").Value, "00000")) & " dígitos. A exportação não pôde ser concluída.", vbInformation, " Exportação Real"
                Me.MousePointer = vbDefault
                Close #1
                Conexao.CommitTrans
                Exit Sub
            End If
            
            'Verificando o tamanho do campo "Conta corrente do fornecedor" para continuar a exportação
            If Len(Format(TDBGrid1.Columns("Conta").Value, "000000000000")) > 12 Then
                MsgBox "A conta corrente do fornecedor deve conter 12 dígitos." & Chr(10) & _
                        "A conta corrente do fornecedor " & Mid(TDBGrid1.Columns("Fornecedor").Value, 1, 30) & " possui " & Len(Format(TDBGrid1.Columns("Conta").Value, "000000000000")) & " dígitos. A exportação não pôde ser concluída.", vbInformation, " Exportação Real"
                Me.MousePointer = vbDefault
                Close #1
                Conexao.CommitTrans
                Exit Sub
            End If
            
            If Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "03" Then 'TED ou DOC
                'Ted - Valores a partir de R$5.000,00
                If (TDBGrid1.Columns("Valor").Value) > 4999.99 Then
                     XLT_TEDDOC = "018"
                     XLT_FORMAPAGTO = "03"
                Else
                'Doc - Valores até RS 4.999,99
                     XLT_TEDDOC = "700"
                     XLT_FORMAPAGTO = "03"
                End If
            Else
                'Não é TED nem DOC. Vai via código estabalecido pelo convênio
                     XLT_TEDDOC = "000"
                     XLT_FORMAPAGTO = Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2)
            End If
            
            XLI_QTDREGARQ = XLI_QTDREGARQ + 1
            XLI_LOTE = XLI_LOTE + 1
            
            If XGT_CEP <> "" Then
                XLT_CEP = Mid(XGT_CEP, 1, 5) + Mid(XGT_CEP, 7, 3)
            Else
                XLT_CEP = "0"
            End If
            
            If (Val(Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2)) > 10) And (Val(Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2)) < 20) Then
                XLT_TIPOSERVICO = "22"
            Else
                XLT_TIPOSERVICO = "98"
            End If
            
            '*****************HEADER DE LOTE - INÍCIO*****************
            XLT_TEXTO = Format(DatContaCorrente.Recordset.Fields!banc_cd_Codigo, "000") & _
                        Format(XLI_LOTE, "0000") & _
                        "1" & "C" & XLT_TIPOSERVICO & XLT_FORMAPAGTO & _
                        "030" & _
                        Space(1) & _
                        "2" & _
                        XLT_CGC & _
                        XLT_CONVENIO & Space(20 - Len(Mid(XLT_CONVENIO, 1, 20))) & _
                        Format(DatContaCorrente.Recordset.Fields!coco_cd_agencia, "00000") & _
                        Space(1) & _
                        Format(DatContaCorrente.Recordset.Fields!coco_tx_conta, "000000000000") & _
                        Space(1) & _
                        Format(Right(FunNuloVal(DatContaCorrente.Recordset.Fields!coco_nr_Dac), 1), "0") & _
                        Mid(PEmpresa, 1, 30) & Space(30 - Len(Mid(PEmpresa, 1, 30))) & _
                        Space(30) & _
                        Space(10) & _
                        Mid(PEndereco, 1, 30) & Space(30 - Len(Mid(PEndereco, 1, 30))) & _
                        Format(FunNuloVal(XGT_NUMPORTA), "00000") & _
                        Mid(XGT_BAIRRO, 1, 15) & Space(15 - Len(Mid(XGT_BAIRRO, 1, 15))) & _
                        PCidade & Space(20 - Len(PCidade)) & _
                        Format(XLT_CEP, "00000000") & _
                        Mid(XGT_ESTADO, 1, 2) & Space(2 - Len(Mid(XGT_ESTADO, 1, 2))) & _
                        Space(8) & _
                        Space(10)
            Print #1, funTiraAcento(XLT_TEXTO, True)
            '*****************HEADER DE LOTE - FIM*****************
            
            XLI_QTDREGLOTE = 1
            XLI_NUMREG = 0
            XLF_TOTALLOTE = 0
            
            While Not TDBGrid1.EOF
                If TDBGrid1.Columns("Exp.").Value <> "0" And Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = XLT_FORMAPAGTO Then 'Pegam todos os registros que fazem parte de um mesmo lote.
                    '02/09/09 - Se estiver no mesmo lote, diferencia TED de DOC através do valor do campo P001. P001=700 para DOC e P001=018 para TED.
                    If Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "03" Then 'TED ou DOC Then
                        'Ted - Valores a partir de R$5.000,00
                        If (TDBGrid1.Columns("Valor").Value) > 4999.99 Then 'Campo P001 - 01/09/09'
                            XLT_TEDDOC = "018"
                        Else
                        'Doc - Valores até RS 4.999,99
                             XLT_TEDDOC = "700"
                        End If
                    Else
                        XLT_TEDDOC = "000"
                    End If
                    TDBGrid1.Columns("Marca").Value = "S"
                    If ((Val(Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2))) < 30) And (Val(Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2)) <> 11) Then 'TODAS AS FORMAS DE PAGAMENTO EXCETO TITULO DE COBRANÇA (BOLETO) e CONTAS/TRIBUTOS COM CÓDIGO DE BARRAS
                        If TDBGrid1.Columns("TipoForn").Value = "J" _
                            Or TDBGrid1.Columns("TipoForn").Value = "3" _
                            Or TDBGrid1.Columns("TipoForn").Value = "4" Then
                            
                            XLT_TIPOFORN = "2"
                            If Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "01" Or Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "03" Then
                                XLT_CONTCPFCGC = "002"
                            Else
                                XLT_CONTCPFCGC = "000"
                            End If
                        Else
                            XLT_TIPOFORN = "1"
                            If Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "01" Or Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "03" Then
                                XLT_CONTCPFCGC = "001"
                            Else
                                XLT_CONTCPFCGC = "000"
                            End If
                        End If
                    
                        XLF_VALOR = (CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("DA").Value))
                            If Len(TDBGrid1.Columns("Dac").Value) = 1 Then
                                XLT_AGENCONTA = Format(TDBGrid1.Columns("Agência").Value, "00000") & _
                                                Mid(TDBGrid1.Columns("Dag").Value, 1, 1) & Space(1 - Len(Mid(TDBGrid1.Columns("Dag").Value, 1, 1))) & _
                                                Format(TDBGrid1.Columns("Conta").Value, "000000000000") & _
                                                Mid(TDBGrid1.Columns("Dac").Value, 1, 1) & _
                                                Space(1)
                                                
                            Else
                                XLT_AGENCONTA = Format(TDBGrid1.Columns("Agência").Value, "00000") & _
                                                Mid(TDBGrid1.Columns("Dag").Value, 1, 1) & Space(1 - Len(Mid(TDBGrid1.Columns("Dag").Value, 1, 1))) & _
                                                Format(TDBGrid1.Columns("Conta").Value, "000000000000") & _
                                                Mid(TDBGrid1.Columns("Dac").Value, 1, 1) & _
                                                Mid(TDBGrid1.Columns("Dac").Value, 2, 1)
                            End If
                    
                        XLI_NUMREG = XLI_NUMREG + 1
                        XLI_QTDREGLOTE = XLI_QTDREGLOTE + 1
                        XLI_QTDREGARQ = XLI_QTDREGARQ + 1
                        XLF_VALTOTLOTE = XLF_VALTOTLOTE + XLF_VALOR
                        If TDBGrid1.Columns("TipoForn").Value = "F" Then
                            XLT_CGC = Format(Mid(TDBGrid1.Columns("CGC_CPF").Value, 1, 3) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 5, 3) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 9, 3) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 13, 2), "00000000000000")
                        Else
                            XLT_CGC = Mid(TDBGrid1.Columns("CGC_CPF").Value, 1, 2) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 4, 3) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 8, 3) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 12, 4) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 17, 2)
                        End If
                        '******DETALHE SEGMENTO A - EXCETO BLOQUETO - INÍCIO*******
                        XLT_TEXTO = Format(DatContaCorrente.Recordset.Fields!banc_cd_Codigo, "000") & _
                                    Format(XLI_LOTE, "0000") & _
                                    "3" & _
                                    Format(XLI_NUMREG, "00000") & _
                                    "A" & _
                                    "000" & _
                                    XLT_TEDDOC & _
                                    Format(TDBGrid1.Columns("Banco").Value, "000") & _
                                    XLT_AGENCONTA & Space(20 - Len(XLT_AGENCONTA)) & _
                                    Mid(TDBGrid1.Columns("Fornecedor").Value, 1, 30) & _
                                    Space(30 - Len(Mid(TDBGrid1.Columns("Fornecedor").Value, 1, 30))) & _
                                    TDBGrid1.Columns("Proc. Pagto.").Value & _
                                    Space(20 - Len(TDBGrid1.Columns("Proc. Pagto.").Value)) & _
                                    Format(TDBGrid1.Columns("Pagamento").Value, "ddMMyyyy") & _
                                    "BRL" & _
                                    "000000000000000" & _
                                    Format((XLF_VALOR * 100), "000000000000000") & _
                                    Space(15) & Space(5) & _
                                    "00000000" & _
                                    "000000000000000" & _
                                    Space(40) & _
                                    "01" & _
                                    Space(10) & _
                                    Mid(TDBGrid1.Columns("Aviso").Value, 1, 1) & Space(10)
                                                
                        Print #1, funTiraAcento(XLT_TEXTO, True)
                        '******DETALHE SEGMENTO A - EXCETO BLOQUETO - FIM*******

                        '******DETALHE SEGMENTO B - EXCETO BLOQUETO - OPCIONAL*******
                        'Já que esse if é opcional,
                        'os dados do fornecedor serão buscados nesse momento para não sobrecarregar o vetor
                        Dim XLO_DADOSFORN As Object 'Recordset com os dados do forncedore
                        Dim XLT_ENDERECO As String  'Endereco do Fornecedor
                        Dim XLT_BAIRRO As String    'Bairro do Fornecedor
                        Dim XLT_CIDADE As String    'Cidade do Fornecedor
                        Dim XLT_ESTADO As String    'Estado do Fornecedor
                        Dim XLT_PORTA As String     'Nº da porta - end. fornecedor
                        
                        XLI_QTDREGLOTE = XLI_QTDREGLOTE + 1
                        XLI_QTDREGARQ = XLI_QTDREGARQ + 1
                        
                        SubQOpenRecordset XLO_DADOSFORN, "SELECT * FROM FornClientes " & _
                            "WHERE focl_cd_forncli = " & TDBGrid1.Columns("CodForn").Value & "", Estatico
                        If Not XLO_DADOSFORN.EOF Then
                            XLT_ENDERECO = FunNulo(XLO_DADOSFORN!focl_tx_Endereco)
                            XLT_BAIRRO = FunNulo(XLO_DADOSFORN!focl_tx_Bairro)
                            XLT_CIDADE = FunNulo(XLO_DADOSFORN!focl_tx_Cidade)
                            If Trim(XLO_DADOSFORN!focl_tx_Cep) <> "" Then
                                XLT_CEP = Mid(XLO_DADOSFORN!focl_tx_Cep, 1, 2) & Mid(XLO_DADOSFORN!focl_tx_Cep, 4, 3) & Right(XLO_DADOSFORN!focl_tx_Cep, 3)
                            Else
                                XLT_CEP = "00000000"
                            End If
                            XLT_ESTADO = FunNulo(XLO_DADOSFORN!focl_tx_Estado)
                            If IsNumeric(XLO_DADOSFORN!focl_nr_Porta) Then
                                XLT_PORTA = FunNulo(XLO_DADOSFORN!focl_nr_Porta)
                            Else
                                XLT_PORTA = "00000"
                            End If
                        End If
                        XLO_DADOSFORN.Close
                        '******DETALHE SEGMENTO B - EXCETO BLOQUETO - OPCIONAL INÍCIO*******
                        XLT_TEXTO = Format(DatContaCorrente.Recordset.Fields!banc_cd_Codigo, "000") & _
                                        Format(XLI_LOTE, "0000") & _
                                        "3" & _
                                        Format(XLI_NUMREG, "00000") & _
                                        "B" & _
                                        Space(3) & _
                                        XLT_TIPOFORN & _
                                        XLT_CGC & _
                                        Mid(XLT_ENDERECO, 1, 30) & _
                                        Space(30 - Len(Mid(XLT_ENDERECO, 1, 30))) & _
                                        Format(XLT_PORTA, "00000") & _
                                        Space(15) & _
                                        Mid(XLT_BAIRRO, 1, 15) & _
                                        Space(15 - Len(Mid(XLT_BAIRRO, 1, 15))) & _
                                        Mid(XLT_CIDADE, 1, 20) & _
                                        Space(20 - Len(XLT_CIDADE)) & _
                                        Mid(XLT_CEP, 1, 5) & Right(XLT_CEP, 3) & _
                                        Mid(XLT_ESTADO, 1, 2) & _
                                        Space(2 - Len(XLT_ESTADO)) & _
                                        "00000000" & _
                                        "000000000000000" & _
                                        "000000000000000" & _
                                        "000000000000000" & _
                                        "000000000000000" & "000000000000000" & _
                                         Space(30)
                        Print #1, funTiraAcento(XLT_TEXTO, True)
                        '******DETALHE SEGMENTO B - EXCETO BLOQUETO - OPCIONAL FIM*******
                    ElseIf (Val(Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2)) = 11) Then 'CONTAS
                        XLF_VALOR = (CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("DA").Value))
                        XLI_NUMREG = XLI_NUMREG + 1
                        XLI_QTDREGLOTE = XLI_QTDREGLOTE + 1
                        XLI_QTDREGARQ = XLI_QTDREGARQ + 1
                        XLF_VALTOTLOTE = XLF_VALTOTLOTE + XLF_VALOR

                        'Forma de pagemento = 11 - Contas e Tributos com Código de Barras
                        '******DETALHE SEGMENTO O - Contas e Tributos com Código de Barras - INÍCIO*******
                        XLT_TEXTO = Format(DatContaCorrente.Recordset.Fields!banc_cd_Codigo, "000") & _
                                                Format(XLI_LOTE, "0000") & _
                                                "3" & _
                                                Format(XLI_NUMREG, "00000") & _
                                                "O" & _
                                                "000" & _
                                                Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 1, 3), "000") & _
                                                Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 4, 1), "0") & _
                                                Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 5, 1), "0") & _
                                                Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 6, 14), "00000000000000") & _
                                                Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 20, 25), "0000000000000000000000000") & _
                                                Mid(TDBGrid1.Columns("Fornecedor").Value, 1, 30) & _
                                                Space(30 - Len(Mid(TDBGrid1.Columns("Fornecedor").Value, 1, 30))) & _
                                                Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & Format(TDBGrid1.Columns("Pagamento").Value, "ddMMyyyy") & _
                                                Format((XLF_VALOR * 100), "000000000000000") & _
                                                TDBGrid1.Columns("Proc. Pagto.").Value & Space(20 - Len(TDBGrid1.Columns("Proc. Pagto.").Value)) & _
                                                Space(15) & Space(5) & _
                                                Space(68) & _
                                                Space(10)
                        Print #1, funTiraAcento(XLT_TEXTO, True)
                        '******DETALHE SEGMENTO O - Contas e Tributos com Código de Barras - FIM*******
                    Else 'Forma de Pagamento = 30 - Títulos do Real, 31 - Títulos de Cobrança
                        XLF_VALOR = (CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("DA").Value))
                        XLI_NUMREG = XLI_NUMREG + 1
                        XLI_QTDREGLOTE = XLI_QTDREGLOTE + 1
                        XLI_QTDREGARQ = XLI_QTDREGARQ + 1
                        XLF_VALTOTLOTE = XLF_VALTOTLOTE + XLF_VALOR
                        XLT_TEXTO = DatContaCorrente.Recordset.Fields!banc_cd_Codigo
                        
                        '******DETALHE SEGMENTO J - BLOQUETO INÍCIO*******
                        'Banco fornecedor = Mid(TDBGrid1.Columns("Bloqueto").Value, 1, 3)
                        'Moeda = Mid(TDBGrid1.Columns("Bloqueto").Value, 4, 1)
                        'Dígito Verificador = Mid(TDBGrid1.Columns("Bloqueto").Value, 5, 1)
                        'Valor Bloqueto = Mid(TDBGrid1.Columns("Bloqueto").Value, 6, 14)
                        'Campo Livre = Mid(TDBGrid1.Columns("Bloqueto").Value, 20, 25)
                        
                        XLT_TEXTO = Format(DatContaCorrente.Recordset.Fields!banc_cd_Codigo, "000") & _
                                    Format(XLI_LOTE, "0000") & _
                                    "3" & _
                                    Format(XLI_NUMREG, "00000") & _
                                    "J" & _
                                    "000" & _
                                    Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 1, 3), "000") & _
                                    Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 4, 1), "0") & _
                                    Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 5, 1), "0") & _
                                    Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 6, 14), "00000000000000") & _
                                    Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 20, 25), "0000000000000000000000000") & _
                                    Mid(TDBGrid1.Columns("Fornecedor").Value, 1, 30) & _
                                    Space(30 - Len(Mid(TDBGrid1.Columns("Fornecedor").Value, 1, 30))) & _
                                    Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & _
                                    Format((XLF_VALOR * 100), "000000000000000") & _
                                    "000000000000000" & _
                                    "000000000000000" & _
                                    Format(TDBGrid1.Columns("Pagamento").Value, "ddMMyyyy") & _
                                    Format((XLF_VALOR * 100), "000000000000000") & _
                                    "000000000000000" & _
                                    TDBGrid1.Columns("Parcela").Value & _
                                    Space(20 - Len(TDBGrid1.Columns("Parcela").Value)) & _
                                    Space(13) & _
                                    Space(15) & _
                                    Space(10)
                        Print #1, funTiraAcento(XLT_TEXTO, True)
                        '******DETALHE SEGMENTO J - BLOQUETO FIM*******
                    End If
                    '******DUPLICATA*******
                    XFT_SQL = "UPDATE Duplicatas " & _
                                    " SET dupl_tx_expBanco = 'S', " & _
                                    " coco_cd_Codigo = " & CboCCorrente.BoundText & ", " & _
                                    " dupl_tx_TipoPagRec = '4'" & _
                                "WHERE dupl_cd_duplicata = " & TDBGrid1.Columns("Código").Value
                    Conexao.Execute XFT_SQL
                    '**********************
                    
                    '******************REGISTRA LOG DA OPERAÇÃO**************************
                    ReDim XGM_MATRIZLOG(3, 2) As Variant
                    
                    XGM_MATRIZLOG(0, 0) = "Duplicata"
                    XGM_MATRIZLOG(1, 0) = "Valor"
                    XGM_MATRIZLOG(2, 0) = "Conta"
                                        
                    XGM_MATRIZLOG(0, 1) = TDBGrid1.Columns("Parcela").Value
                    XGM_MATRIZLOG(1, 1) = TDBGrid1.Columns("Valor").Value
                    XGM_MATRIZLOG(2, 1) = CboCCorrente.Text
                                        
                    Call subRegistraLog("TelaExpBancaria", "1", funCriaDescricaoLog(XGM_MATRIZLOG, EXPORTACAO_FIN, PAGAMENTO_ELETRONICO_REAL))
                    '*******************************************************************
                End If
                TDBGrid1.MoveNext
            Wend
                
            TDBGrid1.Bookmark = XLV_POSICAO '+ 1
            
            XLI_QTDREGARQ = XLI_QTDREGARQ + 1
            XLI_QTDREGLOTE = XLI_QTDREGLOTE + 1
            XLF_SOMALOTE = Format(XLF_VALTOTLOTE * 100, "000000000000000000")
            
            '******TRAILER DE LOTE INÍCIO *******
            XLT_TEXTO = Format(DatContaCorrente.Recordset.Fields!banc_cd_Codigo, "000") & _
                        Format(XLI_LOTE, "0000") & _
                        "5" & _
                        Space(9) & _
                        Format(XLI_QTDREGLOTE, "000000") & _
                        XLF_SOMALOTE & _
                        "000000000000000000" & _
                        Space(171) & _
                        Space(10)
            Print #1, funTiraAcento(XLT_TEXTO, True)
            '******TRAILER DE LOTE FIM *******
        End If
        TDBGrid1.MoveNext
        XLV_POSICAO = TDBGrid1.Bookmark
    Wend
    
    '******TRAILER DE ARQUIVO INÍCIO*******
    XLI_QTDREGARQ = XLI_QTDREGARQ + 1
    
    XLT_TEXTO = Format(DatContaCorrente.Recordset.Fields!banc_cd_Codigo, "000") & _
                "9999" & _
                "9" & _
                Space(9) & _
                Format(XLI_LOTE, "000000") & _
                Format(XLI_QTDREGARQ, "000000") & _
                Space(211)
    Print #1, funTiraAcento(XLT_TEXTO, True)
    '******TRAILER DE ARQUIVO FIM*******
    Close #1
  
    MsgBox "Exportação realizada com sucesso!", vbInformation + vbOKOnly, "ATENÇÃO"
    

    subImprimeListagem


    Conexao.CommitTrans
    subDesabilitaBotoes
    Exit Sub
End Sub
'Essa função imprime um Borderô para os registros selecionados
Sub subImprimeListagem()
  
Dim XLT_FiltroLote As String
  
    On Error GoTo TrataErro:
    Dim GuardaY As Single
    Dim LargPapel As Single, AltPapel As Single, AreaImpressao As Single
    Dim TitRel As String
    Dim RecebeCampo As Variant
    Dim GuardaX As Single, GuardaYInicial As Single
    Dim QuebraY As Single
    Dim ImprimirLinha As Boolean
    Dim xValor As Currency
    Dim XLI_TOTTITULO As Integer
    Dim ResFormulario As Object
    
                         
    TitRel = "Listagem dos Pagamentos a serem transmitidos"     'Imprime o Titulo do Relatório

    Printer.ScaleMode = 7  'vbCentimeters
    Printer.Orientation = 1  'Portrait
    LargPapel = Printer.Width / 567   'Convertendo Twips para Cms
    AltPapel = Printer.Height / 567   'Convertendo Twips para Cms

    subRodape 2, AltPapel, TitRel
    subCabecalho_Listagem_Relatorio TitRel
    GuardaY = Printer.CurrentY
    GuardaYInicial = Printer.CurrentY

    AreaImpressao = AltPapel - AltRodape      ' Variável setada em Rodape()
    
    
    GuardaY = Printer.CurrentY + 0.1
    
 
    'Imprime os titulos das coluna do relatório
    subImprimeTexto "VENC.", 2, GuardaY, 8, "Arial", True, False
    subImprimeTexto "TÍTULO", 3.5, GuardaY, 8, "Arial", True, False
    subImprimeTexto "FORNECEDOR", 5.2, GuardaY, 8, "Arial", True, False
    subImprimeTexto "VALOR", 9.5, GuardaY, 8, "Arial", True, False
    subImprimeTexto "PAGTO", 11.2, GuardaY, 8, "Arial", True, False
    subImprimeTexto "FORMA PAGTO", 13, GuardaY, 8, "Arial", True, False
    subImprimeTexto "AVISO", 16.7, GuardaY, 8, "Arial", True, False
    subImprimeTexto "APROVA S/N", 17.8, GuardaY, 8, "Arial", True, False

    subImprimeLinha 11.6, 15.7, 1
    subImprimeLinha 15.9, 20, 1
    GuardaY = Printer.CurrentY + 0.2
    subImprimeLinha 2, 20, 3
    Printer.Print ""

'testa
    XLI_TOTTITULO = 0
    TDBGrid1.MoveFirst
    
    'Laço para preencher relatório
    '*********
    'Implementar o laço para que grave as linhas na tabela ao inves de
    'mandar imprimir no relatorio
    '*********
    If Not (TDBGrid1.EOF And TDBGrid1.BOF) Then
    
        While Not (TDBGrid1.EOF)
            If (TDBGrid1.Columns("Exp.").Value = "-1") Then
                If Printer.CurrentY >= (AreaImpressao - 0.35) Then
                    Printer.NewPage
                    subRodape 2, AltPapel, TitRel
                    subCabecalho_Listagem (TitRel)

                    subImprimeLinha 2, 20, 3

                    GuardaY = Printer.CurrentY + 0.1
                    subImprimeTexto "VENC.", 2, GuardaY, 8, "Arial", True, False
                    subImprimeTexto "TÍTULO", 3.5, GuardaY, 8, "Arial", True, False
                    subImprimeTexto "FORNECEDOR", 5.2, GuardaY, 8, "Arial", True, False
                    subImprimeTexto "VALOR", 9.5, GuardaY, 8, "Arial", True, False
                    subImprimeTexto "PAGTO", 11.2, GuardaY, 8, "Arial", True, False
                    subImprimeTexto "FORMA PAGTO", 13, GuardaY, 8, "Arial", True, False
                    subImprimeTexto "AVISO", 16.7, GuardaY, 8, "Arial", True, False
                    subImprimeTexto "APROVA S/N", 17.8, GuardaY, 8, "Arial", True, False

                    subImprimeLinha 11.6, 15.7, 1
                    subImprimeLinha 15.9, 20, 1
                    GuardaY = Printer.CurrentY + 0.1
                    subImprimeLinha 2, 20, 3
                    Printer.Print ""
                End If
                

                GuardaY = Printer.CurrentY
                RecebeCampo = TDBGrid1.Columns("Pagamento")
                subQuebraTexto FunNulo(RecebeCampo), 2, 1.3, 7.5, "Arial", False, False
                QuebraY = Printer.CurrentY

                Printer.CurrentY = GuardaY
                RecebeCampo = TDBGrid1.Columns("Proc. Pagto.")
                subQuebraTexto FunNulo(RecebeCampo), 3.5, 1.5, 7.5, "Arial", False, False

                Printer.CurrentY = GuardaY
                RecebeCampo = TDBGrid1.Columns("Fornecedor")
                subQuebraTexto FunNulo(RecebeCampo), 5.2, 4, 7.5, "Arial", False, False
                If QuebraY < Printer.CurrentY Then
                    QuebraY = Printer.CurrentY
                End If
             
                Printer.CurrentY = GuardaY
                RecebeCampo = TDBGrid1.Columns("Valor")
                subQuebraTexto FunNulo(RecebeCampo), 9.5, 1.5, 7.5, "Arial", False, False
                xValor = xValor + CCur(TDBGrid1.Columns("Valor"))

                Printer.CurrentY = GuardaY
                RecebeCampo = TDBGrid1.Columns("Pagamento")
                subQuebraTexto FunNulo(RecebeCampo), 11.2, 1.5, 7.5, "Arial", False, False

                Printer.CurrentY = GuardaY
                RecebeCampo = TDBGrid1.Columns("Forma Pagto.").Value
                subQuebraTexto FunNulo(RecebeCampo), 13, 4, 7.5, "Arial", False, False
                If QuebraY < Printer.CurrentY Then
                    QuebraY = Printer.CurrentY
                End If

                Printer.CurrentY = GuardaY
                RecebeCampo = Mid(TDBGrid1.Columns("Aviso").Value, 1, 1)

                subQuebraTexto FunNulo(RecebeCampo), 17, 1, 7.5, "Arial", False, False

                Printer.CurrentY = GuardaY
                RecebeCampo = "___"
                
                subQuebraTexto FunNulo(RecebeCampo), 18.5, 1, 7.5, "Arial", False, False

                Printer.CurrentY = QuebraY + 0.2

                XLI_TOTTITULO = XLI_TOTTITULO + 1
            End If

            'Avança para o próximo elemento
            TDBGrid1.MoveNext


        Wend
'               Sql = "INSERT INTO RelatorioExportacao(rela_dt_Vencimento, rela_tx_Titulo,rela_tx_Fornecedor,rela_vl_Valor,rela_vl_pagamento,rela_vl_FormaPagamento,rela_tx_Aviso,rela_tx_Aprovado)" & _
'            " VALUES ('" & TDBGrid1.Columns(0).Caption = "Venc." & "','" & TDBGrid1.Columns(1).Caption = "Exp." & ",'" & TDBGrid1.Columns(2).Caption = "Proc. Pagto." & "', " & TDBGrid1.Columns(3).Caption = "Fornecedor" & ",'" & TDBGrid1.Columns(4).Caption = "Valor" & "','" & TDBGrid1.Columns(5).Caption = "Forma Pagto." & ",'" & TDBGrid1.Columns(1).Caption = "Forma Pagto." & ")"
'            Conexao.Execute Sql
'
'            ResFormulario.Update
'            ResFormulario.Close
    
    
    

        'TOTAL DOS TÍTULOS (R$)
        GuardaY = Printer.CurrentY + 0.4
        subImprimeLinha 2, 20, 3
        GuardaY = Printer.CurrentY + 0.2
        Printer.CurrentY = GuardaY
        RecebeCampo = "TOTAL: "
        subQuebraTexto FunNulo(RecebeCampo), 2, 1.6, 9, "Arial", True, False
        QuebraY = Printer.CurrentY

        Printer.CurrentY = GuardaY
        RecebeCampo = Format(xValor, "standard")
        subQuebraTexto FunNulo(RecebeCampo), 9.5, 4, 8, "Arial", True, False
        If QuebraY < Printer.CurrentY Then
            QuebraY = Printer.CurrentY
        End If
        GuardaY = Printer.CurrentY + 1#
        Printer.CurrentY = GuardaY

        'TOTAL DA QTD DE TÍTULOS
        GuardaY = Printer.CurrentY + 0.2
        Printer.CurrentY = GuardaY
        RecebeCampo = "TOTAL DE TÍTULOS: "
        subQuebraTexto FunNulo(RecebeCampo), 2, 3.5, 9, "Arial", True, False
        QuebraY = Printer.CurrentY

        Printer.CurrentY = GuardaY
        RecebeCampo = XLI_TOTTITULO
        subQuebraTexto FunNulo(RecebeCampo), 6, 4, 8, "Arial", True, False

        If QuebraY < Printer.CurrentY Then
            QuebraY = Printer.CurrentY
        End If

        GuardaY = Printer.CurrentY + 1#
        Printer.CurrentY = GuardaY

        TDBGrid1.MoveFirst
    Else
        Printer.Print ""
    End If
    Printer.EndDoc

Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Exit Sub
End Sub

Private Sub CmdFiltro_Click()
    Set Formulario = TelaExpBancaria
    subTelaValoresGlobais "P"
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    subTelaValoresGlobais "G"

    If Filtrou = True Then
        subCarregaVetor FRM_FiltroAtual, Array("dupl_dt_vencimento", "dupl_tx_ExpBanco", "Parcela", _
                    "focl_tx_RazaoSocial", "dupl_vl_valor", "DA", "FORMAPAGTO", "AVISO", _
                    "dupl_tx_DocPagRec", "dupl_tx_ExpBanco", "dupl_cd_Duplicata", _
                    "banc_cd_Codigo", "bafo_cd_Agencia", "bafo_nr_Conta", "bafo_nr_Dac", _
                    "focl_tx_Tipo", "focl_tx_CGCCPF", "focl_cd_FornCli", "bafo_nr_Dag", "DATAPAGAMENTO"), Vetor1, TDBGrid1
    End If
    
    subHabilitaBotoes
    TDBGrid1.SetFocus
End Sub

Private Sub CmdImprimir_Click()
    Call subImprimeListagemGRIDUnBound(2, TDBGrid1.PrintInfo, "Listagem de Contas a Pagar")
End Sub

Private Sub CmdPesquisar_Click()
    Dim XLT_CONDICAO As String  'Armazena condiçõe para o filtro

    XLT_CONDICAO = " WHERE empr_cd_empresa = " & PCodEmpresa & ""
    
    If IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
        XLT_CONDICAO = XLT_CONDICAO & " AND (dupl_dt_vencimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ""
        XLT_CONDICAO = XLT_CONDICAO & " AND dupl_dt_vencimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
    ElseIf IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
        XLT_CONDICAO = XLT_CONDICAO & " AND (dupl_dt_vencimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ")"
    ElseIf Not IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
        XLT_CONDICAO = XLT_CONDICAO & " AND (dupl_dt_vencimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
    End If
    
    If (CboCCorrente.BoundText <> "") Then
        XLT_CONDICAO = XLT_CONDICAO & " AND coco_cd_codigo = " & CboCCorrente.BoundText & " "
    End If
    
    'Ordenando por Vencimento ou por Fornecedor - DANIEL COELHO - 26/04/2011
    If optVencimento.Value = True Then
        XLT_CONDICAO = XLT_CONDICAO & " ORDER BY dupl_dt_vencimento"
    Else
       XLT_CONDICAO = XLT_CONDICAO & " ORDER BY focl_tx_RazaoSocial"
    End If
    
    
    XFT_SQL = "SELECT *, " & _
                    "(Acrescimo+Desconto) as DA , " & _
                    "'-1' as EXP , " & _
                    "'N' as MARCA , " & _
                    "(CASE focl_tx_Tipo WHEN 'F' THEN '03 - DOC C' ELSE '31 - PAGTO DE TÍTULOS EM COBRANCA EM OUTROS BANCOS' END) AS FORMAPAGTO, " & _
                    " '0 - NÃO EMITE AVISO' AS AVISO, " & _
                    "'' as BLOQUETO, " & _
                    " dupl_dt_vencimento AS DATAPAGAMENTO" & _
                    " FROM ConsFINExpBanco " & XLT_CONDICAO

        
                 
                
                

    ' Preencher o vetor na ordem que os campos estao dispostos no grid!
     subCarregaVetor XFT_SQL, Array("dupl_dt_vencimento", "EXP", "Parcela", _
                    "focl_tx_RazaoSocial", "dupl_vl_valor", "DA", "FORMAPAGTO", "AVISO", _
                    "BLOQUETO", "MARCA", "dupl_cd_Duplicata", _
                    "banc_cd_Codigo", "bafo_cd_Agencia", "bafo_nr_Conta", "bafo_nr_Dac", _
                    "focl_tx_Tipo", "focl_tx_CGCCPF", "focl_cd_FornCli", "bafo_nr_Dag", "DATAPAGAMENTO"), Vetor1, TDBGrid1
                                        
                    
    subCarregaVariaveis XFT_SQL
    
    TDBGrid1.Refresh
    
    If Vetor1(0, 0) <> Empty Then
        subHabilitaBotoes
        TDBGrid1.Enabled = True
        TDBGrid1.MoveFirst
    Else
        MsgBox "Não existem pagamentos pendentes para este período!", vbInformation + vbOKOnly, "ATENÇÃO"
        subDesabilitaBotoes
        TDBGrid1.Enabled = False
        Exit Sub
    End If

    CmdExportacao.Enabled = True
    filtra_especial = True
    subTelaValoresGlobais "G"
    
    
    
    
End Sub

Private Sub CmdSair_Click()
    Unload Me
End Sub


Private Sub TDBGrid1_ComboSelect(ByVal ColIndex As Integer)
    TDBGrid1.EditActive = False
End Sub

Private Sub TDBGrid1_AfterColEdit(ByVal ColIndex As Integer)
    If ColIndex = 8 And Mid(TDBGrid1.Columns("Nº Bloqueto"), 1, 3) = "356" Then
        TDBGrid1.Columns("Forma Pagto.") = "30 - PAGTO DE TÍTULOS EM COBRANCA NO REAL"
    End If
End Sub

Private Sub TDBGrid1_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueDBGrid70.StyleDisp)
    If TDBGrid1.Columns("Tipo").CellText(Bookmark) = "A Pagar" Then
        RowStyle.ForeColor = &HFF&
    End If
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = 2 Then   'Verifica se o botão da direita foi pressionado
        If TDBGrid1.ColContaining(x) = 1 Or TDBGrid1.ColContaining(x) = 8 Or TDBGrid1.ColContaining(x) = 6 Or TDBGrid1.ColContaining(x) = 7 Then
            MsgBox "Esta coluna não pode ser filtrada."
        Else
            Set Formulario = TelaExpBancaria
            subTelaValoresGlobais "P"
            FunExecutaFiltroUnbound Array("dupl_dt_vencimento", "dupl_tx_ExpBanco", "Parcela", _
                    "focl_tx_RazaoSocial", "dupl_vl_valor", "DA", "FORMAPAGTO", "AVISO", _
                    "dupl_tx_DocPagRec", "dupl_tx_ExpBanco", "dupl_cd_Duplicata", _
                    "banc_cd_Codigo", "bafo_cd_Agencia", "bafo_nr_Conta", "bafo_nr_Dac", _
                    "focl_tx_Tipo", "focl_tx_CGCCPF", "focl_cd_FornCli", "bafo_nr_Dag", "DATAPAGAMENTO"), Vetor1, TDBGrid1, Formulario, x, XFT_SQL
            subTelaValoresGlobais "G"
        End If
    End If
    subHabilitaBotoes
End Sub

Private Sub Form_Activate()



    Set Formulario = TelaExpBancaria
    
    If CarregouGrid Then
        If Not PrimeiraVez Then
            subTelaValoresGlobais "P"
        End If

        PrimeiraVez = False
    End If
    dtpInicio.SetFocus
End Sub

Private Sub Form_Load()
    Set Formulario = TelaExpBancaria
    Call AjustaTela
    subConectarControleDadosNV DatContaCorrente, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & Int(PCodEmpresa) & _
    " AND banc_cd_codigo =  '356' OR banc_cd_codigo =  '033' ORDER BY coco_tx_Descricao", Estatico
        
    subDesabilitaBotoes
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Unload Me
End Sub

Private Sub TxtCCorrente2_LostFocus()
    If TxtCCorrente2.Text <> "" Then
        CboCCorrente.BoundText = TxtCCorrente2.Text
        If CboCCorrente.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            TxtCCorrente2.SetFocus
        End If
    End If
End Sub
