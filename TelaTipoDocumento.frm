VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form TelaTipoDocumento 
   Caption         =   "Tabela de Tipos de Documento"
   ClientHeight    =   4950
   ClientLeft      =   2070
   ClientTop       =   2610
   ClientWidth     =   8415
   Icon            =   "TelaTipoDocumento.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   4950
   ScaleWidth      =   8415
   WindowState     =   2  'Maximized
   Begin Threed.SSPanel PanTipo 
      Height          =   3450
      Left            =   1335
      TabIndex        =   21
      Top             =   450
      Visible         =   0   'False
      Width           =   6435
      _Version        =   65536
      _ExtentX        =   11351
      _ExtentY        =   6085
      _StockProps     =   15
      Caption         =   " Cadastro de Tipos de Documento"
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
      Begin VB.TextBox TxtDescricao 
         Height          =   285
         Left            =   1245
         MaxLength       =   30
         TabIndex        =   9
         Top             =   525
         Width           =   4995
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
         Left            =   4200
         TabIndex        =   17
         Top             =   3000
         Width           =   975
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
         Left            =   5280
         TabIndex        =   18
         Top             =   3000
         Width           =   975
      End
      Begin Threed.SSPanel SSPanel2 
         Height          =   1965
         Left            =   225
         TabIndex        =   19
         Top             =   960
         Width           =   6015
         _Version        =   65536
         _ExtentX        =   10610
         _ExtentY        =   3466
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
         BorderWidth     =   1
         BevelOuter      =   1
         Begin VB.CheckBox chkExpDominioEntradaServico 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Não Exporta NF Entrada e Serviço p/ Domíno. R-1000/R-3000"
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
            Left            =   120
            TabIndex        =   28
            Top             =   1440
            Width           =   3555
         End
         Begin VB.CheckBox chkExpDominioContabilidade 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Não Exporta Provisão p/ Domínio Contabilidade. R-6000"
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
            Left            =   2520
            TabIndex        =   27
            Top             =   960
            Width           =   3060
         End
         Begin VB.CheckBox chkEstoque 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Estoque"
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
            Left            =   75
            TabIndex        =   25
            Top             =   960
            Width           =   2430
         End
         Begin VB.CheckBox ChkNEC 
            BackColor       =   &H00E0E0E0&
            Caption         =   "NEC"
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
            Left            =   5250
            TabIndex        =   23
            Top             =   555
            Width           =   705
         End
         Begin VB.CheckBox ChkFinanceiro 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Financeiro"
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
            Left            =   3690
            TabIndex        =   12
            Top             =   150
            Width           =   1215
         End
         Begin VB.CheckBox ChkCustos 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Custos"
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
            Left            =   4980
            TabIndex        =   13
            Top             =   150
            Width           =   930
         End
         Begin VB.CheckBox ChkBancario 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Bancário"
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
            Left            =   2520
            TabIndex        =   11
            Top             =   150
            Width           =   1215
         End
         Begin VB.CheckBox ChkDuplicata 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Composição Automática"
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
            Left            =   75
            TabIndex        =   10
            Top             =   150
            Width           =   2430
         End
         Begin VB.CheckBox ChkRecibo 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Recibo"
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
            Left            =   2520
            TabIndex        =   15
            Top             =   555
            Width           =   975
         End
         Begin VB.CheckBox ChkAdiantamento 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Adiantamento"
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
            Left            =   3690
            TabIndex        =   16
            Top             =   555
            Width           =   1515
         End
         Begin VB.CheckBox ChkPrestContas 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Prestação de Contas"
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
            Left            =   75
            TabIndex        =   14
            Top             =   555
            Width           =   2430
         End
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
         Height          =   255
         Index           =   4
         Left            =   210
         TabIndex        =   22
         Top             =   540
         Width           =   975
      End
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   6345
      Top             =   3195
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
      TabIndex        =   20
      Top             =   4320
      Width           =   9120
      _Version        =   65536
      _ExtentX        =   16087
      _ExtentY        =   635
      _StockProps     =   15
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
         Left            =   120
         Picture         =   "TelaTipoDocumento.frx":27A2
         Style           =   1  'Graphical
         TabIndex        =   26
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
         Left            =   8070
         TabIndex        =   8
         Top             =   0
         Width           =   1020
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
         Left            =   6825
         TabIndex        =   7
         Top             =   0
         Width           =   1020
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
         Left            =   5580
         TabIndex        =   6
         Top             =   0
         Width           =   1020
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
         Left            =   4320
         TabIndex        =   5
         Top             =   0
         Width           =   1020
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
         Left            =   3090
         TabIndex        =   4
         Top             =   0
         Width           =   1020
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
         Left            =   600
         TabIndex        =   2
         Top             =   0
         Width           =   1020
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
         Left            =   1845
         TabIndex        =   3
         Top             =   0
         Width           =   1020
      End
   End
   Begin MSDataListLib.DataCombo cboLocalizar 
      Bindings        =   "TelaTipoDocumento.frx":2951
      Height          =   315
      Left            =   2880
      TabIndex        =   1
      Top             =   3765
      Width           =   5160
      _ExtentX        =   9102
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "tido_tx_descricao"
      BoundColumn     =   "tido_cd_tipodoc"
      Text            =   ""
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   480
      Top             =   1320
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaTipoDocumento.frx":2966
      Height          =   3690
      Left            =   45
      TabIndex        =   0
      Top             =   15
      Width           =   21420
      _ExtentX        =   37783
      _ExtentY        =   6509
      _LayoutType     =   4
      _RowHeight      =   25
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Código"
      Columns(0).DataField=   "tido_cd_TipoDoc"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Descrição"
      Columns(1).DataField=   "tido_tx_descricao"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Sigla"
      Columns(2).DataField=   "tido_tx_sigla"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   16
      Columns(3)._MaxComboItems=   5
      Columns(3).ValueItems(0)._DefaultItem=   0
      Columns(3).ValueItems(0).Value=   "1"
      Columns(3).ValueItems(0).Value.vt=   8
      Columns(3).ValueItems(0).DisplayValue=   "Sim"
      Columns(3).ValueItems(0).DisplayValue.vt=   8
      Columns(3).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(3).ValueItems(1)._DefaultItem=   0
      Columns(3).ValueItems(1).Value=   "0"
      Columns(3).ValueItems(1).Value.vt=   8
      Columns(3).ValueItems(1).DisplayValue=   "Não"
      Columns(3).ValueItems(1).DisplayValue.vt=   8
      Columns(3).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(3).ValueItems.Count=   2
      Columns(3).Caption=   "Composição Automática"
      Columns(3).DataField=   "Duplicata"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   16
      Columns(4)._MaxComboItems=   5
      Columns(4).ValueItems(0)._DefaultItem=   0
      Columns(4).ValueItems(0).Value=   "1"
      Columns(4).ValueItems(0).Value.vt=   8
      Columns(4).ValueItems(0).DisplayValue=   "Sim"
      Columns(4).ValueItems(0).DisplayValue.vt=   8
      Columns(4).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(4).ValueItems(1)._DefaultItem=   0
      Columns(4).ValueItems(1).Value=   "0"
      Columns(4).ValueItems(1).Value.vt=   8
      Columns(4).ValueItems(1).DisplayValue=   "Não"
      Columns(4).ValueItems(1).DisplayValue.vt=   8
      Columns(4).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(4).ValueItems.Count=   2
      Columns(4).Caption=   "Bancário"
      Columns(4).DataField=   "Bancario"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   16
      Columns(5)._MaxComboItems=   5
      Columns(5).ValueItems(0)._DefaultItem=   0
      Columns(5).ValueItems(0).Value=   "1"
      Columns(5).ValueItems(0).Value.vt=   8
      Columns(5).ValueItems(0).DisplayValue=   "Sim"
      Columns(5).ValueItems(0).DisplayValue.vt=   8
      Columns(5).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems(1)._DefaultItem=   0
      Columns(5).ValueItems(1).Value=   "0"
      Columns(5).ValueItems(1).Value.vt=   8
      Columns(5).ValueItems(1).DisplayValue=   "Não"
      Columns(5).ValueItems(1).DisplayValue.vt=   8
      Columns(5).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems.Count=   2
      Columns(5).Caption=   "Financeiro"
      Columns(5).DataField=   "Financeiro"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   16
      Columns(6)._MaxComboItems=   5
      Columns(6).ValueItems(0)._DefaultItem=   0
      Columns(6).ValueItems(0).Value=   "1"
      Columns(6).ValueItems(0).Value.vt=   8
      Columns(6).ValueItems(0).DisplayValue=   "Sim"
      Columns(6).ValueItems(0).DisplayValue.vt=   8
      Columns(6).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(1)._DefaultItem=   0
      Columns(6).ValueItems(1).Value=   "0"
      Columns(6).ValueItems(1).Value.vt=   8
      Columns(6).ValueItems(1).DisplayValue=   "Não"
      Columns(6).ValueItems(1).DisplayValue.vt=   8
      Columns(6).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems.Count=   2
      Columns(6).Caption=   "Custos"
      Columns(6).DataField=   "Custo"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   16
      Columns(7)._MaxComboItems=   5
      Columns(7).ValueItems(0)._DefaultItem=   0
      Columns(7).ValueItems(0).Value=   "1"
      Columns(7).ValueItems(0).Value.vt=   8
      Columns(7).ValueItems(0).DisplayValue=   "Sim"
      Columns(7).ValueItems(0).DisplayValue.vt=   8
      Columns(7).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(1)._DefaultItem=   0
      Columns(7).ValueItems(1).Value=   "0"
      Columns(7).ValueItems(1).Value.vt=   8
      Columns(7).ValueItems(1).DisplayValue=   "Não"
      Columns(7).ValueItems(1).DisplayValue.vt=   8
      Columns(7).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems.Count=   2
      Columns(7).Caption=   "Prestação de Contas"
      Columns(7).DataField=   "PrestContas"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   16
      Columns(8)._MaxComboItems=   5
      Columns(8).ValueItems(0)._DefaultItem=   0
      Columns(8).ValueItems(0).Value=   "1"
      Columns(8).ValueItems(0).Value.vt=   8
      Columns(8).ValueItems(0).DisplayValue=   "Sim"
      Columns(8).ValueItems(0).DisplayValue.vt=   8
      Columns(8).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems(1)._DefaultItem=   0
      Columns(8).ValueItems(1).Value=   "0"
      Columns(8).ValueItems(1).Value.vt=   8
      Columns(8).ValueItems(1).DisplayValue=   "Não"
      Columns(8).ValueItems(1).DisplayValue.vt=   8
      Columns(8).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems.Count=   2
      Columns(8).Caption=   "Recibo"
      Columns(8).DataField=   "Recibo"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   16
      Columns(9)._MaxComboItems=   5
      Columns(9).ValueItems(0)._DefaultItem=   0
      Columns(9).ValueItems(0).Value=   "1"
      Columns(9).ValueItems(0).Value.vt=   8
      Columns(9).ValueItems(0).DisplayValue=   "Sim"
      Columns(9).ValueItems(0).DisplayValue.vt=   8
      Columns(9).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(9).ValueItems(1)._DefaultItem=   0
      Columns(9).ValueItems(1).Value=   "0"
      Columns(9).ValueItems(1).Value.vt=   8
      Columns(9).ValueItems(1).DisplayValue=   "Não"
      Columns(9).ValueItems(1).DisplayValue.vt=   8
      Columns(9).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(9).ValueItems.Count=   2
      Columns(9).Caption=   "Adiantamento"
      Columns(9).DataField=   "Adiantamento"
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   16
      Columns(10)._MaxComboItems=   5
      Columns(10).ValueItems(0)._DefaultItem=   0
      Columns(10).ValueItems(0).Value=   "1"
      Columns(10).ValueItems(0).Value.vt=   8
      Columns(10).ValueItems(0).DisplayValue=   "Sim"
      Columns(10).ValueItems(0).DisplayValue.vt=   8
      Columns(10).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(10).ValueItems(1)._DefaultItem=   0
      Columns(10).ValueItems(1).Value=   "0"
      Columns(10).ValueItems(1).Value.vt=   8
      Columns(10).ValueItems(1).DisplayValue=   "Não"
      Columns(10).ValueItems(1).DisplayValue.vt=   8
      Columns(10).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(10).ValueItems.Count=   2
      Columns(10).Caption=   "NEC"
      Columns(10).DataField=   "Nec"
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   16
      Columns(11)._MaxComboItems=   5
      Columns(11).ValueItems(0)._DefaultItem=   0
      Columns(11).ValueItems(0).Value=   "1"
      Columns(11).ValueItems(0).Value.vt=   8
      Columns(11).ValueItems(0).DisplayValue=   "Sim"
      Columns(11).ValueItems(0).DisplayValue.vt=   8
      Columns(11).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(11).ValueItems(1)._DefaultItem=   0
      Columns(11).ValueItems(1).Value=   "0"
      Columns(11).ValueItems(1).Value.vt=   8
      Columns(11).ValueItems(1).DisplayValue=   "Não"
      Columns(11).ValueItems(1).DisplayValue.vt=   8
      Columns(11).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(11).ValueItems.Count=   2
      Columns(11).Caption=   "Estoque"
      Columns(11).DataField=   "Estoque"
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "Não Exporta p/ Provisão Contábil Domínio."
      Columns(12).DataField=   "ExpDocDomino"
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "Não Exporta NF Entrada e Serviço p/ Domínio."
      Columns(13).DataField=   "ExpDocDominoNFEntradaSaida"
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   14
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=14"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1217"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1138"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=8720"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=6562"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=6482"
      Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=528"
      Splits(0)._ColumnProps(13)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(14)=   "Column(1).AllowFocus=0"
      Splits(0)._ColumnProps(15)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(16)=   "Column(1)._MinWidth=-2147483630"
      Splits(0)._ColumnProps(17)=   "Column(2).Width=1667"
      Splits(0)._ColumnProps(18)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._WidthInPix=1588"
      Splits(0)._ColumnProps(20)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(21)=   "Column(2).AllowSizing=0"
      Splits(0)._ColumnProps(22)=   "Column(2)._ColStyle=528"
      Splits(0)._ColumnProps(23)=   "Column(2).Visible=0"
      Splits(0)._ColumnProps(24)=   "Column(2).AllowFocus=0"
      Splits(0)._ColumnProps(25)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(26)=   "Column(2)._MinWidth=54264880"
      Splits(0)._ColumnProps(27)=   "Column(3).Width=2937"
      Splits(0)._ColumnProps(28)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(29)=   "Column(3)._WidthInPix=2858"
      Splits(0)._ColumnProps(30)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(31)=   "Column(3)._ColStyle=529"
      Splits(0)._ColumnProps(32)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(33)=   "Column(3).AllowFocus=0"
      Splits(0)._ColumnProps(34)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(35)=   "Column(3)._MinWidth=7471172"
      Splits(0)._ColumnProps(36)=   "Column(4).Width=2328"
      Splits(0)._ColumnProps(37)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(38)=   "Column(4)._WidthInPix=2249"
      Splits(0)._ColumnProps(39)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(40)=   "Column(4)._ColStyle=529"
      Splits(0)._ColumnProps(41)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(42)=   "Column(4).AllowFocus=0"
      Splits(0)._ColumnProps(43)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(44)=   "Column(4)._MinWidth=6619219"
      Splits(0)._ColumnProps(45)=   "Column(5).Width=2275"
      Splits(0)._ColumnProps(46)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(47)=   "Column(5)._WidthInPix=2196"
      Splits(0)._ColumnProps(48)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(49)=   "Column(5)._ColStyle=529"
      Splits(0)._ColumnProps(50)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(51)=   "Column(5).AllowFocus=0"
      Splits(0)._ColumnProps(52)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(53)=   "Column(6).Width=2196"
      Splits(0)._ColumnProps(54)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(55)=   "Column(6)._WidthInPix=2117"
      Splits(0)._ColumnProps(56)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(57)=   "Column(6)._ColStyle=529"
      Splits(0)._ColumnProps(58)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(59)=   "Column(6).AllowFocus=0"
      Splits(0)._ColumnProps(60)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(61)=   "Column(7).Width=3651"
      Splits(0)._ColumnProps(62)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(63)=   "Column(7)._WidthInPix=3572"
      Splits(0)._ColumnProps(64)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(65)=   "Column(7)._ColStyle=529"
      Splits(0)._ColumnProps(66)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(67)=   "Column(7).AllowFocus=0"
      Splits(0)._ColumnProps(68)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(69)=   "Column(8).Width=1588"
      Splits(0)._ColumnProps(70)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(71)=   "Column(8)._WidthInPix=1508"
      Splits(0)._ColumnProps(72)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(73)=   "Column(8)._ColStyle=17"
      Splits(0)._ColumnProps(74)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(75)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(76)=   "Column(9).Width=2805"
      Splits(0)._ColumnProps(77)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(78)=   "Column(9)._WidthInPix=2725"
      Splits(0)._ColumnProps(79)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(80)=   "Column(9)._ColStyle=529"
      Splits(0)._ColumnProps(81)=   "Column(9).WrapText=1"
      Splits(0)._ColumnProps(82)=   "Column(9).AllowFocus=0"
      Splits(0)._ColumnProps(83)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(84)=   "Column(9)._MinWidth=55436672"
      Splits(0)._ColumnProps(85)=   "Column(10).Width=1005"
      Splits(0)._ColumnProps(86)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(87)=   "Column(10)._WidthInPix=926"
      Splits(0)._ColumnProps(88)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(89)=   "Column(10)._ColStyle=529"
      Splits(0)._ColumnProps(90)=   "Column(10).WrapText=1"
      Splits(0)._ColumnProps(91)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(92)=   "Column(11).Width=1376"
      Splits(0)._ColumnProps(93)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(94)=   "Column(11)._WidthInPix=1296"
      Splits(0)._ColumnProps(95)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(96)=   "Column(11)._ColStyle=529"
      Splits(0)._ColumnProps(97)=   "Column(11).WrapText=1"
      Splits(0)._ColumnProps(98)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(99)=   "Column(12).Width=2646"
      Splits(0)._ColumnProps(100)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(101)=   "Column(12)._WidthInPix=2566"
      Splits(0)._ColumnProps(102)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(103)=   "Column(12)._ColStyle=17"
      Splits(0)._ColumnProps(104)=   "Column(12).WrapText=1"
      Splits(0)._ColumnProps(105)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(106)=   "Column(13).Width=1773"
      Splits(0)._ColumnProps(107)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(108)=   "Column(13)._WidthInPix=1693"
      Splits(0)._ColumnProps(109)=   "Column(13)._EditAlways=0"
      Splits(0)._ColumnProps(110)=   "Column(13)._ColStyle=2097681"
      Splits(0)._ColumnProps(111)=   "Column(13).WrapText=1"
      Splits(0)._ColumnProps(112)=   "Column(13).Order=14"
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
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=48,.bold=0,.fontsize=825,.italic=0"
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
      _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1,.valignment=2,.wraptext=-1"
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
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=82,.parent=13,.alignment=0,.locked=-1"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=79,.parent=14,.alignment=2"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=80,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=81,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=28,.parent=13,.alignment=0"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=14,.alignment=2"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=32,.parent=13,.alignment=0,.wraptext=0"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=29,.parent=14,.alignment=2"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=30,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=31,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=46,.parent=13,.alignment=2"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=43,.parent=14,.alignment=2"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=44,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=45,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=50,.parent=13,.alignment=2"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=47,.parent=14,.alignment=2"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=48,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=49,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=54,.parent=13,.alignment=2"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=51,.parent=14,.alignment=2"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=52,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=53,.parent=17"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=58,.parent=13,.alignment=2"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=55,.parent=14,.alignment=2"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=56,.parent=15"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=57,.parent=17"
      _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=62,.parent=13,.alignment=2"
      _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=59,.parent=14,.alignment=2"
      _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=60,.parent=15"
      _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=61,.parent=17"
      _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=70,.parent=13,.alignment=2"
      _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=67,.parent=14"
      _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=68,.parent=15"
      _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=69,.parent=17"
      _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=66,.parent=13,.alignment=2"
      _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=63,.parent=14,.alignment=2"
      _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=64,.parent=15"
      _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=65,.parent=17"
      _StyleDefs(76)  =   "Splits(0).Columns(10).Style:id=78,.parent=13,.alignment=2"
      _StyleDefs(77)  =   "Splits(0).Columns(10).HeadingStyle:id=75,.parent=14,.alignment=2"
      _StyleDefs(78)  =   "Splits(0).Columns(10).FooterStyle:id=76,.parent=15"
      _StyleDefs(79)  =   "Splits(0).Columns(10).EditorStyle:id=77,.parent=17"
      _StyleDefs(80)  =   "Splits(0).Columns(11).Style:id=74,.parent=13,.alignment=2"
      _StyleDefs(81)  =   "Splits(0).Columns(11).HeadingStyle:id=71,.parent=14,.alignment=2"
      _StyleDefs(82)  =   "Splits(0).Columns(11).FooterStyle:id=72,.parent=15"
      _StyleDefs(83)  =   "Splits(0).Columns(11).EditorStyle:id=73,.parent=17"
      _StyleDefs(84)  =   "Splits(0).Columns(12).Style:id=86,.parent=13,.alignment=2"
      _StyleDefs(85)  =   "Splits(0).Columns(12).HeadingStyle:id=83,.parent=14"
      _StyleDefs(86)  =   "Splits(0).Columns(12).FooterStyle:id=84,.parent=15"
      _StyleDefs(87)  =   "Splits(0).Columns(12).EditorStyle:id=85,.parent=17"
      _StyleDefs(88)  =   "Splits(0).Columns(13).Style:id=90,.parent=13,.alignment=2"
      _StyleDefs(89)  =   "Splits(0).Columns(13).HeadingStyle:id=87,.parent=14,.alignment=2"
      _StyleDefs(90)  =   "Splits(0).Columns(13).FooterStyle:id=88,.parent=15,.alignment=2"
      _StyleDefs(91)  =   "Splits(0).Columns(13).EditorStyle:id=89,.parent=17,.alignment=2"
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
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      Caption         =   "Localizar Descrição:"
      ForeColor       =   &H00800000&
      Height          =   315
      Left            =   120
      TabIndex        =   24
      Top             =   3810
      Width           =   2670
   End
End
Attribute VB_Name = "TelaTipoDocumento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'Dim Tipos() As String * 1
Dim Quantid As Long
Dim ResFormulario As Object
Dim KeyAscii As Integer
Dim ERRLOOP As ADODB.Error
Dim STRERROR As String

Dim Chave As Integer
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
Sub TelaValoresGlobais(GuardaOUPegaValores As String)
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
        xLocalDescricao = xLocalDescricao
        xLocalCampo = Ordem
        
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
Private Sub HabilitaBotoes()
    'Objetivo: Habilita os Botões da Tela
    CmdInserir.Enabled = True
    If Not FunTabelaVazia(Adodc1) Then
        CmdAlterar.Enabled = True
        CmdExcluir.Enabled = True
        CmdImprimir.Enabled = True
        CmdOrdem.Enabled = True
        cboLocalizar.Enabled = True
    Else
        CmdAlterar.Enabled = False
        CmdExcluir.Enabled = False
        CmdImprimir.Enabled = False
        CmdOrdem.Enabled = False
        cboLocalizar.Enabled = False
    End If
    CmdSair.Enabled = True

    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       Botao_Fil.Enabled = False
    Else
       Botao_Fil.Enabled = True
    End If
End Sub
Private Sub DesabilitaBotoes()
    'Objetivo: Desabilita os Botões da Tela
    CmdInserir.Enabled = False
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    'Botao_Fil.Enabled = False
    CmdSair.Enabled = False
    CmdImprimir.Enabled = False
    CmdOrdem.Enabled = False
End Sub
Private Sub Botao_Fil_Click()
    Dim Fil As Integer
    DesabilitaBotoes
    Botao_Fil.Enabled = False
    Set Formulario = TelaTipoDocumento
    TelaValoresGlobais "P"
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    TelaValoresGlobais "G"

    If Filtrou = True Then
        Fil = ContFil
        subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
        ContFil = Fil
    End If

    HabilitaBotoes
    
    TDBGrid1.SetFocus
End Sub
Private Sub Botao_Fil_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Mostra os filtros ativos da tabela"
End Sub

Private Sub cboLocalizar_Change()

  If cboLocalizar.BoundText <> "" Then
      Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
  End If

End Sub

Private Sub CmdAlterar_Click()
    Dim XLO_NF As Object
    
    If Not FunVerifica_Permissao("TelaTipoDocumento", "3") Then
        Exit Sub
    End If
    
    'If (IsNull(Adodc1.Recordset.Fields("tido_tx_sigla")) Or Adodc1.Recordset.Fields("tido_tx_sigla") = "TB") Then
        TelaTipoDocumento.MousePointer = vbHourglass
        PanTipo.Tag = Adodc1.Recordset("tido_cd_tipoDoc")
        PanBotoes.Enabled = False
        PanTipo.Visible = True
        PanTipo.Enabled = True
        PanTipo.Top = (TDBGrid1.Height - PanTipo.Height) / 2
        PanTipo.Left = (TDBGrid1.Width - PanTipo.Width) / 2
        PanTipo.Caption = " Alteração de Tipo de Documento"
        DesabilitaBotoes
        
        TxtDescricao.Text = FunNulo(Adodc1.Recordset.Fields("tido_tx_descricao"))
        If Adodc1.Recordset.Fields("tido_tx_Duplicata") = "1" Then
           ChkDuplicata.Value = 1
        Else
            ChkDuplicata.Value = 0
        End If
        If Adodc1.Recordset.Fields("tido_tx_Recibo") = "1" Then
           ChkRecibo.Value = 1
        Else
            ChkRecibo.Value = 0
        End If
        If Adodc1.Recordset.Fields("tido_tx_Adiantamento") = "1" Then
           ChkAdiantamento.Value = 1
        Else
            ChkAdiantamento.Value = 0
        End If
        If Adodc1.Recordset.Fields("tido_tx_PrestContas") = "1" Then
           ChkPrestContas.Value = 1
        Else
            ChkPrestContas.Value = 0
        End If
        If Adodc1.Recordset.Fields("tido_tx_bancario") = "1" Then
            ChkBancario.Value = 1
        Else
            ChkBancario.Value = 0
        End If
        If Adodc1.Recordset.Fields("tido_tx_financeiro") = "1" Then
            ChkFinanceiro.Value = 1
        Else
            ChkFinanceiro.Value = 0
        End If
        If Adodc1.Recordset.Fields("tido_tx_custo") = "1" Then
            ChkCustos.Value = 1
        Else
            ChkCustos.Value = 0
        End If
        If Adodc1.Recordset.Fields("tido_tx_nec") = "1" Then
            ChkNEC.Value = 1
        Else
            ChkNEC.Value = 0
        End If
        If Adodc1.Recordset.Fields("tido_tx_Estoque") = "1" Then
            chkEstoque.Value = 1
        Else
            chkEstoque.Value = 0
        End If
        
        If Not IsNull(Adodc1.Recordset.Fields("tido_bl_docExpDominio")) Then
            If Adodc1.Recordset.Fields("tido_bl_docExpDominio") = True Then
                chkExpDominioContabilidade.Value = 1
            Else
                chkExpDominioContabilidade.Value = 0
            End If
        End If
        
        If Not IsNull(Adodc1.Recordset.Fields("tido_bl_docExpDominioNFENtradaSaida")) Then
            If Adodc1.Recordset.Fields("tido_bl_docExpDominioNFENtradaSaida") = True Then
                chkExpDominioEntradaServico.Value = 1
            Else
                chkExpDominioEntradaServico.Value = 0
            End If
        End If
        
        
        'HABILITAR CAMPOS
        If Not IsNull(Adodc1.Recordset.Fields("tido_tx_sigla")) Then 'Trata-se de registro fixo
            LblDescricao(4).Enabled = False
            TxtDescricao.Enabled = False
            ChkDuplicata.Enabled = False
            ChkPrestContas.Enabled = False
            ChkAdiantamento.Enabled = False
            ChkNEC.Enabled = False
        Else
            LblDescricao(4).Enabled = True
            TxtDescricao.Enabled = True
            'Permitir alterar somente se ainda não possuir registros
            SubQOpenRecordset XLO_NF, "SELECT * FROM NotasFiscais WHERE tido_cd_TipoDoc = " & Adodc1.Recordset.Fields("tido_cd_TipoDoc") & "", Estatico
            If Not XLO_NF.EOF Then
                ChkDuplicata.Enabled = False
                ChkPrestContas.Enabled = False
                ChkAdiantamento.Enabled = False
                ChkNEC.Enabled = False
            Else
                ChkDuplicata.Enabled = True
                ChkPrestContas.Enabled = True
                ChkAdiantamento.Enabled = True
                ChkNEC.Enabled = True
            End If
            XLO_NF.Close
        End If
        
        ChkRecibo.Enabled = True
        ChkBancario.Enabled = True
        ChkFinanceiro.Enabled = True
        ChkCustos.Enabled = True
        
        TDBGrid1.Enabled = False
        TelaTipoDocumento.MousePointer = vbDefault
    'Else
    '    MsgBox "Não é permitido alterar este tipo de documento!", vbCritical, "ATENÇÃO"
    '    Exit Sub
    'End If
End Sub
Private Sub CmdCancelar_Click()
    Adodc1.Recordset.CancelUpdate
    PanBotoes.Enabled = True
    PanTipo.Visible = False
    HabilitaBotoes
    'CmdConfirmar.Caption = "Confirmar"
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
End Sub
Private Sub CmdConfirmar_Click()
    Dim Sql As String
    Dim nreg As Variant
    Dim XStatus As String
    Dim CodEquip As Integer
    Dim IntLoop As Integer
    Dim XLT_SIGLA As String
    Dim XLO_RESTIPODOC As ADODB.Recordset
    
    On Error GoTo MostraErro
    
    'Função para verificar preenchimento dos campos obrigatórios
    
    If FunObrigatorioTXT(TxtDescricao, "O preenchimento do campo Descrição é obrigatório.") Then Exit Sub
    
    'Se for prestação de contas colocar sigla para o momento da contabilização
    If Me.ChkPrestContas.Value = 1 Then
        XLT_SIGLA = "PC"
    End If
    
    Conexao.BeginTrans
    
    
    If PanTipo.Tag = "I" Then
         If Me.ChkPrestContas.Value = 1 Then
            Sql = "INSERT INTO TipoDocumentos (tido_tx_descricao,tido_tx_sigla, tido_tx_duplicata,tido_tx_Recibo,tido_tx_Adiantamento,tido_tx_PrestContas,tido_tx_bancario,tido_tx_financeiro,tido_tx_custo,tido_tx_NEC,  tido_tx_Estoque, tido_bl_Ativo, tido_bl_docExpDominio, tido_bl_docExpDominioNFENtradaSaida) " & _
                  "VALUES ('" & FunNulo(TxtDescricao.Text) & "','" & XLT_SIGLA & "','" & ChkDuplicata.Value & "','" & ChkRecibo.Value & "','" & ChkAdiantamento.Value & "','" & ChkPrestContas.Value & "','" & ChkBancario.Value & "','" & ChkFinanceiro.Value & "','" & ChkCustos.Value & "','" & ChkNEC.Value & "','" & chkEstoque.Value & "', 1, '" & chkExpDominioContabilidade.Value & "', '" & chkExpDominioEntradaServico.Value & "')"
                  Conexao.Execute Sql
        Else
                Sql = "INSERT INTO TipoDocumentos (tido_tx_descricao, tido_tx_duplicata,tido_tx_Recibo,tido_tx_Adiantamento,tido_tx_PrestContas,tido_tx_bancario,tido_tx_financeiro,tido_tx_custo,tido_tx_NEC,  tido_tx_Estoque, tido_bl_Ativo, tido_bl_docExpDominio, tido_bl_docExpDominioNFENtradaSaida) " & _
                  "VALUES ('" & FunNulo(TxtDescricao.Text) & "','" & ChkDuplicata.Value & "','" & ChkRecibo.Value & "','" & ChkAdiantamento.Value & "','" & ChkPrestContas.Value & "','" & ChkBancario.Value & "','" & ChkFinanceiro.Value & "','" & ChkCustos.Value & "','" & ChkNEC.Value & "','" & chkEstoque.Value & "', 1,'" & chkExpDominioContabilidade.Value & "', '" & chkExpDominioEntradaServico.Value & "')"
                  Conexao.Execute Sql
        
        End If
        
    Else    'Alteração
        If Me.ChkPrestContas.Value = 1 Then
        '02/04/09 - Patrícia----------------------------
            SubQOpenRecordset XLO_RESTIPODOC, "SELECT tido_tx_sigla FROM TipoDocumentos WHERE tido_cd_tipoDoc = " & PanTipo.Tag, "Estatico"
            If Not (XLO_RESTIPODOC.EOF) Then
                XLT_SIGLA = FunNulo(XLO_RESTIPODOC!tido_tx_sigla)
            End If
            XLO_RESTIPODOC.Close
            Set XLO_RESTIPODOC = Nothing
        '------------------------------------------------
            Sql = "UPDATE TipoDocumentos " & _
                         "SET tido_tx_descricao = '" & FunNulo(TxtDescricao.Text) & "'," & _
                             " tido_tx_Duplicata = '" & FunNulo(ChkDuplicata.Value) & "'," & _
                             " tido_tx_Recibo = '" & FunNulo(ChkRecibo.Value) & "'," & _
                             " tido_tx_Adiantamento = '" & FunNulo(ChkAdiantamento.Value) & "'," & _
                             " tido_tx_PrestContas = '" & FunNulo(ChkPrestContas.Value) & "'," & _
                             " tido_tx_bancario = '" & FunNulo(ChkBancario.Value) & "'," & _
                             " tido_tx_sigla = '" & XLT_SIGLA & "'," & _
                             " tido_tx_financeiro = '" & FunNulo(ChkFinanceiro.Value) & "'," & _
                             " tido_tx_custo = '" & FunNulo(ChkCustos.Value) & "'," & _
                             " tido_tx_NEC = '" & FunNulo(ChkNEC.Value) & "'," & _
                             " tido_tx_Estoque = '" & FunNulo(chkEstoque.Value) & "'," & _
                             " tido_bl_docExpDominio = '" & FunNulo(chkExpDominioContabilidade.Value) & "'," & _
                             " tido_bl_docExpDominioNFENtradaSaida = '" & FunNulo(chkExpDominioEntradaServico.Value) & "' " & _
                         " WHERE tido_cd_tipoDoc = " & PanTipo.Tag
                Conexao.Execute Sql
        Else
                        Sql = "UPDATE TipoDocumentos " & _
                         "SET tido_tx_descricao = '" & FunNulo(TxtDescricao.Text) & "'," & _
                             " tido_tx_Duplicata = '" & FunNulo(ChkDuplicata.Value) & "'," & _
                             " tido_tx_Recibo = '" & FunNulo(ChkRecibo.Value) & "'," & _
                             " tido_tx_Adiantamento = '" & FunNulo(ChkAdiantamento.Value) & "'," & _
                             " tido_tx_PrestContas = '" & FunNulo(ChkPrestContas.Value) & "'," & _
                             " tido_tx_bancario = '" & FunNulo(ChkBancario.Value) & "'," & _
                             " tido_tx_financeiro = '" & FunNulo(ChkFinanceiro.Value) & "'," & _
                             " tido_tx_custo = '" & FunNulo(ChkCustos.Value) & "'," & _
                             " tido_tx_NEC = '" & FunNulo(ChkNEC.Value) & "'," & _
                             " tido_tx_Estoque = '" & FunNulo(chkEstoque.Value) & "'," & _
                             " tido_bl_docExpDominio = '" & FunNulo(chkExpDominioContabilidade.Value) & "'," & _
                             " tido_bl_docExpDominioNFENtradaSaida = '" & FunNulo(chkExpDominioEntradaServico.Value) & "' " & _
                         " WHERE tido_cd_tipoDoc = " & PanTipo.Tag
                Conexao.Execute Sql
        End If
    End If
    Conexao.CommitTrans
        
    If XInserir = "I" Then
        FRM_Quantid = funOperacaoQuantid("+")
    End If
    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    
    If XInserir = "A" Then
        'subLocalizaData Adodc1, "tido_cd_TipoDoc", CLng(PanTipo.Tag)
        cboLocalizar.BoundText = PanTipo.Tag
        If Not IsNull(cboLocalizar.SelectedItem) Then
            Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
        End If
    End If
    
    PanTipo.Visible = False
    PanTipo.Enabled = False
    PanBotoes.Enabled = True
    HabilitaBotoes
    
    TDBGrid1.Enabled = True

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
    DesabilitaBotoes
    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem de Tipos de Documento")
    HabilitaBotoes
End Sub
Private Sub CmdImprimir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Imprime os dados da tabela"
End Sub
Private Sub CmdSair_Click()
    MdiPrincipal.BarraStatus.Panels(3).Text = ""
    MdiPrincipal.BarraStatus.Panels(1).Text = ""
    MdiPrincipal.MousePointer = vbDefault
    Unload Me
End Sub
Private Sub CmdSair_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Retorna à tela principal"
End Sub
Private Sub CmdOrdem_Click()
    
    DesabilitaBotoes
    
    Set Formulario = TelaTipoDocumento
    TelaValoresGlobais "P"
    TelaOrdem.Show 1
    TelaValoresGlobais "G"
    HabilitaBotoes
    TDBGrid1.SetFocus
    
    lblLocalizar.Caption = "Localizar " & xLocalDescricao & ":"
    If InStr(1, xLocalCampo, ",") > 0 Then
        cboLocalizar.ListField = Left(xLocalCampo, InStr(1, xLocalCampo, ",") - 1)
    Else
        cboLocalizar.ListField = xLocalCampo
    End If
    cboLocalizar.Text = ""
    
End Sub
Private Sub CmdOrdem_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Ordena os registros atuais da tabela"
End Sub
Private Sub CmdExcluir_Click()
    
    If Not FunVerifica_Permissao("TelaTipoDocumento", "4") Then
        Exit Sub
    End If
    
    If IsNull(Adodc1.Recordset.Fields("tido_tx_sigla")) Then
        If CmdExcluir.Caption = "&Excluir" Then
            'If Not funVerifica_Permissao("FrmExemplo", OrdemRotina) Then Exit Sub
        End If
    
        Dim opcao As Integer
        Dim Houve_Erro As Integer
        Dim Posicao As Variant
        
        Houve_Erro = False
        
        Posicao = Adodc1.Recordset.Bookmark
        DesabilitaBotoes
        
        opcao = MsgBox("Confirma Remoção do Registro ?", 273, "CUIDADO")
        
        If opcao = 1 Then  'Confirma exclusão
           On Error GoTo RotuloErro
           Conexao.BeginTrans
           Conexao.Execute "DELETE FROM TipoDocumentos WHERE tido_cd_tipodoc = " & Adodc1.Recordset.Fields("tido_cd_tipodoc")
           Conexao.CommitTrans
           If Houve_Erro = False Then
              FRM_Quantid = funOperacaoQuantid("-")
              subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
           End If
        End If
           
        HabilitaBotoes
        
        TDBGrid1.Enabled = True
        TDBGrid1.SetFocus
        TDBGrid1.Col = 0
        
        'Posicionando o cursor na linha anterior - Lucas Santiago 22.01.09
        If Posicao > 1 Then
            Adodc1.Recordset.Bookmark = Posicao - 1
        End If
        
        Exit Sub
    Else
        MsgBox "Não é permitido excluir este tipo de documento!", vbCritical, "ATENÇÃO"
        Exit Sub
    End If
    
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
    If Not FunVerifica_Permissao("TelaTipoDocumento", "2") Then
        Exit Sub
    End If
    
    TelaTipoDocumento.MousePointer = vbHourglass
    PanTipo.Tag = "I"
    PanBotoes.Enabled = False
    PanTipo.Visible = True
    PanTipo.Enabled = True
    PanTipo.Top = (TDBGrid1.Height - PanTipo.Height) / 2
    PanTipo.Left = (TDBGrid1.Width - PanTipo.Width) / 2
    PanTipo.Caption = " Inserção de Tipo de Documento"
    TxtDescricao.Text = ""
    ChkDuplicata.Value = 1
    ChkRecibo.Value = 0
    ChkAdiantamento.Value = 0
    ChkPrestContas.Value = 0
    ChkCustos.Value = 0
    ChkBancario.Value = 0
    ChkFinanceiro.Value = 0
    chkEstoque.Value = 0
    DesabilitaBotoes
    TDBGrid1.Enabled = False
    
    TxtDescricao.Enabled = True
    ChkDuplicata.Enabled = True
    ChkRecibo.Enabled = True
    ChkAdiantamento.Enabled = True
    ChkPrestContas.Enabled = True
    ChkBancario.Enabled = True
    ChkFinanceiro.Enabled = True
    LblDescricao(4).Enabled = True

    TxtDescricao.SetFocus
    TelaTipoDocumento.MousePointer = vbDefault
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
    If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
        Set Formulario = TelaTipoDocumento
        TelaValoresGlobais "P"
        FunExecutaFiltro Adodc1, Formulario, x
        TelaValoresGlobais "G"
    End If
    
    HabilitaBotoes
    
End Sub
Private Sub Form_Activate()
    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    Set Formulario = TelaTipoDocumento
    If Not PrimeiraVez Then
        TelaValoresGlobais "P"
    End If
    
    PrimeiraVez = False
    
    MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
End Sub
Private Sub Form_Load()
    Set Formulario = TelaTipoDocumento
    
    Call subAjustaTelaLoc
    
    subManutencaoJanelasAtivas "I", "TelaTipoDocumento"
    
    xLocalDescricao = "Descrição"
    
    'Associa um banco de dados à tabela Tipo de Documentos
    subCarregaDadosNV Adodc1, "", "tido_tx_descricao", "", "SELECT * FROM ConsGENTiposDocumentos"
    
    HabilitaBotoes
    
    filtra_especial = False
    
    TelaValoresGlobais "G"
    PrimeiraVez = True
    
End Sub
Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaTipoDocumento"
End Sub
