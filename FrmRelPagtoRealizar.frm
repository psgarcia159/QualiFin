VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelPagtoRealizar 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Relatório de Pagamentos a Realizar"
   ClientHeight    =   7800
   ClientLeft      =   1815
   ClientTop       =   2895
   ClientWidth     =   8685
   Icon            =   "FrmRelPagtoRealizar.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7800
   ScaleWidth      =   8685
   StartUpPosition =   1  'CenterOwner
   Begin Threed.SSFrame FraExibir 
      Height          =   735
      Left            =   120
      TabIndex        =   43
      Top             =   6480
      Width           =   8490
      _Version        =   65536
      _ExtentX        =   14975
      _ExtentY        =   1296
      _StockProps     =   14
      Caption         =   "Exibir"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.CheckBox ChkImpostos 
         Caption         =   "Impostos"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   4650
         TabIndex        =   47
         Top             =   285
         Value           =   1  'Checked
         Width           =   990
      End
      Begin VB.CheckBox ChkTarifasBancarias 
         Caption         =   "Tarifas Bancárias"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   2430
         TabIndex        =   46
         Top             =   285
         Value           =   1  'Checked
         Width           =   1905
      End
      Begin VB.CheckBox ChkNFservico 
         Caption         =   "NF Fatura Serviço"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   405
         TabIndex        =   45
         Top             =   270
         Value           =   1  'Checked
         Width           =   1725
      End
      Begin VB.CheckBox ChkTransfBancaria 
         Caption         =   "Transf. Bancária"
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   6360
         TabIndex        =   44
         Top             =   285
         Value           =   1  'Checked
         Width           =   1815
      End
   End
   Begin VB.CheckBox chkExibirColunaIdentificador 
      Caption         =   "Exibir coluna identificador"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1350
      TabIndex        =   42
      Top             =   5980
      Visible         =   0   'False
      Width           =   3015
   End
   Begin VB.CheckBox chkDestacarDistribuicao 
      Caption         =   "Não destacar distribuição"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      TabIndex        =   36
      Top             =   7200
      Visible         =   0   'False
      Width           =   2175
   End
   Begin VB.Frame fraEmpresa 
      Caption         =   "Empresas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2350
      Left            =   60
      TabIndex        =   32
      Top             =   900
      Width           =   8535
      Begin VB.CheckBox ChkMarcarTodos 
         Caption         =   "Marcar todas"
         Height          =   255
         Left            =   160
         TabIndex        =   38
         Top             =   240
         Width           =   2415
      End
      Begin VB.ListBox lsbEmpresas 
         Height          =   1635
         ItemData        =   "FrmRelPagtoRealizar.frx":2AFA
         Left            =   120
         List            =   "FrmRelPagtoRealizar.frx":2AFC
         Style           =   1  'Checkbox
         TabIndex        =   37
         Top             =   550
         Width           =   8295
      End
      Begin VB.CheckBox chkConsolidarEmpresas 
         Height          =   255
         Left            =   5640
         TabIndex        =   34
         Top             =   120
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.Label lblEmpresa 
         Caption         =   "Consolidar empresas:"
         Height          =   255
         Left            =   4080
         TabIndex        =   33
         Top             =   120
         Visible         =   0   'False
         Width           =   1695
      End
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   7560
      TabIndex        =   15
      Top             =   7320
      Width           =   1035
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   375
      Left            =   6360
      TabIndex        =   14
      Top             =   7320
      Width           =   1035
   End
   Begin VB.Frame FraEmissao 
      Caption         =   "Período (Emissão)"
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
      Left            =   60
      TabIndex        =   27
      Top             =   60
      Visible         =   0   'False
      Width           =   4230
      Begin MSComCtl2.DTPicker dtpFimEmissao 
         Height          =   315
         Left            =   2580
         TabIndex        =   1
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   82116609
         CurrentDate     =   37459
      End
      Begin MSComCtl2.DTPicker dtpIniEmissao 
         Height          =   315
         Left            =   600
         TabIndex        =   0
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   82116609
         CurrentDate     =   37459
      End
      Begin VB.Label LblFimEmissao 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2160
         TabIndex        =   29
         Top             =   330
         Width           =   375
      End
      Begin VB.Label LblIniEmissao 
         Alignment       =   1  'Right Justify
         Caption         =   "Início:"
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
         Left            =   60
         TabIndex        =   28
         Top             =   360
         Width           =   510
      End
   End
   Begin VB.Frame FraEscopo 
      Caption         =   "Escopo"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3150
      Left            =   60
      TabIndex        =   21
      Top             =   3250
      Width           =   8550
      Begin MSAdodcLib.Adodc DatIdentificador 
         Height          =   330
         Left            =   3000
         Top             =   2400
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
         Caption         =   "DatIdentificador"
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
      Begin VB.TextBox TxtCCorrente 
         Height          =   315
         Left            =   1320
         MaxLength       =   4
         TabIndex        =   7
         Top             =   900
         Width           =   450
      End
      Begin MSAdodcLib.Adodc DatBanco 
         Height          =   330
         Left            =   3060
         Top             =   780
         Visible         =   0   'False
         Width           =   2325
         _ExtentX        =   4101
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
         Caption         =   "DatBanco"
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
      Begin MSAdodcLib.Adodc DatConta 
         Height          =   330
         Left            =   3060
         Top             =   2040
         Visible         =   0   'False
         Width           =   2355
         _ExtentX        =   4154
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
      Begin MSAdodcLib.Adodc DatPcr 
         Height          =   330
         Left            =   3060
         Top             =   1650
         Visible         =   0   'False
         Width           =   2355
         _ExtentX        =   4154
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
      Begin Threed.SSFrame FraStatus 
         Height          =   615
         Left            =   960
         TabIndex        =   22
         Top             =   195
         Width           =   6450
         _Version        =   65536
         _ExtentX        =   11377
         _ExtentY        =   1085
         _StockProps     =   14
         Caption         =   "Status"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.CheckBox ChkCancelado 
            Caption         =   "Cancelado"
            ForeColor       =   &H000000FF&
            Height          =   210
            Left            =   5040
            TabIndex        =   35
            Top             =   285
            Width           =   1095
         End
         Begin VB.CheckBox ChkPrevisto 
            Caption         =   "Previsto"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Left            =   645
            TabIndex        =   4
            Top             =   270
            Value           =   1  'Checked
            Width           =   885
         End
         Begin VB.CheckBox ChkCompromissado 
            Caption         =   "Compromissado"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   1957
            TabIndex        =   5
            Top             =   285
            Value           =   1  'Checked
            Width           =   1425
         End
         Begin VB.CheckBox ChkRealizado 
            Caption         =   "Realizado"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   3810
            TabIndex        =   6
            Top             =   285
            Value           =   1  'Checked
            Width           =   990
         End
      End
      Begin MSAdodcLib.Adodc DatFornecedor 
         Height          =   330
         Left            =   3060
         Top             =   1290
         Visible         =   0   'False
         Width           =   2355
         _ExtentX        =   4154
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
         Caption         =   "DatFornecedor"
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
      Begin MSDataListLib.DataCombo CboFornecedor 
         Bindings        =   "FrmRelPagtoRealizar.frx":2AFE
         Height          =   315
         Left            =   1320
         TabIndex        =   9
         Top             =   1260
         Width           =   6690
         _ExtentX        =   11800
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "focl_tx_fantasia"
         BoundColumn     =   "focl_cd_forncli"
         Text            =   ""
      End
      Begin Threed.SSCommand CmdLimparBcInicio 
         Height          =   315
         Left            =   8040
         TabIndex        =   16
         Top             =   900
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelPagtoRealizar.frx":2B1A
         Picture         =   "FrmRelPagtoRealizar.frx":2F6C
      End
      Begin Threed.SSCommand CmdLimparForn 
         Height          =   315
         Left            =   8040
         TabIndex        =   17
         Top             =   1260
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelPagtoRealizar.frx":307E
         Picture         =   "FrmRelPagtoRealizar.frx":309A
      End
      Begin MSMask.MaskEdBox MskPcr 
         Height          =   330
         Left            =   1320
         TabIndex        =   10
         Top             =   1635
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPcr 
         Bindings        =   "FrmRelPagtoRealizar.frx":31AC
         Height          =   330
         Left            =   2205
         TabIndex        =   11
         Top             =   1635
         Width           =   5805
         _ExtentX        =   10239
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "cere_cd_estruturado"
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
         Left            =   1320
         TabIndex        =   12
         Top             =   2030
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboConta 
         Bindings        =   "FrmRelPagtoRealizar.frx":31C1
         Height          =   330
         Left            =   2205
         TabIndex        =   13
         Top             =   2025
         Width           =   5805
         _ExtentX        =   10239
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
      Begin MSDataListLib.DataCombo CboCCorrente 
         Bindings        =   "FrmRelPagtoRealizar.frx":31D8
         Height          =   315
         Left            =   1815
         TabIndex        =   8
         Top             =   900
         Width           =   6195
         _ExtentX        =   10927
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "coco_cd_codigo"
         Text            =   ""
      End
      Begin Threed.SSCommand cmdLimpaPcr 
         Height          =   315
         Left            =   8040
         TabIndex        =   18
         Top             =   1635
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelPagtoRealizar.frx":31EF
         Picture         =   "FrmRelPagtoRealizar.frx":320B
      End
      Begin Threed.SSCommand cmdLimpaConta 
         Height          =   315
         Left            =   8040
         TabIndex        =   19
         Top             =   2025
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelPagtoRealizar.frx":331D
         Picture         =   "FrmRelPagtoRealizar.frx":3339
      End
      Begin MSDataListLib.DataCombo CboIdentificador 
         Bindings        =   "FrmRelPagtoRealizar.frx":344B
         Height          =   315
         Left            =   1320
         TabIndex        =   39
         Top             =   2415
         Width           =   6690
         _ExtentX        =   11800
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "iden_tx_descricao"
         BoundColumn     =   "iden_cd_Projeto"
         Text            =   ""
      End
      Begin Threed.SSCommand CmdLimparIdentif 
         Height          =   315
         Left            =   8040
         TabIndex        =   40
         Top             =   2400
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelPagtoRealizar.frx":346A
         Picture         =   "FrmRelPagtoRealizar.frx":38BC
      End
      Begin VB.Label LblIdentificador2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Identificador:"
         DataField       =   "c"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   100
         TabIndex        =   41
         Top             =   2450
         Width           =   1155
      End
      Begin VB.Label LblConta 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Contábil:"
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
         Left            =   60
         TabIndex        =   31
         Top             =   2100
         Width           =   1200
      End
      Begin VB.Label LblPcr 
         Alignment       =   1  'Right Justify
         Caption         =   "Centro Custo:"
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
         Left            =   60
         TabIndex        =   30
         Top             =   1695
         Width           =   1200
      End
      Begin VB.Label LblNomeFantasia 
         Alignment       =   1  'Right Justify
         Caption         =   "Fornecedor:"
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
         Left            =   60
         TabIndex        =   26
         Top             =   1320
         Width           =   1200
      End
      Begin VB.Label LblBanco 
         Alignment       =   1  'Right Justify
         Caption         =   "C/C:"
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
         TabIndex        =   25
         Top             =   960
         Width           =   1200
      End
   End
   Begin VB.Frame FraPeriodo 
      Caption         =   "Período (Pagamento)"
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
      Left            =   1560
      TabIndex        =   20
      Top             =   60
      Width           =   5490
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1080
         TabIndex        =   2
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   82116609
         CurrentDate     =   37459
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3480
         TabIndex        =   3
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   82116609
         CurrentDate     =   37459
      End
      Begin VB.Label LblInicio 
         Alignment       =   1  'Right Justify
         Caption         =   "Início:"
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
         Left            =   540
         TabIndex        =   24
         Top             =   345
         Width           =   495
      End
      Begin VB.Label LblFim 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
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
         Left            =   2940
         TabIndex        =   23
         Top             =   345
         Width           =   495
      End
   End
End
Attribute VB_Name = "FrmRelPagtoRealizar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XLT_FILTROEMPRESA As String 'Armazena o nome das empresas selecionadas

Private Sub CboCCorrente_Change()
    If CboCCorrente.Text <> "" Then
        DatBanco.Recordset.Bookmark = CboCCorrente.SelectedItem
        TxtCCorrente.Text = CboCCorrente.BoundText
    End If
End Sub

Private Sub CboConta_Change()
  If CboConta.Text <> "" Then
    DatConta.Recordset.Bookmark = CboConta.SelectedItem
    If DatConta.Recordset.Fields("plco_tx_tipo") <> "A" Then
      MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
      CboConta.BoundText = Mskconta.Text
      CboConta.SetFocus
      Exit Sub
    End If
    Mskconta.Text = CboConta.BoundText
  End If
End Sub

Private Sub CboPcr_Change()
    If CboPcr.Text <> "" Then
        DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
        If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
            MsgBox "Este item do Centro de Custo não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPcr.BoundText = MskPcr.Text
            CboPcr.SetFocus
            Exit Sub
        End If
        MskPcr.Text = CboPcr.BoundText
    End If
End Sub

Private Sub chkConsolidarEmpresas_Click()
    If chkConsolidarEmpresas.Value = 1 Then
    
        CboCCorrente.BoundText = 0
        CboCCorrente.Text = ""
        TxtCCorrente.Enabled = False
        CboCCorrente.Enabled = False
        
        CboPcr.BoundText = 0
        CboPcr.Text = ""
        MskPcr.Text = ""
        MskPcr.Enabled = False
        CboPcr.Enabled = False
        
        
        CboConta.BoundText = 0
        CboConta.Text = ""
        Mskconta = ""
        Mskconta.Enabled = False
        CboConta.Enabled = False
    
    Else
    
        TxtCCorrente.Enabled = True
        CboCCorrente.Enabled = True
        
        MskPcr.Enabled = True
        CboPcr.Enabled = True
    
        Mskconta.Enabled = True
        CboConta.Enabled = True
    End If

End Sub



Private Sub ChkMarcarTodos_Click()
    Dim XLI_I As Integer

    For XLI_I = 0 To lsbEmpresas.ListCount - 1
        lsbEmpresas.Selected(XLI_I) = ChkMarcarTodos.Value
    Next XLI_I
    
    If ChkMarcarTodos.Value Then
        ChkMarcarTodos.Caption = "Desmarcar todas"
    Else
        ChkMarcarTodos.Caption = "Marcar todas"
    End If
    
End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
    Dim FiltroStatus As String          'Filtro do Status que será apresentado no Relatório
    Dim FiltroPeriodo As String         'Filtro do Período que será apresentado no Relatório
    Dim FiltroBanco As String           'Filtro do Banco que será apresentado no Relatório
    Dim FiltroFornCli As String         'Filtro do Fonrcliente que será apresentado no Relatório
    Dim FiltroEmissao As String         'Filtro da Dt Emissão que será apresentado no Relatório
    Dim FiltroContaContabil As String   'Filtro da C.Contábil que será apresentado no Relatório
    Dim FiltroCentroCusto As String     'Filtro do C.Custo que será apresentado no Relatório
    Dim FiltroIdentificador As String   'Filtro do Identificador que será apresentado no Relatório
    Dim XStatus As String               'Status Escolhido
    Dim XStatus2 As String              'Status Escolhido
    Dim XLT_TITULO As String            'Título enviado para o relatório
    Dim XStatus3 As String
    Dim XLT_EMPRESAS As String
    Dim XExibir As String
    Dim XExibir2 As String
    Dim XExibir3 As String
    Dim XExibir4 As String
    
    FrmRelPagtoRealizar.MousePointer = vbHourglass
    
    'Pagamento ou Recebimento
    If XFormulario = "RelPagtoAnalitico" Or XFormulario = "RelPagtoSintetico" Or XFormulario = "RelPagtoAnaliticoCompetencia" Then
        XGT_SELECAO = "(ConsFINRelFinanceiros.dupl_tx_debcred = 'D')"
    Else
        XGT_SELECAO = "(ConsFINRelFinanceiros.dupl_tx_debcred = 'C')"
    End If
    XGT_CONJUNCAO = " AND "
    
    'Período
    If XFormulario = "RelPagtoAnaliticoCompetencia" Then 'Filtrar pela Data de competência
        If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "(ConsFINRelFinanceiros.nofi_dt_entrada >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
                " AND ConsFINRelFinanceiros.nofi_dt_entrada <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " )"
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Período (Data Entrada): " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
        ElseIf (Not IsNull(dtpInicio.Value) And IsNull(dtpFim.Value)) Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "(ConsFINRelFinanceiros.nofi_dt_entrada >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ")"
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Período (Data Entrada): A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
        ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "(ConsFINRelFinanceiros.nofi_dt_entrada <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Período (Data Entrada): Até " & Format$(dtpFim.Value, "dd/mm/yy")
        Else
            FiltroPeriodo = "Período (Data Entrada): Geral"
        End If
    Else
        If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "((ConsFINRelFinanceiros.dupl_dt_vencimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
                " AND ConsFINRelFinanceiros.dupl_dt_vencimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & _
                " AND ConsFINRelFinanceiros.dupl_tx_status <> 'R')" & _
                " OR (ConsFINRelFinanceiros.dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
                " AND ConsFINRelFinanceiros.dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & _
                " AND ConsFINRelFinanceiros.dupl_tx_status = 'R'))"
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
        ElseIf (Not IsNull(dtpInicio.Value) And IsNull(dtpFim.Value)) Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "((ConsFINRelFinanceiros.dupl_dt_vencimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
                " AND ConsFINRelFinanceiros.dupl_tx_status <> 'R')" & _
                " OR (ConsFINRelFinanceiros.dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
                " AND ConsFINRelFinanceiros.dupl_tx_status = 'R'))"
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
        ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "((ConsFINRelFinanceiros.dupl_dt_vencimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & _
                " AND ConsFINRelFinanceiros.dupl_tx_status <> 'R')" & _
                " OR (ConsFINRelFinanceiros.dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & _
                " AND ConsFINRelFinanceiros.dupl_tx_status = 'R'))"
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "dd/mm/yy")
        Else
            FiltroPeriodo = "Período: Geral"
        End If
    End If
    'Emissao (Apenas para os relatórios de Contas a Receber)
    If XFormulario = "RelRecebAnalitico" Or XFormulario = "RelRecebSintetico" Then
        If (Not IsNull(dtpIniEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "(ConsFINRelFinanceiros.nofi_dt_emissao >= " & FunNuloData(dtpIniEmissao.Value, NomeSgbd) & _
                " AND ConsFINRelFinanceiros.nofi_dt_emissao <= " & FunNuloData(dtpFimEmissao.Value, NomeSgbd) & ")"
            XGT_CONJUNCAO = " AND "
            FiltroEmissao = "Emissão: " & Format$(dtpIniEmissao.Value, "dd/mm/yy") & " a " & _
            Format$(dtpFimEmissao.Value, "dd/mm/yy")
        ElseIf (Not IsNull(dtpIniEmissao.Value)) And (IsNull(dtpFimEmissao.Value)) Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "(ConsFINRelFinanceiros.nofi_dt_emissao >= " & FunNuloData(dtpIniEmissao.Value, NomeSgbd) & ")"
                XGT_CONJUNCAO = " AND "
                FiltroEmissao = "Emissão: A partir de " & FunNuloData(dtpIniEmissao.Value, NomeSgbd)
        ElseIf (IsNull(dtpIniEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "(ConsFINRelFinanceiros.nofi_dt_emissao <= " & FunNuloData(dtpFimEmissao.Value, NomeSgbd) & ")"
            XGT_CONJUNCAO = " AND "
            FiltroEmissao = "Emissão: Até " & Format$(dtpFimEmissao.Value, "dd/mm/yy")
        Else
            FiltroEmissao = "Emissão: Geral"
        End If
    End If
                    
    'Status
    If ChkPrevisto.Value = ChkCompromissado.Value And ChkPrevisto.Value = ChkRealizado.Value And ChkPrevisto.Value = ChkCancelado.Value Then
        FiltroStatus = "Status: Geral"
        XStatus = "T" 'Todos
    Else
        If ChkPrevisto.Value = 1 Then
            If ChkCompromissado.Value = 1 Then  'Previsto e Compromissado
                XStatus = "P"
                XStatus2 = "C"
                FiltroStatus = "Status: Previsto e Compromissado"
                XLT_TITULO = "a Realizar"
            ElseIf ChkRealizado.Value = 1 Then  'Previsto e Realizado
                XStatus = "P"
                XStatus2 = "R"
                FiltroStatus = "Status: Previsto e Realizado"
                XLT_TITULO = "Previstos e Realizados"
            ElseIf ChkCancelado.Value = 1 Then ' Previsto e Cancelado
                XStatus = "P"
                XStatus2 = "X"
                FiltroStatus = "Status: Previsto e Cancelado"
                XLT_TITULO = "Previstos e Cancelados"
            Else
                XStatus = "P" 'Previsto
                FiltroStatus = "Status: Previsto"
                XLT_TITULO = "a Realizar"
            End If
        ElseIf ChkCompromissado.Value = 1 Then
            If ChkRealizado.Value = 1 Then   'Compromissado e Realizado
                XStatus = "C"
                XStatus2 = "R"
                FiltroStatus = "Status: Compromissado e Realizado"
                XLT_TITULO = "Compromissados e Realizados"
            ElseIf ChkCancelado.Value = 1 Then 'Compromissado e Cancelado
                XStatus = "C"
                XStatus2 = "X"
                FiltroStatus = "Status: Compromissado e Cancelado"
                XLT_TITULO = "Compromissados e Cancelados"
            Else
                XStatus = "C" 'Compromissado
                FiltroStatus = "Status: Compromissado"
                XLT_TITULO = "a Realizar"
            End If
        ElseIf ChkRealizado.Value = 1 Then
            If ChkCancelado.Value = 1 Then
                XStatus = "R" 'Realizado e Cancelado
                XStatus2 = "X"
                FiltroStatus = "Status: Realizado e Cancelado"
                XLT_TITULO = "Realizados e Cancelados"
            End If
            End If
        'Else
        If ChkCancelado.Value = 0 And ChkRealizado.Value = 1 And ChkCompromissado.Value = 0 And ChkPrevisto.Value = 0 Then
            XStatus = "R" 'Realizado
            FiltroStatus = "Status: Realizado"
            XLT_TITULO = "Realizados"
        End If
'        End If
        
        If ChkCancelado.Value = 1 And XStatus2 = "" And XStatus3 = "" Then
            XStatus = "X" 'Cancelado
            FiltroStatus = "Status: Cancelado"
            XLT_TITULO = " Cancelados"
        End If
        End If
        
        If XStatus <> "T" Then
          If ChkPrevisto.Value = 1 Then
            If ChkCompromissado.Value = 1 Then
              If ChkRealizado.Value = 1 Then  'Previsto, Compromissado e Realizado
                XStatus = "P"
                XStatus2 = "C"
                XStatus3 = "R"
                FiltroStatus = "Status: Previsto, Compromissado e Realizado"
                XLT_TITULO = " a Realizar e Realizados"
               End If
            End If
            If ChkCancelado.Value = 1 Then
              If ChkRealizado.Value = 1 Then  'Previsto, Realizado e Cancelado
                XStatus = "P"
                XStatus2 = "X"
                XStatus3 = "R"
                FiltroStatus = "Status: Previsto, Realizado e Cancelado"
                XLT_TITULO = " Previstos, Realizados e Cancelados"
              End If
            End If
            If ChkCompromissado.Value = 1 Then
              If ChkCancelado.Value = 1 Then  'Previsto, Compromissado e Cancelado
                XStatus = "P"
                XStatus2 = "C"
                XStatus3 = "X"
                FiltroStatus = "Status: Previsto, Compromissado e Cancelado"
                XLT_TITULO = " a Realizar e Cancelados"
              End If
            End If
         End If
  

        If XStatus <> "T" Then
        If ChkCompromissado.Value = 1 Then
            If ChkRealizado.Value = 1 Then
              If ChkCancelado.Value = 1 Then  'Compromissado, Realizadoe Cancelado
                XStatus = "C"
                XStatus2 = "R"
                XStatus3 = "X"
               FiltroStatus = "Status: Compromissado, Realizado e Cancelado"
               XLT_TITULO = " Compromissados, Realizados e Cancelados"
              End If
            End If
            End If
        End If
        End If

         
        If XStatus3 <> "" Then 'Foram escolhidos três status
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "(ConsFINRelFinanceiros.dupl_tx_status = '" & XStatus & "'" & _
            " OR ConsFINRelFinanceiros.dupl_tx_status = '" & XStatus2 & "' or ConsFINRelFinanceiros.dupl_tx_status = '" & XStatus3 & "')"
        ElseIf XStatus2 <> "" Then 'Foram escolhidos dois status
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "(ConsFINRelFinanceiros.dupl_tx_status = '" & XStatus & "'" & _
            " OR ConsFINRelFinanceiros.dupl_tx_status = '" & XStatus2 & "')"
        ElseIf XStatus <> "" And XStatus <> "T" Then 'Foi escolhido apenas um status
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINRelFinanceiros.dupl_tx_status = '" & XStatus & "'"
        End If
    
    
    'Fornecedor
    If Trim$(CboFornecedor.Text) <> "" Then
        XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINRelFinanceiros.focl_cd_forncli = " & CboFornecedor.BoundText & " "
        If DatFornecedor.Recordset.Fields("focl_tx_classe") = "F" Then
            FiltroFornCli = "Fornecedor: " & Trim$(CboFornecedor.Text)
        Else
            FiltroFornCli = "Cliente: " & Trim$(CboFornecedor.Text)
        End If
    Else
        If DatFornecedor.Recordset.Fields("focl_tx_classe") = "F" Then
            FiltroFornCli = "Fornecedor: Geral"
        Else
            FiltroFornCli = "Cliente: Geral"
        End If
    End If
            
    'Banco
    If Trim$(CboCCorrente.Text) <> "" Then
        DatBanco.Recordset.Bookmark = CboCCorrente.SelectedItem
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "ConsFINRelFinanceiros.coco_cd_codigo = " + CStr(CboCCorrente.BoundText)
        FiltroBanco = "Banco Início: " & Trim$(DatBanco.Recordset.Fields("banc_tx_descricao")) & _
            " Agência: " & Trim$(DatBanco.Recordset.Fields("coco_nm_agencia")) & " Conta: " _
            & Trim$(DatBanco.Recordset.Fields("coco_tx_conta")) & ""
    Else
        FiltroBanco = "Banco, Agência e Conta: Geral"
        XGT_SELECAO = XGT_SELECAO & " AND (ConsFINRelFinanceiros.dupl_tx_NaoRelFinanceiro IS NULL OR " & _
                      "ConsFINRelFinanceiros.dupl_tx_NaoRelFinanceiro <> 'X')"
    End If
    
    'Centro de Custo
    If Trim$(CboPcr.Text) <> "" Then
        DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "ConsFINRelFinanceiros.cere_cd_estruturado = '" & DatPcr.Recordset.Fields("cere_cd_estruturado") & "'"
        FiltroCentroCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
            " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
    Else
        FiltroCentroCusto = "Centro de Custo: Geral"
    End If
    
    'Conta Contábil
    If Trim$(CboConta.Text) <> "" Then
        DatConta.Recordset.Bookmark = CboConta.SelectedItem
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "ConsFINRelFinanceiros.plco_cd_conta = '" & DatConta.Recordset.Fields("plco_cd_conta") & "'"
        FiltroContaContabil = "Conta Contábil: " + DatConta.Recordset.Fields("plco_tx_desccontabil").Value
    Else
        FiltroContaContabil = "Conta Contábil: Geral"
    End If
    
    'Identificador
    If Trim$(CboIdentificador.Text) <> "" Then
        DatIdentificador.Recordset.Bookmark = CboIdentificador.SelectedItem
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "ConsFINRelFinanceiros.iden_cd_Projeto = " & DatIdentificador.Recordset.Fields("iden_cd_Projeto") & ""
        FiltroIdentificador = "Identificador: " + DatIdentificador.Recordset.Fields("iden_tx_Descricao").Value
    Else
        FiltroIdentificador = "Identificador: Geral"
    End If
    
    If (PCliente = "QUALIDADOS") Then
        If ChkNFservico.Value = ChkTarifasBancarias.Value And ChkNFservico.Value = ChkImpostos.Value And ChkNFservico.Value = ChkTransfBancaria.Value Then
            If ChkNFservico.Value = 1 Then
                XExibir = 112 'TARIFAS BANCÁRIAS
                XExibir2 = 113 'IMPOSTOS
                XExibir3 = 124 'NOTA FISCAL FATURA DE SERVIÇO
                XExibir4 = 89 'TRANSFERÊNCIA BANCÁRIA
            Else
                XExibir = "T"
            End If
        Else
            If ChkNFservico.Value = 1 Then
                If ChkTarifasBancarias.Value = 1 Then  'NF Fatura Serviço e TARIFAS BANCÁRIAS
                    XExibir = 124
                    XExibir2 = 112
                ElseIf ChkImpostos.Value = 1 Then  'NF Fatura Serviço e Impostos
                    XExibir = 124
                    XExibir2 = 113
                ElseIf ChkTransfBancaria.Value = 1 Then ' NF Fatura Serviço e Transf. Bancária
                    XExibir = 124
                    XExibir2 = 89
                Else
                    XExibir = 124 'NF Fatura Serviço
                End If
            ElseIf ChkTarifasBancarias.Value = 1 Then
                If ChkImpostos.Value = 1 Then   'TARIFAS BANCÁRIAS e Impostos
                    XExibir = 112
                    XExibir2 = 113
                ElseIf ChkTransfBancaria.Value = 1 Then 'TARIFAS BANCÁRIAS e Transf. Bancária
                    XExibir = 112
                    XExibir2 = 89
                Else
                    XExibir = 112 'TARIFAS BANCÁRIAS
                End If
            ElseIf ChkImpostos.Value = 1 Then
                If ChkTransfBancaria.Value = 1 Then
                    XExibir = 113 'Impostos e Transf. Bancária
                    XExibir2 = 89
                Else
                    XExibir = 113 'Impostos
                End If
            End If
            
            If ChkTransfBancaria.Value = 1 And XExibir = "" And XExibir2 = "" Then
                XExibir = 89
            End If
        End If
        
        If XExibir <> "T" Then
            If ChkNFservico.Value = 1 Then
                If ChkTarifasBancarias.Value = 1 Then
                    If ChkImpostos.Value = 1 Then
                        XExibir = 124
                        XExibir2 = 112
                        XExibir3 = 113
                    End If
                End If
                If ChkTransfBancaria.Value = 1 Then
                    If ChkImpostos.Value = 1 Then
                        XExibir = 124
                        XExibir2 = 89
                        XExibir3 = 113
                    End If
                End If
                If ChkTarifasBancarias.Value = 1 Then
                    If ChkTransfBancaria.Value = 1 Then
                        XExibir = 124
                        XExibir2 = 112
                        XExibir3 = 89
                    End If
                End If
            End If
            
            If ChkTarifasBancarias.Value = 1 Then
                If ChkImpostos.Value = 1 Then
                    If ChkTransfBancaria.Value = 1 Then
                        XExibir = 112
                        XExibir2 = 113
                        XExibir3 = 89
                    End If
                End If
            End If
        End If
        
        If XExibir4 <> "" Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINRelFinanceiros.tido_cd_TipoDoc IN (" & XExibir & ", " & XExibir2 & ", " & XExibir3 & ", " & XExibir4 & ")"
        ElseIf XExibir3 <> "" Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINRelFinanceiros.tido_cd_TipoDoc IN (" & XExibir & ", " & XExibir2 & ", " & XExibir3 & ")"
        ElseIf XExibir2 <> "" Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINRelFinanceiros.tido_cd_TipoDoc IN (" & XExibir & ", " & XExibir2 & ")"
        ElseIf XExibir <> "" And XExibir <> "T" Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINRelFinanceiros.tido_cd_TipoDoc IN (" & XExibir & ")"
        End If
    End If
    
    'Recupera os códigos das empresas selecionadas
    XLT_EMPRESAS = BuscarEmpresasSelecionadas
    XLT_FILTROEMPRESA = "Empresas: " & XLT_FILTROEMPRESA
    
    XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINRelFinanceiros.empr_cd_empresa IN (" & XLT_EMPRESAS & ")"
    
    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelFinanceiros WHERE " & XGT_SELECAO)
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        FrmRelPagtoRealizar.MousePointer = vbDefault
        Exit Sub
    End If
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
    
    'Carrega os relatórios
    If XFormulario = "RelPagtoAnalitico" Or XFormulario = "RelPagtoAnaliticoCompetencia" Then
        If XFormulario = "RelPagtoAnaliticoCompetencia" Then
            FrmVisRelatorios.Caption = "Relação de Pagamentos - Analítico (Por Data de Entrada)"
        Else
            FrmVisRelatorios.Caption = "Relação de Pagamentos - Analítico"
        End If
        
        If XGB_PQUALIEST Then
            If chkDestacarDistribuicao.Value = Unchecked Then
                Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelPagtoRealizarCEstoque.rpt")
            Else
                Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelPagtoRealizarSemDestacarDistribuicao.rpt")
            End If
        Else
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelPagtoRealizar.rpt")
        End If
    ElseIf XFormulario = "RelPagtoSintetico" Then
        FrmVisRelatorios.Caption = "Relação de Pagamentos - Sintético"
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelPagtoRealizarSintetico.rpt")
    ElseIf XFormulario = "RelRecebAnalitico" Then
        FrmVisRelatorios.Caption = "Relação de Recebimentos - Analítico"
        If chkExibirColunaIdentificador.Value = 0 Then
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelRecebRealizar.rpt")
        Else
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelRecebRealizarComIdentificador.rpt")
        End If
    ElseIf XFormulario = "RelRecebSintetico" Then
        FrmVisRelatorios.Caption = "Relação de Recebimentos - Sintético"
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelRecebRealizarSintetico.rpt")
    End If
    
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
    
    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("Periodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
        .GetItemByName("Banco").Text = Chr(34) & FiltroBanco & Chr(34)
        .GetItemByName("Fornecedor").Text = Chr(34) & FiltroFornCli & Chr(34)
        If (chkConsolidarEmpresas.Value = 0) Then
        .GetItemByName("CodEmpresa").Text = PCodEmpresa
        End If
        .GetItemByName("FiltroCentroCusto").Text = Chr(34) + FiltroCentroCusto + Chr(34)
        .GetItemByName("FiltroContaContabil").Text = Chr(34) & FiltroContaContabil & Chr(34)
        .GetItemByName("Titulo").Text = Chr(34) & XLT_TITULO & Chr(34)
        If FraStatus.Visible = True Then
            .GetItemByName("Status").Text = Chr(34) & FiltroStatus & Chr(34)
        End If
        If XFormulario = "RelRecebAnalitico" Or XFormulario = "RelRecebSintetico" Then
            .GetItemByName("Emissao").Text = Chr(34) & FiltroEmissao & Chr(34)
        End If
        .GetItemByName("FiltroEmpresa").Text = Chr(34) & XLT_FILTROEMPRESA & Chr(34)
        
        If chkExibirColunaIdentificador.Value = 1 Then
            .GetItemByName("FiltroIdentificador").Text = Chr(34) & FiltroIdentificador & Chr(34)
        End If
    End With
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    FrmRelPagtoRealizar.MousePointer = vbDefault
End Sub

Private Sub CmdLimpaConta_Click()
  CboConta.BoundText = 0
  CboConta.Text = ""
  Mskconta = ""
End Sub

Private Sub CmdLimpaPcr_Click()
    CboPcr.BoundText = 0
    CboPcr.Text = ""
    MskPcr.Text = ""
End Sub

Private Sub CmdLimparBcInicio_Click()
    CboCCorrente.BoundText = 0
    CboCCorrente.Text = ""
End Sub

Private Sub CmdLimparForn_Click()
    CboFornecedor.BoundText = 0
    CboFornecedor.Text = ""
End Sub

Private Sub CmdLimparIdentif_Click()
  CboIdentificador.BoundText = 0
  CboIdentificador.Text = ""
End Sub

Private Sub dtpFim_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)

End Sub

Private Sub dtpFimEmissao_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)

End Sub

Private Sub dtpIniEmissao_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)

End Sub

Private Sub Form_Load()
  Dim Diferencial As Integer

  
  subManutencaoJanelasAtivas "I", "FrmRelPagtoRealizar"
'  Alteração filtro CC por CGC Raiz - Samuel 27/09/18
  If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
    subConectarControleDadosNV DatBanco, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
  Else
    subConectarControleDadosNV DatBanco, "SELECT * FROM ConsGENCCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
  End If
  subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and cere_tx_tipo = 'A' ORDER BY cere_cd_estruturado", Estatico
  subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo where empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
  subConectarControleDadosNV DatIdentificador, "SELECT * FROM Identificadores ORDER BY iden_tx_descricao", Estatico
  
  
  'Dim XLT_EMPRESA As String
  'Dim XLO_EMPRESA As ADODB.Recordset 'Utilizado para verificar o cliente que está executando
  
  



  
  Set Formulario = FrmRelPagtoRealizar
  Diferencial = 0
  
  'Pagamentos
  If XFormulario = "RelPagtoAnalitico" Then
    FrmRelPagtoRealizar.Caption = "Relação de Pagamentos - Analítico"
    subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'F' ORDER BY focl_tx_fantasia ", Estatico
    FraPeriodo.Caption = "Período (Vencimento/Pagamento)"
    chkDestacarDistribuicao.Visible = True
  ElseIf XFormulario = "RelPagtoAnaliticoCompetencia" Then
    FrmRelPagtoRealizar.Caption = "Relação de Pagamentos - Analítico (Por Data de Entrada)"
    subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'F' ORDER BY focl_tx_fantasia ", Estatico
    FraPeriodo.Caption = "Período (Entrada)"
  ElseIf XFormulario = "RelPagtoSintetico" Then
    FrmRelPagtoRealizar.Caption = "Relação de Pagamentos - Sintético"
    subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'F' ORDER BY focl_tx_fantasia ", Estatico
    FraPeriodo.Caption = "Período (Vencimento/Pagamento)"
  'Recebimentos
  ElseIf XFormulario = "RelRecebAnalitico" Then
    subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'C' ORDER BY focl_tx_fantasia ", Estatico
    FrmRelPagtoRealizar.Caption = "Relação de Recebimentos - Analítico"
    FraPeriodo.Caption = "Período (Vencimento/Recebimento)"
    LblNomeFantasia.Caption = "Cliente: "
    FraEmissao.Visible = True
    FraPeriodo.Left = FraEmissao.Left + FraEmissao.Width + 90
    FraPeriodo.Width = FraEmissao.Width
    LblInicio.Left = Lbliniemissao.Left
    LblFim.Left = Lblfimemissao.Left
    dtpInicio.Left = dtpIniEmissao.Left
    dtpFim.Left = dtpFimEmissao.Left
    chkExibirColunaIdentificador.Visible = True
  ElseIf XFormulario = "RelRecebSintetico" Then
    subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'C' ORDER BY focl_tx_fantasia ", Estatico
    FrmRelPagtoRealizar.Caption = "Relação de Recebimentos - Sintético"
    FraPeriodo.Caption = "Período (Vencimento/Recebimento)"
    LblNomeFantasia.Caption = "Cliente: "
    FraEmissao.Visible = True
    FraPeriodo.Left = FraEmissao.Left + FraEmissao.Width + 90
    FraPeriodo.Width = FraEmissao.Width
    LblInicio.Left = Lbliniemissao.Left
    LblFim.Left = Lblfimemissao.Left
    dtpInicio.Left = dtpIniEmissao.Left
    dtpFim.Left = dtpFimEmissao.Left
  End If
  
  LblBanco.Top = LblBanco.Top - Diferencial
  CboCCorrente.Top = CboCCorrente.Top - Diferencial
  CmdLimparBcInicio.Top = CmdLimparBcInicio.Top - Diferencial
  LblNomeFantasia.Top = LblNomeFantasia.Top - Diferencial
  CboFornecedor.Top = CboFornecedor.Top - Diferencial
  CmdLimparForn.Top = CmdLimparForn.Top - Diferencial
  LblPcr.Top = LblPcr.Top - Diferencial
  MskPcr.Top = MskPcr.Top - Diferencial
  CboPcr.Top = CboPcr.Top - Diferencial
  cmdLimpaPcr.Top = cmdLimpaPcr.Top - Diferencial
  CmdImprimir.Top = CmdImprimir.Top - Diferencial
  CmdCancelar.Top = CmdCancelar.Top - Diferencial
  LblConta.Top = LblConta.Top - Diferencial
  Mskconta.Top = Mskconta.Top - Diferencial
  CboConta.Top = CboConta.Top - Diferencial
  cmdLimpaConta.Top = cmdLimpaConta.Top - Diferencial
  FraEscopo.Height = FraEscopo.Height - Diferencial
  FrmRelPagtoRealizar.Height = FrmRelPagtoRealizar.Height - Diferencial
  chkDestacarDistribuicao.Top = chkDestacarDistribuicao.Top - Diferencial
  
'  SubQOpenRecordset XLO_EMPRESA, "SELECT TOP 1 empr_tx_cliente FROM empresas WHERE empr_tx_cliente IS NOT NULL", Estatico
'
'
'  While Not XLO_EMPRESA.EOF
'    XLT_EMPRESA = XLO_EMPRESA!empr_tx_cliente
'    XLO_EMPRESA.MoveNext
'  Wend
'  XLO_EMPRESA.Close
'  Set XLO_EMPRESA = Nothing
  
  
'  If (XLT_EMPRESA = "RJ") Then
'        fraEmpresa.Visible = True
'  Else
'        fraEmpresa.Visible = False
'        FraEscopo.Top = 900
'        CmdImprimir.Top = 3720
'        CmdCancelar.Top = 3720
'        Me.Height = 4755
'        chkDestacarDistribuicao.Top = 3500
'  End If

   'Adiciona as empresas cadastradas à lista
   CarregaListaEmpresas
  
End Sub

Private Sub FraEmissao_DragDrop(Source As Control, X As Single, Y As Single)

End Sub

Private Sub MskConta_GotFocus()
'  Call SelecionaMSK(Mskconta)
End Sub

Private Sub MskConta_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then mskConta_LostFocus
End Sub

Private Sub mskConta_LostFocus()
  If Mskconta.Text <> "" Then
    If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
        Mskconta.Text = Format(Mskconta.Text, XGT_MSKCODREDUZIDO)
    End If
    CboConta.BoundText = Mskconta.Text
    If CboConta.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
      Mskconta.SetFocus
    End If
  End If
End Sub

Private Sub MskPcr_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then MskPcr_LostFocus
End Sub

Private Sub MskPcr_LostFocus()
    MskPcr.PromptInclude = False
    If MskPcr.Text <> "" Then
        If Len(MskPcr.Text) <> Len(pPCRmascara) And pPCRnivel = 1 Then
            MskPcr.Text = funFormataCCusto(MskPcr.Text)
        End If
        MskPcr.Mask = pPCRmascara
        MskPcr.PromptInclude = True
        CboPcr.BoundText = MskPcr.Text
        If CboPcr.Text = "" Then
            MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            If MskPcr.Visible = True Then MskPcr.SetFocus
        End If
    End If
    MskPcr.PromptInclude = True
End Sub

Private Sub SSFrame1_Click()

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


Private Sub CarregaListaEmpresas()
    Dim XLO_EMPRESA As ADODB.Recordset
    Dim XLT_SQL As String
    Dim XLI_INDICEEMPRESAATUAL As Integer
    Dim XLI_I As Integer
    
    XLT_SQL = "SELECT Empresas.empr_cd_Empresa, empr_tx_Fantasia, empr_tx_RazaoSocial, empr_tx_CGC " & _
               "FROM Empresas INNER JOIN FuncionarioEmpresa ON FuncionarioEmpresa.empr_cd_empresa = Empresas.empr_cd_empresa " & _
               "WHERE FuncionarioEmpresa.func_cd_operador = " & func_cd_operador & " " & _
               "ORDER BY empr_tx_Fantasia "
  
    SubQOpenRecordset XLO_EMPRESA, XLT_SQL, Estatico
    
    If Not XLO_EMPRESA.EOF Then
        XLI_INDICEEMPRESAATUAL = 0
        XLO_EMPRESA.MoveFirst
        While Not XLO_EMPRESA.EOF
          
          'Adiciona a empresa à lista
          lsbEmpresas.AddItem (XLO_EMPRESA.Fields("empr_cd_Empresa").Value & " - " & XLO_EMPRESA.Fields("empr_tx_Fantasia").Value & " (" & XLO_EMPRESA.Fields("empr_tx_CGC").Value & ")")
          
          'Guarda o indice da empresa atual que foi adiciona na lista
          If XLO_EMPRESA.Fields("empr_cd_Empresa").Value = PCodEmpresa Then
              XLI_INDICEEMPRESAATUAL = XLI_I
          End If
        
          XLI_I = XLI_I + 1
          XLO_EMPRESA.MoveNext
          
        Wend
        
        'Seleciona a empresa atual na lista
        lsbEmpresas.Selected(XLI_INDICEEMPRESAATUAL) = True
        
    End If

  XLO_EMPRESA.Close
  Set XLO_EMPRESA = Nothing
  
End Sub

Public Function BuscarEmpresasSelecionadas() As String
    Dim XLT_CODEMPRESAS As String
    Dim XLI_I As Integer
    
    XLT_CODEMPRESAS = ""
    XLT_FILTROEMPRESA = ""

    For XLI_I = 0 To lsbEmpresas.ListCount - 1
        If lsbEmpresas.Selected(XLI_I) Then
              XLT_CODEMPRESAS = XLT_CODEMPRESAS & RTrim(LTrim(Split(lsbEmpresas.List(XLI_I), "-")(0))) & ", "
              XLT_FILTROEMPRESA = XLT_FILTROEMPRESA & RTrim(Split(lsbEmpresas.List(XLI_I), "(")(0)) & ", "
        End If
            
    Next XLI_I
    
    If XLT_CODEMPRESAS = "" Then
        XLT_CODEMPRESAS = "0"
    Else
        XLT_CODEMPRESAS = Mid(XLT_CODEMPRESAS, 1, Len(XLT_CODEMPRESAS) - 2)
        XLT_FILTROEMPRESA = Mid(XLT_FILTROEMPRESA, 1, Len(XLT_FILTROEMPRESA) - 2)
    End If
    
    BuscarEmpresasSelecionadas = XLT_CODEMPRESAS

End Function

