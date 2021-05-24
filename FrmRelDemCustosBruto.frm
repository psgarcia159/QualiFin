VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelDemCustosBruto 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Demonstrativo de Custos por Centro de Custos -  Bruto"
   ClientHeight    =   7725
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9660
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelDemCustosBruto.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7725
   ScaleWidth      =   9660
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Caption         =   "Tipo:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   795
      Left            =   120
      TabIndex        =   26
      Top             =   360
      Width           =   2235
      Begin VB.OptionButton optSintetico 
         Caption         =   "Sintético"
         Height          =   255
         Left            =   1200
         TabIndex        =   41
         Top             =   360
         Width           =   975
      End
      Begin VB.OptionButton optAnalitico 
         Caption         =   "Analítico"
         Height          =   495
         Left            =   120
         TabIndex        =   40
         Top             =   240
         Value           =   -1  'True
         Width           =   975
      End
   End
   Begin MSAdodcLib.Adodc DatIdentificador 
      Height          =   330
      Left            =   0
      Top             =   7920
      Visible         =   0   'False
      Width           =   2985
      _ExtentX        =   5265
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
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir..."
      Height          =   375
      Left            =   6600
      TabIndex        =   24
      Top             =   7200
      Width           =   1395
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   8160
      TabIndex        =   23
      Top             =   7200
      Width           =   1395
   End
   Begin VB.Frame FraEscopo 
      Caption         =   "Escopo:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6975
      Left            =   0
      TabIndex        =   0
      Top             =   120
      Width           =   9570
      Begin VB.Frame Frame4 
         Caption         =   "Empresa"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1575
         Left            =   120
         TabIndex        =   53
         Top             =   5280
         Width           =   9255
         Begin VB.ListBox lsbEmpresas 
            Height          =   1185
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   54
            Top             =   240
            Width           =   9015
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Regime:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   795
         Left            =   2400
         TabIndex        =   50
         Top             =   240
         Width           =   2835
         Begin VB.OptionButton optCaixa 
            Caption         =   "Caixa"
            Height          =   495
            Left            =   120
            TabIndex        =   52
            Top             =   240
            Value           =   -1  'True
            Width           =   975
         End
         Begin VB.OptionButton optCompetencia 
            Caption         =   "Competência"
            Height          =   255
            Left            =   1320
            TabIndex        =   51
            Top             =   360
            Width           =   1455
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Pendente"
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
         TabIndex        =   47
         Top             =   2040
         Width           =   4680
         Begin VB.OptionButton optTodos 
            Caption         =   "Todos"
            Height          =   255
            Left            =   360
            TabIndex        =   49
            Top             =   360
            Value           =   -1  'True
            Width           =   975
         End
         Begin VB.OptionButton optPendentes 
            Caption         =   "Apenas Pendentes"
            Height          =   255
            Left            =   2160
            TabIndex        =   48
            Top             =   360
            Width           =   1815
         End
      End
      Begin VB.Frame FraCompetencia 
         Caption         =   "Competência"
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
         Left            =   4920
         TabIndex        =   42
         Top             =   2040
         Width           =   4365
         Begin MSComCtl2.DTPicker dtpFimCompetencia 
            Height          =   315
            Left            =   2760
            TabIndex        =   43
            Top             =   300
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   105381889
            CurrentDate     =   37460
         End
         Begin MSComCtl2.DTPicker dtpInicioCompetencia 
            Height          =   315
            Left            =   600
            TabIndex        =   46
            Top             =   300
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   105381889
            CurrentDate     =   37460
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            Caption         =   "Início:"
            Height          =   255
            Left            =   105
            TabIndex        =   45
            Top             =   345
            Width           =   465
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Fim:"
            Height          =   255
            Left            =   2310
            TabIndex        =   44
            Top             =   360
            Width           =   375
         End
      End
      Begin VB.TextBox TxtCCorrente 
         Height          =   330
         Left            =   1410
         MaxLength       =   4
         TabIndex        =   37
         Top             =   3600
         Width           =   450
      End
      Begin VB.CheckBox ChkCCAcumula 
         Caption         =   "Acumula pelo Centro de Custo selecionado ou Geral"
         Height          =   210
         Left            =   1320
         TabIndex        =   35
         Top             =   4080
         Value           =   1  'Checked
         Width           =   4215
      End
      Begin VB.Frame fraNivel 
         Caption         =   " Nível: "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1050
         Left            =   7440
         TabIndex        =   32
         Top             =   3960
         Width           =   1935
         Begin VB.OptionButton optNivelAnalitico 
            Caption         =   "Nível Analítico"
            Height          =   195
            Left            =   180
            TabIndex        =   34
            Top             =   660
            Width           =   1395
         End
         Begin VB.OptionButton optTodosNiveis 
            Caption         =   "Todos os Níveis"
            Height          =   195
            Left            =   180
            TabIndex        =   33
            Top             =   360
            Value           =   -1  'True
            Width           =   1635
         End
      End
      Begin Threed.SSFrame FraMoeda 
         Height          =   1050
         Left            =   5640
         TabIndex        =   1
         Top             =   3960
         Width           =   1680
         _Version        =   65536
         _ExtentX        =   2963
         _ExtentY        =   1852
         _StockProps     =   14
         Caption         =   "Valores em:"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.CheckBox ChkReal 
            Caption         =   "Real"
            Height          =   225
            Left            =   225
            TabIndex        =   2
            Top             =   285
            Value           =   1  'Checked
            Width           =   615
         End
         Begin MSDataListLib.DataCombo CboMoedas 
            Bindings        =   "FrmRelDemCustosBruto.frx":2AFA
            Height          =   315
            Left            =   180
            TabIndex        =   3
            Top             =   585
            Width           =   1350
            _ExtentX        =   2381
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "moed_tx_descricao"
            BoundColumn     =   "moed_cd_codmoeda"
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
      End
      Begin MSMask.MaskEdBox Mskconta 
         Height          =   330
         Left            =   1410
         TabIndex        =   4
         Top             =   2880
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo CboPlanoContas 
         Bindings        =   "FrmRelDemCustosBruto.frx":2B12
         Height          =   330
         Left            =   2325
         TabIndex        =   5
         Top             =   2880
         Width           =   6660
         _ExtentX        =   11748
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
      Begin MSMask.MaskEdBox MskPcr 
         Height          =   330
         Left            =   1410
         TabIndex        =   6
         Top             =   3240
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   20
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPcr 
         Bindings        =   "FrmRelDemCustosBruto.frx":2B29
         Height          =   330
         Left            =   2325
         TabIndex        =   7
         Top             =   3240
         Width           =   6660
         _ExtentX        =   11748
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
      Begin Threed.SSCommand cmdLimparConta 
         Height          =   315
         Left            =   9030
         TabIndex        =   8
         Top             =   2880
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MouseIcon       =   "FrmRelDemCustosBruto.frx":2B3E
         Picture         =   "FrmRelDemCustosBruto.frx":2F90
      End
      Begin Threed.SSFrame FraStatus 
         Height          =   795
         Left            =   5280
         TabIndex        =   9
         Top             =   240
         Width           =   3960
         _Version        =   65536
         _ExtentX        =   6985
         _ExtentY        =   1402
         _StockProps     =   14
         Caption         =   "Status:"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.CheckBox ChkRealizado 
            Caption         =   "Realizado"
            Height          =   240
            Left            =   2760
            TabIndex        =   12
            Top             =   360
            Value           =   1  'Checked
            Width           =   1065
         End
         Begin VB.CheckBox ChkCompromissado 
            Caption         =   "Compromissado"
            Height          =   210
            Left            =   1200
            TabIndex        =   11
            Top             =   360
            Value           =   1  'Checked
            Width           =   1470
         End
         Begin VB.CheckBox ChkPrevisto 
            Caption         =   "Previsto"
            Height          =   225
            Left            =   120
            TabIndex        =   10
            Top             =   360
            Value           =   1  'Checked
            Width           =   945
         End
      End
      Begin MSDataListLib.DataCombo CboIdentificador 
         Bindings        =   "FrmRelDemCustosBruto.frx":30A2
         Height          =   315
         Left            =   1305
         TabIndex        =   13
         Top             =   4665
         Width           =   3840
         _ExtentX        =   6773
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         ListField       =   "iden_tx_descricao"
         BoundColumn     =   "iden_cd_Projeto"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSCommand CmdLimparIdentif 
         Height          =   315
         Left            =   5160
         TabIndex        =   14
         Top             =   4665
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   556
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MouseIcon       =   "FrmRelDemCustosBruto.frx":30C1
         Picture         =   "FrmRelDemCustosBruto.frx":3513
      End
      Begin Threed.SSCommand cmdLimparCC 
         Height          =   315
         Left            =   9030
         TabIndex        =   25
         Top             =   3240
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MouseIcon       =   "FrmRelDemCustosBruto.frx":3625
         Picture         =   "FrmRelDemCustosBruto.frx":3A77
      End
      Begin VB.Frame FraEmissao 
         Caption         =   "Emissão"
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
         Left            =   4920
         TabIndex        =   15
         Top             =   1200
         Width           =   4365
         Begin MSComCtl2.DTPicker dtpIniEmissao 
            Height          =   315
            Left            =   615
            TabIndex        =   16
            Top             =   300
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   105381889
            CurrentDate     =   37460
         End
         Begin MSComCtl2.DTPicker dtpFimEmissao 
            Height          =   315
            Left            =   2760
            TabIndex        =   17
            Top             =   300
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   105381889
            CurrentDate     =   37460
         End
         Begin VB.Label Lblfimemissao 
            Alignment       =   1  'Right Justify
            Caption         =   "Fim:"
            Height          =   255
            Left            =   2310
            TabIndex        =   19
            Top             =   360
            Width           =   375
         End
         Begin VB.Label Lbliniemissao 
            Alignment       =   1  'Right Justify
            Caption         =   "Início:"
            Height          =   255
            Left            =   105
            TabIndex        =   18
            Top             =   345
            Width           =   465
         End
      End
      Begin VB.Frame FraPeriodo 
         Caption         =   "Período (Vencimento/Pagamento):"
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
         TabIndex        =   27
         Top             =   1200
         Width           =   4680
         Begin MSComCtl2.DTPicker dtpInicio 
            Height          =   315
            Left            =   795
            TabIndex        =   28
            Top             =   300
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   105381889
            CurrentDate     =   37460
         End
         Begin MSComCtl2.DTPicker dtpFim 
            Height          =   315
            Left            =   3030
            TabIndex        =   29
            Top             =   300
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   105381889
            CurrentDate     =   37460
         End
         Begin VB.Label LblInicio 
            Alignment       =   1  'Right Justify
            Caption         =   "Início:"
            Height          =   255
            Left            =   195
            TabIndex        =   31
            Top             =   345
            Width           =   540
         End
         Begin VB.Label LblFim 
            Alignment       =   1  'Right Justify
            Caption         =   "Fim:"
            Height          =   255
            Left            =   2625
            TabIndex        =   30
            Top             =   345
            Width           =   375
         End
      End
      Begin Threed.SSCommand CmdLimparCCorrente 
         Height          =   315
         Left            =   9030
         TabIndex        =   36
         Top             =   3600
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MouseIcon       =   "FrmRelDemCustosBruto.frx":3B89
         Picture         =   "FrmRelDemCustosBruto.frx":3FDB
      End
      Begin MSDataListLib.DataCombo CboCCorrente 
         Bindings        =   "FrmRelDemCustosBruto.frx":40ED
         Height          =   330
         Left            =   1890
         TabIndex        =   38
         Top             =   3600
         Width           =   7095
         _ExtentX        =   12515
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
      Begin VB.Label LblCCorrente 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Corrente:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   90
         TabIndex        =   39
         Top             =   3645
         Width           =   1275
      End
      Begin VB.Label LblPcr 
         Alignment       =   1  'Right Justify
         Caption         =   "Centro Custo:"
         Height          =   195
         Left            =   120
         TabIndex        =   22
         Top             =   3300
         Width           =   1260
      End
      Begin VB.Label LblConta 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Contábil:"
         Height          =   195
         Left            =   120
         TabIndex        =   21
         Top             =   2940
         Width           =   1260
      End
      Begin VB.Label LblIdentificador2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Identificador:"
         DataField       =   "c"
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
         Left            =   90
         TabIndex        =   20
         Top             =   4695
         Width           =   1185
      End
   End
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   0
      Top             =   8280
      Visible         =   0   'False
      Width           =   2985
      _ExtentX        =   5265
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
   Begin MSAdodcLib.Adodc DatConta 
      Height          =   330
      Left            =   3000
      Top             =   7560
      Visible         =   0   'False
      Width           =   2985
      _ExtentX        =   5265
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
   Begin MSAdodcLib.Adodc DatMoedas 
      Height          =   330
      Left            =   0
      Top             =   7560
      Visible         =   0   'False
      Width           =   2985
      _ExtentX        =   5265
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
      Caption         =   "DatMoedas"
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
   Begin MSAdodcLib.Adodc DatPA 
      Height          =   345
      Left            =   3000
      Top             =   7920
      Visible         =   0   'False
      Width           =   2985
      _ExtentX        =   5265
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
      Caption         =   "DatPA"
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
   Begin MSAdodcLib.Adodc DatContaCorrente 
      Height          =   330
      Left            =   3000
      Top             =   8280
      Visible         =   0   'False
      Width           =   2985
      _ExtentX        =   5265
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
End
Attribute VB_Name = "FrmRelDemCustosBruto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim XFO_SUBRELATORIO As ADODB.Recordset
Dim XFT_SELECAOACUM As String, XFT_CONJACUM As String
Dim FiltroStatus As String, FiltroPeriodo As String, FiltroMoeda As String, FiltroCCusto As String, FiltroEmissao As String, FiltroCompetencia As String, FiltroIdentificador As String, FiltroTitulo As String, FiltroAcumulado As String, FiltroPA As String, FiltroCCorrente As String
Dim ConRelDem As StructRelDem
Dim XFB_TEMINDEXADOR As Boolean
Dim XLT_FILTROEMPRESA As String 'Armazena o nome das empresas selecionadas

Private Sub CboCCorrente_Change()
    If CboCCorrente.Text <> "" Then
        DatContaCorrente.Recordset.Bookmark = CboCCorrente.SelectedItem
        TxtCCorrente.Text = CboCCorrente.BoundText
    End If
End Sub


Private Sub CmdLimparCCorrente_Click()
    CboCCorrente.Text = ""
    TxtCCorrente.Text = ""
End Sub


'****************************************************************************************************
'  ROTINAS PARA SELEÇÃO DO TIPO DE RELATÓRIO
'****************************************************************************************************
Private Sub Form_Load()
  Set Formulario = Me
  subManutencaoJanelasAtivas "I", "FrmRelCustos"
  
  'Carrega os recordsets utilizados
  subConectarControleDadosNV DatPA, "SELECT * FROM PlanosDiversos WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY pldi_tx_descricao", Estatico
  'subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo_CodEst where empr_cd_empresa = " & PCodEmpresa & " ORDER BY plco_cd_estruturado", Estatico
  subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCCombo_OrdemAlfa where empr_cd_empresa = " & PCodEmpresa & " ORDER BY DESCCOMBO", Estatico ' 16/04/09 - Patrícia -lteração na ordenação dos dados pelo campo DESCCOMBO. Anterior: ORDER BY plco_cd_estruturado", Estatico
  subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY DESCCOMBO", Estatico ' 16/04/09 - Patrícia -lteração na ordenação dos dados pelo campo DESCCOMBO. Anterior: ORDER BY cere_cd_estruturado", Estatico
  'Alteração filtro CC por CGC Raiz - Samuel 27/09/18
  If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
    subConectarControleDadosNV DatContaCorrente, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY DESCCOMBO", Estatico
  Else
    subConectarControleDadosNV DatContaCorrente, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " ORDER BY DESCCOMBO", Estatico ' 16/04/09 - Patrícia -lteração na ordenação dos dados pelo campo DESCCOMBO. Anterior: ORDER BY coco_tx_Descricao", Estatico
  End If
  subConectarControleDadosNV DatMoedas, "SELECT * FROM Moedas", Estatico
  subConectarControleDadosNV DatIdentificador, "SELECT * FROM Identificadores ORDER BY iden_tx_descricao", Estatico

  'Prepara a mascara do centro de custos
  MskPcr.Mask = pPCRmascara
  
  
  If (XGT_MESTRABALHO <> "00:00:00") Then
    dtpInicio.CheckBox = True
    dtpFim.CheckBox = True
    
    dtpInicio.Value = XGT_MESTRABALHO
    dtpFim.Value = DateAdd("d", -1, DateAdd("m", 1, XGT_MESTRABALHO))
    
  End If
  
  CarregaListaEmpresas
  
End Sub


Private Sub CboPcr_Change()
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
    MskPcr.PromptInclude = False
    MskPcr.Text = CboPcr.BoundText
    MskPcr.PromptInclude = True
  End If
End Sub

Private Sub cboPlanoContas_Change()
  If CboPlanoContas.Text <> "" Then
    DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
    
  End If
End Sub

Private Sub ChkReal_Click()
  If ChkReal.Value = 1 Then
    CboMoedas.Enabled = False
    CboMoedas.Text = ""
  Else
    CboMoedas.Enabled = True
  End If
End Sub

Private Sub cmdLimparCC_Click()
  CboPcr.Text = ""
  MskPcr.PromptInclude = False
  MskPcr.Text = ""
  MskPcr.PromptInclude = True
End Sub

Private Sub cmdLimparConta_Click()
  CboPlanoContas.Text = ""
  Mskconta.Text = ""
End Sub

Private Sub CmdLimparIdentif_Click()
  CboIdentificador.Text = ""
End Sub

Private Sub mskConta_LostFocus()
  Mskconta.PromptInclude = False
  If Mskconta.Text <> "" Then
    If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
        Mskconta.Text = Format(Mskconta.Text, XGT_MSKCODREDUZIDO)
    End If
  
    Mskconta.PromptInclude = True
    CboPlanoContas.BoundText = Mskconta.Text
    If CboPlanoContas.Text = "" Then
      MsgBox "Não existe item do Plano de Contas / Alternativo com este código.", _
        vbCritical + vbOKOnly, "ATENÇÃO"
      If Mskconta.Enabled = True Then Mskconta.SetFocus
    End If
  End If
  Mskconta.PromptInclude = True
End Sub

Private Sub MskPcr_GotFocus()
    Call subSelecionaMSK(MskPcr)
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
      MsgBox "Não existe item do Centro de Custo com este código.", _
        vbCritical + vbOKOnly, "ATENÇÃO"
      If MskPcr.Enabled = True Then MskPcr.SetFocus
    End If
  End If
  MskPcr.PromptInclude = True
End Sub

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

'****************************************************************************************************
'  ROTINAS PARA IMPRESSÃO DOS RELATÓRIOS
'****************************************************************************************************
Private Sub CmdImprimir_Click()
  Dim XLO_QUADROACUM As ADODB.Recordset
  Dim XLT_EMPRESAS As String
  Me.MousePointer = vbHourglass
  
  FiltroStatus = "Status: Geral"
  FiltroPeriodo = "Período: Geral"
  FiltroMoeda = "Moeda: Real"
  FiltroCCusto = "Centro de Custo: Geral"
  FiltroEmissao = "Emissão: Geral"
  FiltroCompetencia = "Compentência: Geral"
  FiltroIdentificador = "Identificador: Geral"
  FiltroCCorrente = "Conta Corrente: Geral"
  
  'Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & CStr(PCodEmpresa))
   XLT_EMPRESAS = BuscarEmpresasSelecionadas
   XLT_FILTROEMPRESA = "Empresas: " & XLT_FILTROEMPRESA
  
   Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa IN (" & XLT_EMPRESAS & ")")
  
 If optAnalitico Then
    If (optCaixa.Value) Then
        '****Demonstrativo do plano de contas analítico por centro de custo (base caixa)
        FiltroTitulo = "Demonstrativo de Custo por C. Custo Bruto (Caixa) - Analítico"
        If Not FunImprimirDemonstrativo("ConsFINDemFinCaixaBruto", "CR", "PC", "A") Then
          Exit Sub
        End If
    Else
        FiltroTitulo = "Demonst. de Custo por C. Custo Bruto (Competência) - Analítico"
        If Not FunImprimirDemonstrativo("ConsFINDemFinComp", "CR", "PC", "A") Then
          Exit Sub
        End If
    End If
ElseIf optSintetico Then
  
  
    If (optCaixa.Value) Then
        '****Demonstrativo do plano de contas sintético por centro de custo (base caixa)
        FiltroTitulo = "Demonstrativo de Custo por C. Custo Bruto (Caixa) - Sintético"
        If Not FunImprimirDemonstrativo("ConsFINDemFinCaixaBruto", "CR", "PC", "S") Then
            Exit Sub
        End If
    Else
        '****Demonstrativo do plano de contas sintético por centro de custo (base caixa)
        FiltroTitulo = "Demonst. de Custo por C. Custo Bruto (Competência) - Sintético"
        If Not FunImprimirDemonstrativo("ConsFINDemFinComp", "CR", "PC", "S") Then
            Exit Sub
        End If
    End If
 End If
 '=================================================================

  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  With FrmVisRelatorios
    'Define o título do formulário
    .Caption = FiltroTitulo
    'Altera o recordset do cabeçalho
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    'Exibe o relatório
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
  Me.MousePointer = vbDefault
End Sub




Private Function FunImprimirDemonstrativo(XLT_CONSULTA As String, _
                                          XLT_TIPOGRUPO As String, _
                                          XLT_TIPOPLANO As String, _
                                          XLT_TIPOREL As String) As Boolean
  
  Dim XLT_EMPRESAS As String
  'XGT_SELECAO = XLT_CONSULTA & ".empr_cd_empresa = " & PCodEmpresa
  XLT_EMPRESAS = BuscarEmpresasSelecionadas
  XGT_SELECAO = XLT_CONSULTA & ".empr_cd_empresa IN (" & XLT_EMPRESAS & ")"
  XGT_CONJUNCAO = " AND "
  
  'Filtros
  XGT_SELECAO = XGT_SELECAO & FunFiltrarPeriodo("PAGREC")
  XGT_SELECAO = XGT_SELECAO & FunFiltrarPeriodo("EMISSAO")
  XGT_SELECAO = XGT_SELECAO & FunFiltrarPeriodo("ENTRADA")
  XGT_SELECAO = XGT_SELECAO & FunFiltrarStatus
  XGT_SELECAO = XGT_SELECAO & FunFiltrarPendente
  XGT_SELECAO = XGT_SELECAO & FunFiltrarConta(XLT_TIPOPLANO, XLT_CONSULTA)
  XGT_SELECAO = XGT_SELECAO & FunFiltrarIdentificador
  If XLT_TIPOGRUPO = "CR" Then XGT_SELECAO = XGT_SELECAO & FunFiltrarCentroCusto
  If XLT_TIPOGRUPO = "CR" Then XGT_SELECAO = XGT_SELECAO & FunFiltrarContaCorrente
  
  'Preenche a estrutura que será passada por parametro para criar a consulta
  With ConRelDem
    .TipoPlano = XLT_TIPOPLANO
    .TipoRel = "S"
    .Agrupamento = XLT_TIPOGRUPO
    .ConsultaBase = XLT_CONSULTA
    .Selecao = XGT_SELECAO
    'Verifica se tem indexador e grava os dados necessários
    If ChkReal.Value = 0 Then
      If Not IsNull(CboMoedas.SelectedItem) Then
        DatMoedas.Recordset.Bookmark = CboMoedas.SelectedItem
        FiltroMoeda = "Moeda: " & DatMoedas.Recordset("moed_tx_descricao").Value
        .CodMoeda = DatMoedas.Recordset("moed_cd_codmoeda").Value
        .TipoIndexador = DatMoedas.Recordset("moed_tx_indexacao").Value
        .TemIndexador = True
      Else
        .TemIndexador = False
      End If
    Else
      .TemIndexador = False
    End If
  End With
  
  'Abre o recordset do relatório. Parte sintética:
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(funSQLRelDemCustos(ConRelDem))
  'Verifica se o recordset possui registros
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem registros para serem impressos.", vbInformation, "Relatório sem dados"
    Me.MousePointer = vbDefault
    FunImprimirDemonstrativo = False
    Exit Function
  End If
  
  'Abre o recordset do relatório. Parte analítica:
  If XLT_TIPOREL = "A" Then
    ConRelDem.TipoRel = "A"
    Set XFO_SUBRELATORIO = ConexaoRelatorio.Execute(funSQLRelDemCustos(ConRelDem))
  End If
  
  'Abre o relatório
  If XLT_TIPOGRUPO = "PC" Then
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelDemCustoPC.rpt")
  Else
    If ChkCCAcumula.Value = 1 Then
      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelDemCustoCR_Acum.rpt")
      XGR_RELATORIO.FormulaFields.GetItemByName("FiltroCCusto").Text = Chr(34) + FiltroCCusto + Chr(34)
    Else
      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelDemCustoCR.rpt")
    End If
  End If
  
  'Passa os parâmetros e filtros
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("Titulo").Text = Chr(34) & FiltroTitulo & Chr(34)
    .GetItemByName("FiltroEmissao").Text = Chr(34) + FiltroEmissao + Chr(34)
    .GetItemByName("FiltroIdentificador").Text = Chr(34) + FiltroIdentificador + Chr(34)
    .GetItemByName("FiltroCCorrente").Text = Chr(34) + FiltroCCorrente + Chr(34)
    .GetItemByName("FiltroMoeda").Text = Chr(34) + FiltroMoeda + Chr(34)
    If optCompetencia.Value Then
        .GetItemByName("FiltroPeriodo").Text = Chr(34) + FiltroCompetencia + Chr(34)
    Else
        .GetItemByName("FiltroPeriodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
    End If
    .GetItemByName("FiltroStatus").Text = Chr(34) + FiltroStatus + Chr(34)
    If XLT_TIPOPLANO = "PA" Then .GetItemByName("FiltroPA").Text = Chr(34) + FiltroPA + Chr(34)
    .GetItemByName("FTipoPlano").Text = Chr(34) + XLT_TIPOPLANO + Chr(34)
    .GetItemByName("FTipoRel").Text = Chr(34) + XLT_TIPOREL + Chr(34)
    If optTodosNiveis.Value = True Then
      .GetItemByName("FNivel").Text = Chr(34) + "SINTETICO" + Chr(34)
    Else
      .GetItemByName("FNivel").Text = Chr(34) + "ANALITICO" + Chr(34)
    End If
    .GetItemByName("TemIndexador").Text = ConRelDem.TemIndexador
  End With
    
  If XLT_TIPOREL = "A" Then
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XFO_SUBRELATORIO, "Analitico"
  End If
  FunImprimirDemonstrativo = True
End Function
Private Function FunFiltrarPeriodo(XLT_TIPO As String) As String
  Dim XLT_FILTRO As String
  Dim XLT_MESACUMULADO As Date, XLT_MES As Date
    
  'Período
    If XLT_TIPO = "PAGREC" Then
    'Recebimento / Pagamento
        If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
          XLT_FILTRO = " AND DATA >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
          " AND DATA <= " & FunNuloData(dtpFim.Value, NomeSgbd)
          FiltroPeriodo = "Período: De " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & _
            Format$(dtpFim.Value, "dd/mm/yy")
        ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
          XLT_FILTRO = " AND DATA >= " & FunNuloData(dtpInicio.Value, NomeSgbd)
          FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
        ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
          XLT_FILTRO = " AND DATA <= " & FunNuloData(dtpFim.Value, NomeSgbd)
          FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "dd/mm/yy")
        Else
          FiltroPeriodo = "Período: Geral"
        End If
  
    ElseIf XLT_TIPO = "EMISSAO" Then
        'Emissão
        If (Not IsNull(dtpIniEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
          XLT_FILTRO = " AND DTEMISSAO >= " & FunNuloData(dtpIniEmissao.Value, NomeSgbd) & _
          " AND DTEMISSAO <= " & FunNuloData(dtpFimEmissao.Value, NomeSgbd)
          XGT_CONJUNCAO = " AND "
          FiltroEmissao = "Emissão: " & Format$(dtpIniEmissao.Value, "dd/mm/yy") & " a " _
          & Format$(dtpFimEmissao.Value, "dd/mm/yy")
        ElseIf (Not IsNull(dtpIniEmissao.Value)) And (IsNull(dtpFimEmissao.Value)) Then
          XLT_FILTRO = " AND DTEMISSAO >= " & FunNuloData(dtpIniEmissao.Value, NomeSgbd)
          XGT_CONJUNCAO = " AND "
          FiltroEmissao = "Emissão: A partir de " & Format$(dtpIniEmissao.Value, "dd/mm/yy")
        ElseIf (IsNull(dtpIniEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
          XLT_FILTRO = " AND DTEMISSAO <= " & FunNuloData(dtpFimEmissao.Value, NomeSgbd)
          XGT_CONJUNCAO = " AND "
          FiltroEmissao = "Emissão: Até " & Format$(dtpFimEmissao.Value, "dd/mm/yy")
        Else
          FiltroEmissao = "Emissão: Geral"
        End If
  
    ElseIf XLT_TIPO = "ENTRADA" Then
        'Emissão
        If (Not IsNull(dtpInicioCompetencia.Value)) And (Not IsNull(dtpFimCompetencia.Value)) Then
          XLT_FILTRO = " AND DTENTRADA >= " & FunNuloData(dtpInicioCompetencia.Value, NomeSgbd) & _
          " AND DTENTRADA <= " & FunNuloData(dtpFimCompetencia.Value, NomeSgbd)
          XGT_CONJUNCAO = " AND "
          FiltroCompetencia = "Competência: " & Format$(dtpInicioCompetencia.Value, "dd/mm/yy") & " a " _
          & Format$(dtpFimCompetencia.Value, "dd/mm/yy")
        ElseIf (Not IsNull(dtpInicioCompetencia.Value)) And (IsNull(dtpFimCompetencia.Value)) Then
          XLT_FILTRO = " AND DTENTRADA >= " & FunNuloData(dtpInicioCompetencia.Value, NomeSgbd)
          XGT_CONJUNCAO = " AND "
          FiltroCompetencia = "Competência: A partir de " & Format$(dtpInicioCompetencia.Value, "dd/mm/yy")
        ElseIf (IsNull(dtpInicioCompetencia.Value)) And (Not IsNull(dtpFimCompetencia.Value)) Then
          XLT_FILTRO = " AND DTENTRADA <= " & FunNuloData(dtpFimCompetencia.Value, NomeSgbd)
          XGT_CONJUNCAO = " AND "
          FiltroCompetencia = "Competência: Até " & Format$(dtpFimCompetencia.Value, "dd/mm/yy")
        Else
          FiltroCompetencia = "Competência: Geral"
        End If

  
    End If
  
  FunFiltrarPeriodo = XLT_FILTRO
End Function


Private Function FunFiltrarPendente() As String
  Dim XLT_FILTRO As String
  
  If optPendentes.Value = True Then 'Foi escolhido dois status
    XLT_FILTRO = " AND (nofi_tx_pendestoque = 'P')"
    XGT_CONJUNCAO = " AND "
  End If
  
  FunFiltrarPendente = XLT_FILTRO
End Function

Private Function FunFiltrarStatus() As String
  Dim XLT_FILTRO As String
  Dim Status As Integer
  Dim XStatus As String, XStatus2 As String
  
  'Status
  If ChkRealizado.Value = 1 Then Status = Status + 1
  If ChkCompromissado.Value = 1 Then Status = Status + 2
  If ChkPrevisto.Value = 1 Then Status = Status + 4
  Select Case Status
  Case 1
    FiltroStatus = "Status: Realizado"
    XStatus = "R"
  Case 2
    FiltroStatus = "Status: Compromissado"
    XStatus = "C"
  Case 3
    FiltroStatus = "Status: Compromissado e Realizado"
    XStatus = "C"
    XStatus2 = "R"
  Case 4
    FiltroStatus = "Status: Previsto"
    XStatus = "P"
  Case 5
    FiltroStatus = "Status: Previsto e Realizado"
    XStatus = "P"
    XStatus2 = "R"
  Case 6
    FiltroStatus = "Status: Previsto e Compromissado"
    XStatus = "P"
    XStatus2 = "C"
  Case 7
    FiltroStatus = "Status: Geral"
    XStatus = "T" 'Todos
  End Select
  
  If XStatus2 <> "" Then 'Foi escolhido dois status
    XLT_FILTRO = " AND (STATUS = '" & XStatus & "' or STATUS = '" & XStatus2 & "')"
    XGT_CONJUNCAO = " AND "
  ElseIf XStatus <> "T" Then
    XLT_FILTRO = " AND STATUS = '" & XStatus & "'"
    XGT_CONJUNCAO = " AND "
  ElseIf XStatus = "T" Then
    XLT_FILTRO = " AND (STATUS = 'R' or STATUS = 'C' or STATUS = 'P')"
    XGT_CONJUNCAO = " AND "
  End If
  
  FunFiltrarStatus = XLT_FILTRO
End Function

Private Function FunFiltrarConta(XLT_PLANO As String, XLT_CONSULTA As String) As String
  Dim XLT_FILTRO As String

  'Conta Contábil
  If XLT_PLANO = "PC" Then  'Plano Normal
    If CboPlanoContas.Text <> "" Then
      DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
      XLT_FILTRO = " AND PlanoContas.plco_cd_EstrutSM LIKE '" & _
        DatConta.Recordset.Fields("plco_cd_EstrutSM") & "%'"
    End If
  Else  'Plano Alternativo
    If CboPlanoContas.Text <> "" Then
      DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
      XLT_FILTRO = " AND plco_cd_EstrutSM LIKE '" & _
        DatConta.Recordset.Fields("itpd_cd_EstrutSM") & "%'"
    End If
   
  End If
  
  FunFiltrarConta = XLT_FILTRO
End Function

Private Function FunFiltrarCentroCusto() As String
  Dim XLT_FILTRO As String
  
  'Centro Custos
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
    XLT_FILTRO = " AND CentroResultados.cere_cd_EstrutSM LIKE '" & _
      DatPcr.Recordset.Fields("cere_cd_EstrutSM") & "%'"
    FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
      " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
  End If
  
  FunFiltrarCentroCusto = XLT_FILTRO
End Function

Private Function FunFiltrarContaCorrente() As String
  Dim XLT_FILTRO As String
  
  'Conta Corrente
  If CboCCorrente.Text <> "" Then
    DatContaCorrente.Recordset.Bookmark = CboCCorrente.SelectedItem
    XLT_FILTRO = " AND coco_cd_codigo = " & DatContaCorrente.Recordset.Fields("coco_cd_codigo") & ""
    FiltroCCorrente = "C/C: " + CStr(DatContaCorrente.Recordset.Fields("coco_cd_codigo")) + _
      " - " + DatContaCorrente.Recordset.Fields("desccombo")
  End If
  
  FunFiltrarContaCorrente = XLT_FILTRO
End Function

Private Function FunFiltrarIdentificador() As String
  Dim XLT_FILTRO As String
  
  'Identificador
  If CboIdentificador.Text <> "" Then
    DatIdentificador.Recordset.Bookmark = CboIdentificador.SelectedItem
    XLT_FILTRO = " AND IDENTIFICADOR = " & DatIdentificador.Recordset.Fields("iden_cd_Projeto")
    FiltroIdentificador = "Identificador: " + DatIdentificador.Recordset.Fields("iden_tx_Descricao")
  End If
  
  FunFiltrarIdentificador = XLT_FILTRO
End Function

Private Sub optAnalitico_Click()
  FraPeriodo.Visible = True
  FraEmissao.Visible = True
  fraNivel.Enabled = True
  optTodosNiveis.Enabled = True
  optNivelAnalitico.Enabled = True
  ChkCCAcumula.Visible = True
  FraMoeda.Visible = True
End Sub

Private Sub optCaixa_Click()
    dtpInicio.Enabled = optCaixa.Value
    dtpFim.Enabled = optCaixa.Value
    dtpIniEmissao.Enabled = Not optCaixa.Value
    dtpIniEmissao.Value = Null
    dtpFimEmissao.Enabled = Not optCaixa.Value
    dtpFimEmissao.Value = Null
    
    dtpInicioCompetencia.Enabled = Not optCaixa.Value
    dtpInicioCompetencia.Value = Null
    dtpFimCompetencia.Enabled = Not optCaixa.Value
    dtpFimCompetencia.Value = Null
    
End Sub

Private Sub optCompetencia_Click()
    dtpInicio.Enabled = Not optCompetencia.Value
    dtpInicio.Value = Null
    dtpFim.Enabled = Not optCompetencia.Value
    dtpFim.Value = Null
    
    dtpIniEmissao.Enabled = optCompetencia.Value
    dtpFimEmissao.Enabled = optCompetencia.Value
    
    dtpInicioCompetencia.Enabled = optCompetencia.Value
    dtpFimCompetencia.Enabled = optCompetencia.Value
    
End Sub

Private Sub optSintetico_Click()
  FraPeriodo.Visible = True
  FraEmissao.Visible = True
  

  
  
  fraNivel.Enabled = True
  optTodosNiveis.Enabled = True
  optNivelAnalitico.Enabled = True
  ChkCCAcumula.Visible = True
  FraMoeda.Visible = True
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
