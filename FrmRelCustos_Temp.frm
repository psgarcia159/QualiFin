VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelDemCustos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Demonstrativo de Custos"
   ClientHeight    =   5430
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9555
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelCustos_Temp.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5430
   ScaleWidth      =   9555
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FraTipoPlano 
      Caption         =   "Tipo de Plano:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   750
      Left            =   60
      TabIndex        =   30
      Top             =   0
      Width           =   9435
      Begin VB.OptionButton OptContabil 
         Caption         =   "Plano Contábil"
         Height          =   285
         Left            =   600
         TabIndex        =   33
         Top             =   300
         Value           =   -1  'True
         Width           =   1605
      End
      Begin VB.OptionButton OptAlternativo 
         Caption         =   "Plano Alternativo :"
         Height          =   285
         Left            =   2520
         TabIndex        =   32
         Top             =   300
         Width           =   1635
      End
      Begin MSDataListLib.DataCombo CboPAlternativo 
         Bindings        =   "FrmRelCustos_Temp.frx":2AFA
         Height          =   315
         Left            =   4200
         TabIndex        =   31
         Top             =   255
         Width           =   5115
         _ExtentX        =   9022
         _ExtentY        =   556
         _Version        =   393216
         Enabled         =   0   'False
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "pldi_tx_descricao"
         BoundColumn     =   "pldi_cd_codigo"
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
   Begin MSAdodcLib.Adodc DatIdentificador 
      Height          =   330
      Left            =   120
      Top             =   6360
      Visible         =   0   'False
      Width           =   2955
      _ExtentX        =   5212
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
      Left            =   6540
      TabIndex        =   28
      Top             =   4980
      Width           =   1395
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   8040
      TabIndex        =   27
      Top             =   4980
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
      Height          =   3030
      Left            =   45
      TabIndex        =   0
      Top             =   1815
      Width           =   9450
      Begin Threed.SSFrame FraMoeda 
         Height          =   1050
         Left            =   5535
         TabIndex        =   1
         Top             =   1815
         Width           =   3780
         _Version        =   65536
         _ExtentX        =   6667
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
            Top             =   345
            Value           =   1  'Checked
            Width           =   615
         End
         Begin MSDataListLib.DataCombo CboMoedas 
            Bindings        =   "FrmRelCustos_Temp.frx":2B0E
            Height          =   315
            Left            =   1080
            TabIndex        =   3
            Top             =   585
            Width           =   2610
            _ExtentX        =   4604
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
         Begin VB.Label LblMoeda 
            Caption         =   "Indexador:"
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   225
            TabIndex        =   4
            Top             =   630
            Width           =   900
         End
      End
      Begin MSMask.MaskEdBox Mskconta 
         Height          =   330
         Left            =   1410
         TabIndex        =   5
         Top             =   1080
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
         Bindings        =   "FrmRelCustos_Temp.frx":2B26
         Height          =   330
         Left            =   2325
         TabIndex        =   6
         Top             =   1080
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
         TabIndex        =   7
         Top             =   1440
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         Enabled         =   0   'False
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
         Bindings        =   "FrmRelCustos_Temp.frx":2B3D
         Height          =   330
         Left            =   2325
         TabIndex        =   8
         Top             =   1440
         Width           =   6660
         _ExtentX        =   11748
         _ExtentY        =   582
         _Version        =   393216
         Enabled         =   0   'False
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
         TabIndex        =   9
         Top             =   1080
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
         MouseIcon       =   "FrmRelCustos_Temp.frx":2B52
         Picture         =   "FrmRelCustos_Temp.frx":2FA4
      End
      Begin Threed.SSFrame FraStatus 
         Height          =   675
         Left            =   120
         TabIndex        =   10
         Top             =   1815
         Width           =   5340
         _Version        =   65536
         _ExtentX        =   9419
         _ExtentY        =   1191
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
            Left            =   3945
            TabIndex        =   13
            Top             =   300
            Value           =   1  'Checked
            Width           =   1065
         End
         Begin VB.CheckBox ChkCompromissado 
            Caption         =   "Compromissado"
            Height          =   210
            Left            =   1920
            TabIndex        =   12
            Top             =   300
            Value           =   1  'Checked
            Width           =   1470
         End
         Begin VB.CheckBox ChkPrevisto 
            Caption         =   "Previsto"
            Height          =   225
            Left            =   405
            TabIndex        =   11
            Top             =   300
            Value           =   1  'Checked
            Width           =   945
         End
      End
      Begin MSDataListLib.DataCombo CboIdentificador 
         Bindings        =   "FrmRelCustos_Temp.frx":30B6
         Height          =   315
         Left            =   1305
         TabIndex        =   14
         Top             =   2550
         Width           =   3765
         _ExtentX        =   6641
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
         Left            =   5100
         TabIndex        =   15
         Top             =   2550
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
         MouseIcon       =   "FrmRelCustos_Temp.frx":30D5
         Picture         =   "FrmRelCustos_Temp.frx":3527
      End
      Begin Threed.SSCommand cmdLimparCC 
         Height          =   315
         Left            =   9030
         TabIndex        =   29
         Top             =   1440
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
         Enabled         =   0   'False
         MouseIcon       =   "FrmRelCustos_Temp.frx":3639
         Picture         =   "FrmRelCustos_Temp.frx":3A8B
      End
      Begin VB.Frame FraMesAno 
         Caption         =   "Período (Competência):"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   120
         TabIndex        =   50
         Top             =   255
         Visible         =   0   'False
         Width           =   2445
         Begin MSComCtl2.DTPicker dtpMesAno 
            Height          =   315
            Left            =   1020
            TabIndex        =   51
            Top             =   300
            Width           =   1215
            _ExtentX        =   2143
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
            CustomFormat    =   "MM/yyyy"
            DateIsNull      =   -1  'True
            Format          =   22675459
            CurrentDate     =   37460
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            Caption         =   "Mês/Ano:"
            Height          =   195
            Left            =   120
            TabIndex        =   52
            Top             =   360
            Width           =   795
         End
      End
      Begin VB.Frame FraAcumulado 
         Caption         =   "Acumulado desde:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   2640
         TabIndex        =   47
         Top             =   255
         Visible         =   0   'False
         Width           =   2385
         Begin MSComCtl2.DTPicker dtpMesAnoAcum 
            Height          =   315
            Left            =   1020
            TabIndex        =   48
            Top             =   300
            Width           =   1215
            _ExtentX        =   2143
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
            CustomFormat    =   "MM/yyyy"
            DateIsNull      =   -1  'True
            Format          =   22675459
            CurrentDate     =   37654
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Mês/Ano:"
            Height          =   195
            Left            =   180
            TabIndex        =   49
            Top             =   360
            Width           =   735
         End
      End
      Begin VB.Frame FraEmiMesAno 
         Caption         =   "Emissão:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   5100
         TabIndex        =   16
         Top             =   255
         Visible         =   0   'False
         Width           =   4230
         Begin MSComCtl2.DTPicker dtpMesAnoEmi 
            Height          =   315
            Left            =   1965
            TabIndex        =   17
            Top             =   300
            Width           =   1260
            _ExtentX        =   2223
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
            CustomFormat    =   "MM/yyyy"
            DateIsNull      =   -1  'True
            Format          =   22675459
            CurrentDate     =   37460
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            Caption         =   "Mês/Ano:"
            Height          =   240
            Left            =   1155
            TabIndex        =   18
            Top             =   360
            Width           =   750
         End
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
         Left            =   5100
         TabIndex        =   19
         Top             =   240
         Width           =   4245
         Begin MSComCtl2.DTPicker dtpIniEmissao 
            Height          =   315
            Left            =   615
            TabIndex        =   20
            Top             =   300
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   22675457
            CurrentDate     =   37460
         End
         Begin MSComCtl2.DTPicker dtpFimEmissao 
            Height          =   315
            Left            =   2640
            TabIndex        =   21
            Top             =   300
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   22675457
            CurrentDate     =   37460
         End
         Begin VB.Label Lblfimemissao 
            Alignment       =   1  'Right Justify
            Caption         =   "Fim:"
            Height          =   255
            Left            =   2190
            TabIndex        =   23
            Top             =   360
            Width           =   375
         End
         Begin VB.Label Lbliniemissao 
            Alignment       =   1  'Right Justify
            Caption         =   "Início:"
            Height          =   255
            Left            =   105
            TabIndex        =   22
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
         TabIndex        =   42
         Top             =   240
         Width           =   4920
         Begin MSComCtl2.DTPicker dtpInicio 
            Height          =   315
            Left            =   795
            TabIndex        =   43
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
            Format          =   22675457
            CurrentDate     =   37460
         End
         Begin MSComCtl2.DTPicker dtpFim 
            Height          =   315
            Left            =   3030
            TabIndex        =   44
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
            Format          =   22675457
            CurrentDate     =   37460
         End
         Begin VB.Label LblInicio 
            Alignment       =   1  'Right Justify
            Caption         =   "Início:"
            Height          =   255
            Left            =   195
            TabIndex        =   46
            Top             =   345
            Width           =   540
         End
         Begin VB.Label LblFim 
            Alignment       =   1  'Right Justify
            Caption         =   "Fim:"
            Height          =   255
            Left            =   2625
            TabIndex        =   45
            Top             =   345
            Width           =   375
         End
      End
      Begin VB.Label LblPcr 
         Alignment       =   1  'Right Justify
         Caption         =   "Centro Custo:"
         Enabled         =   0   'False
         Height          =   195
         Left            =   120
         TabIndex        =   26
         Top             =   1560
         Width           =   1260
      End
      Begin VB.Label LblConta 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Contábil:"
         Height          =   195
         Left            =   120
         TabIndex        =   25
         Top             =   1200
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
         TabIndex        =   24
         Top             =   2595
         Width           =   1185
      End
   End
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   120
      Top             =   5640
      Visible         =   0   'False
      Width           =   2955
      _ExtentX        =   5212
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
      Left            =   120
      Top             =   5280
      Visible         =   0   'False
      Width           =   2955
      _ExtentX        =   5212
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
      Left            =   120
      Top             =   6000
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
      Left            =   120
      Top             =   4920
      Visible         =   0   'False
      Width           =   2955
      _ExtentX        =   5212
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
   Begin Threed.SSFrame FraTipo 
      Height          =   1005
      Left            =   7320
      TabIndex        =   34
      Top             =   780
      Width           =   2205
      _Version        =   65536
      _ExtentX        =   3889
      _ExtentY        =   1773
      _StockProps     =   14
      Caption         =   "Base:"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.OptionButton optCaixa 
         Caption         =   "Base Caixa"
         Height          =   195
         Left            =   240
         TabIndex        =   54
         Top             =   600
         Width           =   1755
      End
      Begin VB.OptionButton optComp 
         Caption         =   "Base Competência"
         Height          =   195
         Left            =   240
         TabIndex        =   53
         Top             =   360
         Value           =   -1  'True
         Width           =   1755
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Agrupamento:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1005
      Left            =   2520
      TabIndex        =   39
      Top             =   780
      Width           =   4695
      Begin VB.OptionButton optCC 
         Caption         =   "Demonstrativo por Centro de Custo"
         Height          =   195
         Left            =   300
         TabIndex        =   41
         Top             =   600
         Width           =   3255
      End
      Begin VB.OptionButton optConta 
         Caption         =   "Demonstrativo por Conta"
         Height          =   195
         Left            =   300
         TabIndex        =   40
         Top             =   300
         Value           =   -1  'True
         Width           =   3255
      End
   End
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
      Height          =   1005
      Left            =   60
      TabIndex        =   35
      Top             =   780
      Width           =   2355
      Begin VB.OptionButton optQuadro 
         Caption         =   "Quadro"
         Height          =   195
         Left            =   600
         TabIndex        =   38
         Top             =   720
         Width           =   1095
      End
      Begin VB.OptionButton optAnalitico 
         Caption         =   "Analítico"
         Height          =   195
         Left            =   600
         TabIndex        =   37
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.OptionButton optSintetico 
         Caption         =   "Sintético"
         Height          =   195
         Left            =   600
         TabIndex        =   36
         Top             =   480
         Width           =   1095
      End
   End
End
Attribute VB_Name = "FrmRelDemCustos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XFO_SUBRELATORIO As ADODB.Recordset
Dim XFT_SELECAOACUM As String, XFT_CONJACUM As String
Dim FiltroStatus As String, FiltroPeriodo As String, FiltroMoeda As String, _
  FiltroCCusto As String, FiltroEmissao As String, XFT_FILTROIDENTIFIC As String, _
  FiltroTitulo As String, FiltroAcumulado As String

Public Sub SubUtilizarIndexador(ByVal FiltroMoeda As String)
  Dim Sql As String
  Dim ResCotacao As Object
  Dim XTipoMoeda, XCodMoeda As String
  
  'Checar se existe cotação para o período
  DatMoedas.Recordset.Bookmark = CboMoedas.SelectedItem
  If DatMoedas.Recordset.Fields("moed_tx_indexacao") = "M" Then
    Sql = "SELECT Cotacoes.cota_dt_datacotacao FROM cotacoes where ((month(Cotacoes.cota_dt_datacotacao)>= " _
      & Format(dtpInicio.Value, "mm") & "and Year(Cotacoes.cota_dt_datacotacao)= " _
      & Format(dtpInicio.Value, "yyyy") & " ) or (month(Cotacoes.cota_dt_datacotacao) <= " _
      & Format(dtpFim.Value, "mm") & " and Year(Cotacoes.cota_dt_datacotacao)= " _
      & Format(dtpInicio.Value, "yyyy") & ")) and moed_cd_codmoeda = 48"
  Else
    If OptCaixa.Value = True Then 'Base Caixa
      Sql = "SELECT Cotacoes.cota_dt_datacotacao FROM Cotacoes RIGHT OUTER JOIN " & _
        "ConsFINCustosBCaixa ON (cota_dt_datacotacao = dupl_dt_vencimento AND " & _
        "dupl_tx_status <> 'R') OR (cota_dt_datacotacao = dupl_dt_pagrec AND " & _
        "dupl_tx_status = 'R') WHERE moed_cd_codmoeda = " & CboMoedas.BoundText
    Else 'Base Competência
      Sql = "SELECT Cotacoes.cota_dt_datacotacao FROM Cotacoes RIGHT OUTER JOIN " & _
        "ConsFINCustosCompetencia ON Cotacoes.cota_dt_datacotacao = " & _
        "dbo.ConsFINCustosCompetencia.nofi_dt_entrada WHERE moed_cd_codmoeda = " & CboMoedas.BoundText
      SubQOpenRecordset ResCotacao, Sql, Estatico
    End If
    SubQOpenRecordset ResCotacao, Sql, Estatico
    ResCotacao.MoveFirst
    If Not ResCotacao.EOF Then
      If ResCotacao!cota_dt_datacotacao Then
        MsgBox "Não existe cotacao para o período selecionado!", vbCritical + vbOKOnly, "ATENÇÃO"
        FrmRelCustos.MousePointer = vbDefault
        ResCotacao.Close
        Exit Sub
      End If
    Else
      MsgBox "Não existem registros para o período selecionado!", vbCritical + vbOKOnly, "ATENÇÃO"
      FrmRelCustos.MousePointer = vbDefault
      ResCotacao.Close
      Exit Sub
    End If
  End If
  DatMoedas.Recordset.Bookmark = CboMoedas.SelectedItem
  XTipoMoeda = DatMoedas.Recordset.Fields("moed_tx_indexacao")
  XCodMoeda = CboMoedas.BoundText
  FiltroMoeda = "Indexador: " + CboMoedas.Text
End Sub

Private Sub CboPAlternativo_Click(Area As Integer)
  If CboPAlternativo.Text <> "" Then
    subConectarControleDadosNV DatConta, _
      "SELECT * FROM ConsGENPCcomboPA_CodEst " & _
      "WHERE pldi_cd_codigo = " & CboPAlternativo.BoundText, Estatico
    Mskconta.Text = ""
    CboPlanoContas.Text = ""
  End If
End Sub

Private Sub CboPcr_Change()
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
    MskPcr.Text = CboPcr.BoundText
  End If
End Sub

Private Sub CboPlanoContas_Change()
  If CboPlanoContas.Text <> "" Then
    DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
    Mskconta.Text = CboPlanoContas.BoundText
  End If
End Sub

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub CmdImprimir_Click()
  Dim XLO_QUADROACUM As ADODB.Recordset

  Me.MousePointer = vbHourglass
  
  FiltroStatus = "Status: Geral"
  FiltroPeriodo = "Período: Geral"
  FiltroMoeda = "Moeda: Real"
  FiltroCCusto = "Centro de Custo: Geral"
  FiltroEmissao = "Emissão: Geral"
  XFT_FILTROIDENTIFIC = "Identificador: Geral"
  
  XGT_SELECAO = "empr_cd_empresa = " & PCodEmpresa
  XGT_CONJUNCAO = " AND "
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  If OptContabil And OptAnalitico And optConta And OptComp Then
  'Demonstrativo do plano de contas analítico por conta (base competência)
    
  ElseIf OptContabil And OptAnalitico And optConta And OptCaixa Then
  'Demonstrativo do plano de contas analítico por conta (base caixa)
    XGT_SELECAO = XGT_SELECAO & FunFiltrarPeriodo("PAGREC")
    XGT_SELECAO = XGT_SELECAO & FunFiltrarPeriodo("EMISSAO")
    XGT_SELECAO = XGT_SELECAO & FunFiltrarStatus
    XGT_SELECAO = XGT_SELECAO & FunFiltrarConta
    XGT_SELECAO = XGT_SELECAO & FunFiltrarIdentificador
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustos_PC_BCaixa WHERE " & XGT_SELECAO)
    Set XFO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosAn_PC_BCaixa WHERE " & XGT_SELECAO)
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoPC.rpt")
    FiltroTitulo = "Demonstrativo de Custo por Conta (Base Caixa) - Analítico"
    
    'Verifica se o recordset possui registros
    If XGO_RSRELATORIO.EOF Then
      MsgBox "Não existem registros para serem impressos.", vbInformation, "Relatório sem dados"
      Me.MousePointer = vbDefault
      Exit Sub
    End If

  ElseIf OptContabil And OptAnalitico And optCC And OptComp Then
  'Demonstrativo do plano de contas analítico por centro de custo (base competência)
  
  ElseIf OptContabil And OptAnalitico And optCC And OptCaixa Then
  'Demonstrativo do plano de contas analítico por centro de custo (base caixa)
    XGT_SELECAO = XGT_SELECAO & FunFiltrarPeriodo("PAGREC")
    XGT_SELECAO = XGT_SELECAO & FunFiltrarPeriodo("EMISSAO")
    XGT_SELECAO = XGT_SELECAO & FunFiltrarStatus
    XGT_SELECAO = XGT_SELECAO & FunFiltrarConta
    XGT_SELECAO = XGT_SELECAO & FunFiltrarCentroCusto
    XGT_SELECAO = XGT_SELECAO & FunFiltrarIdentificador
    
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustos_CR_BCaixa WHERE " & XGT_SELECAO)
    Set XFO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosAn_CR_BCaixa WHERE " & XGT_SELECAO)
    FrmVisRelatorios.Caption = "Demonstrativo de Custo por Centro de Custo (Base Caixa) - Analítico"
    FiltroTitulo = "Demonstrativo de Custo por Conta (Base Caixa) - Analítico"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoContaBCaixa.rpt")
 
  ElseIf OptContabil And OptSintetico And optConta And OptComp Then
  'Demonstrativo do plano de contas sintético por conta (base competência)
  
  ElseIf OptContabil And OptSintetico And optConta And OptCaixa Then
  'Demonstrativo do plano de contas sintético por conta (base caixa)
  
  ElseIf OptContabil And OptSintetico And optCC And OptComp Then
  'Demonstrativo do plano de contas sintético por centro de custo (base competência)
  
  ElseIf OptContabil And OptSintetico And optCC And OptCaixa Then
  'Demonstrativo do plano de contas sintético por centro de custo (base caixa)
 
  ElseIf OptContabil And optQuadro And optConta And OptComp Then
  'Demonstrativo do plano de contas quadro por conta (base competência)
  
  ElseIf OptContabil And optQuadro And optConta And OptCaixa Then
  'Demonstrativo do plano de contas quadro por conta (base caixa)
    XGT_SELECAO = XGT_SELECAO & FunFiltrarPeriodo("QUADROEMISSAO")
    XGT_SELECAO = XGT_SELECAO & FunFiltrarStatus
    XGT_SELECAO = XGT_SELECAO & FunFiltrarConta
'    XGT_SELECAO = XGT_SELECAO & FunFiltrarCentroCusto
    XGT_SELECAO = XGT_SELECAO & FunFiltrarIdentificador
    XFT_SELECAOACUM = XGT_SELECAO
    XFT_CONJACUM = " AND "
    XGT_SELECAO = XGT_SELECAO & FunFiltrarPeriodo("QUADRO")
    XFT_SELECAOACUM = XFT_SELECAOACUM & FunFiltrarPeriodo("QUADRO")
    
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosQuadro_PC_BCaixa WHERE " & XGT_SELECAO)
    Set XFO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosQuadro_PC_BCaixa WHERE " & XFT_SELECAOACUM)
    FrmVisRelatorios.Caption = "Demonstrativo de Custo por Centro de Custo (Base Caixa) - Analítico"
    FiltroTitulo = "Demonstrativo de Custo por Conta (Base Caixa) - Analítico"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoQuadroPC.rpt")
  
  ElseIf OptContabil And optQuadro And optCC And OptComp Then
  'Demonstrativo do plano de contas quadro por centro de custo (base competência)
  
  ElseIf OptContabil And optQuadro And optCC And OptCaixa Then
  'Demonstrativo do plano de contas quadro por centro de custo (base caixa)
  
  
  ElseIf OptAlternativo And OptAnalitico And optConta And OptComp Then
  'Demonstrativo do plano de contas analítico por conta (base competência)
  
  ElseIf OptAlternativo And OptAnalitico And optConta And OptCaixa Then
  'Demonstrativo do plano de contas analítico por conta (base caixa)
  
  ElseIf OptAlternativo And OptAnalitico And optCC And OptComp Then
  'Demonstrativo do plano de contas analítico por centro de custo (base competência)
  
  ElseIf OptAlternativo And OptAnalitico And optCC And OptCaixa Then
  'Demonstrativo do plano de contas analítico por centro de custo (base caixa)
 
  ElseIf OptAlternativo And OptSintetico And optConta And OptComp Then
  'Demonstrativo do plano de contas sintético por conta (base competência)
  
  ElseIf OptAlternativo And OptSintetico And optConta And OptCaixa Then
  'Demonstrativo do plano de contas sintético por conta (base caixa)
  
  ElseIf OptAlternativo And OptSintetico And optCC And OptComp Then
  'Demonstrativo do plano de contas sintético por centro de custo (base competência)
  
  ElseIf OptAlternativo And OptSintetico And optCC And OptCaixa Then
  'Demonstrativo do plano de contas sintético por centro de custo (base caixa)
 
  ElseIf OptAlternativo And optQuadro And optConta And OptComp Then
  'Demonstrativo do plano de contas quadro por conta (base competência)
  
  ElseIf OptAlternativo And optQuadro And optConta And OptCaixa Then
  'Demonstrativo do plano de contas quadro por conta (base caixa)
  
  ElseIf OptAlternativo And optQuadro And optCC And OptComp Then
  'Demonstrativo do plano de contas quadro por centro de custo (base competência)
  
  ElseIf OptAlternativo And optQuadro And optCC And OptCaixa Then
  'Demonstrativo do plano de contas quadro por centro de custo (base caixa)
  
  End If
  
  FrmVisRelatorios.Caption = FiltroTitulo
  Me.MousePointer = vbDefault
End Sub

Private Sub cmdLimparCC_Click()
  CboPcr.Text = ""
  MskPcr.Text = ""
End Sub

Private Sub cmdLimparConta_Click()
  CboPlanoContas.Text = ""
  Mskconta.Text = ""
End Sub

Private Sub Form_Load()
  Dim Diferencial As Integer
  
  Set Formulario = FrmRelCustos
  subManutencaoJanelasAtivas "I", "FrmRelCustos"
  subConectarControleDadosNV DatPA, "SELECT * FROM PlanosDiversos WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY pldi_tx_descricao", Estatico
  subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo_CodEst where empr_cd_empresa = " & PCodEmpresa & " ORDER BY plco_cd_estruturado", Estatico
  subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
  subConectarControleDadosNV DatMoedas, "SELECT * FROM Moedas", Estatico
  subConectarControleDadosNV DatIdentificador, "SELECT * FROM Identificadores ORDER BY iden_tx_descricao", Estatico
End Sub

Private Sub OptAlternativo_Click()
  CboPAlternativo.Enabled = True
  CboPAlternativo_Click 0
End Sub

Private Sub OptAnalitico_Click()
  FraPeriodo.Visible = True
  FraEmissao.Visible = True
  
  FraMesAno.Visible = False
  FraAcumulado.Visible = False
  FraEmiMesAno.Visible = False
End Sub

Private Sub optCC_Click()
  LblPcr.Enabled = True
  MskPcr.Enabled = True
  CboPcr.Enabled = True
  cmdLimparCC.Enabled = True
End Sub

Private Sub optConta_Click()
  LblPcr.Enabled = False
  MskPcr.Enabled = False
  CboPcr.Enabled = False
  cmdLimparCC.Enabled = False
End Sub

Private Sub OptContabil_Click()
  CboPAlternativo.Enabled = False
  subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo_CodEst where empr_cd_empresa = " & PCodEmpresa & " ORDER BY plco_cd_estruturado", Estatico
  Mskconta.Text = ""
  CboPlanoContas.Text = ""
End Sub

Private Sub optQuadro_Click()
  FraPeriodo.Visible = False
  FraEmissao.Visible = False
  
  FraMesAno.Visible = True
  FraAcumulado.Visible = True
  FraEmiMesAno.Visible = True
End Sub

Private Sub OptSintetico_Click()
  FraPeriodo.Visible = True
  FraEmissao.Visible = True
  
  FraMesAno.Visible = False
  FraAcumulado.Visible = False
  FraEmiMesAno.Visible = False
End Sub

Private Sub SubImpr_Contabil_Ana_Conta_Caixa()
  
  'Abre os relatórios
'  If XFormulario = "RelDemCustoConta" Then
'  ElseIf XFormulario = "RelDemCustoContaSintetico" Then
'      Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustos WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
'      FrmVisRelatorios.Caption = "Demonstrativo de Custo por Conta (Base Caixa) - Sintético"
'      FiltroTitulo = "Demonstrativo de Custo por Conta (Base Caixa)"
'      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoContaBCaixaSintetico.rpt")
'  ElseIf XFormulario = "RelDemCustoCCustos" Then
'      Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosporCR WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
'      Set XFO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosAnalitico WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
'      FrmVisRelatorios.Caption = "Demonstrativo de Custo por Centro de Custo (Base Caixa) - Analítico"
'      FiltroTitulo = "Demonstrativo de Custo por Centro de Custo (Base Caixa)"
'      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoCCustoBcaixa.rpt")
'  ElseIf XFormulario = "RelDemCustoCCustosSintetico" Then
'      Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosporCR WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
'      FrmVisRelatorios.Caption = "Demonstrativo de Custo por Centro de Custo (Base Caixa) - Sintético"
'      FiltroTitulo = "Demonstrativo de Custo por Centro de Custo (Base Caixa)"
'      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoCCustoBCaixaSintetico.rpt")
'  ElseIf XFormulario = "RelQuadroCustosConta" Then
'      Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosPorCR WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
'      Set XFO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCustosPorCR WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XLT_CONTROLEACUM & "'")
'      FrmVisRelatorios.Caption = "Quadro de Custo Total por Centro de Custo e Conta (Base Caixa)"
'      FiltroTitulo = "Quadro de Custo Total por Centro de Custo e Conta (Base Caixa)"
'      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelQuadroCustoCRContaCaixa.rpt")
'  ElseIf XFormulario = "RelQuadroCustosCCustos" Then
'      Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelQuadroCR WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XControle & "'")
'      Set XFO_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelQuadroCR WHERE empr_cd_empresa = " & PCodEmpresa & " and Cute_cd_controle = '" & XLT_CONTROLEACUM & "'")
'      FrmVisRelatorios.Caption = "Quadro de Custo Total por Centro de Custo (Base Caixa)"
'      FiltroTitulo = "Quadro de Custo Total por Centro de Custo (Base Caixa)"
'      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelQuadroCustoCRPA.rpt")
'  End If
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  '******************************************************************************************
  'Ativa os Relatórios
'  With XGR_RELATORIO.FormulaFields
'        .GetItemByName("Periodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
'        .GetItemByName("Status").Text = Chr(34) + FiltroStatus + Chr(34)
'        .GetItemByName("Titulo").Text = Chr(34) + FiltroTitulo + Chr(34)
'        .GetItemByName("FiltroIdentificador").Text = Chr(34) + XLT_FILTROIDENTIFIC + Chr(34)
'        If XFormulario <> "RelQuadroCustosConta" And XFormulario <> "RelQuadroCustosCCustos" Then
'          .GetItemByName("Emissao").Text = Chr(34) + FiltroEmissao + Chr(34)
'        End If
'        If XFormulario = "RelDemCustoCCustosSintetico" Then
'          .GetItemByName("CCusto").Text = Chr(34) + FiltroCCusto + Chr(34)
'        ElseIf XFormulario = "RelQuadroCustosConta" Or XFormulario = "RelQuadroCustosCCustos" Then
'          .GetItemByName("Mes").Text = Chr(34) + Format(CStr(Mes), "00") + Chr(34)
'          .GetItemByName("Ano").Text = Chr(34) + CStr(Ano) + Chr(34)
'          .GetItemByName("DesdeMes").Text = Chr(34) + Format(CStr(DesdeMes), "00") + Chr(34)
'          .GetItemByName("DesdeAno").Text = Chr(34) + CStr(DesdeAno) + Chr(34)
'          .GetItemByName("MesEmissao").Text = Chr(34) + Format(CStr(MesEmissao), "00") + Chr(34)
'          .GetItemByName("AnoEmissao").Text = Chr(34) + CStr(AnoEmissao) + Chr(34)
'        End If
'        .GetItemByName("CodEmpresa").Text = Chr(34) + CStr(PCodEmpresa) + Chr(34)
'  End With
'  With FrmVisRelatorios
'        .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
'        If XFormulario = "RelQuadroCustosConta" Or XFormulario = "RelQuadroCustosCCustos" Then
'            .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XFO_SUBRELATORIO, "SaldoAnterior"
'        ElseIf XFormulario = "RelDemCustoConta" Or XFormulario = "RelDemCustoCCustos" Then
'          .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XFO_SUBRELATORIO, "ConsFINRelCustosAnalitico"
'        End If
'        .SubVerRelatorio XGR_RELATORIO, ""
'  End With
'  FrmRelCustos.MousePointer = vbDefault

End Sub

Private Function FunFiltrarPeriodo(XLT_TIPO As String) As String
  Dim XLT_FILTRO As String
  Dim Mes As Integer, Ano As Integer, DesdeMes As Integer, DesdeAno As Integer
  Dim MesEmissao As Integer, AnoEmissao As Integer
    
  'Período
  If XLT_TIPO = "PAGREC" Then
    'Recebimento / Pagamento
    If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
      XLT_FILTRO = " AND DATA >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
      " AND DATA <= " & FunNuloData(dtpFim.Value, NomeSgbd)
      FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & _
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
      XLT_FILTRO = " AND DTEMISSAO <= (" & FunNuloData(dtpFimEmissao.Value, NomeSgbd)
      XGT_CONJUNCAO = " AND "
      FiltroEmissao = "Emissão: Até " & Format$(dtpFimEmissao.Value, "dd/mm/yy")
    Else
      FiltroEmissao = "Emissão: Geral"
    End If
  
  ElseIf XLT_TIPO = "QUADRO" Then
    'Seleção do mês atual
    If Not IsNull(dtpMesAno.Value) Then
      XLT_FILTRO = " AND ((month(DATA) = " & Month(dtpMesAno.Value) & _
        ") AND (Year(DATA) = " & Year(dtpMesAno.Value) & "))"
      FiltroPeriodo = "Mês: " & dtpMesAno.Value
    End If
  
  ElseIf XLT_TIPO = "QUADROEMISSAO" Then
    'Seleção do mês atual
    If Not IsNull(dtpMesAnoEmi.Value) Then
      XLT_FILTRO = " AND ((month(DTEMISSAO) = " & Month(dtpMesAno.Value) & _
        ") AND (Year(DTEMISSAO) = " & Year(dtpMesAno.Value) & "))"
      FiltroEmissao = "Emissão: " & dtpMesAno.Value
    End If
  
  ElseIf XLT_TIPO = "QUADROACUM" Then
    'Seleção do mês atual
    If Not IsNull(dtpMesAnoAcum.Value) Then
      XLT_FILTRO = " AND ((month(DATA) = " & Month(dtpMesAno.Value) & _
        ") AND (Year(DATA) = " & Year(dtpMesAno.Value) & "))"
      FiltroAcumulado = "Acumulado: " & dtpMesAnoAcum.Value
    Else
      XLT_FILTRO = " AND ((month(DATA) = " & Month(dtpMesAno.Value) & _
        ") AND (Year(DATA) = " & Year(dtpMesAno.Value) & "))"
      FiltroAcumulado = "Acumulado: " & DateAdd("m", -1, dtpMesAno.Value)
    End If
  End If
  
  FunFiltrarPeriodo = XLT_FILTRO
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
  End If
  
  FunFiltrarStatus = XLT_FILTRO
End Function

Private Function FunFiltrarConta() As String
  Dim XLT_FILTRO As String

  'Conta Contábil
  If CboPlanoContas.Text <> "" Then
    DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
    XLT_FILTRO = " AND plco_cd_EstrutSM LIKE '" & _
      DatConta.Recordset.Fields("plco_cd_EstrutSM") & "%'"
  End If
  
  FunFiltrarConta = XLT_FILTRO
End Function

Private Function FunFiltrarCentroCusto() As String
  Dim XLT_FILTRO As String
  
  'Centro Custos
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
    XLT_FILTRO = " AND cere_cd_EstrutSM LIKE '" & _
      DatPcr.Recordset.Fields("cere_cd_EstrutSM") & "%'"
    FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
      " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
  End If
  
  FunFiltrarCentroCusto = XLT_FILTRO
End Function

Private Function FunFiltrarIdentificador() As String
  Dim XLT_FILTRO As String
  
  'Identificador
  If CboIdentificador.Text <> "" Then
    DatIdentificador.Recordset.Bookmark = CboIdentificador.SelectedItem
    XLT_FILTRO = " AND IDENTIFICADOR = " & DatIdentificador.Recordset.Fields("iden_cd_Projeto")
    XFT_FILTROIDENTIFIC = "Identificador: " + DatIdentificador.Recordset.Fields("iden_tx_Descricao")
  End If
  
  FunFiltrarIdentificador = XLT_FILTRO
End Function
