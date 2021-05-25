VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelDemCustos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Demonstrativo de Custos"
   ClientHeight    =   8310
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
   Icon            =   "FrmRelDemCustos.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8310
   ScaleWidth      =   9555
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame3 
      Caption         =   "Empresas"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1935
      Left            =   120
      TabIndex        =   63
      Top             =   5640
      Width           =   9375
      Begin VB.ListBox lsbEmpresas 
         Height          =   1410
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   64
         Top             =   240
         Width           =   9015
      End
   End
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
      TabIndex        =   29
      Top             =   0
      Width           =   9435
      Begin VB.OptionButton OptContabil 
         Caption         =   "Plano Contábil"
         Height          =   285
         Left            =   600
         TabIndex        =   32
         Top             =   300
         Value           =   -1  'True
         Width           =   1605
      End
      Begin VB.OptionButton OptAlternativo 
         Caption         =   "Plano Alternativo :"
         Height          =   285
         Left            =   2520
         TabIndex        =   31
         Top             =   300
         Width           =   1635
      End
      Begin MSDataListLib.DataCombo CboPAlternativo 
         Bindings        =   "FrmRelDemCustos.frx":2AFA
         Height          =   315
         Left            =   4200
         TabIndex        =   30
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
      Top             =   8760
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
      Left            =   6570
      TabIndex        =   27
      Top             =   7770
      Width           =   1395
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   8070
      TabIndex        =   26
      Top             =   7770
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
      Height          =   3615
      Left            =   45
      TabIndex        =   0
      Top             =   1815
      Width           =   9450
      Begin VB.TextBox TxtCCorrente 
         Enabled         =   0   'False
         Height          =   330
         Left            =   1410
         MaxLength       =   4
         TabIndex        =   60
         Top             =   1800
         Width           =   450
      End
      Begin VB.CheckBox ChkCCAcumula 
         Caption         =   "Acumula pelo Centro de Custo selecionado ou Geral"
         Enabled         =   0   'False
         Height          =   210
         Left            =   2325
         TabIndex        =   57
         Top             =   2265
         Value           =   1  'Checked
         Width           =   6630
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
         Left            =   7380
         TabIndex        =   54
         Top             =   2490
         Width           =   1935
         Begin VB.OptionButton optNivelAnalitico 
            Caption         =   "Nível Analítico"
            Height          =   195
            Left            =   180
            TabIndex        =   56
            Top             =   660
            Width           =   1635
         End
         Begin VB.OptionButton optTodosNiveis 
            Caption         =   "Todos os Níveis"
            Height          =   195
            Left            =   180
            TabIndex        =   55
            Top             =   360
            Value           =   -1  'True
            Width           =   1635
         End
      End
      Begin Threed.SSFrame FraMoeda 
         Height          =   1050
         Left            =   4875
         TabIndex        =   1
         Top             =   2490
         Width           =   2400
         _Version        =   65536
         _ExtentX        =   4233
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
            Bindings        =   "FrmRelDemCustos.frx":2B0E
            Height          =   315
            Left            =   180
            TabIndex        =   3
            Top             =   585
            Width           =   2070
            _ExtentX        =   3651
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
         Bindings        =   "FrmRelDemCustos.frx":2B26
         Height          =   330
         Left            =   2325
         TabIndex        =   5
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
         TabIndex        =   6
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
         Bindings        =   "FrmRelDemCustos.frx":2B3D
         Height          =   330
         Left            =   2325
         TabIndex        =   7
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
         TabIndex        =   8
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
         MouseIcon       =   "FrmRelDemCustos.frx":2B52
         Picture         =   "FrmRelDemCustos.frx":2FA4
      End
      Begin Threed.SSFrame FraStatus 
         Height          =   675
         Left            =   120
         TabIndex        =   9
         Top             =   2490
         Width           =   4680
         _Version        =   65536
         _ExtentX        =   8255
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
            Left            =   3420
            TabIndex        =   12
            Top             =   300
            Value           =   1  'Checked
            Width           =   1065
         End
         Begin VB.CheckBox ChkCompromissado 
            Caption         =   "Compromissado"
            Height          =   210
            Left            =   1620
            TabIndex        =   11
            Top             =   300
            Value           =   1  'Checked
            Width           =   1470
         End
         Begin VB.CheckBox ChkPrevisto 
            Caption         =   "Previsto"
            Height          =   225
            Left            =   405
            TabIndex        =   10
            Top             =   300
            Value           =   1  'Checked
            Width           =   945
         End
      End
      Begin MSDataListLib.DataCombo CboIdentificador 
         Bindings        =   "FrmRelDemCustos.frx":30B6
         Height          =   315
         Left            =   1305
         TabIndex        =   13
         Top             =   3225
         Width           =   3120
         _ExtentX        =   5503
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
         Left            =   4440
         TabIndex        =   14
         Top             =   3225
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
         MouseIcon       =   "FrmRelDemCustos.frx":30D5
         Picture         =   "FrmRelDemCustos.frx":3527
      End
      Begin Threed.SSCommand cmdLimparCC 
         Height          =   315
         Left            =   9030
         TabIndex        =   28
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
         MouseIcon       =   "FrmRelDemCustos.frx":3639
         Picture         =   "FrmRelDemCustos.frx":3A8B
      End
      Begin VB.Frame FraMesAno 
         Caption         =   "Período (Pagto./Vencto.):"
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
         TabIndex        =   49
         Top             =   240
         Visible         =   0   'False
         Width           =   2445
         Begin MSComCtl2.DTPicker dtpMesAno 
            Height          =   315
            Left            =   1020
            TabIndex        =   50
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
            Format          =   99418115
            CurrentDate     =   37460
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            Caption         =   "Mês/Ano:"
            Height          =   195
            Left            =   120
            TabIndex        =   51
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
         TabIndex        =   46
         Top             =   255
         Visible         =   0   'False
         Width           =   2385
         Begin MSComCtl2.DTPicker dtpMesAnoAcum 
            Height          =   315
            Left            =   1020
            TabIndex        =   47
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
            Format          =   99418115
            CurrentDate     =   37654
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Mês/Ano:"
            Height          =   195
            Left            =   180
            TabIndex        =   48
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
         TabIndex        =   15
         Top             =   255
         Visible         =   0   'False
         Width           =   4230
         Begin MSComCtl2.DTPicker dtpMesAnoEmi 
            Height          =   315
            Left            =   1965
            TabIndex        =   16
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
            Format          =   99418115
            CurrentDate     =   37460
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            Caption         =   "Mês/Ano:"
            Height          =   240
            Left            =   1155
            TabIndex        =   17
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
         TabIndex        =   18
         Top             =   240
         Width           =   4245
         Begin MSComCtl2.DTPicker dtpIniEmissao 
            Height          =   315
            Left            =   615
            TabIndex        =   19
            Top             =   300
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   99418113
            CurrentDate     =   37460
         End
         Begin MSComCtl2.DTPicker dtpFimEmissao 
            Height          =   315
            Left            =   2640
            TabIndex        =   20
            Top             =   300
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   99418113
            CurrentDate     =   37460
         End
         Begin VB.Label Lblfimemissao 
            Alignment       =   1  'Right Justify
            Caption         =   "Fim:"
            Height          =   255
            Left            =   2190
            TabIndex        =   22
            Top             =   360
            Width           =   375
         End
         Begin VB.Label Lbliniemissao 
            Alignment       =   1  'Right Justify
            Caption         =   "Início:"
            Height          =   255
            Left            =   105
            TabIndex        =   21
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
         TabIndex        =   41
         Top             =   240
         Width           =   4920
         Begin MSComCtl2.DTPicker dtpInicio 
            Height          =   315
            Left            =   795
            TabIndex        =   42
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
            Format          =   99418113
            CurrentDate     =   37460
         End
         Begin MSComCtl2.DTPicker dtpFim 
            Height          =   315
            Left            =   3030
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
            Format          =   99418113
            CurrentDate     =   37460
         End
         Begin VB.Label LblInicio 
            Alignment       =   1  'Right Justify
            Caption         =   "Início:"
            Height          =   255
            Left            =   195
            TabIndex        =   45
            Top             =   345
            Width           =   540
         End
         Begin VB.Label LblFim 
            Alignment       =   1  'Right Justify
            Caption         =   "Fim:"
            Height          =   255
            Left            =   2625
            TabIndex        =   44
            Top             =   345
            Width           =   375
         End
      End
      Begin Threed.SSCommand CmdLimparCCorrente 
         Height          =   315
         Left            =   9030
         TabIndex        =   59
         Top             =   1800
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
         MouseIcon       =   "FrmRelDemCustos.frx":3B9D
         Picture         =   "FrmRelDemCustos.frx":3FEF
      End
      Begin MSDataListLib.DataCombo CboCCorrente 
         Bindings        =   "FrmRelDemCustos.frx":4101
         Height          =   330
         Left            =   1890
         TabIndex        =   61
         Top             =   1800
         Width           =   7100
         _ExtentX        =   12515
         _ExtentY        =   582
         _Version        =   393216
         Enabled         =   0   'False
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
         TabIndex        =   62
         Top             =   1850
         Width           =   1275
      End
      Begin VB.Label LblPcr 
         Alignment       =   1  'Right Justify
         Caption         =   "Centro Custo:"
         Enabled         =   0   'False
         Height          =   195
         Left            =   120
         TabIndex        =   25
         Top             =   1500
         Width           =   1260
      End
      Begin VB.Label LblConta 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Contábil:"
         Height          =   195
         Left            =   120
         TabIndex        =   24
         Top             =   1140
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
         TabIndex        =   23
         Top             =   3255
         Width           =   1185
      End
   End
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   75
      Top             =   8385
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
      Left            =   75
      Top             =   8025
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
      Top             =   8400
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
      Left            =   75
      Top             =   7665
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
      TabIndex        =   33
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
         TabIndex        =   53
         Top             =   600
         Value           =   -1  'True
         Width           =   1755
      End
      Begin VB.OptionButton optComp 
         Caption         =   "Base Competência"
         Height          =   195
         Left            =   240
         TabIndex        =   52
         Top             =   360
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
      TabIndex        =   38
      Top             =   780
      Width           =   4695
      Begin VB.OptionButton optCC 
         Caption         =   "Demonstrativo por Centro de Custo"
         Height          =   195
         Left            =   300
         TabIndex        =   40
         Top             =   600
         Width           =   3255
      End
      Begin VB.OptionButton optConta 
         Caption         =   "Demonstrativo por Conta"
         Height          =   195
         Left            =   300
         TabIndex        =   39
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
      TabIndex        =   34
      Top             =   780
      Width           =   2355
      Begin VB.OptionButton OptResumo 
         Caption         =   "Resumo"
         Height          =   195
         Left            =   285
         TabIndex        =   58
         Top             =   765
         Width           =   1095
      End
      Begin VB.OptionButton optQuadro 
         Caption         =   "Quadro"
         Height          =   195
         Left            =   1425
         TabIndex        =   37
         Top             =   300
         Width           =   885
      End
      Begin VB.OptionButton optAnalitico 
         Caption         =   "Analítico"
         Height          =   195
         Left            =   285
         TabIndex        =   36
         Top             =   270
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.OptionButton optSintetico 
         Caption         =   "Sintético"
         Height          =   195
         Left            =   285
         TabIndex        =   35
         Top             =   517
         Width           =   1095
      End
   End
   Begin MSAdodcLib.Adodc DatContaCorrente 
      Height          =   330
      Left            =   3150
      Top             =   7980
      Visible         =   0   'False
      Width           =   2625
      _ExtentX        =   4630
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
Attribute VB_Name = "FrmRelDemCustos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim XFO_SUBRELATORIO As ADODB.Recordset
Dim XFT_SELECAOACUM As String, XFT_CONJACUM As String
Dim FiltroStatus As String, FiltroPeriodo As String, FiltroMoeda As String, FiltroCCusto As String, FiltroEmissao As String, FiltroIdentificador As String, FiltroTitulo As String, FiltroAcumulado As String, FiltroPA As String, FiltroCCorrente As String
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
  CarregaListaEmpresas
End Sub

Private Sub CboPAlternativo_Click(Area As Integer)
  If CboPAlternativo.Text <> "" Then
    subConectarControleDadosNV DatConta, _
      "SELECT * FROM ConsGENPCcomboPA_CodEst " & _
      "WHERE pldi_cd_codigo = " & CboPAlternativo.BoundText, Estatico
    Mskconta.Enabled = False
    Mskconta.Text = ""
    CboPlanoContas.Text = ""
  End If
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
    If OptContabil.Value Then Mskconta.Text = CboPlanoContas.BoundText
  End If
End Sub

Private Sub ChkReal_Click()
  If ChkReal.Value = 1 Then
    CboMoedas.Enabled = False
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

Private Sub Marconi_Click()
    MsgBox "Olá Marconi"
    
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

Private Sub OptAlternativo_Click()
  CboPAlternativo.Enabled = True
  CboPAlternativo_Click 0
End Sub

Private Sub optAnalitico_Click()
  FraPeriodo.Visible = True
  FraEmissao.Visible = True
  
  FraMesAno.Visible = False
  FraAcumulado.Visible = False
  FraEmiMesAno.Visible = False
  
  fraNivel.Enabled = True
  optTodosNiveis.Enabled = True
  optNivelAnalitico.Enabled = True
  ChkCCAcumula.Visible = True
  FraMoeda.Visible = True
End Sub

Private Sub optCaixa_Click()
    FraMesAno.Caption = "Período (Pagto./Vencto.):"
    FraPeriodo.Caption = "Período (Vencimento/Pagamento):"
End Sub

Private Sub optCC_Click()
  LblPcr.Enabled = True
  MskPcr.Enabled = True
  CboPcr.Enabled = True
  ChkCCAcumula.Enabled = True
  cmdLimparCC.Enabled = True
  
  LblCCorrente.Enabled = True
  TxtCCorrente.Enabled = True
  CboCCorrente.Enabled = True
  CmdLimparCCorrente.Enabled = True
End Sub

Private Sub optComp_Click()
    FraMesAno.Caption = "Período (Competência):"
    FraPeriodo.Caption = "Período (Competência):"
End Sub

Private Sub optConta_Click()
  MskPcr.PromptInclude = False
  MskPcr.Text = ""
  MskPcr.PromptInclude = True
  CboPcr.Text = ""
  LblPcr.Enabled = False
  MskPcr.Enabled = False
  CboPcr.Enabled = False
  cmdLimparCC.Enabled = False
  ChkCCAcumula.Enabled = False
  
  LblCCorrente.Enabled = False
  TxtCCorrente.Enabled = False
  CboCCorrente.Enabled = False
  CmdLimparCCorrente.Enabled = False
End Sub

Private Sub OptContabil_Click()
  CboPAlternativo.Enabled = False
  subConectarControleDadosNV DatConta, _
    "SELECT * FROM ConsGENPCcombo_CodEst where empr_cd_empresa = " & _
    PCodEmpresa & " ORDER BY plco_cd_estruturado", Estatico
  Mskconta.Enabled = True
  Mskconta.Text = ""
  CboPlanoContas.Text = ""
End Sub



Private Sub optQuadro_Click()
  FraPeriodo.Visible = False
  FraEmissao.Visible = False
  
  FraMesAno.Visible = True
  FraAcumulado.Visible = True
  FraEmiMesAno.Visible = True

  fraNivel.Enabled = False
  optTodosNiveis.Enabled = False
  optNivelAnalitico.Enabled = False
  ChkCCAcumula.Visible = False
  FraMoeda.Visible = True
End Sub

Private Sub OptResumo_Click()
  FraPeriodo.Visible = True
  FraEmissao.Visible = False
  
  FraMesAno.Visible = False
  FraAcumulado.Visible = False
  FraEmiMesAno.Visible = True
  
  FraMoeda.Visible = False

  fraNivel.Enabled = False
  optTodosNiveis.Enabled = False
  optNivelAnalitico.Enabled = False
  ChkCCAcumula.Visible = False
End Sub


Private Sub optSintetico_Click()
  FraPeriodo.Visible = True
  FraEmissao.Visible = True
  
  FraMesAno.Visible = False
  FraAcumulado.Visible = False
  FraEmiMesAno.Visible = False
  
  fraNivel.Enabled = True
  optTodosNiveis.Enabled = True
  optNivelAnalitico.Enabled = True
  ChkCCAcumula.Visible = True
  FraMoeda.Visible = True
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
  FiltroIdentificador = "Identificador: Geral"
  FiltroCCorrente = "Conta Corrente: Geral"
  
  'Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  XLT_EMPRESAS = BuscarEmpresasSelecionadas
  XLT_FILTROEMPRESA = "Empresas: " & XLT_FILTROEMPRESA
  
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa IN (" & XLT_EMPRESAS & ")")
  
  If OptContabil And optAnalitico And optConta And optComp Then
'****Demonstrativo do plano de contas analítico por conta (base competência)
    FiltroTitulo = "Demonstrativo de Custo por Conta (Base Comp.) - Analítico"
    If Not FunImprimirDemonstrativo("ConsFINDemFinComp", "PC", "PC", "A") Then
      Exit Sub
    End If
    
  ElseIf OptContabil And optAnalitico And optConta And optCaixa Then
'****Demonstrativo do plano de contas analítico por conta (base caixa)
    FiltroTitulo = "Demonstrativo de Custo por Conta (Base Caixa) - Analítico"
    If Not FunImprimirDemonstrativo("ConsFINDemFinCaixa", "PC", "PC", "A") Then
      Exit Sub
    End If
    
  ElseIf OptContabil And optAnalitico And optCC And optComp Then
'****Demonstrativo do plano de contas analítico por centro de custo (base competência)
    FiltroTitulo = "Demonstrativo de Custo por C. Custo (B. Comp.) - Analítico"
    'Verificar se um centro de custo foi selecionado
    If CboPcr.Text = "" Then
        MsgBox "É necessário definir um Centro de Custo.", vbInformation, "Atenção"
        Me.MousePointer = vbDefault
        Exit Sub
    End If
    
    If Not FunImprimirDemonstrativo("ConsFINDemFinComp", "CR", "PC", "A") Then
      Exit Sub
    End If
  
  ElseIf OptContabil And optAnalitico And optCC And optCaixa Then
'****Demonstrativo do plano de contas analítico por centro de custo (base caixa)
    FiltroTitulo = "Demonstrativo de Custo por C. Custo Líquido (B. Caixa) - Analítico"
    'Verificar se um centro de custo foi selecionado
'    If CboPcr.Text = "" Then
'        MsgBox "É necessário definir um Centro de Custo.", vbInformation, "Atenção"
'        Me.MousePointer = vbDefault
'        Exit Sub
'    End If
    
    If Not FunImprimirDemonstrativo("ConsFINDemFinCaixa", "CR", "PC", "A") Then
      Exit Sub
    End If
 
  ElseIf OptContabil And optSintetico And optConta And optComp Then
'****Demonstrativo do plano de contas sintético por conta (base competência)
    FiltroTitulo = "Demonstrativo de Custo por Conta (Base Comp.) - Sintético"
    If Not FunImprimirDemonstrativo("ConsFINDemFinComp", "PC", "PC", "S") Then
      Exit Sub
    End If
  
  ElseIf OptContabil And optSintetico And optConta And optCaixa Then
'****Demonstrativo do plano de contas sintético por conta (base caixa)
    FiltroTitulo = "Demonstrativo de Custo por Conta (Base Caixa) - Sintético"
    If Not FunImprimirDemonstrativo("ConsFINDemFinCaixa", "PC", "PC", "S") Then
      Exit Sub
    End If
  
  ElseIf OptContabil And optSintetico And optCC And optComp Then
'****Demonstrativo do plano de contas sintético por centro de custo (base competência)
    FiltroTitulo = "Demonstrativo de Custo por C. Custo (B. Comp.) - Sintético"
    If CboPcr.Text = "" Then
        MsgBox "É necessário definir um Centro de Custo.", vbInformation, "Atenção"
        Me.MousePointer = vbDefault
        Exit Sub
    End If
    If Not FunImprimirDemonstrativo("ConsFINDemFinComp", "CR", "PC", "S") Then
      Exit Sub
    End If
    
  ElseIf OptContabil And optSintetico And optCC And optCaixa Then
'****Demonstrativo do plano de contas sintético por centro de custo (base caixa)
    FiltroTitulo = "Demonstrativo de Custo por C. Custo Líquido (B. Caixa) - Sintético"
'    If CboPcr.Text = "" Then
'        MsgBox "É necessário definir um Centro de Custo.", vbInformation, "Atenção"
'        Me.MousePointer = vbDefault
'        Exit Sub
'    End If
'    If optNivelAnalitico.Value = True And Me.ChkCCAcumula.Value = 1 Then
'        If Not FunImprimirDemonstrativoPorCR("sp_ConsFINDemFinCaixaPorCR", "CR", "PC", "S") Then
'            Exit Sub
'        End If
'    Else
        If Not FunImprimirDemonstrativo("ConsFINDemFinCaixa", "CR", "PC", "S") Then
            Exit Sub
        End If
'    End If
    
  ElseIf OptContabil And optQuadro And optConta And optComp Then
'****Demonstrativo do plano de contas quadro por conta (base competência)
    FiltroTitulo = "Quadro de Custo por Conta (Base Competência)"
    If Not FunImprimirQuadro("ConsFINDemFinComp", "PC", "PC") Then
      Exit Sub
    End If
  
  ElseIf OptContabil And optQuadro And optConta And optCaixa Then
'****Demonstrativo do plano de contas quadro por conta (base caixa)
    FiltroTitulo = "Quadro de Custo por Conta (Base Caixa)"
    If Not FunImprimirQuadro("ConsFINDemFinCaixa", "PC", "PC") Then
      Exit Sub
    End If
  
  ElseIf OptContabil And optQuadro And optCC And optComp Then
  'Demonstrativo do plano de contas quadro por centro de custo (base competência)
    FiltroTitulo = "Quadro de Custo por Centro de Custo (Base Competência)"
    If Not FunImprimirQuadro("ConsFINDemFinComp", "CR", "PC") Then
      Exit Sub
    End If
  
  ElseIf OptContabil And optQuadro And optCC And optCaixa Then
  'Demonstrativo do plano de contas quadro por centro de custo (base caixa)
    FiltroTitulo = "Quadro de Custo por Centro de Custo (Base Caixa)"
    If Not FunImprimirQuadro("ConsFINDemFinCaixa", "CR", "PC") Then
      Exit Sub
    End If
  
'=================================================================
'RELATÓRIOS DE RESUMO - PARECIDO COM QUADRO, SÓ QUE NÃO TOTALIZA PELA ESTRUTURA ANALÍTICA
  
  ElseIf OptContabil And OptResumo And optConta And optComp Then
'****Demonstrativo do plano de contas quadro por conta (base competência)
    'FiltroTitulo = "Resumo de Custo por Conta (Base Competência)"
    FiltroTitulo = "Resumo Geral de Custos por Conta (Base Competência)"
    If Not FunImprimirResumo("ConsFINDemFinComp", "PC", "PC") Then
      Exit Sub
    End If
  
  ElseIf OptContabil And OptResumo And optConta And optCaixa Then
'****Demonstrativo do plano de contas quadro por conta (base caixa)
'    FiltroTitulo = "Resumo de Custo por Conta (Base Caixa)"
    FiltroTitulo = "Resumo Geral de Custos por Conta (Base Caixa)"
    If Not FunImprimirResumo("ConsFINDemFinCaixa", "PC", "PC") Then
      Exit Sub
    End If
  
  ElseIf OptContabil And OptResumo And optCC And optComp Then
  'Demonstrativo do plano de contas quadro por centro de custo (base competência)
    'FiltroTitulo = "Resumo de Custo por Centro de Custo (Base Competência)"
    FiltroTitulo = "Resumo Geral de Custos por Centro de Custo (Base Competência)"
    If Not FunImprimirResumo("ConsFINDemFinComp", "CR", "PC") Then
      Exit Sub
    End If
  
  ElseIf OptContabil And OptResumo And optCC And optCaixa Then
  'Demonstrativo do plano de contas quadro por centro de custo (base caixa)
    'FiltroTitulo = "Resumo de Custo por Centro de Custo (Base Caixa)"
    FiltroTitulo = "Resumo Geral de Custos por Centro de Custo (Base Caixa)"
    If Not FunImprimirResumo("ConsFINDemFinCaixa", "CR", "PC") Then
      Exit Sub
    End If
'=========================================================================
  
    
  ElseIf OptAlternativo And optAnalitico And optConta And optComp Then
  'Demonstrativo do plano de contas analítico por conta (base competência)
    FiltroTitulo = "Demonstrativo de Custo por Conta (Base Comp.) - Analítico"
    If Not FunImprimirDemonstrativo("ConsFINDemFinCompPA", "PC", "PA", "A") Then
      Exit Sub
    End If
  
  ElseIf OptAlternativo And optAnalitico And optConta And optCaixa Then
  'Demonstrativo do plano de contas analítico por conta (base caixa)
    FiltroTitulo = "Demonstrativo de Custo por Conta (Base Caixa) - Analítico"
    If Not FunImprimirDemonstrativo("ConsFINDemFinCaixaPA", "PC", "PA", "A") Then
      Exit Sub
    End If

  ElseIf OptAlternativo And optAnalitico And optCC And optComp Then
  'Demonstrativo do plano de contas analítico por centro de custo (base competência)
    FiltroTitulo = "Demonstrativo de Custo por C. Custo (B. Comp.) - Analítico"
    If CboPcr.Text = "" Then
        MsgBox "É necessário definir um Centro de Custo.", vbInformation, "Atenção"
        Me.MousePointer = vbDefault
        Exit Sub
    End If
    If Not FunImprimirDemonstrativo("ConsFINDemFinCompPA", "CR", "PA", "A") Then
      Exit Sub
    End If
  
  ElseIf OptAlternativo And optAnalitico And optCC And optCaixa Then
  'Demonstrativo do plano de contas analítico por centro de custo (base caixa)
    FiltroTitulo = "Demonstrativo de Custo por C. Custo (B. Caixa) - Analítico"
'    If CboPcr.Text = "" Then
'        MsgBox "É necessário definir um Centro de Custo.", vbInformation, "Atenção"
'        Me.MousePointer = vbDefault
'        Exit Sub
'    End If
    If Not FunImprimirDemonstrativo("ConsFINDemFinCaixaPA", "CR", "PA", "A") Then
      Exit Sub
    End If
  
  ElseIf OptAlternativo And optSintetico And optConta And optComp Then
  'Demonstrativo do plano de contas sintético por conta (base competência)
    FiltroTitulo = "Demonstrativo de Custo por Conta (Base Comp.) - Sintético"
    If Not FunImprimirDemonstrativo("ConsFINDemFinCompPA", "PC", "PA", "S") Then
      Exit Sub
    End If
  
  ElseIf OptAlternativo And optSintetico And optConta And optCaixa Then
  'Demonstrativo do plano de contas sintético por conta (base caixa)
    FiltroTitulo = "Demonstrativo de Custo por Conta (Base Caixa) - Sintético"
    If Not FunImprimirDemonstrativo("ConsFINDemFinCaixaPA", "PC", "PA", "S") Then
      Exit Sub
    End If
  
  ElseIf OptAlternativo And optSintetico And optCC And optComp Then
  'Demonstrativo do plano de contas sintético por centro de custo (base competência)
    FiltroTitulo = "Demonstrativo de Custo por C. Custo (B. Comp.) - Analítico"
    If CboPcr.Text = "" Then
        MsgBox "É necessário definir um Centro de Custo.", vbInformation, "Atenção"
        Me.MousePointer = vbDefault
        Exit Sub
    End If
    If Not FunImprimirDemonstrativo("ConsFINDemFinCompPA", "CR", "PA", "S") Then
      Exit Sub
    End If
  
  ElseIf OptAlternativo And optSintetico And optCC And optCaixa Then
  'Demonstrativo do plano de contas sintético por centro de custo (base caixa)
    FiltroTitulo = "Demonstrativo de Custo por C. Custo (B. Caixa) - Sintético"
'    If CboPcr.Text = "" Then
'        MsgBox "É necessário definir um Centro de Custo.", vbInformation, "Atenção"
'        Me.MousePointer = vbDefault
'        Exit Sub
'    End If
    If Not FunImprimirDemonstrativo("ConsFINDemFinCaixaPA", "CR", "PA", "S") Then
      Exit Sub
    End If
  
  ElseIf OptAlternativo And optQuadro And optConta And optComp Then
  'Demonstrativo do plano de contas quadro por conta (base competência)
    FiltroTitulo = "Quadro de Custo por Conta (Base Competência)"
    If Not FunImprimirQuadro("ConsFINDemFinCompPA", "PC", "PA") Then
      Exit Sub
    End If
  
  ElseIf OptAlternativo And optQuadro And optConta And optCaixa Then
  'Demonstrativo do plano de contas quadro por conta (base caixa)
    FiltroTitulo = "Quadro de Custo por Conta (Base Caixa)"
    If Not FunImprimirQuadro("ConsFINDemFinCaixaPA", "PC", "PA") Then
      Exit Sub
    End If
  
  ElseIf OptAlternativo And optQuadro And optCC And optComp Then
  'Demonstrativo do plano de contas quadro por centro de custo (base competência)
    FiltroTitulo = "Quadro de Custo por Centro de Custo (Base Competência)"
    If Not FunImprimirQuadro("ConsFINDemFinCompPA", "CR", "PC") Then
      Exit Sub
    End If
  
  ElseIf OptAlternativo And optQuadro And optCC And optCaixa Then
  'Demonstrativo do plano de contas quadro por centro de custo (base caixa)
    FiltroTitulo = "Quadro de Custo por Centro de Custo (Base Caixa)"
    If Not FunImprimirQuadro("ConsFINDemFinCaixaPA", "CR", "PC") Then
      Exit Sub
    End If
  
  'Resumo
  ElseIf OptAlternativo And OptResumo And optConta And optComp Then
  'Demonstrativo do plano de contas quadro por conta (base competência)
    'FiltroTitulo = "Resumo de Custo por Conta (Base Competência)"
    FiltroTitulo = "Resumo Geral de Custos por Conta (Base Competência)"
    If Not FunImprimirResumo("ConsFINDemFinCompPA", "PC", "PA") Then
      Exit Sub
    End If
  
  ElseIf OptAlternativo And OptResumo And optConta And optCaixa Then
  'Demonstrativo do plano de contas quadro por conta (base caixa)
    'FiltroTitulo = "Resumo de Custo por Conta (Base Caixa)"
    FiltroTitulo = "Resumo Geral de Custos por Conta (Base Caixa)"
    If Not FunImprimirResumo("ConsFINDemFinCaixaPA", "PC", "PA") Then
      Exit Sub
    End If
  
  ElseIf OptAlternativo And OptResumo And optCC And optComp Then
  'Demonstrativo do plano de contas quadro por centro de custo (base competência)
    'FiltroTitulo = "Resumo de Custo por Centro de Custo (Base Competência)"
    FiltroTitulo = "Resumo Geral de Custos por Centro de Custo (Base Competência)"
    If Not FunImprimirResumo("ConsFINDemFinCompPA", "CR", "PC") Then
      Exit Sub
    End If
  
  ElseIf OptAlternativo And OptResumo And optCC And optCaixa Then
  'Demonstrativo do plano de contas quadro por centro de custo (base caixa)
    'FiltroTitulo = "Resumo de Custo por Centro de Custo (Base Caixa)"
    FiltroTitulo = "Resumo Geral de Custos por Centro de Custo (Base Caixa)"
    If Not FunImprimirResumo("ConsFINDemFinCaixaPA", "CR", "PC") Then
      Exit Sub
    End If
  End If
    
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

Private Function FunImprimirDemonstrativoPorCR(XLT_CONSULTA As String, _
                                          XLT_TIPOGRUPO As String, _
                                          XLT_TIPOPLANO As String, _
                                          XLT_TIPOREL As String) As Boolean
  
  
    'SERA EXECUTADA A PROCEDURE sp_ConsFINDemFinCaixaPorCR QUE RESOLVE O PROBLEMA DO 0.01 DA COSTA ANDRADE
    '----------------------------------------------------------------------------------------------------
    'OBS 1: OS PARAMENTROS:
    '   - DATAINICIO
    '   - DATAFIM
    '   - EMISSAOINICIO
    '   - EMISSAOFIM
    '   - CENTRORESULTADO
    '   - CONTACONTABIL
    '   - MOEDA
    '   - TIPO DO INDEXADOR
    'SAO OPCIONAIS OU SEJA PODE ENVIAR NULO
    
    'OBS 2: OS PARAMENTROS:
    '   - EMPRESA
    '   - STATUS
    '   - TIPOPLANO
    'SAO OBRIGATÓRIOS.
    
    'OBS 3: ORDEM DOS PARAMETROS
    '   - DATAINICIO
    '   - DATAFIM
    '   - EMISSAOINICIO
    '   - EMISSAOFIM
    '   - EMPRESA
    '   - STATUS
    '   - CODIGOMOEDA
    '   - TIPOINDEXADOR
    '   - TIPOPLANO
    '   - PLANOCONTASSM
    '   - CENTRORESULTADOSM
    '   - CONTACORRENTE
    

    XGT_SELECAO = "exec sp_ConsFINDemFinCaixaPorCR "
    '-------------------------------------INICIO PREENCHIMENTO DOS PARAMETROS DA PROCEDURE------------------------------------------
    'FILTRO DATAINICIO
    XGT_SELECAO = XGT_SELECAO & " " & IIf(Not IsNull(dtpInicio.Value), FunNuloData(dtpInicio.Value, NomeSgbd) & ", ", " NULL, ")
    'FILTRO DATAFIM
    XGT_SELECAO = XGT_SELECAO & IIf(Not IsNull(dtpFim.Value), FunNuloData(dtpFim.Value, NomeSgbd) & ", ", " NULL, ")
    'FILTRO EMISSAOINICIO
    XGT_SELECAO = XGT_SELECAO & IIf(Not IsNull(dtpIniEmissao.Value), FunNuloData(dtpIniEmissao.Value, NomeSgbd) & ", ", " NULL, ")
    'FILTRO EMISSAOFIM
    XGT_SELECAO = XGT_SELECAO & IIf(Not IsNull(dtpFimEmissao.Value), FunNuloData(dtpFimEmissao.Value, NomeSgbd) & ", ", " NULL, ")
    'FILTRO EMPRESAS
    XGT_SELECAO = XGT_SELECAO & PCodEmpresa & ", "
    'FILTRO STATUS
    Dim Status As Integer
    If ChkRealizado.Value = 1 Then Status = Status + 1
    If ChkCompromissado.Value = 1 Then Status = Status + 2
    If ChkPrevisto.Value = 1 Then Status = Status + 4
    XGT_SELECAO = XGT_SELECAO & Status & ", "
    
    'FILTRO DE MOEDA
    If ChkReal.Value = 0 Then
      If Not IsNull(CboMoedas.SelectedItem) Then
        DatMoedas.Recordset.Bookmark = CboMoedas.SelectedItem
        XGT_SELECAO = XGT_SELECAO & DatMoedas.Recordset("moed_cd_codmoeda").Value & ", " & DatMoedas.Recordset("moed_tx_indexacao").Value & ", "
      End If
    Else
      XGT_SELECAO = XGT_SELECAO & "NULL, NULL,  "
    End If
    
    
    'FILTRO PARA TIPO DE PLANO
    XGT_SELECAO = XGT_SELECAO & "'A'" & ", "
    
    'FILTRO PLANO CONTÁBIL. SE PLANO NORMAL OU PLANO ALTERNATIVO
    If XLT_TIPOPLANO = "PC" Then
        If CboPlanoContas.Text <> "" Then
            DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
            XGT_SELECAO = XGT_SELECAO & "'" & DatConta.Recordset.Fields("plco_cd_EstrutSM") & "', "
       Else
            XGT_SELECAO = XGT_SELECAO & "NULL, "
        End If
    ElseIf XLT_TIPOPLANO = "PA" Then
        If CboPlanoContas.Text <> "" Then
            DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
            XGT_SELECAO = XGT_SELECAO & "'" & DatConta.Recordset.Fields("itpd_cd_EstrutSM") & "', "
        Else
            XGT_SELECAO = XGT_SELECAO & "NULL, "
        End If
    End If
    
    'XGT_SELECAO = XGT_SELECAO & FunFiltrarIdentificador
  
        
  
    'FILTRO CENTRO DE RESULTADO
    If XLT_TIPOGRUPO = "CR" Then
        If CboPcr.Text <> "" Then
            DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
            XGT_SELECAO = XGT_SELECAO & "'" & DatPcr.Recordset.Fields("cere_cd_EstrutSM") & "', "
        Else
            XGT_SELECAO = XGT_SELECAO & "NULL, "
        End If
    End If
            
    'FILTRO CONTA-CORRENTE
    If XLT_TIPOGRUPO = "CR" Then
        If CboCCorrente.Text <> "" Then
            DatContaCorrente.Recordset.Bookmark = CboCCorrente.SelectedItem
            XGT_SELECAO = XGT_SELECAO & DatContaCorrente.Recordset.Fields("coco_cd_codigo") & ", "
        Else
            XGT_SELECAO = XGT_SELECAO & "NULL, "
        End If
    End If
            
    'REMOVE A ÚLTIMA VÍRGULA PARA NAO DAR ERRO DE SQL
    XGT_SELECAO = Mid(XGT_SELECAO, 1, Len(XGT_SELECAO) - 2)
    '-------------------------------------FIM PREENCHIMENTO DOS PARAMETROS DA PROCEDURE------------------------------------------
    
    '------------------INICIO PREENCHIMENTO DOS CAMPOS NO CRYSTAL QUE INDICAM OS PARAMETROS UTILIZADOS---------------------------
    'CONTEUDO QUE SERA ENVIADO PARA O CRYSTAL PARA A DATA PAG/REC
    If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        FiltroPeriodo = "Período: De " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
    ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
        FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
    ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "dd/mm/yy")
    Else
        FiltroPeriodo = "Período: Geral"
    End If
    
    'CONTEUDO QUE SERA ENVIADO PARA O CRYSTAL PARA EMISSAO
    If (Not IsNull(dtpIniEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
      FiltroEmissao = "Emissão: " & Format$(dtpIniEmissao.Value, "dd/mm/yy") & " a " & Format$(dtpFimEmissao.Value, "dd/mm/yy")
    ElseIf (Not IsNull(dtpIniEmissao.Value)) And (IsNull(dtpFimEmissao.Value)) Then
      FiltroEmissao = "Emissão: A partir de " & Format$(dtpIniEmissao.Value, "dd/mm/yy")
    ElseIf (IsNull(dtpIniEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
      FiltroEmissao = "Emissão: Até " & Format$(dtpFimEmissao.Value, "dd/mm/yy")
    Else
      FiltroEmissao = "Emissão: Geral"
    End If
    
    'CONTEUDO QUE SERA ENVIADO PARA O CRYSTAL PARA STATUS
    Select Case Status
    Case 1
      FiltroStatus = "Status: Realizado"
    Case 2
      FiltroStatus = "Status: Compromissado"
    Case 3
      FiltroStatus = "Status: Compromissado e Realizado"
    Case 4
      FiltroStatus = "Status: Previsto"
    Case 5
      FiltroStatus = "Status: Previsto e Realizado"
    Case 6
      FiltroStatus = "Status: Previsto e Compromissado"
    Case 7
      FiltroStatus = "Status: Geral"
    End Select
 
    'CONTEUDO QUE SERA ENVIADO PARA O CRYSTAL PARA O CENTRO DE RESULTADO
    If XLT_TIPOGRUPO = "CR" Then
        If CboPcr.Text <> "" Then
            FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") & " - " & DatPcr.Recordset.Fields("cere_tx_descricao")
        End If
    End If
    
    'CONTEUDO QUE SERA ENVIADO PARA O CRYSTAL PARA A CONTA CORRENTE
    If XLT_TIPOGRUPO = "CR" Then
        If CboCCorrente.Text <> "" Then
            DatContaCorrente.Recordset.Bookmark = CboCCorrente.SelectedItem
            FiltroCCorrente = "C/C: " + CStr(DatContaCorrente.Recordset.Fields("coco_cd_codigo")) & " - " & DatContaCorrente.Recordset.Fields("desccombo")
        End If
    End If
        
    'CONTEUDO QUE SERA ENVIADO PARA O CRYSTAL PARA A MOEDA
    If ChkReal.Value = 0 Then
        If Not IsNull(CboMoedas.SelectedItem) Then
            DatMoedas.Recordset.Bookmark = CboMoedas.SelectedItem
            FiltroMoeda = "Moeda: " & DatMoedas.Recordset("moed_tx_descricao").Value
        End If
    End If
    '------------------FIM PREENCHIMENTO DOS CAMPOS NO CRYSTAL QUE INDICAM OS PARAMETROS UTILIZADOS---------------------------
       
    'Abre o recordset do relatório. Parte sintética:
    'Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(funSQLRelDemCustos(ConRelDem))
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(XGT_SELECAO)
           
    'VERIFICA SE O RECORDSET TEM REGISTROS
    If XGO_RSRELATORIO.EOF Then
        MsgBox "Não existem registros para serem impressos.", vbInformation, "Relatório sem dados"
        Me.MousePointer = vbDefault
        FunImprimirDemonstrativoPorCR = False
        Exit Function
    End If
  
    'ABRE O RELATÓRIO
    If XLT_TIPOGRUPO = "PC" Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelDemCustoPC.rpt")
        
    Else
        If ChkCCAcumula.Value = 1 Then
          'Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoCR_Acum.rpt")
          Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelDemCustoCR_AcumAnalitico.rpt")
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
        .GetItemByName("FiltroPeriodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
        .GetItemByName("FiltroStatus").Text = Chr(34) + FiltroStatus + Chr(34)
        If XLT_TIPOPLANO = "PA" Then
            .GetItemByName("FiltroPA").Text = Chr(34) + FiltroPA + Chr(34)
        End If
        .GetItemByName("FTipoPlano").Text = Chr(34) + XLT_TIPOPLANO + Chr(34)
        .GetItemByName("FTipoRel").Text = Chr(34) + XLT_TIPOREL + Chr(34)
        If optTodosNiveis.Value = True Then
            .GetItemByName("FNivel").Text = Chr(34) + "SINTETICO" + Chr(34)
        Else
            .GetItemByName("FNivel").Text = Chr(34) + "ANALITICO" + Chr(34)
        End If
        
        If ChkReal.Value = 0 Then
            If Not IsNull(CboMoedas.SelectedItem) Then
                .GetItemByName("TemIndexador").Text = True
            Else
                .GetItemByName("TemIndexador").Text = False
            End If
        Else
            .GetItemByName("TemIndexador").Text = False
        End If
    
    
    End With
    
    FunImprimirDemonstrativoPorCR = True
End Function

Private Function FunImprimirDemonstrativoTemp(XLT_CONSULTA As String, _
                                          XLT_TIPOGRUPO As String, _
                                          XLT_TIPOPLANO As String, _
                                          XLT_TIPOREL As String) As Boolean
  
  
    'SERA EXECUTADA A PROCEDURE sp_ConsFINDemFinCaixaPorCR QUE RESOLVE O PROBLEMA DO 0.01 DA COSTA ANDRADE
    '----------------------------------------------------------------------------------------------------
    'OBS 1: OS PARAMENTROS:
    '   - DATAINICIO
    '   - DATAFIM
    '   - EMISSAOINICIO
    '   - EMISSAOFIM
    '   - CENTRORESULTADO
    '   - CONTACONTABIL
    '   - MOEDA
    '   - TIPO DO INDEXADOR
    'SAO OPCIONAIS OU SEJA PODE ENVIAR NULO
    
    'OBS 2: OS PARAMENTROS:
    '   - EMPRESA
    '   - STATUS
    '   - TIPOPLANO
    'SAO OBRIGATÓRIOS.
    
    'OBS 3: ORDEM DOS PARAMETROS
    '   - DATAINICIO
    '   - DATAFIM
    '   - EMISSAOINICIO
    '   - EMISSAOFIM
    '   - EMPRESA
    '   - STATUS
    '   - CODIGOMOEDA
    '   - TIPOINDEXADOR
    '   - TIPOPLANO
    '   - PLANOCONTASSM
    '   - CENTRORESULTADOSM
    '   - CONTACORRENTE
    

    XGT_SELECAO = "exec sp_ConsFINDemFinCaixaPorCR "
    '-------------------------------------INICIO PREENCHIMENTO DOS PARAMETROS DA PROCEDURE------------------------------------------
    'FILTRO DATAINICIO
    XGT_SELECAO = XGT_SELECAO & " " & IIf(Not IsNull(dtpInicio.Value), FunNuloData(dtpInicio.Value, NomeSgbd) & ", ", " NULL, ")
    'FILTRO DATAFIM
    XGT_SELECAO = XGT_SELECAO & IIf(Not IsNull(dtpFim.Value), FunNuloData(dtpFim.Value, NomeSgbd) & ", ", " NULL, ")
    'FILTRO EMISSAOINICIO
    XGT_SELECAO = XGT_SELECAO & IIf(Not IsNull(dtpIniEmissao.Value), FunNuloData(dtpIniEmissao.Value, NomeSgbd) & ", ", " NULL, ")
    'FILTRO EMISSAOFIM
    XGT_SELECAO = XGT_SELECAO & IIf(Not IsNull(dtpFimEmissao.Value), FunNuloData(dtpFimEmissao.Value, NomeSgbd) & ", ", " NULL, ")
    'FILTRO EMPRESAS
    XGT_SELECAO = XGT_SELECAO & PCodEmpresa & ", "
    'FILTRO STATUS
    Dim Status As Integer
    If ChkRealizado.Value = 1 Then Status = Status + 1
    If ChkCompromissado.Value = 1 Then Status = Status + 2
    If ChkPrevisto.Value = 1 Then Status = Status + 4
    XGT_SELECAO = XGT_SELECAO & Status & ", "
    
    'FILTRO DE MOEDA
    If ChkReal.Value = 0 Then
      If Not IsNull(CboMoedas.SelectedItem) Then
        DatMoedas.Recordset.Bookmark = CboMoedas.SelectedItem
        XGT_SELECAO = XGT_SELECAO & DatMoedas.Recordset("moed_cd_codmoeda").Value & ", " & DatMoedas.Recordset("moed_tx_indexacao").Value & ", "
      End If
    Else
      XGT_SELECAO = XGT_SELECAO & "NULL, NULL,  "
    End If
    
    
    'FILTRO PARA TIPO DE PLANO
    If Me.ChkCCAcumula.Value = 1 Then
        XGT_SELECAO = XGT_SELECAO & "'A'" & ", "
    Else
        XGT_SELECAO = XGT_SELECAO & "NULL" & ", "
    End If
    
    
    'FILTRO PLANO CONTÁBIL. SE PLANO NORMAL OU PLANO ALTERNATIVO
    If XLT_TIPOPLANO = "PC" Then
        If CboPlanoContas.Text <> "" Then
            DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
            XGT_SELECAO = XGT_SELECAO & "'" & DatConta.Recordset.Fields("plco_cd_EstrutSM") & "', "
       Else
            XGT_SELECAO = XGT_SELECAO & "NULL, "
        End If
    ElseIf XLT_TIPOPLANO = "PA" Then
        If CboPlanoContas.Text <> "" Then
            DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
            XGT_SELECAO = XGT_SELECAO & "'" & DatConta.Recordset.Fields("itpd_cd_EstrutSM") & "', "
        Else
            XGT_SELECAO = XGT_SELECAO & "NULL, "
        End If
    End If
    
    'XGT_SELECAO = XGT_SELECAO & FunFiltrarIdentificador
  
        
  
    'FILTRO CENTRO DE RESULTADO
    If XLT_TIPOGRUPO = "CR" Then
        If CboPcr.Text <> "" Then
            DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
            XGT_SELECAO = XGT_SELECAO & "'" & DatPcr.Recordset.Fields("cere_cd_EstrutSM") & "', "
        Else
            XGT_SELECAO = XGT_SELECAO & "NULL, "
        End If
    End If
            
    'FILTRO CONTA-CORRENTE
    If XLT_TIPOGRUPO = "CR" Then
        If CboCCorrente.Text <> "" Then
            DatContaCorrente.Recordset.Bookmark = CboCCorrente.SelectedItem
            XGT_SELECAO = XGT_SELECAO & DatContaCorrente.Recordset.Fields("coco_cd_codigo") & ", "
        Else
            XGT_SELECAO = XGT_SELECAO & "NULL, "
        End If
    End If
            
    'REMOVE A ÚLTIMA VÍRGULA PARA NAO DAR ERRO DE SQL
    XGT_SELECAO = Mid(XGT_SELECAO, 1, Len(XGT_SELECAO) - 2)
    '-------------------------------------FIM PREENCHIMENTO DOS PARAMETROS DA PROCEDURE------------------------------------------
    
    '------------------INICIO PREENCHIMENTO DOS CAMPOS NO CRYSTAL QUE INDICAM OS PARAMETROS UTILIZADOS---------------------------
    'CONTEUDO QUE SERA ENVIADO PARA O CRYSTAL PARA A DATA PAG/REC
    If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        FiltroPeriodo = "Período: De " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
    ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
        FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
    ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "dd/mm/yy")
    Else
        FiltroPeriodo = "Período: Geral"
    End If
    
    'CONTEUDO QUE SERA ENVIADO PARA O CRYSTAL PARA EMISSAO
    If (Not IsNull(dtpIniEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
      FiltroEmissao = "Emissão: " & Format$(dtpIniEmissao.Value, "dd/mm/yy") & " a " & Format$(dtpFimEmissao.Value, "dd/mm/yy")
    ElseIf (Not IsNull(dtpIniEmissao.Value)) And (IsNull(dtpFimEmissao.Value)) Then
      FiltroEmissao = "Emissão: A partir de " & Format$(dtpIniEmissao.Value, "dd/mm/yy")
    ElseIf (IsNull(dtpIniEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
      FiltroEmissao = "Emissão: Até " & Format$(dtpFimEmissao.Value, "dd/mm/yy")
    Else
      FiltroEmissao = "Emissão: Geral"
    End If
    
    'CONTEUDO QUE SERA ENVIADO PARA O CRYSTAL PARA STATUS
    Select Case Status
    Case 1
      FiltroStatus = "Status: Realizado"
    Case 2
      FiltroStatus = "Status: Compromissado"
    Case 3
      FiltroStatus = "Status: Compromissado e Realizado"
    Case 4
      FiltroStatus = "Status: Previsto"
    Case 5
      FiltroStatus = "Status: Previsto e Realizado"
    Case 6
      FiltroStatus = "Status: Previsto e Compromissado"
    Case 7
      FiltroStatus = "Status: Geral"
    End Select
 
    'CONTEUDO QUE SERA ENVIADO PARA O CRYSTAL PARA O CENTRO DE RESULTADO
    If XLT_TIPOGRUPO = "CR" Then
        If CboPcr.Text <> "" Then
            FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") & " - " & DatPcr.Recordset.Fields("cere_tx_descricao")
        End If
    End If
    
    'CONTEUDO QUE SERA ENVIADO PARA O CRYSTAL PARA A CONTA CORRENTE
    If XLT_TIPOGRUPO = "CR" Then
        If CboCCorrente.Text <> "" Then
            DatContaCorrente.Recordset.Bookmark = CboCCorrente.SelectedItem
            FiltroCCorrente = "C/C: " + CStr(DatContaCorrente.Recordset.Fields("coco_cd_codigo")) & " - " & DatContaCorrente.Recordset.Fields("desccombo")
        End If
    End If
        
    'CONTEUDO QUE SERA ENVIADO PARA O CRYSTAL PARA A MOEDA
    If ChkReal.Value = 0 Then
        If Not IsNull(CboMoedas.SelectedItem) Then
            DatMoedas.Recordset.Bookmark = CboMoedas.SelectedItem
            FiltroMoeda = "Moeda: " & DatMoedas.Recordset("moed_tx_descricao").Value
        End If
    End If
    '------------------FIM PREENCHIMENTO DOS CAMPOS NO CRYSTAL QUE INDICAM OS PARAMETROS UTILIZADOS---------------------------
       
    'Abre o recordset do relatório. Parte sintética:
    'Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(funSQLRelDemCustos(ConRelDem))
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(XGT_SELECAO)
           
    'Verifica se o recordset possui registros
    If XGO_RSRELATORIO.EOF Then
        MsgBox "Não existem registros para serem impressos.", vbInformation, "Relatório sem dados"
        Me.MousePointer = vbDefault
        FunImprimirDemonstrativoTemp = False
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
        .GetItemByName("FiltroPeriodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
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
    FunImprimirDemonstrativoTemp = True
End Function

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
  XGT_SELECAO = XGT_SELECAO & FunFiltrarStatus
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
    .GetItemByName("FiltroPeriodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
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

Private Function FunImprimirQuadro(XLT_CONSULTA As String, XLT_TIPOGRUPO As String, XLT_TIPOPLANO As String) As Boolean
  Dim XLT_SUBSELECAO As String
  
  'Verificações
  If IsNull(dtpMesAno.Value) Then
    MsgBox "Você deve informar o período de competência", vbInformation, "Relatório sem dados"
    dtpMesAno.SetFocus
    Me.MousePointer = vbDefault
    FunImprimirQuadro = False
    Exit Function
  End If
  
  'Filtrando a consulta principal
  XGT_SELECAO = "CentroResultados.empr_cd_empresa = " & PCodEmpresa
  If XLT_TIPOGRUPO = "PC" Then XGT_SELECAO = XGT_SELECAO & FunFiltrarConta(XLT_TIPOGRUPO, XLT_CONSULTA)
  XGT_SELECAO = XGT_SELECAO & FunFiltrarCentroCusto
  
  'Filtro comuns à subconsulta principal e acumulada
  XLT_SUBSELECAO = "sub.empr_cd_empresa = " & PCodEmpresa
  XLT_SUBSELECAO = XLT_SUBSELECAO & FunFiltrarStatus
'  If XLT_TIPOGRUPO = "PC" Then XLT_SUBSELECAO = XLT_SUBSELECAO & FunFiltrarConta(XLT_TIPOPLANO)
'  XLT_SUBSELECAO = XLT_SUBSELECAO & FunFiltrarCentroCusto
  XLT_SUBSELECAO = XLT_SUBSELECAO & FunFiltrarIdentificador
  XLT_SUBSELECAO = XLT_SUBSELECAO & FunFiltrarPeriodo("QUADROEMISSAO")
  'Separando
  XFT_SELECAOACUM = XLT_SUBSELECAO
  'Filtro específico para a subconsulta principal
  XLT_SUBSELECAO = XLT_SUBSELECAO & FunFiltrarPeriodo("QUADRO")
  'Filtro específico para a subconsulta acumulada
  XFT_SELECAOACUM = XFT_SELECAOACUM & FunFiltrarPeriodo("QUADROACUM")
  
  'Preenche a estrutura que será passada por parametro para criar a consulta
  With ConRelDem
    .TipoPlano = XLT_TIPOPLANO
    .TipoRel = "Q"
    .Agrupamento = XLT_TIPOGRUPO
    .ConsultaBase = XLT_CONSULTA
    .Selecao = XGT_SELECAO
    .SubSelecao = XLT_SUBSELECAO
    .SubAcum = XFT_SELECAOACUM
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

  'Abre o recordset do relatório
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(funSQLRelQuadroCustos(ConRelDem))
  'Verifica se o recordset possui registros
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem registros para serem impressos.", vbInformation, "Relatório sem dados"
    Me.MousePointer = vbDefault
    FunImprimirQuadro = False
    Exit Function
  End If
  
  'Abre o recordset da parte acumulada
'  ConRelDem.Selecao = XFT_SELECAOACUM
'  Set XFO_SUBRELATORIO = ConexaoRelatorio.Execute(funSQLRelDemCustos(ConRelDem))
  
  'Abre o relatório
  If XLT_TIPOGRUPO = "PC" Then
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelDemCustoQuadroPC.rpt")
  Else
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelDemCustoQuadroCR.rpt")
  End If
  
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("Titulo").Text = Chr(34) & FiltroTitulo & Chr(34)
    .GetItemByName("FiltroEmissao").Text = Chr(34) + FiltroEmissao + Chr(34)
    .GetItemByName("FiltroAcumulado").Text = Chr(34) + FiltroAcumulado + Chr(34)
    .GetItemByName("FiltroIdentificador").Text = Chr(34) + FiltroIdentificador + Chr(34)
    .GetItemByName("FiltroMoeda").Text = Chr(34) + FiltroMoeda + Chr(34)
    .GetItemByName("FiltroPeriodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
    .GetItemByName("FiltroStatus").Text = Chr(34) + FiltroStatus + Chr(34)
    .GetItemByName("FTipoPlano").Text = Chr(34) + "PC" + Chr(34)
  End With
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XFO_SUBRELATORIO, "Acumulado"
  
  FunImprimirQuadro = True
End Function

Private Function FunImprimirResumo(XLT_CONSULTA As String, XLT_TIPOGRUPO As String, XLT_TIPOPLANO As String) As Boolean
  Dim XLT_SUBSELECAO As String, XLT_FILTRO As String
'
'  'Verificações
'  If IsNull(dtpMesAno.Value) Then
'    MsgBox "Você deve informar o período de competência", vbInformation, "Relatório sem dados"
'    dtpMesAno.SetFocus
'    Me.MousePointer = vbDefault
'    FunImprimirResumo = False
'    Exit Function
'  End If
  
  'Filtrando a consulta principal
  XGT_SELECAO = "empr_cd_empresa = " & PCodEmpresa
  'Filtro de Plano de Contas
  'If XLT_TIPOGRUPO = "PC" Then
    If XLT_TIPOPLANO = "PC" Then  'Plano Normal
      If CboPlanoContas.Text <> "" Then
        DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
        XLT_FILTRO = " AND plco_cd_EstrutSM LIKE '" & _
          DatConta.Recordset.Fields("plco_cd_EstrutSM") & "%'"
      End If
    Else  'Plano Alternativo
      If CboPlanoContas.Text <> "" Then
        DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
        XLT_FILTRO = " AND plco_cd_EstrutSM LIKE '" & _
          DatConta.Recordset.Fields("itpd_cd_EstrutSM") & "%'"
      End If
      XLT_FILTRO = XLT_FILTRO & FunFiltrarPA(XLT_CONSULTA)
    End If
    XGT_SELECAO = XGT_SELECAO & XLT_FILTRO
  'End If
  'Filtro de Centro de Custo
  XLT_FILTRO = ""
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
    XLT_FILTRO = " AND cere_cd_EstrutSM LIKE '" & _
      DatPcr.Recordset.Fields("cere_cd_EstrutSM") & "%'"
    FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
      " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
  End If
  XGT_SELECAO = XGT_SELECAO & XLT_FILTRO
  
  'Filtrando Status
  XGT_SELECAO = XGT_SELECAO & FunFiltrarStatus
  
  'Filtrando Indexador
  XGT_SELECAO = XGT_SELECAO & FunFiltrarIdentificador
  
  'Filtrando Período
  XGT_SELECAO = XGT_SELECAO & FunFiltrarPeriodo("PAGREC")
  'Separando
  XFT_SELECAOACUM = XGT_SELECAO
  'Filtro específico para a subconsulta principal
  XGT_SELECAO = XGT_SELECAO & FunFiltrarPeriodo("PAGREC")
  'Filtro específico para a subconsulta acumulada
  XFT_SELECAOACUM = XFT_SELECAOACUM & FunFiltrarPeriodo("PAGREC")
  
  'Preenche a estrutura que será passada por parametro para criar a consulta
  With ConRelDem
    .TipoPlano = XLT_TIPOPLANO
    .TipoRel = "Q"
    .Agrupamento = XLT_TIPOGRUPO
    .ConsultaBase = XLT_CONSULTA
    .Selecao = XGT_SELECAO
    .SubSelecao = XLT_SUBSELECAO
    .SubAcum = XFT_SELECAOACUM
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

  'Abre o recordset do relatório
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(funSQLRelResumoCustos(ConRelDem))
  'Verifica se o recordset possui registros
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem registros para serem impressos.", vbInformation, "Relatório sem dados"
    Me.MousePointer = vbDefault
    FunImprimirResumo = False
    Exit Function
  End If
  
  'Abre o recordset da parte acumulada
'  ConRelDem.Selecao = XFT_SELECAOACUM
'  Set XFO_SUBRELATORIO = ConexaoRelatorio.Execute(funSQLRelDemCustos(ConRelDem))
  
  'Abre o relatório
'  If XLT_TIPOGRUPO = "PC" Then
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelDemCustoResumo.rpt")
'  Else
'    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustoQuadroCR.rpt")
'  End If
  
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("Titulo").Text = Chr(34) & FiltroTitulo & Chr(34)
    .GetItemByName("FiltroEmissao").Text = Chr(34) + FiltroEmissao + Chr(34)
    .GetItemByName("FiltroAcumulado").Text = Chr(34) + FiltroAcumulado + Chr(34)
    .GetItemByName("FiltroIdentificador").Text = Chr(34) + FiltroIdentificador + Chr(34)
    .GetItemByName("FiltroMoeda").Text = Chr(34) + FiltroMoeda + Chr(34)
    .GetItemByName("FiltroPeriodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
    .GetItemByName("FiltroStatus").Text = Chr(34) + FiltroStatus + Chr(34)
    .GetItemByName("FTipoPlano").Text = Chr(34) + "PC" + Chr(34)
  End With
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XFO_SUBRELATORIO, "Acumulado"
  
  FunImprimirResumo = True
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
      FiltroPeriodo = "Mês: " & Format(dtpMesAno.Value, "mm/yyyy")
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
      XLT_MESACUMULADO = Format(dtpMesAnoAcum.Value, "\01/mm/yyyy")
      XLT_MES = Format(dtpMesAno.Value, "\01/mm/yyyy")
    Else
      XLT_MESACUMULADO = Format(DateAdd("m", -1, dtpMesAno.Value), "\01/mm/yyyy")
      XLT_MES = Format(dtpMesAno.Value, "\01/mm/yyyy")
    End If
    XLT_FILTRO = " AND (DATA >= " & FunNuloData(XLT_MESACUMULADO, NomeSgbd) & _
      " AND DATA < " & FunNuloData(XLT_MES, NomeSgbd) & ")"
    FiltroAcumulado = "Acumulado: " & XLT_MESACUMULADO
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
    XLT_FILTRO = XLT_FILTRO & FunFiltrarPA(XLT_CONSULTA)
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

Private Function FunFiltrarPA(XLT_CONSULTA As String) As String
  Dim XLT_FILTRO As String
  
  'Plano Alternativo
  If OptAlternativo.Value Then
    DatPA.Recordset.Bookmark = CboPAlternativo.SelectedItem
    XLT_FILTRO = " AND " & XLT_CONSULTA & ".pldi_cd_codigo = " & DatPA.Recordset.Fields("pldi_cd_codigo").Value & " AND ItensPDiversos.pldi_cd_codigo = " & DatPA.Recordset.Fields("pldi_cd_codigo").Value
    FiltroPA = DatPA.Recordset.Fields("pldi_tx_descricao").Value
  End If
  
  FunFiltrarPA = XLT_FILTRO
End Function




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

