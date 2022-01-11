VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form TelaRecolhimentos 
   Caption         =   "Recolhimentos"
   ClientHeight    =   7455
   ClientLeft      =   90
   ClientTop       =   1350
   ClientWidth     =   11295
   Icon            =   "TelaRecolhimentos.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   7455
   ScaleWidth      =   11295
   WindowState     =   2  'Maximized
   Begin Threed.SSPanel PnlDados 
      Height          =   1620
      Left            =   45
      TabIndex        =   19
      Top             =   45
      Width           =   11235
      _Version        =   65536
      _ExtentX        =   19817
      _ExtentY        =   2857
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
      Begin VB.Frame FraTipo 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   840
         Left            =   4470
         TabIndex        =   1
         Top             =   20
         Width           =   3795
         Begin VB.OptionButton OptAmbos 
            Caption         =   "Ambos"
            Height          =   210
            Left            =   2880
            TabIndex        =   4
            Top             =   375
            Width           =   825
         End
         Begin VB.OptionButton OptRecolhido 
            Caption         =   "Recolhido"
            Height          =   210
            Left            =   120
            TabIndex        =   2
            Top             =   375
            Width           =   1095
         End
         Begin VB.OptionButton OptNaoRecolhido 
            Caption         =   "Não Recolhido"
            Height          =   210
            Left            =   1320
            TabIndex        =   3
            Top             =   375
            Value           =   -1  'True
            Width           =   1455
         End
      End
      Begin VB.Frame Frame1 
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
         Height          =   840
         Left            =   75
         TabIndex        =   0
         Top             =   15
         Width           =   4335
         Begin MSComCtl2.DTPicker dtpInicio 
            Height          =   300
            Left            =   675
            TabIndex        =   26
            Top             =   375
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   529
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   134348801
            CurrentDate     =   37455
         End
         Begin MSComCtl2.DTPicker dtpFim 
            Height          =   300
            Left            =   2760
            TabIndex        =   27
            Top             =   375
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   529
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   134348801
            CurrentDate     =   37455
         End
         Begin VB.Label Lblinicio 
            Alignment       =   2  'Center
            Caption         =   "Início:"
            Height          =   255
            Left            =   60
            TabIndex        =   21
            Top             =   390
            Width           =   660
         End
         Begin VB.Label lblfim 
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
            Left            =   2280
            TabIndex        =   20
            Top             =   390
            Width           =   375
         End
      End
      Begin Threed.SSCommand CmdPesquisar 
         Height          =   330
         Left            =   8025
         TabIndex        =   5
         Top             =   1230
         Width           =   945
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   582
         _StockProps     =   78
         Caption         =   "&Pesquisar"
      End
      Begin MSMask.MaskEdBox MskPcr 
         Height          =   330
         Left            =   1200
         TabIndex        =   34
         Top             =   885
         Width           =   840
         _ExtentX        =   1482
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPcr 
         Bindings        =   "TelaRecolhimentos.frx":0442
         Height          =   330
         Left            =   2070
         TabIndex        =   35
         Top             =   885
         Width           =   6555
         _ExtentX        =   11562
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
      Begin Threed.SSCommand CmdLimpar 
         Height          =   315
         Left            =   8640
         TabIndex        =   36
         Top             =   885
         Width           =   345
         _Version        =   65536
         _ExtentX        =   609
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "TelaRecolhimentos.frx":0457
         Picture         =   "TelaRecolhimentos.frx":08A9
      End
      Begin MSAdodcLib.Adodc DatPcr 
         Height          =   330
         Left            =   0
         Top             =   0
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
      Begin MSDataListLib.DataCombo CboIdentificador2 
         Bindings        =   "TelaRecolhimentos.frx":09BB
         Height          =   315
         Left            =   1200
         TabIndex        =   41
         Top             =   1245
         Width           =   4380
         _ExtentX        =   7726
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "iden_tx_descricao"
         BoundColumn     =   "iden_cd_Projeto"
         Text            =   ""
      End
      Begin Threed.SSCommand CmdLimparIdentif 
         Height          =   330
         Left            =   5595
         TabIndex        =   42
         Top             =   1230
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "TelaRecolhimentos.frx":09DA
         Picture         =   "TelaRecolhimentos.frx":0E2C
      End
      Begin VB.Frame FraOutros 
         Height          =   855
         Left            =   8280
         TabIndex        =   37
         Top             =   15
         Visible         =   0   'False
         Width           =   2865
         Begin MSDataListLib.DataCombo CboRetencao 
            Bindings        =   "TelaRecolhimentos.frx":0F3E
            Height          =   315
            Left            =   90
            TabIndex        =   38
            Top             =   320
            Width           =   2700
            _ExtentX        =   4763
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "desc_tx_Descricao"
            BoundColumn     =   "desc_cd_Desconto"
            Text            =   "CboRetencao"
         End
         Begin MSAdodcLib.Adodc DatRetencao 
            Height          =   330
            Left            =   1305
            Top             =   0
            Visible         =   0   'False
            Width           =   1305
            _ExtentX        =   2302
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
            Caption         =   "DatRetencao"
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
         Begin VB.Label LblTipo 
            Alignment       =   1  'Right Justify
            Caption         =   "Desconto:"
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
            Left            =   45
            TabIndex        =   39
            Top             =   105
            Width           =   945
         End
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
         Left            =   45
         TabIndex        =   43
         Top             =   1290
         Width           =   1155
      End
      Begin VB.Label LblCCusto 
         Alignment       =   1  'Right Justify
         Caption         =   "C. Custo:"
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
         Left            =   330
         TabIndex        =   33
         Top             =   945
         Width           =   855
      End
   End
   Begin Threed.SSPanel PanBotoes 
      Height          =   480
      Left            =   120
      TabIndex        =   18
      Top             =   4050
      Width           =   11175
      _Version        =   65536
      _ExtentX        =   19711
      _ExtentY        =   847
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
      Begin VB.CommandButton CmdSelTodos 
         Caption         =   "Sel. &Todos"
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
         Left            =   1980
         TabIndex        =   40
         Top             =   120
         Width           =   1500
      End
      Begin VB.CommandButton CmdImprimir 
         Caption         =   "&Imprimir"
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
         Left            =   3585
         TabIndex        =   32
         Top             =   120
         Width           =   1500
      End
      Begin VB.CommandButton CmdRecolhimento 
         Caption         =   "&Recolhimento"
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
         Left            =   375
         TabIndex        =   7
         Top             =   120
         Width           =   1500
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
         Left            =   5175
         TabIndex        =   8
         Top             =   120
         Width           =   1500
      End
      Begin VB.Label LblTotal2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   10050
         TabIndex        =   31
         Top             =   75
         Width           =   1035
      End
      Begin VB.Label LblTotal1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Total:"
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
         Height          =   240
         Left            =   9315
         TabIndex        =   30
         Top             =   120
         Width           =   705
      End
   End
   Begin Threed.SSPanel PanRecolhimento 
      Height          =   2265
      Left            =   0
      TabIndex        =   17
      Top             =   1440
      Visible         =   0   'False
      Width           =   8745
      _Version        =   65536
      _ExtentX        =   15425
      _ExtentY        =   3995
      _StockProps     =   15
      Caption         =   "Recolhimento"
      ForeColor       =   12582912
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
      BevelInner      =   1
      Alignment       =   0
      Enabled         =   0   'False
      Begin VB.TextBox TxtCCorrente 
         Height          =   315
         Left            =   1740
         MaxLength       =   4
         TabIndex        =   11
         Top             =   945
         Width           =   450
      End
      Begin VB.CommandButton CmdConfirmar 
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
         Left            =   6210
         TabIndex        =   15
         Top             =   1785
         Width           =   1140
      End
      Begin VB.CommandButton CmdSairEntMult 
         BackColor       =   &H00000000&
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
         Left            =   7455
         TabIndex        =   16
         Top             =   1785
         Width           =   1140
      End
      Begin VB.ComboBox CboTipoPagto 
         Height          =   315
         ItemData        =   "TelaRecolhimentos.frx":0F58
         Left            =   6570
         List            =   "TelaRecolhimentos.frx":0F71
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   540
         Width           =   2070
      End
      Begin MSAdodcLib.Adodc DatConta 
         Height          =   330
         Left            =   -1965
         Top             =   2490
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
      Begin MSAdodcLib.Adodc DatContaCorrente 
         Height          =   330
         Left            =   -120
         Top             =   1635
         Visible         =   0   'False
         Width           =   1935
         _ExtentX        =   3413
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
      Begin MSDataListLib.DataCombo CboPlanoContas 
         Bindings        =   "TelaRecolhimentos.frx":0FCB
         Height          =   330
         Left            =   1740
         TabIndex        =   13
         Top             =   1365
         Width           =   6900
         _ExtentX        =   12171
         _ExtentY        =   582
         _Version        =   393216
         Enabled         =   0   'False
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
      Begin MSDataListLib.DataCombo cboCCorrente 
         Bindings        =   "TelaRecolhimentos.frx":0FE2
         Height          =   315
         Left            =   2220
         TabIndex        =   12
         Top             =   945
         Width           =   6420
         _ExtentX        =   11324
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "coco_cd_codigo"
         Text            =   ""
      End
      Begin MSComCtl2.DTPicker DtpRecolhimento 
         Height          =   315
         Left            =   3180
         TabIndex        =   9
         Top             =   525
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         DateIsNull      =   -1  'True
         Format          =   153157633
         CurrentDate     =   37455
      End
      Begin MSDataListLib.DataCombo CboIdentificador 
         Bindings        =   "TelaRecolhimentos.frx":1001
         Height          =   315
         Left            =   1740
         TabIndex        =   14
         Top             =   1800
         Width           =   3075
         _ExtentX        =   5424
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "iden_tx_descricao"
         BoundColumn     =   "iden_cd_Projeto"
         Text            =   ""
      End
      Begin Threed.SSCommand CmdLimparIdentif2 
         Height          =   315
         Left            =   4815
         TabIndex        =   28
         Top             =   1800
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "TelaRecolhimentos.frx":1020
         Picture         =   "TelaRecolhimentos.frx":1472
      End
      Begin MSAdodcLib.Adodc DatIdentificador 
         Height          =   330
         Left            =   45
         Top             =   45
         Visible         =   0   'False
         Width           =   1815
         _ExtentX        =   3201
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
      Begin VB.Label LblIdentificador 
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
         Left            =   555
         TabIndex        =   29
         Top             =   1845
         Width           =   1155
      End
      Begin VB.Label LblRecolhimento 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BackStyle       =   0  'Transparent
         Caption         =   "Recolhimento:"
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
         Height          =   225
         Left            =   1770
         TabIndex        =   25
         Top             =   570
         Width           =   1365
      End
      Begin VB.Label LblCCorrente 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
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
         Left            =   330
         TabIndex        =   24
         Top             =   960
         Width           =   1365
      End
      Begin VB.Label LblTipoPagto 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Tipo Pagamento:"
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
         Height          =   240
         Left            =   4980
         TabIndex        =   23
         Top             =   570
         Width           =   1530
      End
      Begin VB.Label LblCC 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   345
         TabIndex        =   22
         Top             =   1395
         Width           =   1350
      End
   End
   Begin TrueDBGrid70.TDBGrid TDBGrid1 
      Height          =   2400
      Left            =   45
      TabIndex        =   6
      Top             =   1695
      Width           =   11235
      _ExtentX        =   19817
      _ExtentY        =   4233
      _LayoutType     =   4
      _RowHeight      =   31
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Previsão"
      Columns(0).DataField=   ""
      Columns(0).NumberFormat=   "dd/mm/yy"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Código Atividade"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Fornecedor"
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Tipo Documento"
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Valor Retido"
      Columns(4).DataField=   ""
      Columns(4).NumberFormat=   "Standard"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   80
      Columns(5)._MaxComboItems=   5
      Columns(5).ValueItems(0)._DefaultItem=   0
      Columns(5).ValueItems(0).Value=   "N"
      Columns(5).ValueItems(0).Value.vt=   8
      Columns(5).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(5).ValueItems(0).DisplayValue(0)=   "bHQAACYEAABCTSYEAAAAAAAANgAAACgAAAASAAAAEgAAAAEAGAAAAAAA8AMAAAAAAAAAAAAAAAAA"
      Columns(5).ValueItems(0).DisplayValue(1)=   "AAAAAAD/////////////////////////////////////////////////////////////////////"
      Columns(5).ValueItems(0).DisplayValue(2)=   "//8AAP//////////////////////////////////////////////////////////////////////"
      Columns(5).ValueItems(0).DisplayValue(3)=   "/wAA////////////////////////////////////////////////////////////////////////"
      Columns(5).ValueItems(0).DisplayValue(4)=   "AAD///////////////////////////////////////////////////////////////////////8A"
      Columns(5).ValueItems(0).DisplayValue(5)=   "AP///////////4CAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgP///////////////wAA"
      Columns(5).ValueItems(0).DisplayValue(6)=   "////////////gICA////////////////////////////////////gICA////////////////AAD/"
      Columns(5).ValueItems(0).DisplayValue(7)=   "//////////+AgID///////////////////////////////////+AgID///////////////8AAP//"
      Columns(5).ValueItems(0).DisplayValue(8)=   "/////////4CAgP///////////////////////////////////4CAgP///////////////wAA////"
      Columns(5).ValueItems(0).DisplayValue(9)=   "////////gICA////////////////////////////////////gICA////////////////AAD/////"
      Columns(5).ValueItems(0).DisplayValue(10)=   "//////+AgID///////////////////////////////////+AgID///////////////8AAP//////"
      Columns(5).ValueItems(0).DisplayValue(11)=   "/////4CAgP///////////////////////////////////4CAgP///////////////wAA////////"
      Columns(5).ValueItems(0).DisplayValue(12)=   "////gICA////////////////////////////////////gICA////////////////AAD/////////"
      Columns(5).ValueItems(0).DisplayValue(13)=   "//+AgID///////////////////////////////////+AgID///////////////8AAP//////////"
      Columns(5).ValueItems(0).DisplayValue(14)=   "/4CAgP///////////////////////////////////4CAgP///////////////wAA////////////"
      Columns(5).ValueItems(0).DisplayValue(15)=   "gICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICA////////////////AAD/////////////"
      Columns(5).ValueItems(0).DisplayValue(16)=   "//////////////////////////////////////////////////////////8AAP//////////////"
      Columns(5).ValueItems(0).DisplayValue(17)=   "/////////////////////////////////////////////////////////wAA////////////////"
      Columns(5).ValueItems(0).DisplayValue(18)=   "////////////////////////////////////////////////////////AAA="
      Columns(5).ValueItems(0).DisplayValue.vt=   9
      Columns(5).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems(1)._DefaultItem=   0
      Columns(5).ValueItems(1).Value=   "S"
      Columns(5).ValueItems(1).Value.vt=   8
      Columns(5).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(5).ValueItems(1).DisplayValue(0)=   "bHQAABIEAABCTRIEAAAAAAAANgAAACgAAAARAAAAEwAAAAEAGAAAAAAA3AMAAAAAAAAAAAAAAAAA"
      Columns(5).ValueItems(1).DisplayValue(1)=   "AAAAAAD///////////////////////////////////////////////////////////////////8A"
      Columns(5).ValueItems(1).DisplayValue(2)=   "////////////////////////////////////////////////////////////////////AP//////"
      Columns(5).ValueItems(1).DisplayValue(3)=   "/////////////////////////////////////////////////////////////wD/////////////"
      Columns(5).ValueItems(1).DisplayValue(4)=   "//////////////////////////////////////////////////////8A////////////gICAgICA"
      Columns(5).ValueItems(1).DisplayValue(5)=   "gICAgICAgICAgICAgICAgICAgICAgICAgICA////////////AP///////////4CAgP//////////"
      Columns(5).ValueItems(1).DisplayValue(6)=   "/////////////////////////4CAgP///////////wD///////////+AgID///////////8AAAD/"
      Columns(5).ValueItems(1).DisplayValue(7)=   "//////////////////+AgID///////////8A////////////gICA////////AAAAAAAAAAAA////"
      Columns(5).ValueItems(1).DisplayValue(8)=   "////////////gICA////////////AP///////////4CAgP///wAAAAAAAAAAAAAAAAAAAP//////"
      Columns(5).ValueItems(1).DisplayValue(9)=   "/////4CAgP///////////wD///////////+AgID///8AAAAAAAD///8AAAAAAAAAAAD///////+A"
      Columns(5).ValueItems(1).DisplayValue(10)=   "gID///////////8A////////////gICA////AAAA////////////AAAAAAAAAAAA////gICA////"
      Columns(5).ValueItems(1).DisplayValue(11)=   "////////AP///////////4CAgP///////////////////////wAAAAAAAP///4CAgP//////////"
      Columns(5).ValueItems(1).DisplayValue(12)=   "/wD///////////+AgID///////////////////////////8AAAD///+AgID///////////8A////"
      Columns(5).ValueItems(1).DisplayValue(13)=   "////////gICA////////////////////////////////////gICA////////////AP//////////"
      Columns(5).ValueItems(1).DisplayValue(14)=   "/4CAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgP///////////wD/////////////////"
      Columns(5).ValueItems(1).DisplayValue(15)=   "//////////////////////////////////////////////////8A////////////////////////"
      Columns(5).ValueItems(1).DisplayValue(16)=   "////////////////////////////////////////////AP//////////////////////////////"
      Columns(5).ValueItems(1).DisplayValue(17)=   "/////////////////////////////////////wD/////////////////////////////////////"
      Columns(5).ValueItems(1).DisplayValue(18)=   "//////////////////////////////8A"
      Columns(5).ValueItems(1).DisplayValue.vt=   9
      Columns(5).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems.Count=   2
      Columns(5).Caption=   "Selecionar"
      Columns(5).DataField=   ""
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "CodigoDesc"
      Columns(6).DataField=   ""
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Recolhimento"
      Columns(7).DataField=   ""
      Columns(7).NumberFormat=   "dd/mm/yy"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Documento"
      Columns(8).DataField=   ""
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "Histórico"
      Columns(9).DataField=   ""
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "CodigoDescontosImpostos"
      Columns(10).DataField=   ""
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "Descrição do Recolhimento"
      Columns(11).DataField=   ""
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "deen_nr_fatura"
      Columns(12).DataField=   ""
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   13
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0).AllowColMove=   -1  'True
      Splits(0).FetchRowStyle=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=13"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1455"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1376"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=66065"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).AllowFocus=0"
      Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(9)=   "Column(0)._MinWidth=6235258"
      Splits(0)._ColumnProps(10)=   "Column(1).Width=1561"
      Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=1482"
      Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=66064"
      Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(16)=   "Column(1).AllowFocus=0"
      Splits(0)._ColumnProps(17)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(18)=   "Column(1)._MinWidth=63056624"
      Splits(0)._ColumnProps(19)=   "Column(2).Width=3519"
      Splits(0)._ColumnProps(20)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(21)=   "Column(2)._WidthInPix=3440"
      Splits(0)._ColumnProps(22)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(23)=   "Column(2)._ColStyle=66064"
      Splits(0)._ColumnProps(24)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(25)=   "Column(2).AllowFocus=0"
      Splits(0)._ColumnProps(26)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(27)=   "Column(2)._MinWidth=61867596"
      Splits(0)._ColumnProps(28)=   "Column(3).Width=1905"
      Splits(0)._ColumnProps(29)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(30)=   "Column(3)._WidthInPix=1826"
      Splits(0)._ColumnProps(31)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(32)=   "Column(3)._ColStyle=66064"
      Splits(0)._ColumnProps(33)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(34)=   "Column(3).AllowFocus=0"
      Splits(0)._ColumnProps(35)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(36)=   "Column(4).Width=1667"
      Splits(0)._ColumnProps(37)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(38)=   "Column(4)._WidthInPix=1588"
      Splits(0)._ColumnProps(39)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(40)=   "Column(4)._ColStyle=66322"
      Splits(0)._ColumnProps(41)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(42)=   "Column(4).AllowFocus=0"
      Splits(0)._ColumnProps(43)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(44)=   "Column(5).Width=1746"
      Splits(0)._ColumnProps(45)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(46)=   "Column(5)._WidthInPix=1667"
      Splits(0)._ColumnProps(47)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(48)=   "Column(5)._ColStyle=66065"
      Splits(0)._ColumnProps(49)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(50)=   "Column(5).AllowFocus=0"
      Splits(0)._ColumnProps(51)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(52)=   "Column(6).Width=265"
      Splits(0)._ColumnProps(53)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(54)=   "Column(6)._WidthInPix=185"
      Splits(0)._ColumnProps(55)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(56)=   "Column(6).AllowSizing=0"
      Splits(0)._ColumnProps(57)=   "Column(6)._ColStyle=65809"
      Splits(0)._ColumnProps(58)=   "Column(6).Visible=0"
      Splits(0)._ColumnProps(59)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(60)=   "Column(6).AllowFocus=0"
      Splits(0)._ColumnProps(61)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(62)=   "Column(7).Width=2223"
      Splits(0)._ColumnProps(63)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(64)=   "Column(7)._WidthInPix=2143"
      Splits(0)._ColumnProps(65)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(66)=   "Column(7)._ColStyle=65808"
      Splits(0)._ColumnProps(67)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(68)=   "Column(7).AllowFocus=0"
      Splits(0)._ColumnProps(69)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(70)=   "Column(8).Width=1852"
      Splits(0)._ColumnProps(71)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(72)=   "Column(8)._WidthInPix=1773"
      Splits(0)._ColumnProps(73)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(74)=   "Column(8)._ColStyle=66064"
      Splits(0)._ColumnProps(75)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(76)=   "Column(8).AllowFocus=0"
      Splits(0)._ColumnProps(77)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(78)=   "Column(8)._MinWidth=64"
      Splits(0)._ColumnProps(79)=   "Column(9).Width=3678"
      Splits(0)._ColumnProps(80)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(81)=   "Column(9)._WidthInPix=3598"
      Splits(0)._ColumnProps(82)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(83)=   "Column(9)._ColStyle=65808"
      Splits(0)._ColumnProps(84)=   "Column(9).WrapText=1"
      Splits(0)._ColumnProps(85)=   "Column(9).AllowFocus=0"
      Splits(0)._ColumnProps(86)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(87)=   "Column(10).Width=2725"
      Splits(0)._ColumnProps(88)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(89)=   "Column(10)._WidthInPix=2646"
      Splits(0)._ColumnProps(90)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(91)=   "Column(10).AllowSizing=0"
      Splits(0)._ColumnProps(92)=   "Column(10)._ColStyle=65808"
      Splits(0)._ColumnProps(93)=   "Column(10).Visible=0"
      Splits(0)._ColumnProps(94)=   "Column(10).WrapText=1"
      Splits(0)._ColumnProps(95)=   "Column(10).AllowFocus=0"
      Splits(0)._ColumnProps(96)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(97)=   "Column(11).Width=2725"
      Splits(0)._ColumnProps(98)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(99)=   "Column(11)._WidthInPix=2646"
      Splits(0)._ColumnProps(100)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(101)=   "Column(11)._ColStyle=65808"
      Splits(0)._ColumnProps(102)=   "Column(11).WrapText=1"
      Splits(0)._ColumnProps(103)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(104)=   "Column(12).Width=2725"
      Splits(0)._ColumnProps(105)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(106)=   "Column(12)._WidthInPix=2646"
      Splits(0)._ColumnProps(107)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(108)=   "Column(12)._ColStyle=65808"
      Splits(0)._ColumnProps(109)=   "Column(12).Visible=0"
      Splits(0)._ColumnProps(110)=   "Column(12).WrapText=1"
      Splits(0)._ColumnProps(111)=   "Column(12).Order=13"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   3
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      DataMode        =   4
      DefColWidth     =   1,134
      HeadLines       =   2
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      MultiSelect     =   2
      DeadAreaBackColor=   12632256
      RowDividerColor =   12632256
      RowSubDividerColor=   12632256
      DirectionAfterEnter=   1
      MaxRows         =   250000
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=0,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=60,.bold=0,.fontsize=825,.italic=0"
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
      _StyleDefs(24)  =   "Splits(0).Style:id=43,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
      _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=44,.parent=2,.bold=-1,.fontsize=825,.italic=0"
      _StyleDefs(27)  =   ":id=44,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(28)  =   ":id=44,.fontname=MS Sans Serif"
      _StyleDefs(29)  =   "Splits(0).FooterStyle:id=45,.parent=3"
      _StyleDefs(30)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
      _StyleDefs(31)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
      _StyleDefs(32)  =   "Splits(0).EditorStyle:id=47,.parent=7"
      _StyleDefs(33)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
      _StyleDefs(34)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
      _StyleDefs(35)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
      _StyleDefs(36)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
      _StyleDefs(37)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
      _StyleDefs(38)  =   "Splits(0).Columns(0).Style:id=28,.parent=43,.alignment=2,.valignment=2"
      _StyleDefs(39)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=44,.alignment=2"
      _StyleDefs(40)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=45"
      _StyleDefs(41)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=47"
      _StyleDefs(42)  =   "Splits(0).Columns(1).Style:id=32,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(43)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=44,.alignment=2"
      _StyleDefs(44)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=45"
      _StyleDefs(45)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=47"
      _StyleDefs(46)  =   "Splits(0).Columns(2).Style:id=58,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(47)  =   "Splits(0).Columns(2).HeadingStyle:id=55,.parent=44,.alignment=2"
      _StyleDefs(48)  =   "Splits(0).Columns(2).FooterStyle:id=56,.parent=45"
      _StyleDefs(49)  =   "Splits(0).Columns(2).EditorStyle:id=57,.parent=47"
      _StyleDefs(50)  =   "Splits(0).Columns(3).Style:id=62,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(51)  =   "Splits(0).Columns(3).HeadingStyle:id=59,.parent=44,.alignment=2"
      _StyleDefs(52)  =   "Splits(0).Columns(3).FooterStyle:id=60,.parent=45"
      _StyleDefs(53)  =   "Splits(0).Columns(3).EditorStyle:id=61,.parent=47"
      _StyleDefs(54)  =   "Splits(0).Columns(4).Style:id=66,.parent=43,.alignment=1,.valignment=2"
      _StyleDefs(55)  =   "Splits(0).Columns(4).HeadingStyle:id=63,.parent=44,.alignment=1"
      _StyleDefs(56)  =   "Splits(0).Columns(4).FooterStyle:id=64,.parent=45"
      _StyleDefs(57)  =   "Splits(0).Columns(4).EditorStyle:id=65,.parent=47"
      _StyleDefs(58)  =   "Splits(0).Columns(5).Style:id=70,.parent=43,.alignment=2,.valignment=2"
      _StyleDefs(59)  =   "Splits(0).Columns(5).HeadingStyle:id=67,.parent=44,.alignment=2"
      _StyleDefs(60)  =   "Splits(0).Columns(5).FooterStyle:id=68,.parent=45"
      _StyleDefs(61)  =   "Splits(0).Columns(5).EditorStyle:id=69,.parent=47"
      _StyleDefs(62)  =   "Splits(0).Columns(6).Style:id=74,.parent=43,.alignment=2,.valignment=2"
      _StyleDefs(63)  =   "Splits(0).Columns(6).HeadingStyle:id=71,.parent=44"
      _StyleDefs(64)  =   "Splits(0).Columns(6).FooterStyle:id=72,.parent=45"
      _StyleDefs(65)  =   "Splits(0).Columns(6).EditorStyle:id=73,.parent=47"
      _StyleDefs(66)  =   "Splits(0).Columns(7).Style:id=78,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(67)  =   "Splits(0).Columns(7).HeadingStyle:id=75,.parent=44,.alignment=0"
      _StyleDefs(68)  =   "Splits(0).Columns(7).FooterStyle:id=76,.parent=45"
      _StyleDefs(69)  =   "Splits(0).Columns(7).EditorStyle:id=77,.parent=47"
      _StyleDefs(70)  =   "Splits(0).Columns(8).Style:id=82,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(71)  =   "Splits(0).Columns(8).HeadingStyle:id=79,.parent=44,.alignment=2"
      _StyleDefs(72)  =   "Splits(0).Columns(8).FooterStyle:id=80,.parent=45"
      _StyleDefs(73)  =   "Splits(0).Columns(8).EditorStyle:id=81,.parent=47"
      _StyleDefs(74)  =   "Splits(0).Columns(9).Style:id=86,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(75)  =   "Splits(0).Columns(9).HeadingStyle:id=83,.parent=44,.alignment=0"
      _StyleDefs(76)  =   "Splits(0).Columns(9).FooterStyle:id=84,.parent=45"
      _StyleDefs(77)  =   "Splits(0).Columns(9).EditorStyle:id=85,.parent=47"
      _StyleDefs(78)  =   "Splits(0).Columns(10).Style:id=16,.parent=43"
      _StyleDefs(79)  =   "Splits(0).Columns(10).HeadingStyle:id=13,.parent=44"
      _StyleDefs(80)  =   "Splits(0).Columns(10).FooterStyle:id=14,.parent=45"
      _StyleDefs(81)  =   "Splits(0).Columns(10).EditorStyle:id=15,.parent=47"
      _StyleDefs(82)  =   "Splits(0).Columns(11).Style:id=20,.parent=43"
      _StyleDefs(83)  =   "Splits(0).Columns(11).HeadingStyle:id=17,.parent=44"
      _StyleDefs(84)  =   "Splits(0).Columns(11).FooterStyle:id=18,.parent=45"
      _StyleDefs(85)  =   "Splits(0).Columns(11).EditorStyle:id=19,.parent=47"
      _StyleDefs(86)  =   "Splits(0).Columns(12).Style:id=24,.parent=43"
      _StyleDefs(87)  =   "Splits(0).Columns(12).HeadingStyle:id=21,.parent=44"
      _StyleDefs(88)  =   "Splits(0).Columns(12).FooterStyle:id=22,.parent=45"
      _StyleDefs(89)  =   "Splits(0).Columns(12).EditorStyle:id=23,.parent=47"
      _StyleDefs(90)  =   "Named:id=33:Normal"
      _StyleDefs(91)  =   ":id=33,.parent=0"
      _StyleDefs(92)  =   "Named:id=34:Heading"
      _StyleDefs(93)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(94)  =   ":id=34,.wraptext=-1"
      _StyleDefs(95)  =   "Named:id=35:Footing"
      _StyleDefs(96)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(97)  =   "Named:id=36:Selected"
      _StyleDefs(98)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(99)  =   "Named:id=37:Caption"
      _StyleDefs(100) =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(101) =   "Named:id=38:HighlightRow"
      _StyleDefs(102) =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(103) =   "Named:id=39:EvenRow"
      _StyleDefs(104) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(105) =   "Named:id=40:OddRow"
      _StyleDefs(106) =   ":id=40,.parent=33"
      _StyleDefs(107) =   "Named:id=41:RecordSelector"
      _StyleDefs(108) =   ":id=41,.parent=34"
      _StyleDefs(109) =   "Named:id=42:FilterBar"
      _StyleDefs(110) =   ":id=42,.parent=33"
   End
End
Attribute VB_Name = "TelaRecolhimentos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Vetor1 As New XArrayDB
Dim ResForm As Object
Dim TipoCh As String 'Indica o tipo de impressão do cheque
                     'U:somente um cheque será impresso
                     'S:somente os cheques selecionados serão impressos
                     'C:será impresso um cheque consolidado
Dim XCCorrente As Integer 'Armazena o cod. da Conta Corrente padrao da empresa
Dim CarregouGrid As Boolean 'Indica se o grid já foi carregado ou não
Dim XConta As Integer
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
Dim ResFormulario As Object
Dim Xvalor As Double
Dim XNumDoc As String
Dim XLB_TEMFATURA As Boolean 'Indica se tem impostos de fatura a recolher
Dim XLT_WHERE As String 'Monta o where quando for imposto consolidados com fatura
Dim XLI_CONTADOR As Integer 'Conta a quantidade de impostos selecionados para indicar se o imposto é simples ou consolidado
  

Dim FRM_BarraFerramentasPressionada As Boolean
Dim FRM_VariasVezes As Boolean    'Indica se vai executar a insercao na TelaPadrao varias ou uma vez
Dim FRM_XInserir As String        'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XOrigem As String         'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLAtivo As String        'Atualizar o SQL Ativo após modificações de filtro e ordem
Sub subDistribuicaoImpostoSimples()

Dim XValorDist  As Double
Dim XValorTotal As Double

    XValorTotal = 0
    XValorDist = 0

    DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
    
    If CboIdentificador <> "" Then DatIdentificador.Recordset.Bookmark = CboIdentificador.SelectedItem
        'Se for fatura tem que pegar o percentual de distribuição da nota origem pra distribuir o imposto
        If XLB_TEMFATURA = False Then
            SubQOpenRecordset ResFormulario, "SELECT cere_cd_pcr, sum(ValorDesc) as Valor FROM ConsFINRecolhimento2 WHERE deen_nr_darfdam = '" & Right(XNumDoc, 7) & "' group by cere_cd_pcr", Dinamico
        Else
            'Pegando o valor total das notas que deu origem ao imposto para realizar a distribuição de imposto consolidado ou com faturas
            SubQOpenRecordset ResFormulario, "SELECT sum(nofi_vl_valor) as Valor FROM NotasFiscais WHERE nofi_nr_fatura = '" & TDBGrid1.Columns("deen_nr_fatura") & "'", Dinamico
            If Not ResFormulario.EOF Then
                XValorTotal = XValorTotal + ResFormulario!VALOR
                ResFormulario.Close
            End If
            
            SubQOpenRecordset ResFormulario, "SELECT cere_cd_pcr, sum(dist_vl_valor/" & FunTrataFloat(CStr(XValorTotal)) & _
            ") percentual FROM Distribuicao WHERE nofi_cd_notafiscal IN " & _
            " (SELECT nofi_cd_notafiscal FROM NotasFiscais WHERE nofi_nr_fatura = '" & TDBGrid1.Columns("Documento") & "')" & _
            " GROUP BY cere_cd_pcr ", Dinamico
        End If
            
            While Not ResFormulario.EOF
                
                If XLB_TEMFATURA Then
                    XValorDist = Xvalor * ResFormulario!percentual
                Else
                    XValorDist = ResFormulario!VALOR
                End If
                
                Sql = "INSERT INTO Distribuicao(iden_cd_Projeto,cere_cd_pcr,plco_cd_conta,dist_vl_valor,nofi_cd_notafiscal)" & _
                    " VALUES (" & FunNuloBancoVal(CboIdentificador.BoundText) & ",'" & ResFormulario!cere_cd_Pcr & "','" & DatConta.Recordset.Fields("plco_cd_conta") & "'," & FunTrataFloat(CStr(XValorDist)) & "," & Chave & ")"
                Conexao.Execute Sql
            
                ResFormulario.MoveNext
        
            Wend
        ResFormulario.Close
    
End Sub

Sub subDistribuicaoImpostoConsolidado()
    
    Dim XValorDist  As Double
    Dim XValorTotal As Double

    XValorTotal = 0
    XValorDist = 0
    XLT_WHERE = ""
    
    DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
        
    If CboIdentificador <> "" Then DatIdentificador.Recordset.Bookmark = CboIdentificador.SelectedItem
        
        If XLB_TEMFATURA = False Then
            SubQOpenRecordset ResFormulario, "SELECT cere_cd_pcr, sum(ValorDesc) as Valor FROM ConsFINRecolhimento2 WHERE deen_nr_darfdam = '" & Right(XNumDoc, 7) & "' group by cere_cd_pcr", Dinamico
        Else
            'Pegar o valor total das notas pra realizar a distribuicao e montar o where
            If XLB_TEMFATURA And XLI_CONTADOR > 1 Then
                TDBGrid1.MoveFirst
                Do While Not TDBGrid1.EOF
                    If TDBGrid1.Columns("Selecionar").Value = "S" Then
                        'Pegando o valor total das notas que deu origem ao imposto para realizar a distribuição de imposto consolidado ou com faturas
                        SubQOpenRecordset ResFormulario, "SELECT sum(nofi_vl_valor) as Valor FROM NotasFiscais WHERE nofi_nr_fatura = '" & TDBGrid1.Columns("deen_nr_fatura") & "'", Dinamico
                        If Not ResFormulario.EOF Then
                            XValorTotal = XValorTotal + ResFormulario!VALOR
                            ResFormulario.Close
                        End If
                        
                        'Montando o where
                        XLT_WHERE = XLT_WHERE + " nofi_nr_fatura = " & TDBGrid1.Columns("deen_nr_fatura") & " OR "
                        
                    End If
                    
                    TDBGrid1.MoveNext
                Loop
                'Removendo o último OR
                XLT_WHERE = Mid(XLT_WHERE, 1, Len(XLT_WHERE) - 3)
            End If
                
            'Pegar os centros de resultado
            SubQOpenRecordset ResFormulario, "SELECT cere_cd_pcr, convert(decimal(10,5),sum(dist_vl_valor/" & FunTrataFloat(CStr(XValorTotal)) & _
            ")) percentual FROM Distribuicao WHERE nofi_cd_notafiscal IN " & _
            " (SELECT nofi_cd_notafiscal FROM NotasFiscais WHERE " & XLT_WHERE & ")" & _
            " GROUP BY cere_cd_pcr ", Dinamico
        
        End If

        
        While Not ResFormulario.EOF
            
            If XLB_TEMFATURA = False Then
                XValorDist = ResFormulario!VALOR
            Else
                XValorDist = Xvalor * ResFormulario!percentual
            End If
            
            Sql = "INSERT INTO Distribuicao(iden_cd_Projeto,cere_cd_pcr,plco_cd_conta,dist_vl_valor,nofi_cd_notafiscal)" & _
                " VALUES (" & FunNuloBancoVal(CboIdentificador.BoundText) & ",'" & ResFormulario!cere_cd_Pcr & "','" & DatConta.Recordset.Fields("plco_cd_conta") & "'," & FunTrataFloat(CStr(XValorDist)) & "," & Chave & ")"
            Conexao.Execute Sql
            
            ResFormulario.MoveNext
        
        Wend
    
    ResFormulario.Close
    
    
End Sub
Function funChecarDARF() As Boolean
    Dim CodAtividade As String
    
    funChecarDARF = True
    
    If Vetor1(0, 0) <> Empty Then
        TDBGrid1.MoveFirst
        While Not (TDBGrid1.EOF) And TDBGrid1.Columns("Selecionar").Value = "N" Or IsDate(TDBGrid1.Columns("recolhimento").Value)
            TDBGrid1.MoveNext
        Wend
        If TDBGrid1.EOF Then
            MsgBox "Não existem recolhimentos selecionados ou todos os impostos já foram recolhidos", vbCritical, "ATENÇÃO"
            PanRecolhimento.Visible = False
            Exit Function
        Else
            CodAtividade = TDBGrid1.Columns("Código Atividade")
        End If
        
        TDBGrid1.MoveFirst
        Do While Not TDBGrid1.EOF
            If TDBGrid1.Columns("Selecionar").Value = "S" Then
               If CodAtividade <> TDBGrid1.Columns("Código Atividade") And Not IsDate(TDBGrid1.Columns("recolhimento").Value) Then
                   MsgBox "Os recolhimentos selecionados devem possuir o mesmo código de atividade.", vbCritical, "ATENÇÃO"
                   Exit Function
               End If
            End If
            TDBGrid1.MoveNext
        Loop
    End If
    
    funChecarDARF = False
End Function

Sub subAjustarTela()
    Formulario.Top = 0
    Formulario.Height = Resolucaoy - 1380
    Formulario.Width = ResolucaoX - 60
    Formulario.Left = 5
    Formulario.PnlDados.Top = 45 '*
    Formulario.PnlDados.Left = 75 '*
    Formulario.TDBGrid1.Top = Formulario.PnlDados.Top + Formulario.PnlDados.Height + 45
    Formulario.TDBGrid1.Left = 75
    Formulario.TDBGrid1.Width = Formulario.Width - 300
    Formulario.TDBGrid1.Height = Formulario.Height - Formulario.TDBGrid1.Top - Formulario.PanBotoes.Height - 250
    Formulario.PanBotoes.Top = Formulario.TDBGrid1.Top + Formulario.TDBGrid1.Height + 50
    Formulario.PanBotoes.Left = 75 + (Formulario.TDBGrid1.Width - Formulario.PanBotoes.Width) / 2
    'Formulario.PnlDados.Left = 75 + (Formulario.TDBGrid1.Width - Formulario.PnlDados.Width) / 2
    Formulario.PnlDados.Width = Formulario.Width - 300
End Sub



Sub subTelaValoresGlobais(GuardaOUPegaValores As String)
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





Private Sub CboCCorrente_Change()
    If CboCCorrente.Text <> "" Then
        DatContaCorrente.Recordset.Bookmark = CboCCorrente.SelectedItem
        TxtCCorrente.Text = CboCCorrente.BoundText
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

Private Sub CboRetencao_Change()
    Dim ResPadrao As Object
    
    SubQOpenRecordset ResPadrao, "SELECT plco_cd_CodReduzido FROM ConsFINPlcDescImp WHERE desc_cd_Desconto =" & CboRetencao.BoundText & "", Estatico
    If Not ResPadrao.EOF And Not IsNull(ResPadrao!plco_cd_CodReduzido) Then
        CboPlanoContas.BoundText = ResPadrao!plco_cd_CodReduzido
    End If
    ResPadrao.Close
End Sub

Private Sub CmdConfirmar_Click()
    Dim XData As String
    Dim xsigla As String
    Dim XTipoDoc As Integer
    Dim xNumFat As Long
    Dim ResDoc As Object
    Dim XLI_CONT As Integer
    Dim XLT_HISTORICO As String
    Dim XValorTotal As Double ' Valor total da nota fical que deu origem ao imposto. Usado para fatura
    Dim XFornCli As Integer 'Armazena o código do fornecedor associado ao INSS. Utilizado quando é selecionado apenas um INSS.
    Dim XCount As Integer 'Armazena a quantidade de documentos INSS que irão gerar a conta a pagar
    Dim XFornecedor As String ' Armazena o fornecedor de cada imposto - 23/01/09 - Patrícia
    Dim XMesmoFornecedor As Boolean ' Verifica se os impostos s serem recolhidos são de um mesmo fornecedor - 23/01/09 - Patrícia
    XCount = 0
    
    On Error GoTo TrataErro
    
 '   If funChecarDARF Then Exit Sub
    If FunObrigatorioCBO(CboCCorrente, "O preenchimento do campo Conta Corrente é obrigatório.") Then Exit Sub
    If FunObrigatorioCBOX(CboTipoPagto, "O preenchimento do campo Tipo de Pagamento é obrigatório.") Then Exit Sub
    
    If Vetor1(0, 0) <> Empty Then
        If TipoRecolhi = "1" Then 'ISS
            xsigla = "DAM"
        ElseIf TipoRecolhi = "2" Then 'IRRF
            xsigla = "DARF"
        ElseIf TipoRecolhi = "3" Then 'INSS
            xsigla = "INSS"
        ElseIf TipoRecolhi = "8" Then 'CSRF
            xsigla = "DARF"
        Else
            xsigla = "OUTR"
        End If
    
        'Obter o código do tipo de documento p/ DARF/DAM/INSS.
        SubQOpenRecordset ResDoc, "SELECT tido_cd_tipodoc FROM TipoDocumentos WHERE tido_tx_sigla= '" & xsigla & "'", "Estatico"
        XTipoDoc = ResDoc!tido_cd_TipoDoc
        ResDoc.Close
    
        XNumDoc = Format(FunPegaGuardaUltimo("D"), "A000000000")
        xNumFat = FunPegaGuardaUltimo("F")
        
        XLI_CONTADOR = 0
        Xvalor = 0
        XLB_TEMFATURA = False
        
        '**** Atualizando a tabela de descontosNF ****
        TDBGrid1.MoveFirst
        While Not TDBGrid1.EOF
            'If TDBGrid1.Columns("Selecionar").Value = "S" Then
            If TDBGrid1.Columns("Selecionar").Value = "S" And Not IsDate(TDBGrid1.Columns("recolhimento").Value) Then
                XCount = XCount + 1
                If TDBGrid1.Columns("Fornecedor").Value = XFornecedor Then ' if inserido em 23/01/09 - Patrícia
                    XMesmoFornecedor = True
                Else
                    XMesmoFornecedor = False
                End If
                
                'Pega o código do fornecedor associado ao INSS
                If XCount = 1 Then
                    XFornecedor = TDBGrid1.Columns("Fornecedor").Value '23/01/09 - Patrícia
                    SubQOpenRecordset ResDoc, "SELECT focl_cd_forncli FROM notasfiscais WHERE nofi_nr_fatura = " & TDBGrid1.Columns("deen_nr_fatura").Value, "Estatico"
                    XFornCli = ResDoc!focl_cd_forncli
                    ResDoc.Close
                End If
                
                Sql = "UPDATE DescontosNF " & _
                      "SET deen_nr_darfdam = '" & Right(XNumDoc, 7) & "'," & _
                      "deen_dt_recolhimento = " & FunNuloData(DtpRecolhimento.Value, NomeSgbd) & "" & _
                      "WHERE deen_cd_desconto = " & TDBGrid1.Columns("CodigoDesc")
                Conexao.Execute Sql
                
                Xvalor = Xvalor + TDBGrid1.Columns("Valor Retido")
                
                TDBGrid1.Columns("Recolhimento").Value = Format$(DtpRecolhimento.Value, "DD/MM/YY")
                
                XLT_HISTORICO = TDBGrid1.Columns("Descrição do Recolhimento") + " - Atividade: " + TDBGrid1.Columns("Código Atividade")
                XLI_CONTADOR = XLI_CONTADOR + 1
                
                If TDBGrid1.Columns("Histórico") = "Fatura" Then
                    XLB_TEMFATURA = True
                End If
                
            End If
            TDBGrid1.MoveNext
        Wend
        
        '**** Notas Fiscais/Distribuição/Duplicatas****
        SubQOpenRecordset ResFormulario, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
        ResFormulario.AddNew
        
        ResFormulario!nofi_tx_tipomov = "S"
        ResFormulario!nofi_tx_status = "C"
        ResFormulario!nofi_nr_documento = XNumDoc
        ResFormulario!nofi_tx_serie = "U"
        ResFormulario!tido_cd_TipoDoc = XTipoDoc
        ResFormulario!nofi_dt_entrada = Format$(Now, "DD/MM/YY")
        ResFormulario!nofi_dt_emissao = Format$(Now, "DD/MM/YY")
        'ResFormulario!nofi_tx_historico = Left("PAGO " + UCase(XLT_HISTORICO) + ", DOCUMENTO: " + Right(XNumDoc, 7), 60)
        ResFormulario!nofi_tx_historico = Left("PAGO " + UCase(XLT_HISTORICO), 41) + ", DOCUMENTO:" + Right(XNumDoc, 7)
        ResFormulario!nofi_vl_valor = Xvalor
        ResFormulario!nofi_tx_distribuir = "N"
        ResFormulario!nofi_nr_fatura = xNumFat
        ResFormulario!nofi_tx_tipofatura = "1"
        ResFormulario!empr_cd_empresa = PCodEmpresa
        'Se foi selecionado apenas um INSS, grava o código do fornecedor associado:
        If XCount = 1 Or XMesmoFornecedor Then 'linha de código alterada em 23/01/09 - Patrícia. Anterior: If XCount = 1  Then
            ResFormulario!focl_cd_forncli = XFornCli
        End If
        
        
        ResFormulario.Update

        Chave = ResFormulario!nofi_cd_notafiscal
            
        ResFormulario.Close
        
        If XLI_CONTADOR = 1 Then
            TDBGrid1.MoveFirst
            Do While Not TDBGrid1.EOF
                If TDBGrid1.Columns("Selecionar").Value = "S" Then
                    Call subDistribuicaoImpostoSimples
                 End If
                TDBGrid1.MoveNext
            Loop
        Else
            Call subDistribuicaoImpostoConsolidado
        End If
        
        'ATUALIZAR SE FOR DISTRIBUIDO
        Conexao.Execute "UPDATE NotasFiscais SET nofi_tx_distribuir = 'S' WHERE nofi_cd_NotaFiscal = " & Chave & "" & _
                            " AND (SELECT count(*) FROM distribuicao WHERE nofi_cd_NotaFiscal = " & Chave & ") > 1"
        
        'Grava Duplicata
        Sql = "INSERT INTO Duplicatas(dupl_nr_duplicata,dupl_dt_vencimento,dupl_vl_valor,dupl_tx_status,dupl_tx_tipopagrec,coco_cd_codigo,dupl_tx_debcred,dupl_nr_fatura)" & _
              " VALUES ('U'," & FunNuloData(DtpRecolhimento.Value, NomeSgbd) & "," & FunTrataFloat(CStr(Xvalor)) & ",'C','" & CStr(CboTipoPagto.ItemData(CboTipoPagto.ListIndex)) & "'," & CboCCorrente.BoundText & ",'D'," & xNumFat & ")"
        Conexao.Execute Sql
        
        
        
        
        If XGT_IMPRIMEPP = "S" Then
            If MsgBox("Deseja Imprimir Processo de Pagamento?", vbQuestion + vbYesNo, "ATENÇÃO") = vbYes Then
                subImprimePP xNumFat, False
            End If
        End If
        
        '////////RELATÓRIO DE ANEXO DA GUIA//////////
        If MsgBox("Deseja imprimir Anexo da Guia?", vbQuestion + vbYesNo, "ATENÇÃO") = vbYes Then
            Dim XTipo As String
            Dim FiltroDarf As String
               
            'Documento
            FiltroDarf = "Documento: " & Right(XNumDoc, 7)
            
            'Abre os recordsets e verifica se eles possuem dados
            Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelAnexoGuia WHERE ConsFINRelAnexoGuia.deen_nr_DarfDam = '" & Right(XNumDoc, 7) & "'  and empr_cd_empresa = " & PCodEmpresa & "")
            Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
            
            'Carrega o relatório
            FrmVisRelatorios.Caption = "Anexo da Guia de Recolhimento"
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelAnexoGuia.rpt")
            
            'Passa o recordset para o relatório
            XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
                
            'Ativa os Relatórios
            With XGR_RELATORIO.FormulaFields
                .GetItemByName("CodEmpresa").Text = Chr(34) + CStr(PCodEmpresa) + Chr(34)
                .GetItemByName("FiltroDarf").Text = Chr(34) + FiltroDarf + Chr(34)
            End With
            FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
            FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
        End If
        '/////////////////////////////////////////////////////
    End If
    
    LblTotal2.Caption = ""
    
    PanRecolhimento.Visible = False
    PanRecolhimento.Enabled = False
    TDBGrid1.Enabled = True
    TDBGrid1.Refresh
    
    Call CmdPesquisar_Click
'
'    TDBGrid1.MoveFirst
'    If Not TDBGrid1.EOF And Not TDBGrid1.BOF Then
'        While Not TDBGrid1.EOF
'
'                TDBGrid1.Columns("Selecionar").Value = "N"
'                LblTotal2 = Format(CDbl(FunNuloVal(LblTotal2)) - (CDbl(TDBGrid1.Columns("Valor Retido").Value)), "standard")
'
'            TDBGrid1.MoveNext
'        Wend
'    End If
'    TDBGrid1.MoveFirst
    

    TDBGrid1.SetFocus
    
    
    
    'Unload Me
    Exit Sub
    
ResumoDoErro:
    Unload Me
    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    
    Resume ResumoDoErro
End Sub

Private Sub CmdImprimir_Click()
    Call subImprimeListagemGRIDUnBound(2, TDBGrid1.PrintInfo, "Listagem de Impostos a Recolher")
End Sub

Private Sub CmdLimpar_Click()
    CboPcr.BoundText = 0
    CboPcr.Text = ""
    MskPcr.Text = ""
End Sub

Private Sub CmdLimparIdentif_Click()
    CboIdentificador2.BoundText = 0
    CboIdentificador2.Text = ""
End Sub

Private Sub CmdLimparIdentif2_Click()
    CboIdentificador.BoundText = 0
    CboIdentificador.Text = ""
End Sub

Private Sub CmdPesquisar_Click()
    Dim Sql As String
    Dim XLT_CONDICAO As String
    
'    Dim Sigla As String
'
'    If TipoRecolhi = "1" Then 'ISS
'        Sigla = "DAM"
'    ElseIf TipoRecolhi = "2" Then 'IRRF
'        Sigla = "DARF"
'    ElseIf TipoRecolhi = "3" Then 'INSS
'        Sigla = "INSS"
'    End If
    
    LblTotal2.Caption = ""
    
    If TipoRecolhi <> "4" Then 'Outros descontos
        XLT_CONDICAO = " desc_tx_tipobase = '" & TipoRecolhi & "' and "
    Else
        If CboRetencao.Text = "" Then
            MsgBox "Selecione um Desconto.", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
        XLT_CONDICAO = " (desc_tx_tipobase is null or desc_tx_tipobase= '' or desc_tx_tipobase='4' or desc_tx_tipobase = '5' or desc_tx_tipobase = '6') and desc_cd_Desconto = " & CboRetencao.BoundText & " and "
    End If
           
    If OptAmbos.Value = True Then
        If IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
            'Sql = "SELECT * FROM ConsFINRecolhimento WHERE deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " and deen_dt_prevrecolhimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " ORDER BY deen_dt_prevrecolhimento "
            XLT_CONDICAO = XLT_CONDICAO & " deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " and deen_dt_prevrecolhimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " and deen_dt_prevrecolhimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " ORDER BY deen_dt_prevrecolhimento "
        ElseIf IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
            'Sql = "SELECT * FROM ConsFINRecolhimento WHERE deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " ORDER BY deen_dt_prevrecolhimento "
            XLT_CONDICAO = XLT_CONDICAO & " deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " and deen_dt_prevrecolhimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " ORDER BY deen_dt_prevrecolhimento "
        ElseIf Not IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
            'Sql = "SELECT * FROM ConsFINRecolhimento WHERE deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " ORDER BY deen_dt_prevrecolhimento "
            XLT_CONDICAO = XLT_CONDICAO & " deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " and deen_dt_prevrecolhimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " ORDER BY deen_dt_prevrecolhimento "
        ElseIf Not IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
            'Sql = "SELECT * FROM ConsFINRecolhimento WHERE deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento <= " & FunNuloData(Now, NomeSgbd) & " ORDER BY deen_dt_prevrecolhimento "
            XLT_CONDICAO = XLT_CONDICAO & " deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " ORDER BY deen_dt_prevrecolhimento "
        End If
        
    ElseIf OptRecolhido.Value = True Then
        If IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
            'Sql = "SELECT * FROM ConsFINRecolhimento WHERE deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " and deen_dt_prevrecolhimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " and deen_dt_recolhimento is not null ORDER BY deen_dt_recolhimento"
            XLT_CONDICAO = XLT_CONDICAO & " deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " and deen_dt_prevrecolhimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " and deen_dt_prevrecolhimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " and deen_dt_recolhimento is not null ORDER BY deen_dt_recolhimento"
        ElseIf IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
            'Sql = "SELECT * FROM ConsFINRecolhimento WHERE deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " and deen_dt_recolhimento is not null ORDER BY deen_dt_recolhimento "
            XLT_CONDICAO = XLT_CONDICAO & " deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " and deen_dt_prevrecolhimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " and deen_dt_recolhimento is not null ORDER BY deen_dt_recolhimento "
        ElseIf Not IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
            'Sql = "SELECT * FROM ConsFINRecolhimento WHERE deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " and deen_dt_recolhimento is not null ORDER BY deen_dt_recolhimento "
            XLT_CONDICAO = XLT_CONDICAO & " deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " and deen_dt_prevrecolhimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " and deen_dt_recolhimento is not null ORDER BY deen_dt_recolhimento "
        ElseIf Not IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
            'Sql = "SELECT * FROM ConsFINRecolhimento WHERE deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento <= " & FunNuloData(Now, NomeSgbd) & " and deen_dt_recolhimento is not null ORDER BY deen_dt_recolhimento "
            XLT_CONDICAO = XLT_CONDICAO & " deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " and deen_dt_recolhimento is not null ORDER BY deen_dt_recolhimento "
        End If
        
    ElseIf OptNaoRecolhido.Value = True Then
        If IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
            'Sql = "SELECT * FROM ConsFINRecolhimento WHERE deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " and deen_dt_prevrecolhimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " and deen_dt_recolhimento is null ORDER BY deen_dt_prevrecolhimento"
            XLT_CONDICAO = XLT_CONDICAO & " deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " and deen_dt_prevrecolhimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " and deen_dt_prevrecolhimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " and deen_dt_recolhimento is null ORDER BY deen_dt_prevrecolhimento"
        ElseIf IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
            'Sql = "SELECT * FROM ConsFINRecolhimento WHERE deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " and deen_dt_recolhimento is null ORDER BY deen_dt_prevrecolhimento "
            XLT_CONDICAO = XLT_CONDICAO & " deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " and deen_dt_prevrecolhimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " and deen_dt_recolhimento is null ORDER BY deen_dt_prevrecolhimento "
        ElseIf Not IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
            'Sql = "SELECT * FROM ConsFINRecolhimento WHERE deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " and deen_dt_recolhimento is null ORDER BY deen_dt_prevrecolhimento "
            XLT_CONDICAO = XLT_CONDICAO & " deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " and deen_dt_prevrecolhimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " and deen_dt_recolhimento is null ORDER BY deen_dt_prevrecolhimento "
        ElseIf Not IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
            'Sql = "SELECT * FROM ConsFINRecolhimento WHERE deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento <= " & FunNuloData(Now, NomeSgbd) & " and deen_dt_recolhimento is null ORDER BY deen_dt_prevrecolhimento "
            XLT_CONDICAO = XLT_CONDICAO & " deen_nr_Fatura <> 0 and empr_cd_empresa = " & PCodEmpresa & " and deen_dt_recolhimento is null ORDER BY deen_dt_prevrecolhimento "
        End If
        
    End If
    
    If CboPcr.Text = "" And CboIdentificador2.Text = "" Then 'Não selecionou CR nem identificador
        Sql = "SELECT * FROM ConsFINRecolhimento WHERE " & XLT_CONDICAO
    Else
        If CboPcr.Text <> "" And CboIdentificador2.Text <> "" Then 'selecionou CR e identificador
            Sql = "SELECT * FROM ConsFINRecolhimento LEFT JOIN ConsFINDistribuicao ON ConsFINRecolhimento.deen_nr_fatura = ConsFINDistribuicao.nofi_nr_fatura " & _
                    " WHERE ConsFINDistribuicao.cere_cd_Pcr = '" & DatPcr.Recordset.Fields("cere_cd_pcr") & "' " & _
                    " AND ConsFINDistribuicao.iden_cd_Projeto = " & CboIdentificador2.BoundText & " AND " & XLT_CONDICAO
        ElseIf CboPcr.Text <> "" Then 'Selecionou apenas CR
            Sql = "SELECT * FROM ConsFINRecolhimento LEFT JOIN ConsFINDistribuicao ON ConsFINRecolhimento.deen_nr_fatura = ConsFINDistribuicao.nofi_nr_fatura " & _
                    " WHERE ConsFINDistribuicao.cere_cd_Pcr = '" & DatPcr.Recordset.Fields("cere_cd_pcr") & "' AND " & XLT_CONDICAO
        Else 'Selecionou apenas identificador
            Sql = "SELECT distinct ConsFINRecolhimento.*, ConsFINDistribuicao.nofi_nr_fatura, ConsFINDistribuicao.dist_vl_valor, ConsFINDistribuicao.nofi_vl_valor, " & _
                    " ConsFINDistribuicao.nofi_tx_tipomov, ConsFINDistribuicao.nofi_cd_notafiscal, ConsFINDistribuicao.tido_tx_custo, ConsFINDistribuicao.iden_cd_Projeto " & _
                    " FROM ConsFINRecolhimento LEFT JOIN ConsFINDistribuicao ON ConsFINRecolhimento.deen_nr_fatura = ConsFINDistribuicao.nofi_nr_fatura " & _
                    " WHERE ConsFINDistribuicao.iden_cd_Projeto = " & CboIdentificador2.BoundText & " AND " & XLT_CONDICAO
        End If
    End If
    
    subCarregaVetor Sql, Array("deen_dt_prevrecolhimento", "desc_nr_atividade", "focl_tx_fantasia", "TipoDocDesc", "deen_vl_valor", "Selecionar", "deen_cd_desconto", "deen_dt_recolhimento", "NumDocumento", "historico", "desc_cd_desconto", "desc_tx_descricao", "deen_nr_fatura"), Vetor1, TDBGrid1
    
    If Vetor1(0, 0) = Empty Then
       CmdRecolhimento.Enabled = False
       CmdSair.Enabled = True
    Else
        TDBGrid1.MoveFirst
        Do While Not TDBGrid1.EOF
'           If IsDate(TDBGrid1.Columns("Recolhimento")) Then
'              TDBGrid1.Columns("Selecionar").Value = "S"
'           Else
'              TDBGrid1.Columns("Selecionar").Value = "N"
'           End If
           
           If Not IsDate(TDBGrid1.Columns("Recolhimento")) Then
              
              TDBGrid1.Columns("Selecionar").Value = "N"
           End If
           TDBGrid1.MoveNext
        Loop
        CmdRecolhimento.Enabled = True
    End If
    
    TDBGrid1.SetFocus
    TDBGrid1.Refresh
    
    filtra_especial = True
        
    If Vetor1(0, 0) <> Empty Then
        TDBGrid1.MoveFirst
    End If
            
    LblTotal2.Caption = ""
    CmdSelTodos.Caption = "Sel. &Todos"
    
'    subTelaValoresGlobais "G"
'    PrimeiraVez = True
    
    CarregouGrid = True

End Sub


Private Sub CmdRecolhimento_Click()
    Dim ResPadrao As Object
    
    If funChecarDARF Then Exit Sub
    
    If Vetor1(0, 0) <> Empty Then
        TDBGrid1.MoveFirst
        While Not (TDBGrid1.EOF) And ((TDBGrid1.Columns("selecionar").Value = "S" And IsDate(TDBGrid1.Columns("recolhimento").Value)) Or TDBGrid1.Columns("selecionar").Value = "N")
            TDBGrid1.MoveNext
        Wend
        If TDBGrid1.EOF Then
            If OptNaoRecolhido.Value = True Then
                MsgBox "Nenhum imposto foi selecionado.", vbCritical, "ATENÇÃO"
            Else
                MsgBox "Todos os Impostos Selecionados já foram recolhidos.", vbCritical, "ATENÇÃO"
            End If
            PanRecolhimento.Visible = False
            TDBGrid1.MoveFirst
            Exit Sub
        Else
            If TDBGrid1.Columns("selecionar").Value = "S" And Not IsDate(TDBGrid1.Columns("recolhimento").Value) Then
                If TipoRecolhi <> "4" Then
                    If TDBGrid1.Columns("Código Atividade") = "" Then
                        MsgBox "O código de atividade é obrigatório para IRRF, ISS e INSS. " _
                        + Chr(13) + "Informe o código através da tela 'Descontos sobre Faturas (Contas a Pagar)'.", vbCritical, "ATENÇÃO"
                        Exit Sub
                    End If
                    
                    'SubQOpenRecordset ResPadrao, "SELECT plco_cd_CodReduzido FROM ConsFINPlcDescImp WHERE desc_nr_atividade ='" & TDBGrid1.Columns("Código Atividade") & "' AND empr_cd_empresa = " & PCodEmpresa & "", Estatico
                    'While Not ResPadrao.EOF And IsNull(ResPadrao!plco_cd_CodReduzido)
                    '    ResPadrao.MoveNext
                    'Wend
                    SubQOpenRecordset ResPadrao, "SELECT plco_cd_CodReduzido FROM ConsFINPlcDescImp WHERE desc_cd_desconto =" & TDBGrid1.Columns("CodigoDescontosImpostos") & " AND empr_cd_empresa = " & PCodEmpresa & "", Estatico
                    If Not IsNull(ResPadrao!plco_cd_CodReduzido) Then
                        CboPlanoContas.BoundText = ResPadrao!plco_cd_CodReduzido
                    Else
                        MsgBox "O Desconto não possui conta contábil. " _
                        + Chr(13) + "Informe a conta contábil através da tela 'Descontos sobre Faturas (Contas a Pagar)'.", vbCritical, "ATENÇÃO"
                        Exit Sub
                    End If
                Else
                    SubQOpenRecordset ResPadrao, "SELECT plco_cd_CodReduzido FROM ConsFINPlcDescImp WHERE desc_cd_desconto =" & CboRetencao.BoundText & " AND empr_cd_empresa = " & PCodEmpresa, Estatico
                    If Not IsNull(ResPadrao!plco_cd_CodReduzido) Then
                        CboPlanoContas.BoundText = ResPadrao!plco_cd_CodReduzido
                    Else
                        MsgBox "O Desconto não possui conta contábil. " _
                        + Chr(13) + "Informe a conta contábil através da tela 'Descontos sobre Faturas (Contas a Pagar)'.", vbCritical, "ATENÇÃO"
                        ResPadrao.Close
                        Exit Sub
                    End If
                End If
                ResPadrao.Close
            End If
        End If
    End If
    PanRecolhimento.Visible = True
    PanRecolhimento.Enabled = True
    PanRecolhimento.Top = (TDBGrid1.Height - PanRecolhimento.Height) / 2
    PanRecolhimento.Left = (TDBGrid1.Width - PanRecolhimento.Width) / 2
    DtpRecolhimento.Value = Format(Now, "dd/mm/yy")
    DtpRecolhimento.SetFocus
    CboCCorrente.BoundText = XCCorrente
    CboTipoPagto.ListIndex = 0
'    MskPcr.Mask = ""
 '   MskPcr.Text = ""
  '  MskPcr.Mask = pPCRmascara
   ' CboPcr.Text = ""
End Sub

Private Sub CmdSair_Click()
    
    Unload Me

End Sub

Private Sub CmdSairEntMult_Click()
    PanBotoes.Enabled = True
    PanRecolhimento.Visible = False
    PanRecolhimento.Enabled = False
    CmdRecolhimento.Enabled = True
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
End Sub







Private Sub CmdSelTodos_Click()
  TDBGrid1.MoveFirst
  If Not TDBGrid1.EOF And Not TDBGrid1.BOF Then
     While Not TDBGrid1.EOF
         If CmdSelTodos.Caption = "Limpa &Todos" Then
             TDBGrid1.Columns("Selecionar").Value = "N"
             LblTotal2 = Format(CDbl(FunNuloVal(LblTotal2)) - (CDbl(TDBGrid1.Columns("Valor Retido").Value)), "standard")
         Else
             TDBGrid1.Columns("Selecionar").Value = "S"
             LblTotal2 = Format(CDbl(FunNuloVal(LblTotal2)) + (CDbl(TDBGrid1.Columns("Valor Retido").Value)), "standard")
         End If
         TDBGrid1.Refresh
         TDBGrid1.MoveNext
     Wend
  End If
  TDBGrid1.MoveFirst
  If CmdSelTodos.Caption = "Sel. &Todos" Then
    CmdSelTodos.Caption = "Limpa &Todos"
  Else
    CmdSelTodos.Caption = "Sel. &Todos"
  End If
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
            MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            If MskPcr.Visible = True Then MskPcr.SetFocus
        End If
    End If
    MskPcr.PromptInclude = True
End Sub

Private Sub TDBGrid1_AfterColUpdate(ByVal ColIndex As Integer)
'    If ColIndex = 5 Then
'
'        If TDBGrid1.Columns(5).Value = "S" Then
'            TDBGrid1.Columns(5).Value = "N"
'        Else
'            TDBGrid1.Columns(5).Value = "S"
'        End If
'    End If
End Sub

Private Sub TDBGrid1_DblClick()
    If Not TDBGrid1.EOF And Not TDBGrid1.BOF Then
        If IsDate(TDBGrid1.Columns("recolhimento").Value) Then
            MsgBox "Este Imposto já foi recolhido!", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
        
        If TDBGrid1.Columns("Selecionar").Value = "N" Then
           TDBGrid1.Columns("Selecionar").Value = "S"
           LblTotal2 = Format(CDbl(FunNuloVal(LblTotal2)) + CDbl(TDBGrid1.Columns("Valor Retido").Value), "standard")
        Else
           TDBGrid1.Columns("Selecionar").Value = "N"
           LblTotal2 = Format(CDbl(FunNuloVal(LblTotal2)) - CDbl(TDBGrid1.Columns("valor Retido").Value), "standard")
        End If
        TDBGrid1.Refresh
    End If
End Sub

Private Sub TDBGrid1_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueDBGrid70.StyleDisp)
    If IsDate(TDBGrid1.Columns("Recolhimento").CellText(Bookmark)) Then
        RowStyle.ForeColor = &HFF&
    End If
End Sub


Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = 2 Then   'Verifica se o botão da direita foi pressionado
        MsgBox "Esta tela não pode ser filtrada."
'        Set Formulario = TelaCheques
'        subTelaValoresGlobais "P"
'        funExecutaFiltro Adodc1, TDBGrid1, X
'        subTelaValoresGlobais "G"
    End If
    
    CmdRecolhimento.Enabled = True

End Sub


Private Sub Form_Activate()
    Set Formulario = TelaRecolhimentos
    
    'Call subAjustarTela

    If CarregouGrid Then
        If Not PrimeiraVez Then
            subTelaValoresGlobais "P"
        End If
        PrimeiraVez = False
    End If
    dtpInicio.SetFocus
End Sub

Private Sub Form_Load()
    Dim ResPadrao As Object
    
    Set Formulario = TelaRecolhimentos
    
    Call subAjustarTela
    
    
    subManutencaoJanelasAtivas "I", "TelaRecolhimentos"
    'Alteração filtro CC por CGC Raiz - Samuel 27/09/18
    If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
        subConectarControleDadosNV DatContaCorrente, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
    Else
        subConectarControleDadosNV DatContaCorrente, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    End If
    'subConectarControleDados DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' and (plco_tx_recdesp= 'D' or plco_tx_recdesp= 'G') ORDER BY plco_tx_desccontabil", Estatico
    subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY plco_tx_desccontabil", Estatico
    subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
    subConectarControleDadosNV DatIdentificador, "SELECT * FROM Identificadores ORDER BY iden_tx_descricao", Estatico
    subConectarControleDados DatRetencao, "SELECT * FROM DescontosImpostos WHERE desc_tx_classe = 'D' AND (desc_tx_tipobase IS NULL OR desc_tx_tipobase = '' or desc_tx_tipobase='4' or desc_tx_tipobase = '5' or desc_tx_tipobase = '6') ORDER BY desc_tx_Descricao ", Estatico

    SubQOpenRecordset ResPadrao, "SELECT Empr_cd_codcontacorrente FROM Empresas", "Estatico"
    If Not IsNull(ResPadrao!Empr_cd_codcontacorrente) Then XCCorrente = ResPadrao!Empr_cd_codcontacorrente
    ResPadrao.Close
        
    If TipoRecolhi = "1" Then
        TelaRecolhimentos.Caption = "Recolhimentos (ISS)"
    ElseIf TipoRecolhi = "2" Then
        TelaRecolhimentos.Caption = "Recolhimentos (IRRF)"
    ElseIf TipoRecolhi = "3" Then
        TelaRecolhimentos.Caption = "Recolhimentos (INSS)"
    ElseIf TipoRecolhi = "8" Then
        TelaRecolhimentos.Caption = "Recolhimentos (CSRF)"
    Else
        TelaRecolhimentos.Caption = "Outros Recolhimento"
        OptRecolhido.Top = 150
        OptRecolhido.Left = 150
        OptNaoRecolhido.Top = 375
        OptNaoRecolhido.Left = 150
        OptAmbos.Top = 610
        OptAmbos.Left = 150
        FraTipo.Top = 15
        FraTipo.Width = 1655
        FraTipo.Height = 855
        FraOutros.Enabled = True
        FraOutros.Visible = True
    End If
    
    CmdRecolhimento.Enabled = False
        
    'CboTipoPagto.RemoveItem (2)
    CboTipoPagto.RemoveItem (5)
End Sub

Private Sub Form_Unload(Cancel As Integer)
   subManutencaoJanelasAtivas "R", "TelaConcBancaria"
   Unload Me
End Sub

Private Sub TDBGrid1_SelChange(Cancel As Integer)
'Rotina para somar um conjunto de campos selecionados de uma coluna

Dim XLD_TOTALSELECAO As Variant
    Dim i As Integer

    i = 0
    
    XLD_TOTALSELECAO = 0
       
    If TDBGrid1.SelRange Then
        If TDBGrid1.SelStartCol = TDBGrid1.SelEndCol And (TDBGrid1.SelEndCol = 3 Or TDBGrid1.SelEndCol = 4) Then
        
            For i = 0 To TDBGrid1.SelBookmarks.Count - 1 Step 1
            
                If (TDBGrid1.Columns(TDBGrid1.SelEndCol).CellValue(TDBGrid1.SelBookmarks(i))) <> "" Then
                    XLD_TOTALSELECAO = XLD_TOTALSELECAO + (TDBGrid1.Columns(TDBGrid1.SelEndCol).CellValue(TDBGrid1.SelBookmarks(i)))
                End If
            Next
            
            MsgBox "Total selecionado: R$ " & Format(CStr(XLD_TOTALSELECAO), "0.00"), vbInformation, "Seleção"
        End If
        
        
    End If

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


