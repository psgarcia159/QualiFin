VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form FrmLiquidoFolhaPagamento 
   Caption         =   "Líquido da Folha"
   ClientHeight    =   9495
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9735
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9495
   ScaleWidth      =   9735
   StartUpPosition =   1  'CenterOwner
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
      Height          =   375
      Left            =   8520
      TabIndex        =   9
      Top             =   9120
      Width           =   1215
   End
   Begin MSAdodcLib.Adodc adoLiquidoFolha 
      Height          =   375
      Left            =   0
      Top             =   9120
      Visible         =   0   'False
      Width           =   2415
      _ExtentX        =   4260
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
      Caption         =   "adoLiquidoFolha"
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
   Begin VB.Frame Frame2 
      Height          =   615
      Left            =   0
      TabIndex        =   4
      Top             =   -60
      Width           =   9735
      Begin VB.CommandButton cmdImportarDados 
         Caption         =   "&Importar Dados"
         Height          =   350
         Left            =   2760
         TabIndex        =   7
         Top             =   180
         Width           =   1455
      End
      Begin MSComCtl2.DTPicker dtpCompetencia 
         Height          =   315
         Left            =   1320
         TabIndex        =   5
         Top             =   210
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MM/yyyy"
         Format          =   52297731
         CurrentDate     =   37460
      End
      Begin VB.Label Label1 
         Caption         =   "Competência:"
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
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   1170
      End
   End
   Begin TabDlg.SSTab SSTab 
      Height          =   8445
      Left            =   0
      TabIndex        =   0
      Top             =   600
      Width           =   9735
      _ExtentX        =   17171
      _ExtentY        =   14896
      _Version        =   393216
      Tab             =   1
      TabHeight       =   520
      TabCaption(0)   =   "Líquido Total"
      TabPicture(0)   =   "FrmLiquidoFolhaPagamento.frx":0000
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "tdbgDistribuicaoTarifas"
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Funcionários"
      TabPicture(1)   =   "FrmLiquidoFolhaPagamento.frx":001C
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "TDBFuncionarios"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "Frame3"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).ControlCount=   2
      TabCaption(2)   =   "Sócios"
      TabPicture(2)   =   "FrmLiquidoFolhaPagamento.frx":0038
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "TDBSocios"
      Tab(2).Control(1)=   "Frame4"
      Tab(2).ControlCount=   2
      Begin VB.Frame Frame4 
         Height          =   2535
         Left            =   -74880
         TabIndex        =   34
         Top             =   5760
         Width           =   9495
         Begin VB.TextBox txtTipoDocSocio 
            Height          =   315
            Left            =   2040
            MaxLength       =   4
            TabIndex        =   37
            Top             =   600
            Width           =   855
         End
         Begin VB.TextBox txtHistoricoSocio 
            Height          =   315
            Left            =   2040
            MaxLength       =   100
            TabIndex        =   36
            Top             =   960
            Width           =   6825
         End
         Begin VB.TextBox txtContaCorrenteSocio 
            Height          =   330
            Left            =   2040
            MaxLength       =   4
            TabIndex        =   35
            Top             =   2025
            Width           =   855
         End
         Begin MSAdodcLib.Adodc adoContaCorrenteSocio 
            Height          =   330
            Left            =   9240
            Top             =   2040
            Visible         =   0   'False
            Width           =   2640
            _ExtentX        =   4657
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
            Caption         =   "adoContaCorrente"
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
         Begin MSAdodcLib.Adodc adoContaContabilCustoSocio 
            Height          =   330
            Left            =   9240
            Top             =   1310
            Visible         =   0   'False
            Width           =   3360
            _ExtentX        =   5927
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
            Caption         =   "adoContaContabilCustoSocio"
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
         Begin MSAdodcLib.Adodc adoTipoDocSocio 
            Height          =   330
            Left            =   9240
            Top             =   600
            Visible         =   0   'False
            Width           =   2175
            _ExtentX        =   3836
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
            Caption         =   "adoTipoDoc"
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
         Begin MSDataListLib.DataCombo CboTipoDocSocio 
            Bindings        =   "FrmLiquidoFolhaPagamento.frx":0054
            Height          =   315
            Left            =   2925
            TabIndex        =   38
            Top             =   600
            Width           =   5970
            _ExtentX        =   10530
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "tido_tx_descricao"
            BoundColumn     =   "tido_cd_tipodoc"
            Text            =   "CboTipoDocSocio"
         End
         Begin MSComCtl2.DTPicker DtpEmissaoSocio 
            Height          =   315
            Left            =   2040
            TabIndex        =   39
            Top             =   240
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            _Version        =   393216
            DateIsNull      =   -1  'True
            Format          =   52297729
            CurrentDate     =   37460
         End
         Begin MSMask.MaskEdBox MskContaContabilCustoSocio 
            Height          =   315
            Left            =   2040
            TabIndex        =   40
            Top             =   1320
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   556
            _Version        =   393216
            PromptInclude   =   0   'False
            MaxLength       =   7
            PromptChar      =   "_"
         End
         Begin MSDataListLib.DataCombo CboContaContabilCustoSocio 
            Bindings        =   "FrmLiquidoFolhaPagamento.frx":0072
            Height          =   315
            Left            =   2925
            TabIndex        =   41
            Top             =   1305
            Width           =   5970
            _ExtentX        =   10530
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "plco_cd_codreduzido"
            Text            =   "CboContaContabilCustoSocio"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSDataListLib.DataCombo CboContaCorrenteSocio 
            Bindings        =   "FrmLiquidoFolhaPagamento.frx":009B
            Height          =   315
            Left            =   2925
            TabIndex        =   42
            Top             =   2025
            Width           =   5970
            _ExtentX        =   10530
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   "CboContaCorrente"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSComCtl2.DTPicker DtpVencimentoSocio 
            Height          =   315
            Left            =   4875
            TabIndex        =   43
            Top             =   240
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            _Version        =   393216
            DateIsNull      =   -1  'True
            Format          =   52297729
            CurrentDate     =   37460
         End
         Begin MSMask.MaskEdBox MskContaContabilDespesaSocio 
            Height          =   315
            Left            =   2040
            TabIndex        =   44
            Top             =   1670
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   556
            _Version        =   393216
            PromptInclude   =   0   'False
            MaxLength       =   7
            PromptChar      =   "_"
         End
         Begin MSDataListLib.DataCombo CboContaContabilDespesaSocio 
            Bindings        =   "FrmLiquidoFolhaPagamento.frx":00BF
            Height          =   315
            Left            =   2925
            TabIndex        =   45
            Top             =   1670
            Width           =   5970
            _ExtentX        =   10530
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "plco_cd_codreduzido"
            Text            =   "CboContaContabilDespesaSocio"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSAdodcLib.Adodc adoContaContabilDespesaSocio 
            Height          =   330
            Left            =   9240
            Top             =   1670
            Visible         =   0   'False
            Width           =   3600
            _ExtentX        =   6350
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
            Caption         =   "adoContaContabilDespesaSocio"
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
         Begin Threed.SSCommand CmdLimparTipoDocSocio 
            Height          =   315
            Left            =   9000
            TabIndex        =   57
            Top             =   600
            Width           =   315
            _Version        =   65536
            _ExtentX        =   556
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmLiquidoFolhaPagamento.frx":00EA
            Picture         =   "FrmLiquidoFolhaPagamento.frx":053C
         End
         Begin Threed.SSCommand CmdLimparCContabilCustoSocio 
            Height          =   315
            Left            =   9000
            TabIndex        =   58
            Top             =   1310
            Width           =   315
            _Version        =   65536
            _ExtentX        =   556
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmLiquidoFolhaPagamento.frx":064E
            Picture         =   "FrmLiquidoFolhaPagamento.frx":0AA0
         End
         Begin Threed.SSCommand CmdLimparCContabilDespesaSocio 
            Height          =   315
            Left            =   9000
            TabIndex        =   59
            Top             =   1670
            Width           =   315
            _Version        =   65536
            _ExtentX        =   556
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmLiquidoFolhaPagamento.frx":0BB2
            Picture         =   "FrmLiquidoFolhaPagamento.frx":1004
         End
         Begin Threed.SSCommand cmdLimparContaCorrenteSocio 
            Height          =   315
            Left            =   9000
            TabIndex        =   60
            Top             =   2030
            Width           =   315
            _Version        =   65536
            _ExtentX        =   556
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmLiquidoFolhaPagamento.frx":1116
            Picture         =   "FrmLiquidoFolhaPagamento.frx":1568
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            Caption         =   "Tipo Doc.:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   375
            TabIndex        =   52
            Top             =   600
            Width           =   1605
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            Caption         =   "Emissão:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   375
            TabIndex        =   51
            Top             =   270
            Width           =   1605
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            Caption         =   "Histórico:"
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
            Left            =   375
            TabIndex        =   50
            Top             =   960
            Width           =   1605
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            Caption         =   "C. Contábil Custo:"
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
            Left            =   375
            TabIndex        =   49
            Top             =   1320
            Width           =   1605
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            Caption         =   "C. Corrente:"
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
            Left            =   375
            TabIndex        =   48
            Top             =   2025
            Width           =   1605
         End
         Begin VB.Label LblVencimento 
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
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   3600
            TabIndex        =   47
            Top             =   300
            Width           =   1035
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            Caption         =   "C. Contábil Despesa:"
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
            Left            =   135
            TabIndex        =   46
            Top             =   1695
            Width           =   1845
         End
      End
      Begin VB.Frame Frame3 
         Height          =   2535
         Left            =   120
         TabIndex        =   13
         Top             =   5760
         Width           =   9495
         Begin MSAdodcLib.Adodc adoContaCorrente 
            Height          =   330
            Left            =   9240
            Top             =   2040
            Visible         =   0   'False
            Width           =   2030
            _ExtentX        =   3572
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
            Caption         =   "adoContaCorrente"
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
         Begin MSAdodcLib.Adodc adoContaContabilCusto 
            Height          =   330
            Left            =   9240
            Top             =   1310
            Visible         =   0   'False
            Width           =   1920
            _ExtentX        =   3387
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
            Caption         =   "adoContaContabil"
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
         Begin VB.TextBox txtContaCorrente 
            Height          =   330
            Left            =   2040
            MaxLength       =   4
            TabIndex        =   24
            Top             =   2025
            Width           =   855
         End
         Begin VB.TextBox txtHistorico 
            Height          =   315
            Left            =   2040
            MaxLength       =   100
            TabIndex        =   19
            Top             =   960
            Width           =   6825
         End
         Begin VB.TextBox txtTipoDoc 
            Height          =   315
            Left            =   2040
            MaxLength       =   4
            TabIndex        =   14
            Top             =   600
            Width           =   855
         End
         Begin MSAdodcLib.Adodc adoTipoDoc 
            Height          =   330
            Left            =   9240
            Top             =   600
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
            Caption         =   "adoTipoDoc"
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
         Begin MSDataListLib.DataCombo CboTipoDoc 
            Bindings        =   "FrmLiquidoFolhaPagamento.frx":167A
            Height          =   315
            Left            =   2925
            TabIndex        =   16
            Top             =   600
            Width           =   5970
            _ExtentX        =   10530
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "tido_tx_descricao"
            BoundColumn     =   "tido_cd_tipodoc"
            Text            =   "CboTipoDoc"
         End
         Begin MSComCtl2.DTPicker DtpEmissao 
            Height          =   315
            Left            =   2040
            TabIndex        =   17
            Top             =   240
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            _Version        =   393216
            DateIsNull      =   -1  'True
            Format          =   52297729
            CurrentDate     =   37460
         End
         Begin MSMask.MaskEdBox MskContaContabilCusto 
            Height          =   315
            Left            =   2040
            TabIndex        =   21
            Top             =   1320
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   556
            _Version        =   393216
            PromptInclude   =   0   'False
            MaxLength       =   7
            PromptChar      =   "_"
         End
         Begin MSDataListLib.DataCombo CboContaContabilCusto 
            Bindings        =   "FrmLiquidoFolhaPagamento.frx":1693
            Height          =   315
            Left            =   2925
            TabIndex        =   22
            Top             =   1305
            Width           =   5970
            _ExtentX        =   10530
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "plco_cd_codreduzido"
            Text            =   "CboContaContabilCusto"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSDataListLib.DataCombo CboContaCorrente 
            Bindings        =   "FrmLiquidoFolhaPagamento.frx":16B7
            Height          =   315
            Left            =   2925
            TabIndex        =   25
            Top             =   2025
            Width           =   5970
            _ExtentX        =   10530
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   "CboContaCorrente"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSComCtl2.DTPicker DtpVencimento 
            Height          =   315
            Left            =   4875
            TabIndex        =   28
            Top             =   240
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            _Version        =   393216
            DateIsNull      =   -1  'True
            Format          =   52297729
            CurrentDate     =   37460
         End
         Begin MSMask.MaskEdBox MskContaContabilDespesa 
            Height          =   315
            Left            =   2040
            TabIndex        =   31
            Top             =   1670
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   556
            _Version        =   393216
            PromptInclude   =   0   'False
            MaxLength       =   7
            PromptChar      =   "_"
         End
         Begin MSDataListLib.DataCombo CboContaContabilDespesa 
            Bindings        =   "FrmLiquidoFolhaPagamento.frx":16D6
            Height          =   315
            Left            =   2925
            TabIndex        =   32
            Top             =   1670
            Width           =   5970
            _ExtentX        =   10530
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "plco_cd_codreduzido"
            Text            =   "CboContaContabilDespesa"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSAdodcLib.Adodc adoContaContabilDespesa 
            Height          =   330
            Left            =   9240
            Top             =   1670
            Visible         =   0   'False
            Width           =   1920
            _ExtentX        =   3387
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
            Caption         =   "adoContaContabil"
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
         Begin Threed.SSCommand CmdLimparTipoDoc 
            Height          =   315
            Left            =   9000
            TabIndex        =   53
            Top             =   600
            Width           =   315
            _Version        =   65536
            _ExtentX        =   556
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmLiquidoFolhaPagamento.frx":16FC
            Picture         =   "FrmLiquidoFolhaPagamento.frx":1B4E
         End
         Begin Threed.SSCommand CmdLimparCContabilCusto 
            Height          =   315
            Left            =   9000
            TabIndex        =   54
            Top             =   1310
            Width           =   315
            _Version        =   65536
            _ExtentX        =   556
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmLiquidoFolhaPagamento.frx":1C60
            Picture         =   "FrmLiquidoFolhaPagamento.frx":20B2
         End
         Begin Threed.SSCommand CmdLimparCContabilDespesa 
            Height          =   315
            Left            =   9000
            TabIndex        =   55
            Top             =   1670
            Width           =   315
            _Version        =   65536
            _ExtentX        =   556
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmLiquidoFolhaPagamento.frx":21C4
            Picture         =   "FrmLiquidoFolhaPagamento.frx":2616
         End
         Begin Threed.SSCommand cmdLimparContaCorrente 
            Height          =   315
            Left            =   9000
            TabIndex        =   56
            Top             =   2030
            Width           =   315
            _Version        =   65536
            _ExtentX        =   556
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmLiquidoFolhaPagamento.frx":2728
            Picture         =   "FrmLiquidoFolhaPagamento.frx":2B7A
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            Caption         =   "C. Contábil Despesa:"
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
            Left            =   135
            TabIndex        =   33
            Top             =   1695
            Width           =   1845
         End
         Begin VB.Label LblVencimento 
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
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   2
            Left            =   3600
            TabIndex        =   27
            Top             =   300
            Width           =   1035
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            Caption         =   "C. Corrente:"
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
            Left            =   375
            TabIndex        =   26
            Top             =   2025
            Width           =   1605
         End
         Begin VB.Label LblConta 
            Alignment       =   1  'Right Justify
            Caption         =   "C. Contábil Custo:"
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
            Left            =   375
            TabIndex        =   23
            Top             =   1320
            Width           =   1605
         End
         Begin VB.Label LblHistorico 
            Alignment       =   1  'Right Justify
            Caption         =   "Histórico:"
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
            Left            =   375
            TabIndex        =   20
            Top             =   960
            Width           =   1605
         End
         Begin VB.Label LblEmissao 
            Alignment       =   1  'Right Justify
            Caption         =   "Emissão:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   375
            TabIndex        =   18
            Top             =   270
            Width           =   1605
         End
         Begin VB.Label LblTipoDoc 
            Alignment       =   1  'Right Justify
            Caption         =   "Tipo Doc.:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   375
            TabIndex        =   15
            Top             =   600
            Width           =   1605
         End
      End
      Begin VB.Frame Frame1 
         Height          =   855
         Left            =   -120
         TabIndex        =   1
         Top             =   -960
         Width           =   10215
         Begin MSComCtl2.DTPicker dtpProvisao 
            Height          =   315
            Left            =   1320
            TabIndex        =   2
            Top             =   320
            Width           =   1035
            _ExtentX        =   1826
            _ExtentY        =   556
            _Version        =   393216
            CustomFormat    =   "MM/yyyy"
            Format          =   52297731
            CurrentDate     =   37460
         End
         Begin VB.Label lblData 
            Caption         =   "Competência:"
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
            Left            =   120
            TabIndex        =   3
            Top             =   360
            Width           =   1290
         End
      End
      Begin TrueOleDBGrid70.TDBGrid tdbgDistribuicaoTarifas 
         Bindings        =   "FrmLiquidoFolhaPagamento.frx":2C8C
         Height          =   7815
         Left            =   -74880
         TabIndex        =   8
         Top             =   480
         Width           =   9495
         _ExtentX        =   16748
         _ExtentY        =   13785
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Código Estruturado"
         Columns(0).DataField=   "CODESTRUTURADO"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Centro de Resultado"
         Columns(1).DataField=   "DESCRICAOCR"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Líquido"
         Columns(2).DataField=   "LIQUIDO"
         Columns(2).NumberFormat=   "Standard"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   3
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectorWidth=   503
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=3"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=512"
         Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(6)=   "Column(1).Width=10107"
         Splits(0)._ColumnProps(7)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(8)=   "Column(1)._WidthInPix=10028"
         Splits(0)._ColumnProps(9)=   "Column(1)._ColStyle=512"
         Splits(0)._ColumnProps(10)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(11)=   "Column(2).Width=3307"
         Splits(0)._ColumnProps(12)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(13)=   "Column(2)._WidthInPix=3228"
         Splits(0)._ColumnProps(14)=   "Column(2)._ColStyle=514"
         Splits(0)._ColumnProps(15)=   "Column(2).Order=3"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   3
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
         _StyleDefs(24)  =   "Splits(0).Style:id=47,.parent=1"
         _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=56,.parent=4"
         _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=48,.parent=2"
         _StyleDefs(27)  =   "Splits(0).FooterStyle:id=49,.parent=3"
         _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=50,.parent=5"
         _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=52,.parent=6"
         _StyleDefs(30)  =   "Splits(0).EditorStyle:id=51,.parent=7"
         _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=53,.parent=8"
         _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=54,.parent=9"
         _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=55,.parent=10"
         _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=57,.parent=11"
         _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=58,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=62,.parent=47,.alignment=0"
         _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=59,.parent=48,.alignment=2"
         _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=60,.parent=49"
         _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=61,.parent=51"
         _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=66,.parent=47,.alignment=0"
         _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=63,.parent=48,.alignment=2"
         _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=64,.parent=49"
         _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=65,.parent=51"
         _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=70,.parent=47,.alignment=1"
         _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=67,.parent=48,.alignment=2"
         _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=68,.parent=49"
         _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=69,.parent=51"
         _StyleDefs(48)  =   "Named:id=33:Normal"
         _StyleDefs(49)  =   ":id=33,.parent=0"
         _StyleDefs(50)  =   "Named:id=34:Heading"
         _StyleDefs(51)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(52)  =   ":id=34,.wraptext=-1"
         _StyleDefs(53)  =   "Named:id=35:Footing"
         _StyleDefs(54)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(55)  =   "Named:id=36:Selected"
         _StyleDefs(56)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(57)  =   "Named:id=37:Caption"
         _StyleDefs(58)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(59)  =   "Named:id=38:HighlightRow"
         _StyleDefs(60)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(61)  =   "Named:id=39:EvenRow"
         _StyleDefs(62)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(63)  =   "Named:id=40:OddRow"
         _StyleDefs(64)  =   ":id=40,.parent=33"
         _StyleDefs(65)  =   "Named:id=41:RecordSelector"
         _StyleDefs(66)  =   ":id=41,.parent=34"
         _StyleDefs(67)  =   "Named:id=42:FilterBar"
         _StyleDefs(68)  =   ":id=42,.parent=33"
      End
      Begin TrueOleDBGrid70.TDBGrid tdbgFuncionarios 
         Bindings        =   "FrmLiquidoFolhaPagamento.frx":2CAA
         Height          =   6495
         Left            =   -74880
         TabIndex        =   11
         Top             =   480
         Width           =   10095
         _ExtentX        =   17806
         _ExtentY        =   11456
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Código Estruturado"
         Columns(0).DataField=   "CODESTRUTURADO"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Centro de Resultado"
         Columns(1).DataField=   "DESCRICAOCR"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Líquido"
         Columns(2).DataField=   "LIQUIDO"
         Columns(2).NumberFormat=   "Standard"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   3
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectorWidth=   503
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=3"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=512"
         Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(6)=   "Column(1).Width=9604"
         Splits(0)._ColumnProps(7)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(8)=   "Column(1)._WidthInPix=9525"
         Splits(0)._ColumnProps(9)=   "Column(1)._ColStyle=512"
         Splits(0)._ColumnProps(10)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(11)=   "Column(2).Width=4419"
         Splits(0)._ColumnProps(12)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(13)=   "Column(2)._WidthInPix=4339"
         Splits(0)._ColumnProps(14)=   "Column(2)._ColStyle=514"
         Splits(0)._ColumnProps(15)=   "Column(2).Order=3"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   3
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
         _StyleDefs(24)  =   "Splits(0).Style:id=47,.parent=1"
         _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=56,.parent=4"
         _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=48,.parent=2"
         _StyleDefs(27)  =   "Splits(0).FooterStyle:id=49,.parent=3"
         _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=50,.parent=5"
         _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=52,.parent=6"
         _StyleDefs(30)  =   "Splits(0).EditorStyle:id=51,.parent=7"
         _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=53,.parent=8"
         _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=54,.parent=9"
         _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=55,.parent=10"
         _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=57,.parent=11"
         _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=58,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=62,.parent=47,.alignment=0"
         _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=59,.parent=48,.alignment=2"
         _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=60,.parent=49"
         _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=61,.parent=51"
         _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=66,.parent=47,.alignment=0"
         _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=63,.parent=48,.alignment=2"
         _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=64,.parent=49"
         _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=65,.parent=51"
         _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=70,.parent=47,.alignment=1"
         _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=67,.parent=48,.alignment=2"
         _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=68,.parent=49"
         _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=69,.parent=51"
         _StyleDefs(48)  =   "Named:id=33:Normal"
         _StyleDefs(49)  =   ":id=33,.parent=0"
         _StyleDefs(50)  =   "Named:id=34:Heading"
         _StyleDefs(51)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(52)  =   ":id=34,.wraptext=-1"
         _StyleDefs(53)  =   "Named:id=35:Footing"
         _StyleDefs(54)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(55)  =   "Named:id=36:Selected"
         _StyleDefs(56)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(57)  =   "Named:id=37:Caption"
         _StyleDefs(58)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(59)  =   "Named:id=38:HighlightRow"
         _StyleDefs(60)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(61)  =   "Named:id=39:EvenRow"
         _StyleDefs(62)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(63)  =   "Named:id=40:OddRow"
         _StyleDefs(64)  =   ":id=40,.parent=33"
         _StyleDefs(65)  =   "Named:id=41:RecordSelector"
         _StyleDefs(66)  =   ":id=41,.parent=34"
         _StyleDefs(67)  =   "Named:id=42:FilterBar"
         _StyleDefs(68)  =   ":id=42,.parent=33"
      End
      Begin TrueOleDBGrid70.TDBGrid tdbgSocios 
         Bindings        =   "FrmLiquidoFolhaPagamento.frx":2CC8
         Height          =   6495
         Left            =   -74880
         TabIndex        =   12
         Top             =   480
         Width           =   10095
         _ExtentX        =   17806
         _ExtentY        =   11456
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Código Estruturado"
         Columns(0).DataField=   "CODESTRUTURADO"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Centro de Resultado"
         Columns(1).DataField=   "DESCRICAOCR"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Sócio"
         Columns(2).DataField=   "FUNCIONARIO"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Líquido"
         Columns(3).DataField=   "LIQUIDO"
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
         Splits(0)._ColumnProps(1)=   "Column(0).Width=3175"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=3096"
         Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=512"
         Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(6)=   "Column(1).Width=4763"
         Splits(0)._ColumnProps(7)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(8)=   "Column(1)._WidthInPix=4683"
         Splits(0)._ColumnProps(9)=   "Column(1)._ColStyle=512"
         Splits(0)._ColumnProps(10)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(11)=   "Column(2).Width=6535"
         Splits(0)._ColumnProps(12)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(13)=   "Column(2)._WidthInPix=6456"
         Splits(0)._ColumnProps(14)=   "Column(2)._ColStyle=512"
         Splits(0)._ColumnProps(15)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(16)=   "Column(3).Width=2725"
         Splits(0)._ColumnProps(17)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(18)=   "Column(3)._WidthInPix=2646"
         Splits(0)._ColumnProps(19)=   "Column(3)._ColStyle=514"
         Splits(0)._ColumnProps(20)=   "Column(3).Order=4"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   3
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
         _StyleDefs(24)  =   "Splits(0).Style:id=47,.parent=1"
         _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=56,.parent=4"
         _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=48,.parent=2"
         _StyleDefs(27)  =   "Splits(0).FooterStyle:id=49,.parent=3"
         _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=50,.parent=5"
         _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=52,.parent=6"
         _StyleDefs(30)  =   "Splits(0).EditorStyle:id=51,.parent=7"
         _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=53,.parent=8"
         _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=54,.parent=9"
         _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=55,.parent=10"
         _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=57,.parent=11"
         _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=58,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=62,.parent=47,.alignment=0"
         _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=59,.parent=48,.alignment=2"
         _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=60,.parent=49"
         _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=61,.parent=51"
         _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=66,.parent=47,.alignment=0"
         _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=63,.parent=48,.alignment=2"
         _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=64,.parent=49"
         _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=65,.parent=51"
         _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=16,.parent=47,.alignment=0"
         _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=13,.parent=48,.alignment=2"
         _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=14,.parent=49"
         _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=15,.parent=51"
         _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=70,.parent=47,.alignment=1"
         _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=67,.parent=48,.alignment=2"
         _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=68,.parent=49"
         _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=69,.parent=51"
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
      Begin TrueDBGrid70.TDBGrid TDBFuncionarios 
         Height          =   5265
         Left            =   120
         TabIndex        =   29
         Top             =   480
         Width           =   9465
         _ExtentX        =   16695
         _ExtentY        =   9287
         _LayoutType     =   4
         _RowHeight      =   15
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Código Estruturado"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Centro de Resultado"
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Líquido"
         Columns(2).DataField=   ""
         Columns(2).NumberFormat=   "Standard"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   84
         Columns(3)._MaxComboItems=   5
         Columns(3).ValueItems(0)._DefaultItem=   0
         Columns(3).ValueItems(0).Value=   "N"
         Columns(3).ValueItems(0).Value.vt=   8
         Columns(3).ValueItems(0).DisplayValue=   ""
         Columns(3).ValueItems(0).DisplayValue.vt=   8
         Columns(3).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(3).ValueItems(1)._DefaultItem=   0
         Columns(3).ValueItems(1).Value=   "S"
         Columns(3).ValueItems(1).Value.vt=   8
         Columns(3).ValueItems(1).DisplayValue=   ""
         Columns(3).ValueItems(1).DisplayValue.vt=   8
         Columns(3).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(3).ValueItems.Count=   2
         Columns(3).Caption=   "Selecionar"
         Columns(3).DataField=   ""
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   4
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   4
         Splits(0).RecordSelectorWidth=   503
         Splits(0).AllowColMove=   -1  'True
         Splits(0).FetchRowStyle=   -1  'True
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=4"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=3810"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=3731"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=66064"
         Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
         Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(8)=   "Column(1).Width=5186"
         Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=5106"
         Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=66064"
         Splits(0)._ColumnProps(13)=   "Column(1).WrapText=1"
         Splits(0)._ColumnProps(14)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(15)=   "Column(2).Width=3916"
         Splits(0)._ColumnProps(16)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._WidthInPix=3836"
         Splits(0)._ColumnProps(18)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(19)=   "Column(2)._ColStyle=66066"
         Splits(0)._ColumnProps(20)=   "Column(2).WrapText=1"
         Splits(0)._ColumnProps(21)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(22)=   "Column(3).Width=609"
         Splits(0)._ColumnProps(23)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(24)=   "Column(3)._WidthInPix=529"
         Splits(0)._ColumnProps(25)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(26)=   "Column(3)._ColStyle=66065"
         Splits(0)._ColumnProps(27)=   "Column(3).WrapText=1"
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
         DefColWidth     =   1,134
         HeadLines       =   2
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         MultiSelect     =   0
         DeadAreaBackColor=   12632256
         RowDividerColor =   12632256
         RowSubDividerColor=   12632256
         DirectionAfterEnter=   1
         MaxRows         =   250000
         _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
         _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=0,.valignment=0,.bgcolor=&H80000005&"
         _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
         _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
         _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=224,.bold=0,.fontsize=825,.italic=0"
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
         _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
         _StyleDefs(27)  =   "Splits(0).FooterStyle:id=45,.parent=3"
         _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
         _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
         _StyleDefs(30)  =   "Splits(0).EditorStyle:id=47,.parent=7"
         _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
         _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
         _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
         _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
         _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=62,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=59,.parent=44,.alignment=2"
         _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=60,.parent=45"
         _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=61,.parent=47"
         _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=82,.parent=43,.alignment=0"
         _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=79,.parent=44,.alignment=2"
         _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=80,.parent=45,.alignment=0"
         _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=81,.parent=47"
         _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=16,.parent=43,.alignment=1"
         _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=13,.parent=44,.alignment=2"
         _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=14,.parent=45"
         _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=15,.parent=47"
         _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=70,.parent=43,.alignment=2,.valignment=2"
         _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=67,.parent=44,.alignment=2"
         _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=68,.parent=45"
         _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=69,.parent=47"
         _StyleDefs(52)  =   "Named:id=33:Normal"
         _StyleDefs(53)  =   ":id=33,.parent=0"
         _StyleDefs(54)  =   "Named:id=34:Heading"
         _StyleDefs(55)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(56)  =   ":id=34,.wraptext=-1"
         _StyleDefs(57)  =   "Named:id=35:Footing"
         _StyleDefs(58)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(59)  =   "Named:id=36:Selected"
         _StyleDefs(60)  =   ":id=36,.parent=33,.alignment=0,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(61)  =   "Named:id=37:Caption"
         _StyleDefs(62)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(63)  =   "Named:id=38:HighlightRow"
         _StyleDefs(64)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(65)  =   "Named:id=39:EvenRow"
         _StyleDefs(66)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(67)  =   "Named:id=40:OddRow"
         _StyleDefs(68)  =   ":id=40,.parent=33"
         _StyleDefs(69)  =   "Named:id=41:RecordSelector"
         _StyleDefs(70)  =   ":id=41,.parent=34"
         _StyleDefs(71)  =   "Named:id=42:FilterBar"
         _StyleDefs(72)  =   ":id=42,.parent=33"
      End
      Begin TrueDBGrid70.TDBGrid TDBSocios 
         Height          =   5265
         Left            =   -74880
         TabIndex        =   30
         Top             =   480
         Width           =   9465
         _ExtentX        =   16695
         _ExtentY        =   9287
         _LayoutType     =   4
         _RowHeight      =   15
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Código Estruturado"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Centro de Resultado"
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Líquido"
         Columns(2).DataField=   ""
         Columns(2).NumberFormat=   "Standard"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   84
         Columns(3)._MaxComboItems=   5
         Columns(3).ValueItems(0)._DefaultItem=   0
         Columns(3).ValueItems(0).Value=   "N"
         Columns(3).ValueItems(0).Value.vt=   8
         Columns(3).ValueItems(0).DisplayValue=   ""
         Columns(3).ValueItems(0).DisplayValue.vt=   8
         Columns(3).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(3).ValueItems(1)._DefaultItem=   0
         Columns(3).ValueItems(1).Value=   "S"
         Columns(3).ValueItems(1).Value.vt=   8
         Columns(3).ValueItems(1).DisplayValue=   ""
         Columns(3).ValueItems(1).DisplayValue.vt=   8
         Columns(3).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(3).ValueItems.Count=   2
         Columns(3).Caption=   "Selecionar"
         Columns(3).DataField=   ""
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   4
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   4
         Splits(0).RecordSelectorWidth=   503
         Splits(0).AllowColMove=   -1  'True
         Splits(0).FetchRowStyle=   -1  'True
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=4"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=3810"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=3731"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=66064"
         Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
         Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(8)=   "Column(1).Width=5186"
         Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=5106"
         Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=66064"
         Splits(0)._ColumnProps(13)=   "Column(1).WrapText=1"
         Splits(0)._ColumnProps(14)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(15)=   "Column(2).Width=3916"
         Splits(0)._ColumnProps(16)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(17)=   "Column(2)._WidthInPix=3836"
         Splits(0)._ColumnProps(18)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(19)=   "Column(2)._ColStyle=66066"
         Splits(0)._ColumnProps(20)=   "Column(2).WrapText=1"
         Splits(0)._ColumnProps(21)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(22)=   "Column(3).Width=609"
         Splits(0)._ColumnProps(23)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(24)=   "Column(3)._WidthInPix=529"
         Splits(0)._ColumnProps(25)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(26)=   "Column(3)._ColStyle=66065"
         Splits(0)._ColumnProps(27)=   "Column(3).WrapText=1"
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
         _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=224,.bold=0,.fontsize=825,.italic=0"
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
         _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=52,.parent=4,.alignment=2"
         _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
         _StyleDefs(27)  =   "Splits(0).FooterStyle:id=45,.parent=3"
         _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
         _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
         _StyleDefs(30)  =   "Splits(0).EditorStyle:id=47,.parent=7,.alignment=0"
         _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
         _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
         _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
         _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
         _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=62,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=59,.parent=44,.alignment=2"
         _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=60,.parent=45"
         _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=61,.parent=47"
         _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=82,.parent=43,.alignment=0"
         _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=79,.parent=44,.alignment=2"
         _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=80,.parent=45"
         _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=81,.parent=47"
         _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=16,.parent=43,.alignment=1"
         _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=13,.parent=44,.alignment=2"
         _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=14,.parent=45"
         _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=15,.parent=47"
         _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=70,.parent=43,.alignment=2,.valignment=2"
         _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=67,.parent=44,.alignment=2"
         _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=68,.parent=45"
         _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=69,.parent=47"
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
         _StyleDefs(64)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(65)  =   "Named:id=39:EvenRow"
         _StyleDefs(66)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(67)  =   "Named:id=40:OddRow"
         _StyleDefs(68)  =   ":id=40,.parent=33"
         _StyleDefs(69)  =   "Named:id=41:RecordSelector"
         _StyleDefs(70)  =   ":id=41,.parent=34"
         _StyleDefs(71)  =   "Named:id=42:FilterBar"
         _StyleDefs(72)  =   ":id=42,.parent=33"
      End
   End
   Begin MSAdodcLib.Adodc adoFuncionarios 
      Height          =   375
      Left            =   2520
      Top             =   9120
      Visible         =   0   'False
      Width           =   2415
      _ExtentX        =   4260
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
      Caption         =   "adoFuncionarios"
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
   Begin MSAdodcLib.Adodc adoSocios 
      Height          =   375
      Left            =   5040
      Top             =   9120
      Visible         =   0   'False
      Width           =   2415
      _ExtentX        =   4260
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
      Caption         =   "adoSocios"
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
   Begin VB.CommandButton CmdGravar 
      Caption         =   "&Gravar"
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
      Left            =   7200
      TabIndex        =   10
      Top             =   9120
      Width           =   1215
   End
End
Attribute VB_Name = "FrmLiquidoFolhaPagamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim XLO_ARRAYFUN As New XArray
Dim XLO_ARRAYSOCIO As New XArray

Const GRID_CODESTRUTURADO = 0
Const GRID_CR = 1
Const GRID_LIQUIDO = 2
Const GRID_SELECIONAR = 3
Const GRID_CODIGOCR = 4
Const GRID_IDFORNCLI = 5

Private Function LerBancoDados() As Double
    
    Dim XLI_COLUNA As Integer
    Dim XLI_LINHA As Integer
    Dim XLD_LIQUIDO As Double
    
    'FUNCIONÁRIOS
    subCarregaDadosNV adoFuncionarios, "", "", "", "EXEC sp_sel_liquidoFolhaPagamento @resultado = 2, @empresa = " & CStr(PCodEmpresa) & ", @competencia = " & FunNuloData(CDate("01/" & Format(dtpCompetencia.Value, "MM/yyyy")), "Sql Server")
    If Not adoFuncionarios.Recordset.EOF And Not adoFuncionarios.Recordset.BOF Then
        adoFuncionarios.Recordset.MoveFirst
    End If

    While Not adoFuncionarios.Recordset.EOF
    
        If XLO_ARRAYFUN.UpperBound(1) <> 0 Or XLO_ARRAYFUN(0, 0) <> Empty Then
            XLO_ARRAYFUN.Insert 1, XLO_ARRAYFUN.UpperBound(1) + 1
        End If
        
        XLI_LINHA = XLO_ARRAYFUN.UpperBound(1)
        For XLI_COLUNA = 0 To GRID_CODIGOCR
        
            If (XLI_COLUNA = GRID_CODIGOCR) Then
                XLO_ARRAYFUN(XLI_LINHA, GRID_CODIGOCR) = Trim(adoFuncionarios.Recordset("IDCR") & "")
            ElseIf (XLI_COLUNA = GRID_CODESTRUTURADO) Then
                XLO_ARRAYFUN(XLI_LINHA, GRID_CODESTRUTURADO) = CStr(adoFuncionarios.Recordset("CODESTRUTURADO"))
            ElseIf (XLI_COLUNA = GRID_CR) Then
                XLO_ARRAYFUN(XLI_LINHA, GRID_CR) = Trim(adoFuncionarios.Recordset("DESCRICAOCR") & "")
            ElseIf (XLI_COLUNA = GRID_LIQUIDO) Then
                XLO_ARRAYFUN(XLI_LINHA, GRID_LIQUIDO) = CDbl(adoFuncionarios.Recordset("LIQUIDO"))
            ElseIf (XLI_COLUNA = GRID_SELECIONAR) Then
                XLO_ARRAYFUN(XLI_LINHA, GRID_SELECIONAR) = 0
            End If
        Next
        adoFuncionarios.Recordset.MoveNext
    Wend
    adoFuncionarios.Recordset.Close
    
    'SÓCIOS
    subCarregaDadosNV adoSocios, "", "", "", "EXEC sp_sel_liquidoFolhaPagamento @resultado = 3, @empresa = " & CStr(PCodEmpresa) & ", @competencia = " & FunNuloData(CDate("01/" & Format(dtpCompetencia.Value, "MM/yyyy")), "Sql Server")
    If Not adoSocios.Recordset.EOF And Not adoSocios.Recordset.BOF Then
        adoSocios.Recordset.MoveFirst
    End If
    
    While Not adoSocios.Recordset.EOF
    
        If XLO_ARRAYSOCIO.UpperBound(1) <> 0 Or XLO_ARRAYSOCIO(0, 0) <> Empty Then
            XLO_ARRAYSOCIO.Insert 1, XLO_ARRAYSOCIO.UpperBound(1) + 1
        End If
        
        XLI_LINHA = XLO_ARRAYSOCIO.UpperBound(1)
        For XLI_COLUNA = 0 To GRID_IDFORNCLI
        
            If (XLI_COLUNA = GRID_CODIGOCR) Then
                XLO_ARRAYSOCIO(XLI_LINHA, GRID_CODIGOCR) = Trim(adoSocios.Recordset("IDCR") & "")
            ElseIf (XLI_COLUNA = GRID_IDFORNCLI) Then
                XLO_ARRAYSOCIO(XLI_LINHA, GRID_IDFORNCLI) = Trim(adoSocios.Recordset("IDFORNCLI") & "")
            ElseIf (XLI_COLUNA = GRID_CODESTRUTURADO) Then
                XLO_ARRAYSOCIO(XLI_LINHA, GRID_CODESTRUTURADO) = CStr(adoSocios.Recordset("CODESTRUTURADO"))
            ElseIf (XLI_COLUNA = GRID_CR) Then
                XLO_ARRAYSOCIO(XLI_LINHA, GRID_CR) = Trim(adoSocios.Recordset("DESCRICAOCR") & "")
            ElseIf (XLI_COLUNA = GRID_LIQUIDO) Then
                XLO_ARRAYSOCIO(XLI_LINHA, GRID_LIQUIDO) = CDbl(adoSocios.Recordset("LIQUIDO"))
            ElseIf (XLI_COLUNA = GRID_SELECIONAR) Then
                XLO_ARRAYSOCIO(XLI_LINHA, GRID_SELECIONAR) = 0
            End If
        Next
        adoSocios.Recordset.MoveNext
    Wend
    adoSocios.Recordset.Close
                
End Function

Private Sub CboContaCorrente_Click(Area As Integer)
    If cboContaCorrente.Text <> "" Then
        adoContaCorrente.Recordset.Bookmark = cboContaCorrente.SelectedItem
        TxtContaCorrente.Text = cboContaCorrente.BoundText
    End If
End Sub

Private Sub CboContaCorrenteSocio_Click(Area As Integer)
    If CboContaCorrenteSocio.Text <> "" Then
        adoContaCorrenteSocio.Recordset.Bookmark = CboContaCorrenteSocio.SelectedItem
        txtContaCorrenteSocio.Text = CboContaCorrenteSocio.BoundText
    End If
End Sub

Private Sub CboContaContabilCusto_Click(Area As Integer)
    If CboContaContabilCusto.Text <> "" Then
        adoContaContabilCusto.Recordset.Bookmark = CboContaContabilCusto.SelectedItem
        If adoContaContabilCusto.Recordset.Fields("plco_tx_tipo") <> "A" Then
            MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboContaContabilCusto.BoundText = MskContaContabilCusto.Text
            CboContaContabilCusto.SetFocus
            Exit Sub
        End If
        MskContaContabilCusto.Text = CboContaContabilCusto.BoundText
    End If
End Sub

Private Sub CboContaContabilDespesa_Click(Area As Integer)
    If CboContaContabilDespesa.Text <> "" Then
        adoContaContabilDespesa.Recordset.Bookmark = CboContaContabilDespesa.SelectedItem
        If adoContaContabilDespesa.Recordset.Fields("plco_tx_tipo") <> "A" Then
            MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboContaContabilDespesa.BoundText = MskContaContabilDespesa.Text
            CboContaContabilDespesa.SetFocus
            Exit Sub
        End If
        MskContaContabilDespesa.Text = CboContaContabilDespesa.BoundText
    End If
End Sub

Private Sub CboContaContabilCustoSocio_Click(Area As Integer)
    If CboContaContabilCustoSocio.Text <> "" Then
        adoContaContabilCustoSocio.Recordset.Bookmark = CboContaContabilCustoSocio.SelectedItem
        If adoContaContabilCustoSocio.Recordset.Fields("plco_tx_tipo") <> "A" Then
            MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboContaContabilCustoSocio.BoundText = MskContaContabilCustoSocio.Text
            CboContaContabilCustoSocio.SetFocus
            Exit Sub
        End If
        MskContaContabilCustoSocio.Text = CboContaContabilCustoSocio.BoundText
    End If
End Sub

Private Sub CboContaContabilDespesaSocio_Click(Area As Integer)
    If CboContaContabilDespesaSocio.Text <> "" Then
        adoContaContabilDespesaSocio.Recordset.Bookmark = CboContaContabilDespesaSocio.SelectedItem
        If adoContaContabilDespesaSocio.Recordset.Fields("plco_tx_tipo") <> "A" Then
            MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboContaContabilDespesaSocio.BoundText = MskContaContabilDespesaSocio.Text
            CboContaContabilDespesaSocio.SetFocus
            Exit Sub
        End If
        MskContaContabilDespesaSocio.Text = CboContaContabilDespesaSocio.BoundText
    End If
End Sub

Private Sub CboTipoDoc_Click(Area As Integer)
    If CboTipoDoc.Text <> "" Then
        adoTipoDoc.Recordset.Bookmark = CboTipoDoc.SelectedItem
        txtTipoDoc.Text = CboTipoDoc.BoundText
    End If
End Sub

Private Sub CboTipoDocSocio_Click(Area As Integer)
    If CboTipoDocSocio.Text <> "" Then
        adoTipoDocSocio.Recordset.Bookmark = CboTipoDocSocio.SelectedItem
        txtTipoDocSocio.Text = CboTipoDocSocio.BoundText
    End If
End Sub

Private Sub cmdGravar_Click()
    Dim XLI_FATURA As Long
    Dim XLI_IDNOTAFISCAL As Long
    Dim XLI_IDDUPLICATA As Long
    Dim XLO_RS As ADODB.Recordset
    Dim XLO_CR As ADODB.Recordset
    Dim XLD_VALOR As Double
    Dim XLI_COUNT As Integer
    Dim XLI_VERIFICARFUN As Boolean
    Dim XLI_VERIFICARSOCIO As Boolean

    'FUNCIONÁRIOS
    If Not TDBFuncionarios.EOF Then

        Screen.MousePointer = vbHourglass
        
        XLI_VERIFICARFUN = False

        TDBFuncionarios.MoveFirst
        
        For XLI_COUNT = 0 To (XLO_ARRAYFUN.UpperBound(1) - 1)   '-- exclui a linha de TOTAL
            If XLO_ARRAYFUN(XLI_COUNT, GRID_SELECIONAR) <> 0 Then
                XLD_VALOR = XLD_VALOR + XLO_ARRAYFUN(XLI_COUNT, GRID_LIQUIDO)
                XLI_VERIFICARFUN = True
            End If
        Next
        
        If XLI_VERIFICARFUN = True Then
            SubQOpenRecordset XLO_RS, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
            XLO_RS.AddNew
    
            XLI_FATURA = FunPegaGuardaUltimo("F")
            XLO_RS!nofi_dt_emissao = DtpEmissao.Value
            XLO_RS!nofi_tx_tipomov = "S"
            XLO_RS!nofi_tx_status = "C"
            XLO_RS!nofi_nr_documento = Format(FunPegaGuardaUltimo("D"), "A000000000")
            XLO_RS!focl_cd_forncli = 1842 'BANCO ITAU LEASING S
            XLO_RS!nofi_tx_serie = "U"
            XLO_RS!tido_cd_TipoDoc = CboTipoDoc.BoundText
            XLO_RS!nofi_dt_entrada = DateAdd("d", -1, DateAdd("m", 1, CDate("01/" & Format(dtpCompetencia.Value, "MM/YYYY"))))
            XLO_RS!nofi_tx_historico = "PG FOLHA MÊS " & Format$(dtpCompetencia.Value, "MM/YYYY")
            XLO_RS!nofi_vl_valor = XLD_VALOR
            XLO_RS!nofi_tx_distribuir = "S"
            XLO_RS!nofi_nr_fatura = XLI_FATURA
            XLO_RS!nofi_tx_tipofatura = "1"
            XLO_RS!empr_cd_empresa = PCodEmpresa
    
            XLO_RS.Update
            XLI_IDNOTAFISCAL = XLO_RS!nofi_cd_notafiscal
            XLO_RS.Close
            
            TDBFuncionarios.MoveLast
            
            'Faz a distribuição da folha
            TDBFuncionarios.MoveFirst
            For XLI_COUNT = 0 To (XLO_ARRAYFUN.UpperBound(1) - 1)   '-- exclui a linha de TOTAL
                If XLO_ARRAYFUN(XLI_COUNT, GRID_SELECIONAR) <> 0 Then
                
                    SubQOpenRecordset XLO_CR, "SELECT cere_tx_classe FROM CentroResultados WHERE cere_cd_Estruturado = '" & XLO_ARRAYFUN(XLI_COUNT, GRID_CODESTRUTURADO) & "' AND empr_cd_Empresa = " & CStr(PCodEmpresa) & "", Dinamico
                    
                    Conexao.Execute "INSERT INTO DISTRIBUICAO " & _
                            "(" & _
                            "    plco_cd_Conta, " & _
                            "    cere_cd_Pcr, " & _
                            "    nofi_cd_notafiscal, " & _
                            "    dist_vl_valor, " & _
                            "    dist_vl_GlosaDevolucao, " & _
                            "    iden_cd_Projeto " & _
                            ") " & _
                            "VALUES " & _
                            "( " & _
                            "    " & IIf(XLO_CR!cere_tx_classe = "R", adoContaContabilCusto.Recordset.Fields("plco_cd_Conta"), adoContaContabilDespesa.Recordset.Fields("plco_cd_Conta")) & ", " & _
                            "    " & XLO_ARRAYFUN(XLI_COUNT, GRID_CODIGOCR) & ", " & _
                            "    " & XLI_IDNOTAFISCAL & ", " & _
                            "    " & Replace(CDbl(XLO_ARRAYFUN(XLI_COUNT, GRID_LIQUIDO)), ",", ".") & ", " & _
                            "    0, " & _
                            "    NULL " & _
                            ")"
                End If
                TDBFuncionarios.MoveNext
            Next
        
            XLI_COUNT = 0
        
            SubQOpenRecordset XLO_RS, "SELECT * FROM Duplicatas WHERE dupl_cd_duplicata = -1", Dinamico
            XLO_RS.AddNew
    
            XLO_RS!dupl_nr_duplicata = "U"
            XLO_RS!dupl_dt_vencimento = DtpVencimento.Value
            XLO_RS!dupl_vl_GlosaDevolucao = 0
            XLO_RS!dupl_vl_valor = XLD_VALOR
            XLO_RS!dupl_tx_status = "C"
    
            TDBFuncionarios.MoveFirst
            If Right$(XLO_ARRAYFUN(XLI_COUNT, GRID_CR), 6) = "CHEQUE" Then
                XLO_RS!dupl_tx_tipopagrec = "1"
            Else
                XLO_RS!dupl_tx_tipopagrec = "4"
            End If
    
            XLO_RS!coco_cd_codigo = cboContaCorrente.BoundText
            XLO_RS!bafo_cd_codigo = Null
            XLO_RS!dupl_tx_debcred = "D"
            XLO_RS!dupl_nr_fatura = XLI_FATURA
    
            XLO_RS.Update
            XLI_IDDUPLICATA = XLO_RS!dupl_cd_Duplicata
            XLO_RS.Close
    
        Else
            Screen.MousePointer = Default
            MsgBox "Nenhuma folha de pagamento de funcionários selecionada.", vbInformation
        End If

    'SÓCIOS
    If Not TDBSocios.EOF Then
        XLI_VERIFICARSOCIO = False
        TDBSocios.MoveFirst
        For XLI_COUNT = 0 To (XLO_ARRAYSOCIO.UpperBound(1) - 1)     '-- exclui a linha de TOTAL
            If XLO_ARRAYSOCIO(XLI_COUNT, GRID_SELECIONAR) <> 0 Then
                XLI_VERIFICARSOCIO = True
                SubQOpenRecordset XLO_CR, "SELECT cere_tx_classe FROM CentroResultados WHERE cere_cd_Estruturado = '" & XLO_ARRAYSOCIO(XLI_COUNT, GRID_CODESTRUTURADO) & "' AND empr_cd_Empresa = " & CStr(PCodEmpresa) & "", Dinamico
                SubQOpenRecordset XLO_RS, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
                XLO_RS.AddNew
    
                XLD_VALOR = XLO_ARRAYSOCIO(XLI_COUNT, GRID_LIQUIDO)
                XLI_FATURA = FunPegaGuardaUltimo("F")
    
                XLO_RS!nofi_dt_emissao = DtpEmissaoSocio.Value
                XLO_RS!nofi_tx_tipomov = "S"
                XLO_RS!nofi_tx_status = "C"
                XLO_RS!nofi_nr_documento = Format(FunPegaGuardaUltimo("D"), "A000000000")
                XLO_RS!focl_cd_forncli = XLO_ARRAYSOCIO(XLI_COUNT, GRID_IDFORNCLI)
                XLO_RS!nofi_tx_serie = "U"
                XLO_RS!tido_cd_TipoDoc = CboTipoDocSocio.BoundText
                XLO_RS!nofi_dt_entrada = DateAdd("d", -1, DateAdd("m", 1, CDate("01/" & Format(dtpCompetencia.Value, "MM/YYYY"))))
                XLO_RS!nofi_tx_historico = "PG PRO-LABORE MÊS " & Format$(dtpCompetencia.Value, "MM/YYYY")
                XLO_RS!nofi_vl_valor = XLD_VALOR
                XLO_RS!nofi_tx_distribuir = "S"
                XLO_RS!nofi_nr_fatura = XLI_FATURA
                XLO_RS!nofi_tx_tipofatura = "1"
                XLO_RS!empr_cd_empresa = PCodEmpresa
    
                XLO_RS.Update
                XLI_IDNOTAFISCAL = XLO_RS!nofi_cd_notafiscal
                XLO_RS.Close
    
                Conexao.Execute "INSERT INTO DISTRIBUICAO " & _
                         "(" & _
                         "    plco_cd_Conta, " & _
                         "    cere_cd_Pcr, " & _
                         "    nofi_cd_notafiscal, " & _
                         "    dist_vl_valor, " & _
                         "    dist_vl_GlosaDevolucao, " & _
                         "    iden_cd_Projeto " & _
                         ") " & _
                         "VALUES " & _
                         "( " & _
                         "    " & IIf(XLO_CR!cere_tx_classe = "R", adoContaContabilCustoSocio.Recordset.Fields("plco_cd_Conta"), adoContaContabilDespesaSocio.Recordset.Fields("plco_cd_Conta")) & ", " & _
                         "    " & XLO_ARRAYSOCIO(XLI_COUNT, GRID_CODIGOCR) & ", " & _
                         "    " & XLI_IDNOTAFISCAL & ", " & _
                         "    " & Replace(XLD_VALOR, ",", ".") & ", " & _
                         "    0, " & _
                         "    NULL " & _
                         ")"
    
                SubQOpenRecordset XLO_RS, "SELECT * FROM Duplicatas WHERE dupl_cd_duplicata = -1", Dinamico
                XLO_RS.AddNew
    
                XLO_RS!dupl_nr_duplicata = "U"
                XLO_RS!dupl_dt_vencimento = DtpVencimentoSocio.Value
                XLO_RS!dupl_vl_GlosaDevolucao = 0
                XLO_RS!dupl_vl_valor = XLD_VALO
                XLO_RS!dupl_tx_status = "S"
    
                If Right$(XLO_ARRAYSOCIO(XLI_COUNT, GRID_CR), 6) = "CHEQUE" Then
                   XLO_RS!dupl_tx_tipopagrec = "1"
                Else
                   XLO_RS!dupl_tx_tipopagrec = "4"
                End If
    
                XLO_RS!coco_cd_codigo = CboTipoDocSocio.BoundText
                XLO_RS!bafo_cd_codigo = Null
                XLO_RS!dupl_tx_debcred = "D"
                XLO_RS!dupl_nr_fatura = XLI_FATURA
    
                XLO_RS.Update
                XLI_IDDUPLICATA = XLO_RS!dupl_cd_Duplicata
                XLO_RS.Close
            End If
            TDBSocios.MoveNext
        Next
        
        If XLI_VERIFICARSOCIO = False Then
            Screen.MousePointer = Default
            MsgBox "Nenhuma folha de pagamento de sócios selecionada.", vbInformation
        End If
    End If
    
    If XLI_VERIFICARFUN = True Or XLI_VERIFICARSOCIO = True Then
        'Armazena o plano de contas selecionado pelo usuário na tabela Empresas
        SubQOpenRecordset XLO_RS, "SELECT plco_cd_ContaCusto_Fun, plco_cd_ContaDespesa_Fun, plco_cd_ContaCusto_Socio, plco_cd_ContaDespesa_Socio FROM Empresas WHERE empr_cd_empresa =" & PCodEmpresa, Estatico
        
        adoContaContabilCusto.Recordset.Bookmark = CboContaContabilCusto.SelectedItem
        adoContaContabilDespesa.Recordset.Bookmark = CboContaContabilDespesa.SelectedItem
        adoContaContabilCustoSocio.Recordset.Bookmark = CboContaContabilCustoSocio.SelectedItem
        adoContaContabilDespesaSocio.Recordset.Bookmark = CboContaContabilDespesaSocio.SelectedItem
        
        XLI_SQL = "UPDATE Empresas SET " & _
                  " plco_cd_ContaCusto_Fun = " & adoContaContabilCusto.Recordset.Fields("plco_cd_conta") & _
                  ", plco_cd_ContaDespesa_Fun = " & adoContaContabilDespesa.Recordset.Fields("plco_cd_conta") & _
                  ", plco_cd_ContaCusto_Socio = " & adoContaContabilCustoSocio.Recordset.Fields("plco_cd_conta") & _
                  ", plco_cd_ContaDespesa_Socio = " & adoContaContabilDespesaSocio.Recordset.Fields("plco_cd_conta") & _
                  " WHERE empr_cd_empresa = " & PCodEmpresa & ""
  
        Conexao.Execute XLI_SQL
    
'        XLO_RS!plco_cd_ContaCusto_Fun = adoContaContabilCusto.Recordset.Fields("plco_cd_conta")
'        XLO_RS!plco_cd_ContaDespesa_Fun = adoContaContabilDespesa.Recordset.Fields("plco_cd_conta")
'        XLO_RS!plco_cd_ContaCusto_Socio = adoContaContabilCustoSocio.Recordset.Fields("plco_cd_conta")
'        XLO_RS!plco_cd_ContaDespesa_Socio = adoContaContabilDespesaSocio.Recordset.Fields("plco_cd_conta")
'        XLO_RS.Update

        'Armazena a conta corrente selecionada pelo usuário na tabela Empresas
        SubQOpenRecordset XLO_RS, "SELECT coco_cd_codigo_Fun, coco_cd_codigo_Socio FROM Empresas WHERE empr_cd_Empresa = " & CStr(PCodEmpresa) & "", Dinamico
        XLO_RS!coco_cd_codigo_Fun = cboContaCorrente.BoundText
        XLO_RS!coco_cd_codigo_Socio = CboContaCorrenteSocio.BoundText
        XLO_RS.Update
        
        Screen.MousePointer = Default
        MsgBox "A operação foi realizada com sucesso.", vbInformation
    End If
    
    Else
        Screen.MousePointer = Default
        MsgBox "Não há registros a serem gravados. Tente importar dados novamente.", vbInformation
    End If
End Sub

Private Sub cmdImportarDados_Click()
    subCarregaDadosNV adoLiquidoFolha, "", "", "", "EXEC sp_sel_liquidoFolhaPagamento @resultado = 1, @empresa = " & CStr(PCodEmpresa) & ", @competencia = " & FunNuloData(CDate("01/" & Format(dtpCompetencia.Value, "MM/yyyy")), "Sql Server")
    
    XLO_ARRAYFUN.ReDim 0, 0, 0, 5
    XLO_ARRAYFUN.Clear
    XLO_ARRAYSOCIO.ReDim 0, 0, 0, 5
    XLO_ARRAYSOCIO.Clear
    TDBFuncionarios.Array = XLO_ARRAYFUN
    TDBSocios.Array = XLO_ARRAYSOCIO
    LerBancoDados
    TDBFuncionarios.ReBind
    TDBSocios.ReBind
    
End Sub

Private Sub CmdLimparCContabilCusto_Click()
    CboContaContabilCusto.BoundText = 0
    CboContaContabilCusto.Text = ""
    MskContaContabilCusto.Text = ""
End Sub

Private Sub CmdLimparCContabilDespesa_Click()
    CboContaContabilDespesa.BoundText = 0
    CboContaContabilDespesa.Text = ""
    MskContaContabilDespesa.Text = ""
End Sub

Private Sub CmdLimparContaCorrente_Click()
    cboContaCorrente.BoundText = 0
    cboContaCorrente.Text = ""
    TxtContaCorrente.Text = ""
End Sub

Private Sub CmdLimparContaCorrenteSocio_Click()
    CboContaCorrenteSocio.BoundText = 0
    CboContaCorrenteSocio.Text = ""
    txtContaCorrenteSocio.Text = ""
End Sub

Private Sub CmdLimparCContabilCustoSocio_Click()
    CboContaContabilCustoSocio.BoundText = 0
    CboContaContabilCustoSocio.Text = ""
    MskContaContabilCustoSocio.Text = ""
End Sub

Private Sub CmdLimparCContabilDespesaSocio_Click()
    CboContaContabilDespesaSocio.BoundText = 0
    CboContaContabilDespesaSocio.Text = ""
    MskContaContabilDespesaSocio.Text = ""
End Sub

Private Sub CmdLimparHistorico_Click()
    TxtHistorico.Text = ""
End Sub

Private Sub CmdLimparHistoricoSocio_Click()
    txtHistoricoSocio.Text = ""
End Sub

Private Sub CmdLimparTipoDoc_Click()
    CboTipoDoc.BoundText = 0
    CboTipoDoc.Text = ""
    txtTipoDoc.Text = ""
End Sub

Private Sub CmdLimparTipoDocSocio_Click()
    CboTipoDocSocio.BoundText = 0
    CboTipoDocSocio.Text = ""
    txtTipoDocSocio.Text = ""
End Sub

Private Sub CmdSair_Click()
    Unload Me
End Sub

Private Sub Form_Load()

    Dim PlcoFun_Socio As Object
    Dim CocoFun As Object
    Dim CocoSocio As Object
    
    dtpCompetencia.Value = Format$(DateAdd("M", -1, Now), "DD/MM/YYYY")
    
    DtpEmissao.Value = Format$(Now, "DD/MM/YYYY")
    DtpEmissaoSocio.Value = Format$(Now, "DD/MM/YYYY")
    
    DtpVencimento.Value = Format$(Now, "DD/MM/YYYY")
    DtpVencimentoSocio.Value = Format$(Now, "DD/MM/YYYY")

    'Tipo de Documento
    subConectarControleDadosNV adoTipoDoc, "SELECT * FROM Tipodocumentos WHERE (tido_tx_sigla IS NULL or tido_tx_sigla='RA' or tido_tx_sigla='NF' or tido_tx_sigla='NFCF' or tido_tx_sigla='NFF' or tido_tx_sigla='NFS'  or tido_tx_sigla='NFFS') and tido_bl_ativo = 1  ORDER BY tido_tx_descricao", Estatico
    txtTipoDoc.Text = 124
    txtTipoDoc_LostFocus
    
    'Tipo de DocumentoSocio
    subConectarControleDadosNV adoTipoDocSocio, "SELECT * FROM Tipodocumentos WHERE (tido_tx_sigla IS NULL or tido_tx_sigla='RA' or tido_tx_sigla='NF' or tido_tx_sigla='NFCF' or tido_tx_sigla='NFF' or tido_tx_sigla='NFS'  or tido_tx_sigla='NFFS') and tido_bl_ativo = 1  ORDER BY tido_tx_descricao", Estatico
    txtTipoDocSocio.Text = 109
    txtTipoDocSocio_LostFocus
    
    'Historico
    TxtHistorico.Text = "PG FOLHA MÊS " & Format$(dtpCompetencia.Value, "MM/YYYY")
    
    'HistoricoSocio
    txtHistoricoSocio.Text = "PG PRO-LABORE MÊS " & Format$(dtpCompetencia.Value, "MM/YYYY")
    
    'Conta Contabil
    subConectarControleDadosNV adoContaContabilCusto, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' and (plco_tx_recdesp= 'D' or plco_tx_recdesp= 'G') AND plco_tx_status = 'A' ORDER BY plco_tx_desccontabil", Estatico
    subConectarControleDadosNV adoContaContabilDespesa, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' and (plco_tx_recdesp= 'D' or plco_tx_recdesp= 'G') AND plco_tx_status = 'A' ORDER BY plco_tx_desccontabil", Estatico
    
    'Conta ContabilSocio
    subConectarControleDadosNV adoContaContabilCustoSocio, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' and (plco_tx_recdesp= 'D' or plco_tx_recdesp= 'G') AND plco_tx_status = 'A' ORDER BY plco_tx_desccontabil", Estatico
    subConectarControleDadosNV adoContaContabilDespesaSocio, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' and (plco_tx_recdesp= 'D' or plco_tx_recdesp= 'G') AND plco_tx_status = 'A' ORDER BY plco_tx_desccontabil", Estatico
    
    SubQOpenRecordset PlcoFun_Socio, "SELECT plco_cd_ContaCusto_Fun, plco_cd_ContaDespesa_Fun, plco_cd_ContaCusto_Socio, plco_cd_ContaDespesa_Socio FROM Empresas WHERE empr_cd_empresa =" & PCodEmpresa, Estatico
    
    If Not (PlcoFun_Socio.EOF And PlcoFun_Socio.BOF) Then
        If Not IsNull(PlcoFun_Socio!plco_cd_ContaCusto_Fun) Then
            adoContaContabilCusto.Recordset.Filter = "plco_cd_Conta = " + PlcoFun_Socio!plco_cd_ContaCusto_Fun
            MskContaContabilCusto.Text = adoContaContabilCusto.Recordset.Fields("plco_cd_CodReduzido")
        Else
            MskContaContabilCusto.Text = ""
        End If
        
        If Not IsNull(PlcoFun_Socio!plco_cd_ContaDespesa_Fun) Then
            adoContaContabilDespesa.Recordset.Filter = "plco_cd_Conta = " + PlcoFun_Socio!plco_cd_ContaDespesa_Fun
            MskContaContabilDespesa.Text = adoContaContabilDespesa.Recordset.Fields("plco_cd_CodReduzido")
        Else
            MskContaContabilDespesa.Text = ""
        End If
        
        If Not IsNull(PlcoFun_Socio!plco_cd_ContaCusto_Socio) Then
            adoContaContabilCustoSocio.Recordset.Filter = "plco_cd_Conta = " + PlcoFun_Socio!plco_cd_ContaCusto_Socio
            MskContaContabilCustoSocio.Text = adoContaContabilCustoSocio.Recordset.Fields("plco_cd_CodReduzido")
        Else
            MskContaContabilCustoSocio.Text = ""
        End If
        
        If Not IsNull(PlcoFun_Socio!plco_cd_ContaDespesa_Socio) Then
            adoContaContabilDespesaSocio.Recordset.Filter = "plco_cd_Conta = " + PlcoFun_Socio!plco_cd_ContaDespesa_Socio
            MskContaContabilDespesaSocio.Text = adoContaContabilDespesaSocio.Recordset.Fields("plco_cd_CodReduzido")
        Else
            MskContaContabilDespesaSocio.Text = ""
        End If
        
        MskContaContabilCusto_LostFocus
        MskContaContabilDespesa_LostFocus
        MskContaContabilCustoSocio_LostFocus
        MskContaContabilDespesaSocio_LostFocus
    End If
    
    'Conta Corrente
    subConectarControleDadosNV adoContaCorrente, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " AND coco_tx_status = 'A' ORDER BY coco_tx_Descricao", Estatico
    SubQOpenRecordset CocoFun, "SELECT coco_cd_codigo_Fun FROM Empresas WHERE empr_cd_empresa =" & PCodEmpresa, Estatico
    
    If Not (CocoFun.EOF And CocoFun.BOF) Then
        If Not IsNull(CocoFun!coco_cd_codigo_Fun) Then
            TxtContaCorrente.Text = CocoFun!coco_cd_codigo_Fun
        Else
            TxtContaCorrente.Text = ""
        End If
            txtContaCorrente_LostFocus
    End If
    
    'Conta CorrenteSocio
    subConectarControleDadosNV adoContaCorrenteSocio, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " AND coco_tx_status = 'A' ORDER BY coco_tx_Descricao", Estatico
    SubQOpenRecordset CocoSocio, "SELECT coco_cd_codigo_Socio FROM Empresas WHERE empr_cd_empresa =" & PCodEmpresa, Estatico
    
    If Not (CocoSocio.EOF And CocoSocio.BOF) Then
        If Not IsNull(CocoSocio!coco_cd_codigo_Socio) Then
            txtContaCorrenteSocio.Text = CocoSocio!coco_cd_codigo_Socio
        Else
            txtContaCorrenteSocio.Text = ""
        End If
            txtContaCorrenteSocio_LostFocus
    End If
End Sub

Private Sub txtTipoDoc_GotFocus()
    Call subSelecionaTXT(txtTipoDoc)
End Sub

Private Sub txtTipoDoc_LostFocus()
    If txtTipoDoc.Text <> "" Then
        CboTipoDoc.BoundText = txtTipoDoc.Text
        adoTipoDoc.Recordset.Bookmark = CboTipoDoc.SelectedItem
        If CboTipoDoc.Text = "" Then
            MsgBox "Não existe Tipo de Documento com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtTipoDoc.SetFocus
        End If
    End If
End Sub

Private Sub txtTipoDocSocio_GotFocus()
    Call subSelecionaTXT(txtTipoDocSocio)
End Sub

Private Sub txtTipoDocSocio_LostFocus()
    If txtTipoDocSocio.Text <> "" Then
        CboTipoDocSocio.BoundText = txtTipoDocSocio.Text
        adoTipoDocSocio.Recordset.Bookmark = CboTipoDocSocio.SelectedItem
        If CboTipoDocSocio.Text = "" Then
            MsgBox "Não existe Tipo de Documento com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtTipoDocSocio.SetFocus
        End If
    End If
End Sub

Private Sub MskContaContabilCusto_GotFocus()
    Call subSelecionaMSK(MskContaContabilCusto)
End Sub

Private Sub MskContaContabilDespesa_GotFocus()
    Call subSelecionaMSK(MskContaContabilDespesa)
End Sub

Private Sub MskContaContabilCusto_LostFocus()
    If MskContaContabilCusto.Text <> "" Then
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            MskContaContabilCusto.Text = Format(MskContaContabilCusto.Text, XGT_MSKCODREDUZIDO)
        End If
        CboContaContabilCusto.BoundText = MskContaContabilCusto.Text
        adoContaContabilCusto.Recordset.Bookmark = CboContaContabilCusto.SelectedItem
        If CboContaContabilCusto.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            MskContaContabilCusto.SetFocus
        End If
    
    End If
End Sub

Private Sub MskContaContabilDespesa_LostFocus()
    If MskContaContabilDespesa.Text <> "" Then
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            MskContaContabilDespesa.Text = Format(MskContaContabilDespesa.Text, XGT_MSKCODREDUZIDO)
        End If
        CboContaContabilDespesa.BoundText = MskContaContabilDespesa.Text
        adoContaContabilDespesa.Recordset.Bookmark = CboContaContabilDespesa.SelectedItem
        If CboContaContabilDespesa.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            MskContaContabilDespesa.SetFocus
        End If
    End If
End Sub

Private Sub MskContaContabilCustoSocio_GotFocus()
    Call subSelecionaMSK(MskContaContabilCustoSocio)
End Sub

Private Sub MskContaContabilDespesaSocio_GotFocus()
    Call subSelecionaMSK(MskContaContabilDespesaSocio)
End Sub

Private Sub MskContaContabilCustoSocio_LostFocus()
    If MskContaContabilCustoSocio.Text <> "" Then
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            MskContaContabilCustoSocio.Text = Format(MskContaContabilCustoSocio.Text, XGT_MSKCODREDUZIDO)
        End If
        CboContaContabilCustoSocio.BoundText = MskContaContabilCustoSocio.Text
        adoContaContabilCustoSocio.Recordset.Bookmark = CboContaContabilCustoSocio.SelectedItem
        If CboContaContabilCustoSocio.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            MskContaContabilCustoSocio.SetFocus
        End If
    
    End If
End Sub

Private Sub MskContaContabilDespesaSocio_LostFocus()
    If MskContaContabilDespesaSocio.Text <> "" Then
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            MskContaContabilDespesaSocio.Text = Format(MskContaContabilDespesaSocio.Text, XGT_MSKCODREDUZIDO)
        End If
        CboContaContabilDespesaSocio.BoundText = MskContaContabilDespesaSocio.Text
        adoContaContabilDespesaSocio.Recordset.Bookmark = CboContaContabilDespesaSocio.SelectedItem
        If CboContaContabilCustoSocio.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            MskContaContabilDespesaSocio.SetFocus
        End If
    
    End If
End Sub

Private Sub txtContaCorrente_GotFocus()
    Call subSelecionaTXT(TxtContaCorrente)
End Sub

Private Sub txtContaCorrente_LostFocus()
    If TxtContaCorrente.Text <> "" Then
        cboContaCorrente.BoundText = TxtContaCorrente.Text
        adoContaCorrente.Recordset.Bookmark = cboContaCorrente.SelectedItem
        If cboContaCorrente.Text = "" Then
            MsgBox "Não existe banco cadastrado com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            TxtContaCorrente.SetFocus
        End If
    End If
End Sub

Private Sub txtContaCorrenteSocio_GotFocus()
    Call subSelecionaTXT(txtContaCorrenteSocio)
End Sub

Private Sub txtContaCorrenteSocio_LostFocus()
    If txtContaCorrenteSocio.Text <> "" Then
        CboContaCorrenteSocio.BoundText = txtContaCorrenteSocio.Text
        adoContaCorrenteSocio.Recordset.Bookmark = CboContaCorrenteSocio.SelectedItem
        If CboContaCorrenteSocio.Text = "" Then
            MsgBox "Não existe banco cadastrado com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtContaCorrenteSocio.SetFocus
        End If
    End If
End Sub
