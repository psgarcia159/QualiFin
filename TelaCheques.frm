VERSION 5.00
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form TelaCheques 
   Caption         =   "Relação de Pagamentos Pendentes"
   ClientHeight    =   4665
   ClientLeft      =   1155
   ClientTop       =   780
   ClientWidth     =   9030
   Icon            =   "TelaCheques.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   4665
   ScaleWidth      =   9030
   WindowState     =   2  'Maximized
   Begin MSAdodcLib.Adodc DatBanco 
      Height          =   375
      Left            =   10440
      Top             =   600
      Visible         =   0   'False
      Width           =   1935
      _ExtentX        =   3413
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
   Begin Threed.SSPanel PanVerso 
      Height          =   2520
      Left            =   480
      TabIndex        =   33
      Top             =   5280
      Visible         =   0   'False
      Width           =   7155
      _Version        =   65536
      _ExtentX        =   12621
      _ExtentY        =   4445
      _StockProps     =   15
      Caption         =   "Impressão de Versos"
      ForeColor       =   12582912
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
      BevelInner      =   1
      Alignment       =   0
      Begin VB.Frame FraImpressoraVerso 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Impressora"
         Height          =   420
         Left            =   855
         TabIndex        =   65
         Top             =   1935
         Visible         =   0   'False
         Width           =   3750
         Begin VB.OptionButton OptMatricialVerso 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Matricial"
            Height          =   195
            Left            =   945
            TabIndex        =   67
            Top             =   180
            Value           =   -1  'True
            Width           =   960
         End
         Begin VB.OptionButton OptJatodeTintaVerso 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Jato de Tinta"
            Height          =   195
            Left            =   2250
            TabIndex        =   66
            Top             =   180
            Width           =   1230
         End
      End
      Begin VB.TextBox TxtCCorrente2 
         Height          =   330
         Left            =   870
         MaxLength       =   4
         TabIndex        =   36
         Top             =   1530
         Width           =   450
      End
      Begin VB.Frame FraNumCheque 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Nº do Cheque"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   1200
         TabIndex        =   41
         Top             =   555
         Width           =   4935
         Begin VB.TextBox TxtFim 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   3120
            TabIndex        =   35
            Top             =   300
            Width           =   825
         End
         Begin VB.TextBox TxtInicio 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   1440
            TabIndex        =   34
            Top             =   300
            Width           =   825
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Caption         =   "De:"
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
            Left            =   1005
            TabIndex        =   43
            Top             =   315
            Width           =   390
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H00E0E0E0&
            Caption         =   "Até:"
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
            Left            =   2715
            TabIndex        =   42
            Top             =   315
            Width           =   375
         End
      End
      Begin VB.CommandButton CmdImprimeVerso 
         Caption         =   "I&mprimir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   4725
         TabIndex        =   38
         Top             =   2040
         Width           =   1110
      End
      Begin VB.CommandButton CmdRetornaVerso 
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
         Height          =   345
         Left            =   5895
         TabIndex        =   39
         Top             =   2010
         Width           =   1110
      End
      Begin MSDataListLib.DataCombo CboCCorrente 
         Bindings        =   "TelaCheques.frx":0442
         Height          =   330
         Left            =   1350
         TabIndex        =   37
         Top             =   1530
         Width           =   5655
         _ExtentX        =   9975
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
      Begin VB.Label LblStatus 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Banco:"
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
         Left            =   195
         TabIndex        =   40
         Top             =   1575
         Width           =   660
      End
   End
   Begin Threed.SSPanel PanBordero 
      Height          =   1500
      Left            =   1080
      TabIndex        =   47
      Top             =   8280
      Visible         =   0   'False
      Width           =   7350
      _Version        =   65536
      _ExtentX        =   12965
      _ExtentY        =   2646
      _StockProps     =   15
      Caption         =   "Borderô"
      ForeColor       =   12582912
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
      BevelInner      =   1
      Alignment       =   0
      Begin VB.CommandButton CmdEfetivar 
         Caption         =   "&Efetivar"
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
         Left            =   3900
         TabIndex        =   53
         Top             =   1050
         Width           =   1065
      End
      Begin VB.CommandButton CmdImpBordero 
         Caption         =   "I&mprimir"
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
         Left            =   5025
         TabIndex        =   49
         Top             =   1050
         Width           =   1065
      End
      Begin VB.CommandButton CmdRetBordero 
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
         Height          =   315
         Left            =   6150
         TabIndex        =   48
         Top             =   1050
         Width           =   1065
      End
      Begin MSDataListLib.DataCombo CboCCBordero 
         Bindings        =   "TelaCheques.frx":0459
         Height          =   330
         Left            =   1485
         TabIndex        =   50
         Top             =   555
         Width           =   5745
         _ExtentX        =   10134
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
      Begin VB.Label LblCCBordero 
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
         Height          =   270
         Left            =   120
         TabIndex        =   51
         Top             =   585
         Width           =   1365
      End
   End
   Begin Threed.SSPanel PanCheque 
      Height          =   3120
      Left            =   4320
      TabIndex        =   25
      Top             =   5040
      Visible         =   0   'False
      Width           =   7350
      _Version        =   65536
      _ExtentX        =   12965
      _ExtentY        =   5503
      _StockProps     =   15
      Caption         =   "Impressão de Cheque"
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
      Begin VB.TextBox TxtCCorrente 
         Height          =   330
         Left            =   1485
         MaxLength       =   4
         TabIndex        =   18
         Top             =   1170
         Width           =   450
      End
      Begin VB.TextBox TxtCodBanco 
         Height          =   315
         Left            =   1485
         MaxLength       =   4
         TabIndex        =   20
         Top             =   1545
         Width           =   450
      End
      Begin MSAdodcLib.Adodc Datnominal 
         Height          =   330
         Left            =   3315
         Top             =   1545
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
         Caption         =   "Datnominal"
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
      Begin VB.TextBox TxtCidade 
         Height          =   300
         Left            =   1485
         MaxLength       =   30
         TabIndex        =   17
         Top             =   840
         Width           =   2355
      End
      Begin VB.TextBox TxtNroCheque 
         Height          =   300
         Left            =   1485
         MaxLength       =   7
         TabIndex        =   16
         Top             =   510
         Width           =   945
      End
      Begin VB.TextBox TxtVerso 
         Enabled         =   0   'False
         Height          =   660
         Left            =   1485
         MaxLength       =   260
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   22
         Top             =   1920
         Width           =   5730
      End
      Begin VB.CommandButton CmdRetornar 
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
         Height          =   345
         Left            =   6105
         TabIndex        =   24
         Top             =   2640
         Width           =   1110
      End
      Begin MSDataListLib.DataCombo CboNominal 
         Bindings        =   "TelaCheques.frx":0470
         Height          =   315
         Left            =   1960
         TabIndex        =   21
         Top             =   1545
         Width           =   5280
         _ExtentX        =   9313
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         ListField       =   "banc_tx_descricao"
         BoundColumn     =   "banc_cd_codigo"
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo CboCCorrente2 
         Bindings        =   "TelaCheques.frx":0489
         Height          =   330
         Left            =   1960
         TabIndex        =   19
         Top             =   1170
         Width           =   5280
         _ExtentX        =   9313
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
      Begin MSComCtl2.DTPicker DtpEmissao 
         Height          =   315
         Left            =   3900
         TabIndex        =   44
         Top             =   480
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   556
         _Version        =   393216
         DateIsNull      =   -1  'True
         Format          =   154075137
         CurrentDate     =   37460
      End
      Begin VB.Frame FraImpressora 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Impressora"
         Height          =   420
         Left            =   180
         TabIndex        =   62
         Top             =   2565
         Visible         =   0   'False
         Width           =   4515
         Begin VB.OptionButton OptImpreCheque 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Impressora de Cheque"
            Height          =   195
            Left            =   2450
            TabIndex        =   68
            Top             =   180
            Width           =   1950
         End
         Begin VB.OptionButton OptJatodeTinta 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Jato de Tinta"
            Height          =   195
            Left            =   1100
            TabIndex        =   64
            Top             =   180
            Width           =   1230
         End
         Begin VB.OptionButton OptMatricial 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Matricial"
            Height          =   195
            Left            =   100
            TabIndex        =   63
            Top             =   180
            Value           =   -1  'True
            Width           =   960
         End
      End
      Begin VB.CommandButton CmdImpCheque 
         Caption         =   "I&mprimir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   4920
         TabIndex        =   23
         Top             =   2640
         Width           =   1110
      End
      Begin VB.Label LblVlCons2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "999.999,99"
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   6255
         TabIndex        =   46
         Top             =   495
         Visible         =   0   'False
         Width           =   945
      End
      Begin VB.Label LblVlCons 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5520
         TabIndex        =   45
         Top             =   510
         Visible         =   0   'False
         Width           =   705
      End
      Begin VB.Label LblEmissao 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3105
         TabIndex        =   32
         Top             =   525
         Width           =   765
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
         Height          =   270
         Left            =   120
         TabIndex        =   31
         Top             =   1200
         Width           =   1365
      End
      Begin VB.Label LblNominal 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Nominal:"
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
         Left            =   240
         TabIndex        =   29
         Top             =   1560
         Width           =   1155
      End
      Begin VB.Label LblCidade 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Cidade:"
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
         Left            =   720
         TabIndex        =   28
         Top             =   870
         Width           =   735
      End
      Begin VB.Label LblNroCheque 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Nº do Cheque:"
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
         Left            =   150
         TabIndex        =   27
         Top             =   525
         Width           =   1320
      End
      Begin VB.Label LblVerso 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Verso:"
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
         Height          =   285
         Left            =   120
         TabIndex        =   26
         Top             =   1920
         Width           =   1305
      End
   End
   Begin VB.Frame SSFrame1 
      Caption         =   "Período de Vencimento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1515
      Left            =   45
      TabIndex        =   56
      Top             =   0
      Width           =   10125
      Begin VB.TextBox txtBanco 
         Height          =   330
         Left            =   1200
         MaxLength       =   4
         TabIndex        =   72
         Top             =   1020
         Width           =   550
      End
      Begin VB.CheckBox ChkPrevisto 
         Caption         =   "Incluir Previstos"
         Height          =   195
         Left            =   5040
         TabIndex        =   4
         Top             =   300
         Width           =   1470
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
         Height          =   315
         Left            =   8760
         TabIndex        =   3
         Top             =   1020
         Width           =   1185
      End
      Begin MSComCtl2.DTPicker DtpData 
         Height          =   315
         Left            =   1230
         TabIndex        =   0
         Top             =   240
         Width           =   1450
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yy"
         DateIsNull      =   -1  'True
         Format          =   154009601
         CurrentDate     =   37825.4625578704
      End
      Begin MSComCtl2.DTPicker DtpEmissao2 
         Height          =   315
         Left            =   7380
         TabIndex        =   5
         Top             =   225
         Visible         =   0   'False
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         DateIsNull      =   -1  'True
         Format          =   154009601
         CurrentDate     =   37460
      End
      Begin MSComCtl2.DTPicker DtpDataFim 
         Height          =   315
         Left            =   3330
         TabIndex        =   1
         Top             =   240
         Width           =   1450
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yy"
         DateIsNull      =   -1  'True
         Format          =   154009601
         CurrentDate     =   37825.4635648148
      End
      Begin MSAdodcLib.Adodc DatFornecedor 
         Height          =   330
         Left            =   3000
         Top             =   660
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
         Bindings        =   "TelaCheques.frx":04A0
         Height          =   315
         Left            =   1215
         TabIndex        =   2
         Top             =   630
         Width           =   7035
         _ExtentX        =   12409
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "focl_tx_RazaoSocial"
         BoundColumn     =   "focl_cd_forncli"
         Text            =   ""
      End
      Begin Threed.SSCommand CmdLimparForn 
         Height          =   315
         Left            =   8300
         TabIndex        =   60
         Top             =   630
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "TelaCheques.frx":04BC
         Picture         =   "TelaCheques.frx":04D8
      End
      Begin MSDataListLib.DataCombo cboBanco 
         Bindings        =   "TelaCheques.frx":05EA
         Height          =   330
         Left            =   1815
         TabIndex        =   69
         Top             =   1020
         Width           =   6440
         _ExtentX        =   11351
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
      Begin Threed.SSCommand cmdLimparBanco 
         Height          =   315
         Left            =   8300
         TabIndex        =   71
         Top             =   1015
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "TelaCheques.frx":0601
         Picture         =   "TelaCheques.frx":061D
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "C. Corrente:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   150
         TabIndex        =   70
         Top             =   1080
         Width           =   1020
      End
      Begin VB.Label LblNomeFantasia 
         Alignment       =   1  'Right Justify
         Caption         =   "Fornecedor:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   150
         TabIndex        =   61
         Top             =   690
         Width           =   1035
      End
      Begin VB.Label LblEmissao2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Emissão:"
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
         ForeColor       =   &H00400040&
         Height          =   195
         Index           =   2
         Left            =   6450
         TabIndex        =   59
         Top             =   285
         Visible         =   0   'False
         Width           =   915
      End
      Begin VB.Label LblPendentes 
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   1
         Left            =   2955
         TabIndex        =   58
         Top             =   285
         Width           =   465
      End
      Begin VB.Label LblPendentes 
         BackStyle       =   0  'Transparent
         Caption         =   "Início:"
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
         Index           =   2
         Left            =   660
         TabIndex        =   57
         Top             =   285
         Width           =   525
      End
   End
   Begin MSAdodcLib.Adodc DatConta 
      Height          =   330
      Left            =   10440
      Top             =   120
      Visible         =   0   'False
      Width           =   2010
      _ExtentX        =   3545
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
   Begin Threed.SSPanel PanBotoes 
      Height          =   690
      Left            =   45
      TabIndex        =   30
      Top             =   4320
      Width           =   8790
      _Version        =   65536
      _ExtentX        =   15505
      _ExtentY        =   1217
      _StockProps     =   15
      BackColor       =   12632256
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
      Begin VB.CommandButton CmdNominal 
         Caption         =   "&Nominal"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   165
         TabIndex        =   6
         Top             =   15
         Width           =   1500
      End
      Begin VB.CommandButton CmdVerso 
         Caption         =   "&Verso"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   1886
         TabIndex        =   7
         Top             =   15
         Width           =   1500
      End
      Begin VB.CommandButton CmdImpVerso 
         Caption         =   "Im&p. Verso"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   165
         TabIndex        =   11
         Top             =   360
         Width           =   1500
      End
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
         Height          =   300
         Left            =   3607
         TabIndex        =   13
         Top             =   360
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
         Height          =   300
         Left            =   5328
         TabIndex        =   14
         Top             =   360
         Width           =   1500
      End
      Begin VB.CommandButton CmdChConsol 
         Caption         =   "C&onsolidado"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   5328
         TabIndex        =   9
         Top             =   15
         Width           =   1500
      End
      Begin VB.CommandButton CmdChSel 
         Caption         =   "Se&quência"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   7050
         TabIndex        =   10
         Top             =   15
         Width           =   1500
      End
      Begin VB.CommandButton CmdCopia 
         BackColor       =   &H00000000&
         Caption         =   "&Cópia"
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
         Height          =   300
         Left            =   1886
         TabIndex        =   12
         Top             =   360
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
         Height          =   300
         Left            =   7050
         TabIndex        =   15
         Top             =   360
         Width           =   1500
      End
      Begin VB.CommandButton CmdCheque 
         Caption         =   "&Único"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   3607
         TabIndex        =   8
         Top             =   0
         Width           =   1500
      End
      Begin VB.Label LblTotBordero1 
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
         Height          =   255
         Left            =   7110
         TabIndex        =   55
         Top             =   30
         Visible         =   0   'False
         Width           =   705
      End
      Begin VB.Label LblTotBordero2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "999.999,99"
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   7845
         TabIndex        =   54
         Top             =   15
         Visible         =   0   'False
         Width           =   945
      End
   End
   Begin TrueDBGrid70.TDBGrid TDBGrid1 
      Height          =   2775
      Left            =   0
      TabIndex        =   52
      Top             =   1560
      Width           =   10005
      _ExtentX        =   17648
      _ExtentY        =   4895
      _LayoutType     =   4
      _RowHeight      =   28
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Vencimento"
      Columns(0).DataField=   ""
      Columns(0).NumberFormat=   "dd/mm/yy"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Favorecido/Nominal"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Descrição"
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Nº Doc"
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Identificador"
      Columns(4).DataField=   ""
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Valor"
      Columns(5).DataField=   ""
      Columns(5).NumberFormat=   "Standard"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Desconto/Acréscimo"
      Columns(6).DataField=   ""
      Columns(6).NumberFormat=   "Standard"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   80
      Columns(7)._MaxComboItems=   5
      Columns(7).ValueItems(0)._DefaultItem=   0
      Columns(7).ValueItems(0).Value=   "N"
      Columns(7).ValueItems(0).Value.vt=   8
      Columns(7).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(7).ValueItems(0).DisplayValue(0)=   "bHQAACYEAABCTSYEAAAAAAAANgAAACgAAAASAAAAEgAAAAEAGAAAAAAA8AMAAAAAAAAAAAAAAAAA"
      Columns(7).ValueItems(0).DisplayValue(1)=   "AAAAAAD/////////////////////////////////////////////////////////////////////"
      Columns(7).ValueItems(0).DisplayValue(2)=   "//8AAP//////////////////////////////////////////////////////////////////////"
      Columns(7).ValueItems(0).DisplayValue(3)=   "/wAA////////////////////////////////////////////////////////////////////////"
      Columns(7).ValueItems(0).DisplayValue(4)=   "AAD///////////////////////////////////////////////////////////////////////8A"
      Columns(7).ValueItems(0).DisplayValue(5)=   "AP///////////4CAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgP///////////////wAA"
      Columns(7).ValueItems(0).DisplayValue(6)=   "////////////gICA////////////////////////////////////gICA////////////////AAD/"
      Columns(7).ValueItems(0).DisplayValue(7)=   "//////////+AgID///////////////////////////////////+AgID///////////////8AAP//"
      Columns(7).ValueItems(0).DisplayValue(8)=   "/////////4CAgP///////////////////////////////////4CAgP///////////////wAA////"
      Columns(7).ValueItems(0).DisplayValue(9)=   "////////gICA////////////////////////////////////gICA////////////////AAD/////"
      Columns(7).ValueItems(0).DisplayValue(10)=   "//////+AgID///////////////////////////////////+AgID///////////////8AAP//////"
      Columns(7).ValueItems(0).DisplayValue(11)=   "/////4CAgP///////////////////////////////////4CAgP///////////////wAA////////"
      Columns(7).ValueItems(0).DisplayValue(12)=   "////gICA////////////////////////////////////gICA////////////////AAD/////////"
      Columns(7).ValueItems(0).DisplayValue(13)=   "//+AgID///////////////////////////////////+AgID///////////////8AAP//////////"
      Columns(7).ValueItems(0).DisplayValue(14)=   "/4CAgP///////////////////////////////////4CAgP///////////////wAA////////////"
      Columns(7).ValueItems(0).DisplayValue(15)=   "gICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICA////////////////AAD/////////////"
      Columns(7).ValueItems(0).DisplayValue(16)=   "//////////////////////////////////////////////////////////8AAP//////////////"
      Columns(7).ValueItems(0).DisplayValue(17)=   "/////////////////////////////////////////////////////////wAA////////////////"
      Columns(7).ValueItems(0).DisplayValue(18)=   "////////////////////////////////////////////////////////AAA="
      Columns(7).ValueItems(0).DisplayValue.vt=   9
      Columns(7).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(1)._DefaultItem=   0
      Columns(7).ValueItems(1).Value=   "S"
      Columns(7).ValueItems(1).Value.vt=   8
      Columns(7).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(7).ValueItems(1).DisplayValue(0)=   "bHQAABIEAABCTRIEAAAAAAAANgAAACgAAAARAAAAEwAAAAEAGAAAAAAA3AMAAAAAAAAAAAAAAAAA"
      Columns(7).ValueItems(1).DisplayValue(1)=   "AAAAAAD///////////////////////////////////////////////////////////////////8A"
      Columns(7).ValueItems(1).DisplayValue(2)=   "////////////////////////////////////////////////////////////////////AP//////"
      Columns(7).ValueItems(1).DisplayValue(3)=   "/////////////////////////////////////////////////////////////wD/////////////"
      Columns(7).ValueItems(1).DisplayValue(4)=   "//////////////////////////////////////////////////////8A////////////gICAgICA"
      Columns(7).ValueItems(1).DisplayValue(5)=   "gICAgICAgICAgICAgICAgICAgICAgICAgICA////////////AP///////////4CAgP//////////"
      Columns(7).ValueItems(1).DisplayValue(6)=   "/////////////////////////4CAgP///////////wD///////////+AgID///////////8AAAD/"
      Columns(7).ValueItems(1).DisplayValue(7)=   "//////////////////+AgID///////////8A////////////gICA////////AAAAAAAAAAAA////"
      Columns(7).ValueItems(1).DisplayValue(8)=   "////////////gICA////////////AP///////////4CAgP///wAAAAAAAAAAAAAAAAAAAP//////"
      Columns(7).ValueItems(1).DisplayValue(9)=   "/////4CAgP///////////wD///////////+AgID///8AAAAAAAD///8AAAAAAAAAAAD///////+A"
      Columns(7).ValueItems(1).DisplayValue(10)=   "gID///////////8A////////////gICA////AAAA////////////AAAAAAAAAAAA////gICA////"
      Columns(7).ValueItems(1).DisplayValue(11)=   "////////AP///////////4CAgP///////////////////////wAAAAAAAP///4CAgP//////////"
      Columns(7).ValueItems(1).DisplayValue(12)=   "/wD///////////+AgID///////////////////////////8AAAD///+AgID///////////8A////"
      Columns(7).ValueItems(1).DisplayValue(13)=   "////////gICA////////////////////////////////////gICA////////////AP//////////"
      Columns(7).ValueItems(1).DisplayValue(14)=   "/4CAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgP///////////wD/////////////////"
      Columns(7).ValueItems(1).DisplayValue(15)=   "//////////////////////////////////////////////////8A////////////////////////"
      Columns(7).ValueItems(1).DisplayValue(16)=   "////////////////////////////////////////////AP//////////////////////////////"
      Columns(7).ValueItems(1).DisplayValue(17)=   "/////////////////////////////////////wD/////////////////////////////////////"
      Columns(7).ValueItems(1).DisplayValue(18)=   "//////////////////////////////8A"
      Columns(7).ValueItems(1).DisplayValue.vt=   9
      Columns(7).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems.Count=   2
      Columns(7).Caption=   "Seleção"
      Columns(7).DataField=   ""
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Cód. Duplicata"
      Columns(8).DataField=   ""
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "Banco Fornecedor"
      Columns(9).DataField=   ""
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "Agência Fornecedor"
      Columns(10).DataField=   ""
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "Nº Agência Fornecedor"
      Columns(11).DataField=   ""
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "C/C Fornecedor"
      Columns(12).DataField=   ""
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "Nota Fiscal"
      Columns(13).DataField=   ""
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(14)._VlistStyle=   0
      Columns(14)._MaxComboItems=   5
      Columns(14).Caption=   "Duplicata"
      Columns(14).DataField=   ""
      Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(15)._VlistStyle=   0
      Columns(15)._MaxComboItems=   5
      Columns(15).Caption=   "Fatura"
      Columns(15).DataField=   ""
      Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(16)._VlistStyle=   0
      Columns(16)._MaxComboItems=   5
      Columns(16).Caption=   "Nº Doc. Pagto."
      Columns(16).DataField=   ""
      Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(17)._VlistStyle=   0
      Columns(17)._MaxComboItems=   5
      Columns(17).Caption=   "CodContaCorrente"
      Columns(17).DataField=   ""
      Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(18)._VlistStyle=   0
      Columns(18)._MaxComboItems=   5
      Columns(18).Caption=   "Conta Corrente"
      Columns(18).DataField=   ""
      Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(19)._VlistStyle=   0
      Columns(19)._MaxComboItems=   5
      Columns(19).Caption=   "TipoDoc"
      Columns(19).DataField=   ""
      Columns(19)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(20)._VlistStyle=   0
      Columns(20)._MaxComboItems=   5
      Columns(20).Caption=   "RazaoSocial"
      Columns(20).DataField=   ""
      Columns(20)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(21)._VlistStyle=   0
      Columns(21)._MaxComboItems=   5
      Columns(21).Caption=   "Banco"
      Columns(21).DataField=   ""
      Columns(21)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(22)._VlistStyle=   0
      Columns(22)._MaxComboItems=   5
      Columns(22).Caption=   "Col. Ext."
      Columns(22).DataField=   ""
      Columns(22)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(23)._VlistStyle=   0
      Columns(23)._MaxComboItems=   5
      Columns(23).Caption=   "Consolidado"
      Columns(23).DataField=   ""
      Columns(23)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(24)._VlistStyle=   0
      Columns(24)._MaxComboItems=   5
      Columns(24).Caption=   "Verso"
      Columns(24).DataField=   ""
      Columns(24)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   25
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0).AllowColMove=   -1  'True
      Splits(0).FetchRowStyle=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=25"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1905"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1826"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=74257"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=3863"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=3784"
      Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=74256"
      Splits(0)._ColumnProps(13)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(14)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(15)=   "Column(2).Width=3916"
      Splits(0)._ColumnProps(16)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(17)=   "Column(2)._WidthInPix=3836"
      Splits(0)._ColumnProps(18)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._ColStyle=74256"
      Splits(0)._ColumnProps(20)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(21)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(22)=   "Column(3).Width=2725"
      Splits(0)._ColumnProps(23)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(24)=   "Column(3)._WidthInPix=2646"
      Splits(0)._ColumnProps(25)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(26)=   "Column(3)._ColStyle=65808"
      Splits(0)._ColumnProps(27)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(28)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(29)=   "Column(4).Width=2725"
      Splits(0)._ColumnProps(30)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(31)=   "Column(4)._WidthInPix=2646"
      Splits(0)._ColumnProps(32)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(33)=   "Column(4)._ColStyle=65808"
      Splits(0)._ColumnProps(34)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(35)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(36)=   "Column(5).Width=1958"
      Splits(0)._ColumnProps(37)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(38)=   "Column(5)._WidthInPix=1879"
      Splits(0)._ColumnProps(39)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(40)=   "Column(5)._ColStyle=74514"
      Splits(0)._ColumnProps(41)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(42)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(43)=   "Column(6).Width=1826"
      Splits(0)._ColumnProps(44)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(45)=   "Column(6)._WidthInPix=1746"
      Splits(0)._ColumnProps(46)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(47)=   "Column(6)._ColStyle=74514"
      Splits(0)._ColumnProps(48)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(49)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(50)=   "Column(7).Width=1402"
      Splits(0)._ColumnProps(51)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(52)=   "Column(7)._WidthInPix=1323"
      Splits(0)._ColumnProps(53)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(54)=   "Column(7)._ColStyle=66065"
      Splits(0)._ColumnProps(55)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(56)=   "Column(7).AllowFocus=0"
      Splits(0)._ColumnProps(57)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(58)=   "Column(8).Width=2725"
      Splits(0)._ColumnProps(59)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(60)=   "Column(8)._WidthInPix=2646"
      Splits(0)._ColumnProps(61)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(62)=   "Column(8).AllowSizing=0"
      Splits(0)._ColumnProps(63)=   "Column(8)._ColStyle=74000"
      Splits(0)._ColumnProps(64)=   "Column(8).Visible=0"
      Splits(0)._ColumnProps(65)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(66)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(67)=   "Column(9).Width=2725"
      Splits(0)._ColumnProps(68)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(69)=   "Column(9)._WidthInPix=2646"
      Splits(0)._ColumnProps(70)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(71)=   "Column(9)._ColStyle=74000"
      Splits(0)._ColumnProps(72)=   "Column(9).Visible=0"
      Splits(0)._ColumnProps(73)=   "Column(9).WrapText=1"
      Splits(0)._ColumnProps(74)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(75)=   "Column(10).Width=2725"
      Splits(0)._ColumnProps(76)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(77)=   "Column(10)._WidthInPix=2646"
      Splits(0)._ColumnProps(78)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(79)=   "Column(10)._ColStyle=74000"
      Splits(0)._ColumnProps(80)=   "Column(10).Visible=0"
      Splits(0)._ColumnProps(81)=   "Column(10).WrapText=1"
      Splits(0)._ColumnProps(82)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(83)=   "Column(11).Width=2725"
      Splits(0)._ColumnProps(84)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(85)=   "Column(11)._WidthInPix=2646"
      Splits(0)._ColumnProps(86)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(87)=   "Column(11)._ColStyle=74000"
      Splits(0)._ColumnProps(88)=   "Column(11).Visible=0"
      Splits(0)._ColumnProps(89)=   "Column(11).WrapText=1"
      Splits(0)._ColumnProps(90)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(91)=   "Column(12).Width=2725"
      Splits(0)._ColumnProps(92)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(93)=   "Column(12)._WidthInPix=2646"
      Splits(0)._ColumnProps(94)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(95)=   "Column(12)._ColStyle=74000"
      Splits(0)._ColumnProps(96)=   "Column(12).Visible=0"
      Splits(0)._ColumnProps(97)=   "Column(12).WrapText=1"
      Splits(0)._ColumnProps(98)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(99)=   "Column(13).Width=2725"
      Splits(0)._ColumnProps(100)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(101)=   "Column(13)._WidthInPix=2646"
      Splits(0)._ColumnProps(102)=   "Column(13)._EditAlways=0"
      Splits(0)._ColumnProps(103)=   "Column(13)._ColStyle=74000"
      Splits(0)._ColumnProps(104)=   "Column(13).Visible=0"
      Splits(0)._ColumnProps(105)=   "Column(13).WrapText=1"
      Splits(0)._ColumnProps(106)=   "Column(13).Order=14"
      Splits(0)._ColumnProps(107)=   "Column(14).Width=2725"
      Splits(0)._ColumnProps(108)=   "Column(14).DividerColor=0"
      Splits(0)._ColumnProps(109)=   "Column(14)._WidthInPix=2646"
      Splits(0)._ColumnProps(110)=   "Column(14)._EditAlways=0"
      Splits(0)._ColumnProps(111)=   "Column(14)._ColStyle=74000"
      Splits(0)._ColumnProps(112)=   "Column(14).Visible=0"
      Splits(0)._ColumnProps(113)=   "Column(14).WrapText=1"
      Splits(0)._ColumnProps(114)=   "Column(14).Order=15"
      Splits(0)._ColumnProps(115)=   "Column(15).Width=2725"
      Splits(0)._ColumnProps(116)=   "Column(15).DividerColor=0"
      Splits(0)._ColumnProps(117)=   "Column(15)._WidthInPix=2646"
      Splits(0)._ColumnProps(118)=   "Column(15)._EditAlways=0"
      Splits(0)._ColumnProps(119)=   "Column(15)._ColStyle=74000"
      Splits(0)._ColumnProps(120)=   "Column(15).Visible=0"
      Splits(0)._ColumnProps(121)=   "Column(15).WrapText=1"
      Splits(0)._ColumnProps(122)=   "Column(15).Order=16"
      Splits(0)._ColumnProps(123)=   "Column(16).Width=1667"
      Splits(0)._ColumnProps(124)=   "Column(16).DividerColor=0"
      Splits(0)._ColumnProps(125)=   "Column(16)._WidthInPix=1588"
      Splits(0)._ColumnProps(126)=   "Column(16)._EditAlways=0"
      Splits(0)._ColumnProps(127)=   "Column(16)._ColStyle=74256"
      Splits(0)._ColumnProps(128)=   "Column(16).WrapText=1"
      Splits(0)._ColumnProps(129)=   "Column(16).Order=17"
      Splits(0)._ColumnProps(130)=   "Column(17).Width=2725"
      Splits(0)._ColumnProps(131)=   "Column(17).DividerColor=0"
      Splits(0)._ColumnProps(132)=   "Column(17)._WidthInPix=2646"
      Splits(0)._ColumnProps(133)=   "Column(17)._EditAlways=0"
      Splits(0)._ColumnProps(134)=   "Column(17)._ColStyle=74000"
      Splits(0)._ColumnProps(135)=   "Column(17).Visible=0"
      Splits(0)._ColumnProps(136)=   "Column(17).WrapText=1"
      Splits(0)._ColumnProps(137)=   "Column(17).Order=18"
      Splits(0)._ColumnProps(138)=   "Column(18).Width=2725"
      Splits(0)._ColumnProps(139)=   "Column(18).DividerColor=0"
      Splits(0)._ColumnProps(140)=   "Column(18)._WidthInPix=2646"
      Splits(0)._ColumnProps(141)=   "Column(18)._EditAlways=0"
      Splits(0)._ColumnProps(142)=   "Column(18)._ColStyle=74000"
      Splits(0)._ColumnProps(143)=   "Column(18).WrapText=1"
      Splits(0)._ColumnProps(144)=   "Column(18).Order=19"
      Splits(0)._ColumnProps(145)=   "Column(19).Width=2725"
      Splits(0)._ColumnProps(146)=   "Column(19).DividerColor=0"
      Splits(0)._ColumnProps(147)=   "Column(19)._WidthInPix=2646"
      Splits(0)._ColumnProps(148)=   "Column(19)._EditAlways=0"
      Splits(0)._ColumnProps(149)=   "Column(19).AllowSizing=0"
      Splits(0)._ColumnProps(150)=   "Column(19)._ColStyle=74000"
      Splits(0)._ColumnProps(151)=   "Column(19).Visible=0"
      Splits(0)._ColumnProps(152)=   "Column(19).WrapText=1"
      Splits(0)._ColumnProps(153)=   "Column(19).AllowFocus=0"
      Splits(0)._ColumnProps(154)=   "Column(19).Order=20"
      Splits(0)._ColumnProps(155)=   "Column(20).Width=2725"
      Splits(0)._ColumnProps(156)=   "Column(20).DividerColor=0"
      Splits(0)._ColumnProps(157)=   "Column(20)._WidthInPix=2646"
      Splits(0)._ColumnProps(158)=   "Column(20)._EditAlways=0"
      Splits(0)._ColumnProps(159)=   "Column(20)._ColStyle=65808"
      Splits(0)._ColumnProps(160)=   "Column(20).Visible=0"
      Splits(0)._ColumnProps(161)=   "Column(20).WrapText=1"
      Splits(0)._ColumnProps(162)=   "Column(20).Order=21"
      Splits(0)._ColumnProps(163)=   "Column(21).Width=2725"
      Splits(0)._ColumnProps(164)=   "Column(21).DividerColor=0"
      Splits(0)._ColumnProps(165)=   "Column(21)._WidthInPix=2646"
      Splits(0)._ColumnProps(166)=   "Column(21)._EditAlways=0"
      Splits(0)._ColumnProps(167)=   "Column(21)._ColStyle=65808"
      Splits(0)._ColumnProps(168)=   "Column(21).WrapText=1"
      Splits(0)._ColumnProps(169)=   "Column(21).Order=22"
      Splits(0)._ColumnProps(170)=   "Column(22).Width=2725"
      Splits(0)._ColumnProps(171)=   "Column(22).DividerColor=0"
      Splits(0)._ColumnProps(172)=   "Column(22)._WidthInPix=2646"
      Splits(0)._ColumnProps(173)=   "Column(22)._EditAlways=0"
      Splits(0)._ColumnProps(174)=   "Column(22)._ColStyle=65808"
      Splits(0)._ColumnProps(175)=   "Column(22).WrapText=1"
      Splits(0)._ColumnProps(176)=   "Column(22).Order=23"
      Splits(0)._ColumnProps(177)=   "Column(23).Width=2725"
      Splits(0)._ColumnProps(178)=   "Column(23).DividerColor=0"
      Splits(0)._ColumnProps(179)=   "Column(23)._WidthInPix=2646"
      Splits(0)._ColumnProps(180)=   "Column(23)._EditAlways=0"
      Splits(0)._ColumnProps(181)=   "Column(23)._ColStyle=65808"
      Splits(0)._ColumnProps(182)=   "Column(23).WrapText=1"
      Splits(0)._ColumnProps(183)=   "Column(23).Order=24"
      Splits(0)._ColumnProps(184)=   "Column(24).Width=2725"
      Splits(0)._ColumnProps(185)=   "Column(24).DividerColor=0"
      Splits(0)._ColumnProps(186)=   "Column(24)._WidthInPix=2646"
      Splits(0)._ColumnProps(187)=   "Column(24)._EditAlways=0"
      Splits(0)._ColumnProps(188)=   "Column(24)._ColStyle=65808"
      Splits(0)._ColumnProps(189)=   "Column(24).WrapText=1"
      Splits(0)._ColumnProps(190)=   "Column(24).Order=25"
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
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=28,.parent=43,.alignment=2,.valignment=2"
      _StyleDefs(37)  =   ":id=28,.locked=-1"
      _StyleDefs(38)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=44,.alignment=2"
      _StyleDefs(39)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=45"
      _StyleDefs(40)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=47"
      _StyleDefs(41)  =   "Splits(0).Columns(1).Style:id=32,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(42)  =   ":id=32,.locked=-1"
      _StyleDefs(43)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=44,.alignment=2"
      _StyleDefs(44)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=45"
      _StyleDefs(45)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=47"
      _StyleDefs(46)  =   "Splits(0).Columns(2).Style:id=58,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(47)  =   ":id=58,.locked=-1"
      _StyleDefs(48)  =   "Splits(0).Columns(2).HeadingStyle:id=55,.parent=44,.alignment=2"
      _StyleDefs(49)  =   "Splits(0).Columns(2).FooterStyle:id=56,.parent=45"
      _StyleDefs(50)  =   "Splits(0).Columns(2).EditorStyle:id=57,.parent=47"
      _StyleDefs(51)  =   "Splits(0).Columns(3).Style:id=130,.parent=43"
      _StyleDefs(52)  =   "Splits(0).Columns(3).HeadingStyle:id=127,.parent=44"
      _StyleDefs(53)  =   "Splits(0).Columns(3).FooterStyle:id=128,.parent=45"
      _StyleDefs(54)  =   "Splits(0).Columns(3).EditorStyle:id=129,.parent=47"
      _StyleDefs(55)  =   "Splits(0).Columns(4).Style:id=134,.parent=43"
      _StyleDefs(56)  =   "Splits(0).Columns(4).HeadingStyle:id=131,.parent=44"
      _StyleDefs(57)  =   "Splits(0).Columns(4).FooterStyle:id=132,.parent=45"
      _StyleDefs(58)  =   "Splits(0).Columns(4).EditorStyle:id=133,.parent=47"
      _StyleDefs(59)  =   "Splits(0).Columns(5).Style:id=66,.parent=43,.alignment=1,.valignment=2"
      _StyleDefs(60)  =   ":id=66,.locked=-1"
      _StyleDefs(61)  =   "Splits(0).Columns(5).HeadingStyle:id=63,.parent=44,.alignment=1"
      _StyleDefs(62)  =   "Splits(0).Columns(5).FooterStyle:id=64,.parent=45"
      _StyleDefs(63)  =   "Splits(0).Columns(5).EditorStyle:id=65,.parent=47"
      _StyleDefs(64)  =   "Splits(0).Columns(6).Style:id=82,.parent=43,.alignment=1,.locked=-1"
      _StyleDefs(65)  =   "Splits(0).Columns(6).HeadingStyle:id=79,.parent=44,.alignment=1"
      _StyleDefs(66)  =   "Splits(0).Columns(6).FooterStyle:id=80,.parent=45"
      _StyleDefs(67)  =   "Splits(0).Columns(6).EditorStyle:id=81,.parent=47"
      _StyleDefs(68)  =   "Splits(0).Columns(7).Style:id=70,.parent=43,.alignment=2,.valignment=2"
      _StyleDefs(69)  =   "Splits(0).Columns(7).HeadingStyle:id=67,.parent=44,.alignment=2"
      _StyleDefs(70)  =   "Splits(0).Columns(7).FooterStyle:id=68,.parent=45"
      _StyleDefs(71)  =   "Splits(0).Columns(7).EditorStyle:id=69,.parent=47"
      _StyleDefs(72)  =   "Splits(0).Columns(8).Style:id=78,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(73)  =   ":id=78,.locked=-1"
      _StyleDefs(74)  =   "Splits(0).Columns(8).HeadingStyle:id=75,.parent=44"
      _StyleDefs(75)  =   "Splits(0).Columns(8).FooterStyle:id=76,.parent=45"
      _StyleDefs(76)  =   "Splits(0).Columns(8).EditorStyle:id=77,.parent=47"
      _StyleDefs(77)  =   "Splits(0).Columns(9).Style:id=86,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(78)  =   ":id=86,.locked=-1"
      _StyleDefs(79)  =   "Splits(0).Columns(9).HeadingStyle:id=83,.parent=44"
      _StyleDefs(80)  =   "Splits(0).Columns(9).FooterStyle:id=84,.parent=45"
      _StyleDefs(81)  =   "Splits(0).Columns(9).EditorStyle:id=85,.parent=47"
      _StyleDefs(82)  =   "Splits(0).Columns(10).Style:id=16,.parent=43,.locked=-1"
      _StyleDefs(83)  =   "Splits(0).Columns(10).HeadingStyle:id=13,.parent=44"
      _StyleDefs(84)  =   "Splits(0).Columns(10).FooterStyle:id=14,.parent=45"
      _StyleDefs(85)  =   "Splits(0).Columns(10).EditorStyle:id=15,.parent=47"
      _StyleDefs(86)  =   "Splits(0).Columns(11).Style:id=20,.parent=43,.locked=-1"
      _StyleDefs(87)  =   "Splits(0).Columns(11).HeadingStyle:id=17,.parent=44"
      _StyleDefs(88)  =   "Splits(0).Columns(11).FooterStyle:id=18,.parent=45"
      _StyleDefs(89)  =   "Splits(0).Columns(11).EditorStyle:id=19,.parent=47"
      _StyleDefs(90)  =   "Splits(0).Columns(12).Style:id=24,.parent=43,.locked=-1"
      _StyleDefs(91)  =   "Splits(0).Columns(12).HeadingStyle:id=21,.parent=44"
      _StyleDefs(92)  =   "Splits(0).Columns(12).FooterStyle:id=22,.parent=45"
      _StyleDefs(93)  =   "Splits(0).Columns(12).EditorStyle:id=23,.parent=47"
      _StyleDefs(94)  =   "Splits(0).Columns(13).Style:id=94,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(95)  =   ":id=94,.locked=-1"
      _StyleDefs(96)  =   "Splits(0).Columns(13).HeadingStyle:id=91,.parent=44"
      _StyleDefs(97)  =   "Splits(0).Columns(13).FooterStyle:id=92,.parent=45"
      _StyleDefs(98)  =   "Splits(0).Columns(13).EditorStyle:id=93,.parent=47"
      _StyleDefs(99)  =   "Splits(0).Columns(14).Style:id=98,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(100) =   ":id=98,.locked=-1"
      _StyleDefs(101) =   "Splits(0).Columns(14).HeadingStyle:id=95,.parent=44"
      _StyleDefs(102) =   "Splits(0).Columns(14).FooterStyle:id=96,.parent=45"
      _StyleDefs(103) =   "Splits(0).Columns(14).EditorStyle:id=97,.parent=47"
      _StyleDefs(104) =   "Splits(0).Columns(15).Style:id=62,.parent=43,.locked=-1"
      _StyleDefs(105) =   "Splits(0).Columns(15).HeadingStyle:id=59,.parent=44"
      _StyleDefs(106) =   "Splits(0).Columns(15).FooterStyle:id=60,.parent=45"
      _StyleDefs(107) =   "Splits(0).Columns(15).EditorStyle:id=61,.parent=47"
      _StyleDefs(108) =   "Splits(0).Columns(16).Style:id=74,.parent=43,.locked=-1"
      _StyleDefs(109) =   "Splits(0).Columns(16).HeadingStyle:id=71,.parent=44,.alignment=2"
      _StyleDefs(110) =   "Splits(0).Columns(16).FooterStyle:id=72,.parent=45"
      _StyleDefs(111) =   "Splits(0).Columns(16).EditorStyle:id=73,.parent=47"
      _StyleDefs(112) =   "Splits(0).Columns(17).Style:id=90,.parent=43,.locked=-1"
      _StyleDefs(113) =   "Splits(0).Columns(17).HeadingStyle:id=87,.parent=44"
      _StyleDefs(114) =   "Splits(0).Columns(17).FooterStyle:id=88,.parent=45"
      _StyleDefs(115) =   "Splits(0).Columns(17).EditorStyle:id=89,.parent=47"
      _StyleDefs(116) =   "Splits(0).Columns(18).Style:id=102,.parent=43,.locked=-1"
      _StyleDefs(117) =   "Splits(0).Columns(18).HeadingStyle:id=99,.parent=44"
      _StyleDefs(118) =   "Splits(0).Columns(18).FooterStyle:id=100,.parent=45"
      _StyleDefs(119) =   "Splits(0).Columns(18).EditorStyle:id=101,.parent=47"
      _StyleDefs(120) =   "Splits(0).Columns(19).Style:id=114,.parent=43,.locked=-1"
      _StyleDefs(121) =   "Splits(0).Columns(19).HeadingStyle:id=111,.parent=44"
      _StyleDefs(122) =   "Splits(0).Columns(19).FooterStyle:id=112,.parent=45"
      _StyleDefs(123) =   "Splits(0).Columns(19).EditorStyle:id=113,.parent=47"
      _StyleDefs(124) =   "Splits(0).Columns(20).Style:id=122,.parent=43"
      _StyleDefs(125) =   "Splits(0).Columns(20).HeadingStyle:id=119,.parent=44"
      _StyleDefs(126) =   "Splits(0).Columns(20).FooterStyle:id=120,.parent=45"
      _StyleDefs(127) =   "Splits(0).Columns(20).EditorStyle:id=121,.parent=47"
      _StyleDefs(128) =   "Splits(0).Columns(21).Style:id=118,.parent=43"
      _StyleDefs(129) =   "Splits(0).Columns(21).HeadingStyle:id=115,.parent=44"
      _StyleDefs(130) =   "Splits(0).Columns(21).FooterStyle:id=116,.parent=45"
      _StyleDefs(131) =   "Splits(0).Columns(21).EditorStyle:id=117,.parent=47"
      _StyleDefs(132) =   "Splits(0).Columns(22).Style:id=126,.parent=43"
      _StyleDefs(133) =   "Splits(0).Columns(22).HeadingStyle:id=123,.parent=44"
      _StyleDefs(134) =   "Splits(0).Columns(22).FooterStyle:id=124,.parent=45"
      _StyleDefs(135) =   "Splits(0).Columns(22).EditorStyle:id=125,.parent=47"
      _StyleDefs(136) =   "Splits(0).Columns(23).Style:id=106,.parent=43"
      _StyleDefs(137) =   "Splits(0).Columns(23).HeadingStyle:id=103,.parent=44"
      _StyleDefs(138) =   "Splits(0).Columns(23).FooterStyle:id=104,.parent=45"
      _StyleDefs(139) =   "Splits(0).Columns(23).EditorStyle:id=105,.parent=47"
      _StyleDefs(140) =   "Splits(0).Columns(24).Style:id=110,.parent=43"
      _StyleDefs(141) =   "Splits(0).Columns(24).HeadingStyle:id=107,.parent=44"
      _StyleDefs(142) =   "Splits(0).Columns(24).FooterStyle:id=108,.parent=45"
      _StyleDefs(143) =   "Splits(0).Columns(24).EditorStyle:id=109,.parent=47"
      _StyleDefs(144) =   "Named:id=33:Normal"
      _StyleDefs(145) =   ":id=33,.parent=0"
      _StyleDefs(146) =   "Named:id=34:Heading"
      _StyleDefs(147) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(148) =   ":id=34,.wraptext=-1"
      _StyleDefs(149) =   "Named:id=35:Footing"
      _StyleDefs(150) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(151) =   "Named:id=36:Selected"
      _StyleDefs(152) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(153) =   "Named:id=37:Caption"
      _StyleDefs(154) =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(155) =   "Named:id=38:HighlightRow"
      _StyleDefs(156) =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(157) =   "Named:id=39:EvenRow"
      _StyleDefs(158) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(159) =   "Named:id=40:OddRow"
      _StyleDefs(160) =   ":id=40,.parent=33"
      _StyleDefs(161) =   "Named:id=41:RecordSelector"
      _StyleDefs(162) =   ":id=41,.parent=34"
      _StyleDefs(163) =   "Named:id=42:FilterBar"
      _StyleDefs(164) =   ":id=42,.parent=33"
   End
End
Attribute VB_Name = "TelaCheques"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Vetor1 As New XArrayDB
Dim ResForm As Object
Dim TipoCh As String 'Indica o tipo de impressão do cheque
                     'U:somente um cheque será impresso
                     'S:somente os cheques selecionados serão impressos
                     'C:será impresso um cheque consolidado
Dim XContCorrente As Integer 'Armazena o código da conta corrente
Dim XCidade As String, XVerso As String
Dim CarregouGrid As Boolean 'Indica se o grid já foi carregado ou não
Dim XFT_BORDERO As String
Dim XFT_DOCPAGREC As String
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

Dim XFT_TIPONEC As String  'Indica de exporta ou não para a contabilidade
Dim XFB_IMPRIMECHEQUE As Boolean

'Cássio Medeiros 05/02/2014
'Comandos Impressora de Cheque Elgin
Private Declare Function NSCheq_ChangePort Lib "nscheq.dll" (ByVal intPorta As Integer) As Integer
Private Declare Function cmdsSendBank Lib "nscheq.dll" (ByVal strBanco As String) As Integer
Private Declare Function cmdsSendCity Lib "nscheq.dll" (ByVal strCidade As String) As Integer
Private Declare Function cmdsSendDate Lib "nscheq.dll" (ByVal blank As Integer, ByVal strDia As String, ByVal strMes As String, ByVal strAno As String) As Integer
Private Declare Function cmdsSendName Lib "nscheq.dll" (ByVal strFavorecido As String) As Integer
Private Declare Function cmdsSendValor Lib "nscheq.dll" (ByVal strValor As String) As Integer
Private Declare Function cmdsSendNumCheque Lib "nscheq.dll" (ByVal strNumCheque As String) As Integer
Private Declare Function cmdsSendEndosso Lib "nscheq.dll" (ByVal strEndosso As String) As Integer
 
Private Declare Function cmdsSendFormFeed Lib "nscheq.dll" () As Integer
Private Declare Function cmdsSendLayOut Lib "nscheq.dll" (ByVal numBanco As Integer, strLayout As String) As Integer
Private Declare Function cmdsRestoreLayOut Lib "nscheq.dll" (ByVal strEndosso As String) As Integer
Private Declare Function cmdsRestoreAllLayOuts Lib "nscheq.dll" () As Integer

Function FunRemoveCaracterString(Caracter As String) As String
 
    Dim i As Integer
    
    i = 1
    
    Do While (i < Len(Trim(Caracter)))
        If Not IsNumeric(Mid(Caracter, i, 1)) Then
            Caracter = Replace(Caracter, (Mid(Caracter, i, 1)), "")
            i = i - 1
        End If
        i = i + 1
    Loop
    
    FunRemoveCaracterString = Caracter
    
End Function

Sub subAjustarTela()
    Formulario.Top = 1015
    Formulario.Height = Resolucaoy - 1380
    Formulario.Width = ResolucaoX - 50
    Formulario.Left = 5
    Formulario.TDBGrid1.Top = Formulario.SSFrame1.Top + Formulario.SSFrame1.Height + 45
    Formulario.TDBGrid1.Left = 75
    Formulario.TDBGrid1.Width = Formulario.Width - 300
    Formulario.TDBGrid1.Height = Formulario.Height - Formulario.TDBGrid1.Top - Formulario.PanBotoes.Height - 450
    Formulario.PanBotoes.Top = Formulario.TDBGrid1.Top + Formulario.TDBGrid1.Height + 50
    Formulario.PanBotoes.Left = 75 + (Formulario.TDBGrid1.Width - Formulario.PanBotoes.Width) / 2
    Formulario.SSFrame1.Left = 75
    Formulario.SSFrame1.Width = Formulario.Width - 300
End Sub

Sub subCarregaVetorGrid(Sql As String, VetorCampos As Variant, Vetor As XArrayDB, Grid As TDBGrid)   'Carrega o vetores
    Dim ResAvaliacao As Object
    Dim Cont As Integer
    Dim x As Integer
    
    'Carrega os valores no vetor
    
    'sql - string sql com a tabela ou consulta para carregar o vetor e o grid
    'VetorCampos - vetor simples com os campos na respectiva ordem do grid
    'Vetor - vetor que será preenchido
    'Grid - grid que será preenchido
    
    SubQOpenRecordset ResAvaliacao, Sql, Estatico
    Vetor.ReDim 0, 0, 0, Grid.Columns.Count - 1
    Vetor.Clear
    Grid.Array = Vetor
    i = 0
    
    If Not (ResAvaliacao.EOF And ResAvaliacao.BOF) Then
        ResAvaliacao.MoveFirst
        Do While Not ResAvaliacao.EOF
            If Vetor.UpperBound(1) <> 0 Or Vetor(0, 0) <> Empty Then
                Vetor.Insert 1, Vetor.UpperBound(1) + 1
            End If
            Cont = Vetor.UpperBound(1)
            For x = 0 To Grid.Columns.Count - 3
                subSetaVal Vetor, Cont, x, FunNulo(ResAvaliacao(VetorCampos(x)))
            Next
            ResAvaliacao.MoveNext
        Loop
        
        With Grid
            .ReBind
        End With
        
    End If
    ResAvaliacao.Close
End Sub

Sub subImpChCons()
   'Essa função imprime um cheque consolidado, contendo o valor total de todos os
   'cheques selecionados

    On Error GoTo TrataErro:
    Dim TamanhoPapel As Single
    Dim LargPapel As Single, AltPapel As Single
    Dim VlTotal As Double 'Valor total dos cheques consolidados
    Dim XLL_CODDUPL As Long
    Dim XLO_IMPRESSORA As Printer
    Dim XLT_IMPRESSORA As String
    Dim XLB_TRANSATIVA As Boolean
    
    If OptImpreCheque.Value = False Then
        'Nome da impressora padrão
        XLT_IMPRESSORA = Printer.DeviceName
        FrmImpressora.Show vbModal
        
        Printer.ScaleMode = 7  'vbCentimeters
        Printer.Orientation = 1  'Portrait
            
        Printer.Height = Printer.ScaleY(7.7, vbCentimeters, vbTwips) 'Seta a altura
        Printer.Width = Printer.ScaleX(17.7, vbCentimeters, vbTwips) 'Seta a largurar
    End If
    VlTotal = 0
    
    '***************CONTABILIDADE*******************
    'possui o módulo de contabilidade
    If XGB_PQUALICONT Then
        If funMesFechado(DtpEmissao.Value) <> "A" Then
            MsgBox "Não é possível efetivar o pagamento nessa data, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
    End If
    '***********************************************
    
    XLB_TRANSATIVA = False
    
    Conexao.BeginTrans
    
    XLB_TRANSATIVA = True
    
    TDBGrid1.MoveFirst
    
    While Not (TDBGrid1.EOF)
        If (TDBGrid1.Columns("Seleção").Value = "S") And (TDBGrid1.Columns("Nº Doc. Pagto.") = "") Then
            If TDBGrid1.Columns("Desconto/Acréscimo") <> "" Then
                VlTotal = VlTotal + (CDbl(TDBGrid1.Columns("valor").Value) + CDbl(TDBGrid1.Columns("Desconto/Acréscimo").Value))
            Else
                VlTotal = VlTotal + CDbl(TDBGrid1.Columns("Valor").Value)
            End If
            Conexao.Execute "UPDATE Duplicatas " & _
                            " SET dupl_tx_docpagrec = '" & Format(TxtNroCheque.Text, "0000000") & "'," & _
                            " dupl_tx_status = 'R'," & _
                            " dupl_tx_Consolidado='S', " & _
                            " dupl_dt_pagrec = " & FunNuloData(DtpEmissao.Value, NomeSgbd) & "," & _
                            " coco_cd_codigo='" & CboCCorrente2.BoundText & "'" & _
                            " WHERE  dupl_cd_duplicata= " & TDBGrid1.Columns("Cód. Duplicata").Value
            TDBGrid1.Columns("Nº Doc. Pagto.") = TxtNroCheque.Text
            TDBGrid1.Columns("CodContaCorrente") = CboCCorrente2.BoundText
            TDBGrid1.Columns("Conta Corrente") = CboCCorrente2.Text
            TDBGrid1.Columns("Consolidado") = "S"
            subAtualizaNotasFiscais (TDBGrid1.Columns("Fatura"))
            XLL_CODDUPL = TDBGrid1.Columns("Cód. Duplicata").Value
            
            '******************REGISTRA LOG DA OPERAÇÃO**************************
            ReDim XGM_MATRIZLOG(6, 2) As Variant
            
            XGM_MATRIZLOG(0, 0) = "Fatura"
            XGM_MATRIZLOG(1, 0) = "Duplicata" 'Número da duplicata
            XGM_MATRIZLOG(2, 0) = "Valor"
            XGM_MATRIZLOG(3, 0) = "Conta"
            XGM_MATRIZLOG(4, 0) = "Doc. Pagto/Rec"
            XGM_MATRIZLOG(5, 0) = "Data Pagto/Rec"
            XGM_MATRIZLOG(0, 1) = TDBGrid1.Columns("Fatura").Value
            XGM_MATRIZLOG(1, 1) = TDBGrid1.Columns("Duplicata").Value
            XGM_MATRIZLOG(2, 1) = TDBGrid1.Columns("Valor").Value
            XGM_MATRIZLOG(3, 1) = CboCCorrente2.Text
            XGM_MATRIZLOG(4, 1) = Format(TxtNroCheque.Text, "0000000")
            XGM_MATRIZLOG(5, 1) = FunNuloData(DtpEmissao.Value, NomeSgbd)
            
            Call subRegistraLog("TelaDuplicatas", "1", funCriaDescricaoLog(XGM_MATRIZLOG, EFETIVAR_CONSOLIDADO, PAGAMENTO_CHEQUE))
            '*******************************************************************
            
        End If
        TDBGrid1.MoveNext
    Wend
    
    'A GRAVAÇÃO DO VERSO FOI COLOCADA ANTES DA CONTABILIZAÇÃO E DA IMPRESSAO DO CHEQUE
    If TxtVerso.Text <> "" Then
        Conexao.Execute "INSERT INTO VersoCheques(coco_cd_codigo, vech_tx_numcheque, vech_tx_descricaonominal, vech_tx_descricaoverso) " & _
        " VALUES (" & CboCCorrente2.BoundText & ",'" & Format(TxtNroCheque.Text, "0000000") & "','" & FunTrataString(FunNulo(CboNominal.Text)) & "','" & FunTrataString(TxtVerso.Text) & "')"
    End If
        
    TDBGrid1.MoveFirst
    While Not (TDBGrid1.EOF)
        If (TDBGrid1.Columns("Nº Doc. Pagto.")) = TxtNroCheque.Text Then
            TDBGrid1.Columns("Verso") = "S"
        End If
        TDBGrid1.MoveNext
    Wend
    
    '***************CONTABILIDADE*******************
    SubContabilizarParcela XLL_CODDUPL, DtpEmissao.Value, True, False
    '***********************************************
    
    Conexao.CommitTrans
    
    XLB_TRANSATIVA = False
    If OptImpreCheque.Value = False Then
    
        If XFB_IMPRIMECHEQUE Then
            funImprimeCheque Formulario, VlTotal, DatConta.Recordset.Fields("banc_cd_codigo"), FunNulo(TxtCidade.Text), FunNulo(CboNominal.Text), Format(DtpEmissao.Value, "dd/mm/yy")
        End If
        'a gravação do verso do cheque estava aqui
        
        'Printer.NewPage
        Printer.EndDoc
        
        'Retorna para a impressora padrão
        For Each XLO_IMPRESSORA In Printers
          If XLO_IMPRESSORA.DeviceName = XLT_IMPRESSORA Then
            Set Printer = XLO_IMPRESSORA
            Exit For
          End If
        Next
    
    Else
        'Impressora de Cheque Elgin ImpreCheq
         
         ' Abre a Porta Serial COM1
         iRetorno = NSCheq_ChangePort(0)
        
         ' Envia o Nro do Banco 999
         iRetorno = cmdsSendBank(Format(DatConta.Recordset.Fields("banc_cd_codigo"), "000"))
                 
         ' Envia o Nro do Cheque 999999
         iRetorno = cmdsSendNumCheque(Format(TxtNroCheque.Text, "000000"))
         
         ' Envia Data dd mm aa
         iRetorno = cmdsSendDate(0, Format(DtpEmissao.Value, "DD"), Format(DtpEmissao.Value, "MM"), Format(DtpEmissao.Value, "YY"))
             
         ' Envia Nome do Favorecido
         iRetorno = cmdsSendName(CboNominal.Text)
             
         ' Envia Cidade
         iRetorno = cmdsSendCity(TxtCidade.Text)
             
         ' Envia o valor 99999999999999 e imprime o Cheque
         iRetorno = cmdsSendValor(Format(Replace(Replace(Format(VlTotal, "standard"), ",", ""), ".", ""), "00000000000000"))
         
         If TxtVerso.Text <> "" Then
             If MsgBox("Confirma impressão do verso do cheque?", vbQuestion + vbYesNo, "ATENÇÃO") = vbYes Then
                 ImprimirVerso TxtVerso.Text, 70
             End If
         End If
    
    End If
    
Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    If XLB_TRANSATIVA Then Conexao.RollbackTrans
    Exit Sub
End Sub

Sub subImpCheque()
'Imprime o cheque referente ao registro corrente
    On Error GoTo TrataErro:
    Dim TamanhoPapel As Single
    Dim LargPapel As Single, AltPapel As Single
    Dim VlTotal As Double
    Dim XLO_IMPRESSORA As Printer
    Dim XLT_IMPRESSORA As String
    Dim XLB_TRANSATIVA As Boolean
    Dim iRetorno As Integer
    
    If TDBGrid1.Columns("Desconto/Acréscimo").Value <> "" Then
        VlTotal = CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("Desconto/Acréscimo").Value)
    Else
        VlTotal = CDbl(TDBGrid1.Columns("Valor").Value)
    End If
    
    If OptImpreCheque.Value = False Then
        'Nome da impressora padrão
        XLT_IMPRESSORA = Printer.DeviceName
        FrmImpressora.Show vbModal
        
        Printer.ScaleMode = 7  'vbCentimeters
        Printer.Orientation = 1  'Portrait
        
        Printer.Height = Printer.ScaleY(7.7, vbCentimeters, vbTwips) 'Seta a altura
        Printer.Width = Printer.ScaleX(17.7, vbCentimeters, vbTwips) 'Seta a largurar
    End If
    '***************CONTABILIDADE*******************
    'possui o módulo de contabilidade
    If XGB_PQUALICONT Then
        If funMesFechado(DtpEmissao.Value) <> "A" Then
            MsgBox "Não é possível efetivar o pagamento nessa data, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
    End If
    '***********************************************
        
    XLB_TRANSATIVA = False
    
    Conexao.BeginTrans
    
    XLB_TRANSATIVA = True
    
    Conexao.Execute "UPDATE Duplicatas SET dupl_tx_docpagrec = '" & Format(TxtNroCheque.Text, "0000000") & "', dupl_tx_status = 'R', dupl_dt_pagrec = " & FunNuloData(DtpEmissao.Value, NomeSgbd) & ", coco_cd_codigo='" & CboCCorrente2.BoundText & "' WHERE  dupl_cd_duplicata= " & TDBGrid1.Columns("Cód. Duplicata").Value
    TDBGrid1.Columns("Nº Doc. Pagto.") = TxtNroCheque.Text
    TDBGrid1.Columns("CodContaCorrente") = CboCCorrente2.BoundText
    TDBGrid1.Columns("Conta Corrente") = CboCCorrente2.Text
        
        
    'GRAVAÇÃO DO VERSO
    If TxtVerso.Text <> "" Then
        Conexao.Execute "INSERT INTO VersoCheques(coco_cd_codigo,vech_tx_numcheque,vech_tx_descricaonominal,vech_tx_descricaoverso) VALUES (" & CboCCorrente2.BoundText & ",'" & Format(TxtNroCheque.Text, "0000000") & "','" & FunTrataString(FunNulo(CboNominal.Text)) & "','" & FunTrataString(TxtVerso.Text) & "')"
        TDBGrid1.Columns("Verso") = "S"
    End If
    
    subAtualizaNotasFiscais (TDBGrid1.Columns("Fatura"))
    
    '******************REGISTRA LOG DA OPERAÇÃO**************************
    ReDim XGM_MATRIZLOG(6, 2) As Variant
    
    XGM_MATRIZLOG(0, 0) = "Fatura"
    XGM_MATRIZLOG(1, 0) = "Duplicata" 'Número da duplicata
    XGM_MATRIZLOG(2, 0) = "Valor"
    XGM_MATRIZLOG(3, 0) = "Conta"
    XGM_MATRIZLOG(4, 0) = "Doc. Pagto/Rec"
    XGM_MATRIZLOG(5, 0) = "Data Pagto/Rec"
    XGM_MATRIZLOG(0, 1) = TDBGrid1.Columns("Fatura").Value
    XGM_MATRIZLOG(1, 1) = TDBGrid1.Columns("Duplicata").Value
    XGM_MATRIZLOG(2, 1) = TDBGrid1.Columns("Valor").Value
    XGM_MATRIZLOG(3, 1) = CboCCorrente2.Text
    XGM_MATRIZLOG(4, 1) = Format(TxtNroCheque.Text, "0000000")
    XGM_MATRIZLOG(5, 1) = FunNuloData(DtpEmissao.Value, NomeSgbd)
    
    Call subRegistraLog("TelaDuplicatas", "1", funCriaDescricaoLog(XGM_MATRIZLOG, EFETIVAR, PAGAMENTO_CHEQUE))
    '*******************************************************************
    
    Conexao.CommitTrans
    
    XLB_TRANSATIVA = False
    
    If OptImpreCheque.Value = False Then
        If XFB_IMPRIMECHEQUE Then
            funImprimeCheque Formulario, VlTotal, DatConta.Recordset.Fields("banc_cd_codigo"), TxtCidade.Text, CboNominal.Text, Format(DtpEmissao.Value, "dd/mm/yy")
        End If
    
        'Retorna para a impressora padrão
        For Each XLO_IMPRESSORA In Printers
          If XLO_IMPRESSORA.DeviceName = XLT_IMPRESSORA Then
            Set Printer = XLO_IMPRESSORA
            Exit For
          End If
        Next
    
    Else
         'Impressora de Cheque Elgin ImpreCheq
         
         ' Abre a Porta Serial COM1
         iRetorno = NSCheq_ChangePort(0)
        
         ' Envia o Nro do Banco 999
         iRetorno = cmdsSendBank(Format(DatConta.Recordset.Fields("banc_cd_codigo"), "000"))
                 
         ' Envia o Nro do Cheque 999999
         iRetorno = cmdsSendNumCheque(Format(TxtNroCheque.Text, "000000"))
         
         ' Envia Data dd mm aa
         iRetorno = cmdsSendDate(0, Format(DtpEmissao.Value, "DD"), Format(DtpEmissao.Value, "MM"), Format(DtpEmissao.Value, "YY"))
             
         ' Envia Nome do Favorecido
         iRetorno = cmdsSendName(CboNominal.Text)
             
         ' Envia Cidade
         iRetorno = cmdsSendCity(TxtCidade.Text)
             
         ' Envia o valor 99999999999999 e imprime o Cheque
         iRetorno = cmdsSendValor(Format(Replace(Replace(Format(VlTotal, "standard"), ",", ""), ".", ""), "00000000000000"))
         
         If TxtVerso.Text <> "" Then
             If MsgBox("Confirma impressão do verso do cheque?", vbQuestion + vbYesNo, "ATENÇÃO") = vbYes Then
                 ImprimirVerso TxtVerso.Text, 70
             End If
         End If
     
    End If
  
Exit Sub

TrataErro:
    TDBGrid1.Columns("Nº Doc. Pagto.") = ""
    funTrataErros (ComMensagem)
    If XLB_TRANSATIVA Then Conexao.RollbackTrans
    Exit Sub
End Sub

Sub subAtualizaNotasFiscais(FaturaDupl As Long)
    Dim StatusDupl As String
    Dim ResNF As ADODB.Recordset
    Dim XLB_CONSOLIDADO As Boolean  'Indica se o pag/Rec é consolidado
    Dim XLD_PAGREC As Date          'Data do pagto/rec
    
    'Verifica Se todas as duplicatas de uma nota já forma pagas. Se sim atualiza a nota
    SubQOpenRecordset ResNF, "SELECT dupl_tx_status FROM Duplicatas WITH (ROWLOCK) WHERE dupl_nr_fatura = " & FaturaDupl & " AND dupl_tx_status <> 'R'", "Estatico"
    If ResNF.EOF And ResNF.BOF Then
        ResNF.Close
        StatusDupl = "R"
        Conexao.Execute ("UPDATE NotasFiscais WITH (ROWLOCK) SET nofi_tx_status = 'R' WHERE nofi_nr_fatura =" & FaturaDupl & "")
    End If
     
    SubQOpenRecordset ResNF, "SELECT nofi_tx_controle, nofi_tx_status, tido_tx_sigla, tido_tx_Nec FROM ConsFINNotasFiscais where nofi_nr_fatura = " & FaturaDupl, "Estatico"
    ResNF.MoveFirst
    
    XFT_TIPONEC = ResNF!tido_tx_Nec
    xsigla = FunNulo(ResNF!tido_tx_sigla)
    XControle = FunNulo(ResNF!nofi_tx_controle)

    ResNF.Close
    
    'Atualizar as partes da transferência bancária
    If TDBGrid1.Columns("Favorecido/Nominal").Value = "" Then 'Se não existe fornecedor o registro é uma transferencia bancária ou um recolhimento
       If xsigla = "TB" Then
            SubQOpenRecordset ResNF, "SELECT nofi_nr_fatura FROM NotasFiscais WHERE nofi_tx_controle = '" & XControle & "'  and empr_cd_empresa = " & PCodEmpresa & "", Estatico
            ResNF.MoveFirst
            Do While Not ResNF.EOF
                'Atualiza a tabela de Duplicatas
                If TipoCh = "C" Then 'Consolidado
                    Conexao.Execute "UPDATE Duplicatas WITH (ROWLOCK) SET " & _
                                    " dupl_tx_docpagrec = '" & Format(TxtNroCheque.Text, "0000000") & "', " & _
                                    " dupl_tx_status='R', dupl_dt_pagrec = " & FunNuloData(DtpEmissao.Value, NomeSgbd) & ", " & _
                                    " dupl_tx_Consolidado = 'S' " & _
                    " WHERE dupl_nr_fatura = " & ResNF!nofi_nr_fatura
                Else
                    Conexao.Execute "UPDATE Duplicatas WITH (ROWLOCK) SET " & _
                                    " dupl_tx_docpagrec = '" & Format(TxtNroCheque.Text, "0000000") & "', " & _
                                    " dupl_tx_status = 'R', dupl_dt_pagrec = " & FunNuloData(DtpEmissao.Value, NomeSgbd) & " " & _
                    " WHERE dupl_nr_fatura = " & ResNF!nofi_nr_fatura
                End If
                ResNF.MoveNext
            Loop
            ResNF.Close
            'Atualiza a tabela de NotasFiscais
            Conexao.Execute "UPDATE NotasFiscais WITH (ROWLOCK) SET nofi_tx_status = '" & StatusDupl & "' where nofi_tx_controle = '" & XControle & "'  and empr_cd_empresa = " & PCodEmpresa & ""
        End If
    End If
       
    '***************CONTABILIDADE*******************
    If TipoPagto = "Ch" Then
        XLD_PAGREC = DtpEmissao.Value
        If TipoCh = "C" Then 'Consolidado
            XLB_CONSOLIDADO = True
        Else
            XLB_CONSOLIDADO = False
        End If
    Else 'Borderôs, crédito ou débito em conta
        XLD_PAGREC = DtpEmissao2.Value
        XLB_CONSOLIDADO = True
    End If

    If Not XLB_CONSOLIDADO Then
        SubContabilizarParcela TDBGrid1.Columns("Cód. Duplicata"), XLD_PAGREC, XLB_CONSOLIDADO, False
    End If
    '***********************************************
End Sub

Sub subImpDCSel(NumCh As Double)
Dim XLL_CODDUPL As Long
'Essa função imprime todos os cheques que foram selecionados

    On Error GoTo TrataErro:
    Dim XLT_VERSO As String
    Dim contch As Double
    Dim ResPadrao As Object
    Dim XValPag As Double 'Armazena o valor total do pagamento, com os acréscimos e saldos incluídos
 
    contch = NumCh 'auxiliar na emissao dos versos
          
    
    '***************CONTABILIDADE*******************
    'possui o módulo de contabilidade
    If XGB_PQUALICONT Then
        If funMesFechado(DtpEmissao.Value) <> "A" Then
            MsgBox "Não é possível efetivar o pagamento nessa data, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
    End If
    '***********************************************
    
    TDBGrid1.MoveFirst
    While Not (TDBGrid1.EOF)
        If (TDBGrid1.Columns("Seleção").Value = "S") And (TDBGrid1.Columns("Nº Doc. Pagto.") = "") Then
                                       
            If TDBGrid1.Columns("Desconto/Acréscimo").Value <> "" Then
                XValPag = CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("Desconto/Acréscimo").Value)
            Else
                XValPag = TDBGrid1.Columns("Valor").Value
            End If

            Conexao.BeginTrans

            Conexao.Execute "UPDATE Duplicatas SET dupl_tx_docpagrec = '" & Format(NumCh, "A00000") & "', dupl_tx_status='R',dupl_dt_pagrec = " & FunNuloData(DtpEmissao.Value, NomeSgbd) & "," & _
                            "coco_cd_codigo='" & CboCCorrente2.BoundText & "' WHERE  dupl_cd_duplicata= " & TDBGrid1.Columns("Cód. Duplicata").Value
            
            TDBGrid1.Columns("Nº Doc. Pagto.") = Format(NumCh, "A00000")
            TDBGrid1.Columns("CodContaCorrente") = CboCCorrente2.BoundText
            TDBGrid1.Columns("Conta Corrente") = CboCCorrente2.Text
            
            'GRAVAÇÃO DO VERSO
            XLT_VERSO = TDBGrid1.Columns("RazaoSocial") + " - " + TDBGrid1.Columns("Nota Fiscal") + " - " + TDBGrid1.Columns("Descrição")
            Conexao.Execute "INSERT INTO VersoCheques(coco_cd_codigo,vech_tx_numcheque,vech_tx_descricaonominal,vech_tx_descricaoverso) " & _
            " VALUES (" & CboCCorrente2.BoundText & ",'" & Format(NumCh, "0000000") & "','" & FunTrataString(FunNulo(CboNominal.Text)) & "','" & FunTrataString(XLT_VERSO) & "')"
            
            If (TDBGrid1.Columns("Nº Doc. Pagto.")) = TxtNroCheque.Text Then
                TDBGrid1.Columns("Verso") = "S"
            End If
            
            If XFT_TIPONEC = "0" Or XFT_TIPONEC = "" Then
                XLL_CODDUPL = TDBGrid1.Columns("Cód. Duplicata").Value
            End If
                      
            subAtualizaNotasFiscais (TDBGrid1.Columns("Fatura"))
            
            SubContabilizarParcela XLL_CODDUPL, DtpEmissao2.Value, True, False
                        
            '******************REGISTRA LOG DA OPERAÇÃO**************************
            ReDim XGM_MATRIZLOG(6, 2) As Variant
            
            XGM_MATRIZLOG(0, 0) = "Fatura"
            XGM_MATRIZLOG(1, 0) = "Duplicata" 'Número da duplicata
            XGM_MATRIZLOG(2, 0) = "Valor"
            XGM_MATRIZLOG(3, 0) = "Conta"
            XGM_MATRIZLOG(4, 0) = "Doc. Pagto/Rec"
            XGM_MATRIZLOG(5, 0) = "Data Pagto/Rec"
            XGM_MATRIZLOG(0, 1) = TDBGrid1.Columns("Fatura").Value
            XGM_MATRIZLOG(1, 1) = TDBGrid1.Columns("Duplicata").Value
            XGM_MATRIZLOG(2, 1) = TDBGrid1.Columns("Valor").Value
            XGM_MATRIZLOG(3, 1) = CboCCorrente2.Text
            XGM_MATRIZLOG(4, 1) = Format(NumCh, "A00000")
            XGM_MATRIZLOG(5, 1) = FunNuloData(DtpEmissao.Value, NomeSgbd)
            
            Call subRegistraLog("TelaDuplicatas", "1", funCriaDescricaoLog(XGM_MATRIZLOG, EFETIVAR, PAGAMENTO_DEBITO_CREDITO))
            '*******************************************************************
            
            Conexao.CommitTrans
            NumCh = NumCh + 1
        End If
        TDBGrid1.MoveNext
    Wend
    
    'Atualizando a tabelas de Ultimos somente se o número do débito doi registrado pelo sistema
    XGT_SQL = "UPDATE ultimos SET Ulti_nr_DocPagRec = '" & NumCh - 1 & "'"
    Conexao.Execute XGT_SQL
    
    MsgBox "Efetivação realizada com sucesso!", vbInformation + vbOKOnly, "ATENÇÃO"
     
Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Conexao.RollbackTrans
    Exit Sub
End Sub
Sub subImpChSel_IMP_LASER(NumCh As Double)

'Essa função imprime todos os cheques que foram selecionados

    On Error GoTo TrataErro:

    Dim contch As Double
    Dim XLT_VERSO As String
    Dim XLO_IMPRESSORA As Printer
    Dim XLT_IMPRESSORA As String
    Dim ResPadrao As Object

    contch = NumCh 'auxiliar na emissao dos versos
    
    '/*/*/*/*/*/*/CRIA TABELA TEMPORÁRIA PARA FECHAMENTO DO LANÇAMENTO/*/*/*/*/*/*/*/
    'Cria a tabela temporária com os orcamentos
    XLT_SQL = _
          "CREATE TABLE #CHEQUES (" & _
          " dupl_tx_DocPagRec   VARCHAR(10)," & _
          " dupl_vl_valor       DECIMAL(18,2)," & _
          " DA                  DECIMAL(18,2)," & _
          " focl_tx_RazaoSocial VARCHAR(50), " & _
          " dupl_dt_PagRec      DATETIME " & _
          ")"
    ConexaoRelatorio.Execute XLT_SQL
    '/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/
  
    '***************CONTABILIDADE*******************
    'possui o módulo de contabilidade
    If XGB_PQUALICONT Then
        If funMesFechado(DtpEmissao.Value) <> "A" Then
            MsgBox "Não é possível efetivar o pagamento nessa data, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
    End If
    '***********************************************
        
    TDBGrid1.MoveFirst
    While Not (TDBGrid1.EOF)
        If (TDBGrid1.Columns("Seleção").Value = "S") And (TDBGrid1.Columns("Nº Doc. Pagto.") = "") Then
            '***** Impressão do Cheque *****

            If TDBGrid1.Columns("Desconto/Acréscimo").Value <> "" Then
                XValPag = CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("Desconto/Acréscimo").Value)
            Else
                XValPag = TDBGrid1.Columns("Valor").Value
            End If

            SubQOpenRecordset ResPadrao, "SELECT * FROM Bancos WHERE banc_cd_codigo=" & DatConta.Recordset.Fields("banc_cd_codigo"), "Estatico"

            If ResPadrao.EOF And ResPadrao.BOF Then
                If MsgBox("O banco deve estar cadastrado!", vbInformation + vbOK, "ATENÇÃO") = vbOK Then
                    Exit Sub
                End If
            End If

            Conexao.BeginTrans

            Conexao.Execute "UPDATE Duplicatas SET dupl_tx_docpagrec = '" & Format(NumCh, "0000000") & "', dupl_tx_status='R',dupl_dt_pagrec = " & FunNuloData(DtpEmissao.Value, NomeSgbd) & "," & _
                            "coco_cd_codigo='" & CboCCorrente2.BoundText & "' WHERE  dupl_cd_duplicata= " & TDBGrid1.Columns("Cód. Duplicata").Value
            TDBGrid1.Columns("Nº Doc. Pagto.") = Format(NumCh, "0000000")
            TDBGrid1.Columns("CodContaCorrente") = CboCCorrente2.BoundText
            TDBGrid1.Columns("Conta Corrente") = CboCCorrente2.Text

            'GRAVAÇÃO DO VERSO
            XLT_VERSO = TDBGrid1.Columns("RazaoSocial") + " - " + TDBGrid1.Columns("Nota Fiscal") + " - " + TDBGrid1.Columns("Descrição")
            Conexao.Execute "INSERT INTO VersoCheques(coco_cd_codigo,vech_tx_numcheque,vech_tx_descricaonominal,vech_tx_descricaoverso) " & _
            " VALUES (" & CboCCorrente2.BoundText & ",'" & Format(NumCh, "0000000") & "','" & FunTrataString(FunNulo(CboNominal.Text)) & "','" & FunTrataString(XLT_VERSO) & "')"

            If (TDBGrid1.Columns("Nº Doc. Pagto.")) = TxtNroCheque.Text Then
                TDBGrid1.Columns("Verso") = "S"
            End If

            subAtualizaNotasFiscais (TDBGrid1.Columns("Fatura"))

            '/*/*/*/*/*/*/*/*/*/*/
            'Preenche a tabela com lançamentos a débito ou a crédito
            XLT_SQL = _
              "INSERT INTO #CHEQUES (" & _
                " dupl_tx_DocPagRec," & _
                " dupl_vl_valor," & _
                " DA," & _
                " focl_tx_RazaoSocial, " & _
                " dupl_dt_PagRec  " & _
                " )" & _
                " VALUES (" & _
                "'" & Format(NumCh, "0000000") & "'," & _
                "" & FunTrataFloat(CDbl(TDBGrid1.Columns("Valor").Value)) & "," & _
                "" & FunTrataFloat(CDbl(TDBGrid1.Columns("Desconto/Acréscimo").Value)) & "," & _
                "'" & FunNulo(UCase(TDBGrid1.Columns("Favorecido/Nominal").Value)) & "', " & _
                "" & FunNuloData(DtpEmissao.Value, NomeSgbd) & ")"
              ConexaoRelatorio.Execute XLT_SQL
                            
            '******************REGISTRA LOG DA OPERAÇÃO**************************
            ReDim XGM_MATRIZLOG(6, 2) As Variant
            
            XGM_MATRIZLOG(0, 0) = "Fatura"
            XGM_MATRIZLOG(1, 0) = "Duplicata" 'Número da duplicata
            XGM_MATRIZLOG(2, 0) = "Valor"
            XGM_MATRIZLOG(3, 0) = "Conta"
            XGM_MATRIZLOG(4, 0) = "Doc. Pagto/Rec"
            XGM_MATRIZLOG(5, 0) = "Data Pagto/Rec"
            XGM_MATRIZLOG(0, 1) = TDBGrid1.Columns("Fatura").Value
            XGM_MATRIZLOG(1, 1) = TDBGrid1.Columns("Duplicata").Value
            XGM_MATRIZLOG(2, 1) = TDBGrid1.Columns("Valor").Value
            XGM_MATRIZLOG(3, 1) = CboCCorrente2.Text
            XGM_MATRIZLOG(4, 1) = Format(NumCh, "0000000")
            XGM_MATRIZLOG(5, 1) = FunNuloData(DtpEmissao.Value, NomeSgbd)
            
            Call subRegistraLog("TelaDuplicatas", "1", funCriaDescricaoLog(XGM_MATRIZLOG, EFETIVAR, PAGAMENTO_CHEQUE))
            '*******************************************************************
              
            Conexao.CommitTrans

            NumCh = NumCh + 1
        End If
        TDBGrid1.MoveNext
    Wend

    'Abre os recordsets e verificar se eles possuem dados
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM #CHEQUES")
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        FrmRelChEmitidos.MousePointer = vbDefault
        Exit Sub
    End If

    'Abre o relatório
    FrmVisRelatorios.Caption = "Cheques"
    
    'Impresao de cheques do Santander
    If DatConta.Recordset.Fields("banc_cd_codigo") <> "353" Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\Cheques.rpt")
    Else
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\ChequesSantander.rpt")
    End If
    
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1

    '********** Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields
    End With
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""

    ConexaoRelatorio.Execute "DROP TABLE #CHEQUES"
Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Conexao.RollbackTrans
    Exit Sub
End Sub
Sub subImpChSelOutrosBancos(NumCh As Double)

'Essa função imprime todos os cheques que foram selecionados

    On Error GoTo TrataErro:
 
    Dim TamanhoPapel As Single
    Dim LargPapel As Single, AltPapel As Single
    Dim contch As Double
    Dim XLT_VERSO As String

    contch = NumCh 'auxiliar na emissao dos versos

    Dim RecebeCampo As String
    Dim ResPadrao As Object
    Dim GuardaY, GuardaX As Single
    Dim XValPag As Double 'Armazena o valor total do pagamento, com os acréscimos e saldos incluídos

    '***************CONTABILIDADE*******************
    'possui o módulo de contabilidade
    If XGB_PQUALICONT Then
        If funMesFechado(DtpEmissao.Value) <> "A" Then
            MsgBox "Não é possível efetivar o pagamento nessa data, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
    End If
    '***********************************************
    Open "lpt1" For Output As #1
    'Open "D0T4_001" For Output As #1
    
    TDBGrid1.MoveFirst
    While Not (TDBGrid1.EOF)
        If (TDBGrid1.Columns("Seleção").Value = "S") And (TDBGrid1.Columns("Nº Doc. Pagto.") = "") Then

            If TDBGrid1.Columns("Desconto/Acréscimo").Value <> "" Then
                XValPag = CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("Desconto/Acréscimo").Value)
            Else
                XValPag = TDBGrid1.Columns("Valor").Value
            End If

            SubQOpenRecordset ResPadrao, "SELECT * FROM Bancos WHERE banc_cd_codigo=" & DatConta.Recordset.Fields("banc_cd_codigo"), "Estatico"

            If ResPadrao.EOF And ResPadrao.BOF Then
                If MsgBox("O banco deve estar cadastrado!", vbInformation + vbOK, "ATENÇÃO") = vbOK Then
                    Exit Sub
                End If
            End If

            'Valor do cheque
            RecebeCampo = FunNulo(Format$(XValPag, "standard"))
            Print #1, Space(54); Chr(27) + "E" + RecebeCampo

            'Valor do cheque por extenso
            RecebeCampo = funExtenso(XValPag)

            Dim XFim As Single, final As Integer, x As Integer
            Dim linha1 As String
            Dim linha2 As String

            XFim = 17 - ResPadrao!banc_vl_colext 'em centimetros
            If Len(RecebeCampo) <= 54 Then ' máximo suportado em uma linha de cheque com fonte 10
                final = Len(RecebeCampo)
            Else
                final = 54
            End If

            If Len(RecebeCampo) > 54 Then
               Do While Mid(RecebeCampo, final, 1) <> " "
                  final = final - 1
               Loop
               linha1 = Mid(RecebeCampo, 1, final)
               linha2 = Mid(RecebeCampo, final + 1, Len(RecebeCampo) - final)
            Else
               linha1 = RecebeCampo
               linha2 = ""
            End If
            
            linha1 = Trim(linha1)
            linha2 = Trim(linha2)
            
            If Len(RecebeCampo) <= 54 And linha2 = "" Then
                While Len(linha1) < 54
                    linha1 = linha1 + "*"
                Wend
            End If
            
            If Len(RecebeCampo) > 54 And linha2 <> "" Then
                'While Printer.TextWidth(linha2) < (XFim + 2)
                While Len(linha2) < 56
                    linha2 = linha2 + "*"
                Wend
            End If
            
            Print #1, Chr(27) + "F", Chr(27) + "k0" + "" 'desativa negrito e seta fonte para Times
            Print #1, Space(2), linha1
            Print #1, ""
            Print #1, linha2
            
            RecebeCampo = " " + FunNulo(UCase(TDBGrid1.Columns("Favorecido/Nominal").Value))
            
            Print #1, ""
            Print #1, funTiraAcento(RecebeCampo, True)
            
            RecebeCampo = FunNulo(UCase(TxtCidade.Text))
            RecebeCampo = RecebeCampo + Space(5) + Format$(DtpEmissao.Value, "DD")
            RecebeCampo = RecebeCampo + Space(4) + funCalculaMes(Format$(DtpEmissao.Value, "MM"))
            RecebeCampo = "  " + RecebeCampo + Space(7) + Format$(DtpEmissao.Value, "YYYY")
            Print #1, ""
            Print #1, Space(25), RecebeCampo
            Print #1, ""
            Print #1, ""
            Print #1, ""
            Print #1, ""
            Print #1, ""
            Print #1, ""
            Print #1, ""
            Print #1, ""
            Print #1, ""
            
            ResPadrao.Close
            Conexao.BeginTrans

            Conexao.Execute "UPDATE Duplicatas SET dupl_tx_docpagrec = '" & Format(NumCh, "0000000") & "', dupl_tx_status='R',dupl_dt_pagrec = " & FunNuloData(DtpEmissao.Value, NomeSgbd) & "," & _
                            "coco_cd_codigo='" & CboCCorrente2.BoundText & "' WHERE  dupl_cd_duplicata= " & TDBGrid1.Columns("Cód. Duplicata").Value
            TDBGrid1.Columns("Nº Doc. Pagto.") = Format(NumCh, "0000000")
            TDBGrid1.Columns("CodContaCorrente") = CboCCorrente2.BoundText
            TDBGrid1.Columns("Conta Corrente") = CboCCorrente2.Text

            'GRAVAÇÃO DO VERSO
            XLT_VERSO = TDBGrid1.Columns("RazaoSocial") + " - " + TDBGrid1.Columns("Nota Fiscal") + " - " + TDBGrid1.Columns("Descrição")
            Conexao.Execute "INSERT INTO VersoCheques(coco_cd_codigo,vech_tx_numcheque,vech_tx_descricaonominal,vech_tx_descricaoverso) " & _
            " VALUES (" & CboCCorrente2.BoundText & ",'" & Format(NumCh, "0000000") & "','" & FunTrataString(FunNulo(CboNominal.Text)) & "','" & FunTrataString(XLT_VERSO) & "')"

            If (TDBGrid1.Columns("Nº Doc. Pagto.")) = TxtNroCheque.Text Then
                TDBGrid1.Columns("Verso") = "S"
            End If

            subAtualizaNotasFiscais (TDBGrid1.Columns("Fatura"))

            Conexao.CommitTrans

            NumCh = NumCh + 1
        End If
        TDBGrid1.MoveNext
    Wend
    Close #1
    
Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Conexao.RollbackTrans
    Exit Sub
End Sub


Sub subImpChSel(NumCh As Double)

On Error GoTo TrataErro:
 
    Dim rs As ADODB.Recordset
    Dim XLT_VERSO As String
    Dim RecebeCampo As String
    Dim XValPag As Double 'Armazena o valor total do pagamento, com os acréscimos e saldos incluídos
    Dim XFim As Single, final As Integer
    Dim linha1 As String 'Primeira Linha do valor extenso do Cheque
    Dim linha2 As String 'Segunda Linha do valor Extenso do Cheque
    Dim XLI_QTDCHEQUE As Integer 'Quantidade de cheques a serem impressos
    Dim XLI_QTDIMPRESSOS As Integer 'Quantidade de cheques impressos
    Dim XLI_PRINTER As Integer 'IMPRESSORA
    Dim XLB_TRANSACAOATIVA  As Boolean
    Dim XLB_ARQUIVOABERTO  As Boolean
    Dim XLL_NUMEROCHEQUE As Double
           
    Dim XLB_CONTABILIZOU As Boolean
    

    '***************CONTABILIDADE*******************
    'possui o módulo de contabilidade
    If XGB_PQUALICONT Then
        If funMesFechado(DtpEmissao.Value) <> "A" Then
            MsgBox "Não é possível efetivar o pagamento nessa data, pois o mês contábil já foi fechado. " + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
    End If
    '***********************************************
    
    TDBGrid1.MoveFirst
    
    'Contar a quantidade de cheques que serão impressos
    While Not (TDBGrid1.EOF)
        If (TDBGrid1.Columns("Seleção").Value = "S") Then
            XLI_QTDCHEQUE = XLI_QTDCHEQUE + 1
        End If
        TDBGrid1.MoveNext
    Wend
    
    TDBGrid1.MoveFirst
   
    'o numero do cheque sera incrementado duas vezes
    'na primeira vez para dar baixa nas duplicatas
    'na segunda vez para imprimir o cheque
    XLL_NUMEROCHEQUE = NumCh
    
    While Not (TDBGrid1.EOF)
        If (TDBGrid1.Columns("Seleção").Value = "S") And (TDBGrid1.Columns("Nº Doc. Pagto.") = "") Then

            TDBGrid1.Columns("Nº Doc. Pagto.") = Format(XLL_NUMEROCHEQUE, "0000000")
            TDBGrid1.Columns("CodContaCorrente") = CboCCorrente2.BoundText
            TDBGrid1.Columns("Conta Corrente") = CboCCorrente2.Text
            
            Conexao.BeginTrans
            
            XLB_TRANSACAOATIVA = True
    
            Conexao.Execute _
            "UPDATE Duplicatas WITH (ROWLOCK) " & _
            "SET " & _
            "   dupl_tx_docpagrec = '" & Format(XLL_NUMEROCHEQUE, "0000000") & "', " & _
            "   dupl_tx_status = 'R', " & _
            "   dupl_dt_pagrec = " & FunNuloData(DtpEmissao.Value, NomeSgbd) & ", " & _
            "   coco_cd_codigo = '" & CboCCorrente2.BoundText & "' " & _
            "WHERE  " & _
            "   dupl_cd_duplicata = " & TDBGrid1.Columns("Cód. Duplicata").Value

            'GRAVAÇÃO DO VERSO
            XLT_VERSO = TDBGrid1.Columns("RazaoSocial") + " - " + TDBGrid1.Columns("Nota Fiscal") + " - " + TDBGrid1.Columns("Descrição")
            
            Conexao.Execute _
            "INSERT INTO VersoCheques WITH (ROWLOCK) " & _
            "(" & _
            "   coco_cd_codigo, " & _
            "   vech_tx_numcheque, " & _
            "   vech_tx_descricaonominal, " & _
            "   vech_tx_descricaoverso" & _
            ") " & _
            "VALUES " & _
            "( " & _
                CboCCorrente2.BoundText & ",'" & _
                Format(XLL_NUMEROCHEQUE, "0000000") & "','" & _
                FunTrataString(FunNulo(CboNominal.Text)) & "','" & _
                FunTrataString(XLT_VERSO) & _
            "')"

            If (TDBGrid1.Columns("Nº Doc. Pagto.")) = XLL_NUMEROCHEQUE Then
                TDBGrid1.Columns("Verso") = "S"
            End If
            
            Conexao.CommitTrans
            
            XLB_TRANSACAOATIVA = False
            XLB_CONTABILIZOU = False
            
            subAtualizaNotasFiscais (TDBGrid1.Columns("Fatura"))
        
            XLB_CONTABILIZOU = True
            
            
            '******************REGISTRA LOG DA OPERAÇÃO**************************
            ReDim XGM_MATRIZLOG(6, 2) As Variant
            
            XGM_MATRIZLOG(0, 0) = "Fatura"
            XGM_MATRIZLOG(1, 0) = "Duplicata" 'Número da duplicata
            XGM_MATRIZLOG(2, 0) = "Valor"
            XGM_MATRIZLOG(3, 0) = "Conta"
            XGM_MATRIZLOG(4, 0) = "Doc. Pagto/Rec"
            XGM_MATRIZLOG(5, 0) = "Data Pagto/Rec"
            XGM_MATRIZLOG(0, 1) = TDBGrid1.Columns("Fatura").Value
            XGM_MATRIZLOG(1, 1) = TDBGrid1.Columns("Duplicata").Value
            XGM_MATRIZLOG(2, 1) = TDBGrid1.Columns("Valor").Value
            XGM_MATRIZLOG(3, 1) = CboCCorrente2.Text
            XGM_MATRIZLOG(4, 1) = Format(XLL_NUMEROCHEQUE, "0000000")
            XGM_MATRIZLOG(5, 1) = FunNuloData(DtpEmissao.Value, NomeSgbd)
            
            Call subRegistraLog("TelaDuplicatas", "1", funCriaDescricaoLog(XGM_MATRIZLOG, EFETIVAR, PAGAMENTO_CHEQUE))
            '*******************************************************************
    
            
            
            XLL_NUMEROCHEQUE = XLL_NUMEROCHEQUE + 1
            TxtNroCheque.Text = XLL_NUMEROCHEQUE
        End If
        
        TDBGrid1.MoveNext
    Wend
    

GoTo Impressao
  
    
TrataErro:

    If XLB_TRANSACAOATIVA Then Conexao.RollbackTrans
    
    funTrataErros (ComMensagem)
    
    If Not XLB_CONTABILIZOU Then
    
        Conexao.Execute _
        "DELETE FROM VersoCheques " & _
        "WHERE " & _
        "   coco_cd_codigo = '" & CboCCorrente2.BoundText & "' AND " & _
        "   vech_tx_numcheque = '" & Format(XLL_NUMEROCHEQUE, "0000000") & "'"
        
        
        Conexao.Execute _
        "UPDATE Duplicatas " & _
        "SET " & _
        "   dupl_tx_docpagrec = NULL, " & _
        "   dupl_tx_status = 'C', " & _
        "   dupl_dt_pagrec = NULL " & _
        "WHERE  " & _
        "   dupl_cd_duplicata = " & TDBGrid1.Columns("Cód. Duplicata").Value & " AND " & _
        "   dupl_tx_docpagrec = '" & Format(XLL_NUMEROCHEQUE, "0000000") & "' AND " & _
        "   dupl_dt_pagrec = " & FunNuloData(DtpEmissao.Value, NomeSgbd) & " AND " & _
        "   coco_cd_codigo = '" & CboCCorrente2.BoundText & "' "
    
        TDBGrid1.Columns("Banco") = CboCCorrente2.BoundText
    End If
    
    TDBGrid1.Columns("Nº Doc. Pagto.") = ""
    
    
Impressao:
    
On Error GoTo TrataErroImpressao

    XLI_PRINTER = FreeFile
    Open "LPT1" For Output As #XLI_PRINTER
    
    XLB_ARQUIVOABERTO = True
    
    TDBGrid1.MoveFirst
    
    
    
    TxtNroCheque.Text = NumCh
    XLL_NUMEROCHEQUE = NumCh
           
    XLI_QTDIMPRESSOS = 0
    
    TDBGrid1.MoveFirst
    
    '**************************CONFIGURANDO O CHEQUES - IMPRIMINDO PELA PORTA DA IMPRESSORA******************************
    While Not (TDBGrid1.EOF)
         If (TDBGrid1.Columns("Seleção").Value = "S") And (TDBGrid1.Columns("Nº Doc. Pagto.") = Format(XLL_NUMEROCHEQUE, "0000000")) Then
                  
            
            XLI_QTDIMPRESSOS = XLI_QTDIMPRESSOS + 1
            '***** Impressão do Cheque *****
            XValPag = CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("Desconto/Acréscimo").Value)
        
            'Impressão de cheques do banco Santander Banespa
            If (TDBGrid1.Columns("Banco") = "353") Or (TDBGrid1.Columns("Banco") = "33") Or (TDBGrid1.Columns("Banco") = "033" Or TDBGrid1.Columns("Banco") = "341") Then 'Impressão de Cheques do Santander
                
                'Valor do cheque
                RecebeCampo = FunNulo(Format$(XValPag, "standard"))
                                
                Print #XLI_PRINTER, Chr(27) + Chr(0) & "";
                Print #XLI_PRINTER, Space(39), Space(17 - Len(RecebeCampo)) & RecebeCampo
            
                'Valor do cheque por extenso
                RecebeCampo = funExtenso(XValPag)
            
                'máximo suportado em uma linha de cheque com fonte 10
                If Len(RecebeCampo) <= 54 Then final = Len(RecebeCampo) Else final = 54
            
                If Len(RecebeCampo) > 54 Then
                    While Mid(RecebeCampo, final, 1) <> " "
                        final = final - 1
                    Wend
                    linha1 = Mid(RecebeCampo, 1, final)
                    linha2 = Mid(RecebeCampo, final + 1, Len(RecebeCampo) - final)
                Else
                   linha1 = RecebeCampo
                   linha2 = ""
                End If
                
                linha1 = Space(7) & Trim(linha1)
                linha2 = Trim(linha2)
                
                If Len(RecebeCampo) <= 54 And linha2 = "" Then
                    While Len(linha1) < 54
                        linha1 = linha1 + "*"
                    Wend
                End If
                
                If Len(RecebeCampo) > 54 And linha2 <> "" Then
                    While Len(linha2) < 56
                        linha2 = linha2 + "*"
                    Wend
                End If
                
                'Print #XLI_PRINTER, Chr(27) + Chr(51) + "3", Chr(27) + "F", Chr(27) + "k0" + "" 'desativa negrito, seta fonte para Times e imprime uma linha em branco
                
                Print #XLI_PRINTER, ""
                Print #XLI_PRINTER, ""
                Print #XLI_PRINTER, linha1 'imprime a primeira linha do valor por extenso do cheque
                                
                'Continuacao do valor do cheque por extenso
                If linha2 <> "" Then
                    'Print #XLI_PRINTER, Tab(5); Chr(27) + Chr(50) + linha2
                    Print #XLI_PRINTER, linha2
                Else
                    'Print #XLI_PRINTER, Chr(27) + Chr(50) + linha2
                    Print #XLI_PRINTER, linha2
                End If
                
                
                
                Print #XLI_PRINTER, "" 'imprime linha em branco
                Print #XLI_PRINTER, "" 'imprime linha em branco
                Print #XLI_PRINTER, "" 'imprime linha em branco
                
                'Texto para cheque nominal
                RecebeCampo = FunNulo(UCase(TDBGrid1.Columns("Favorecido/Nominal").Value))
                Print #XLI_PRINTER, funTiraAcento(RecebeCampo, True)
                
                   
                Print #XLI_PRINTER, "" 'imprime linha em branco
                
                'Cidade
                RecebeCampo = FunNulo(UCase(TxtCidade.Text))
                
                'Dia
                RecebeCampo = RecebeCampo + Space(3) + Format$(DtpEmissao.Value, "DD")
                
                'Mês
                RecebeCampo = RecebeCampo + Space(2) + funTiraAcento(funCalculaMes(Format$(DtpEmissao.Value, "MM")), True)
                
                'Ano
                RecebeCampo = "  " + RecebeCampo + Space(9) + Format$(DtpEmissao.Value, "YYYY")
                 
                
                Print #XLI_PRINTER, Tab(27), RecebeCampo 'imprime cidade e data do cheque
                
                'Quando estiver imprimindo o último cheque
                'não deverá imprimir espaços para que os proximos chegues imprimam corretamente
                If XLI_QTDCHEQUE <> XLI_QTDIMPRESSOS Then
                    
'                    If (XLI_QTDIMPRESSOS Mod 3 = 0) Then
'                        Print #XLI_PRINTER, Chr(27) + Chr(50) + ""
'                        Print #XLI_PRINTER, ""
'                        Print #XLI_PRINTER, ""
'                        Print #XLI_PRINTER, ""
'                        Print #XLI_PRINTER, ""
'                        Print #XLI_PRINTER, ""
'                        Print #XLI_PRINTER, ""
'                        Print #XLI_PRINTER, ""
'                        Print #XLI_PRINTER, ""
'                        Print #XLI_PRINTER, ""
'
'                    Else
                        'Print #XLI_PRINTER, Chr(27) + Chr(50) + ""
                        Print #XLI_PRINTER, ""
                        Print #XLI_PRINTER, ""
                        Print #XLI_PRINTER, ""
                        Print #XLI_PRINTER, ""
                        Print #XLI_PRINTER, ""
                        Print #XLI_PRINTER, ""
                        Print #XLI_PRINTER, ""
                        Print #XLI_PRINTER, ""
                        Print #XLI_PRINTER, ""
                        Print #XLI_PRINTER, ""
                        Print #XLI_PRINTER, ""
                        Print #XLI_PRINTER, ""
                        Print #XLI_PRINTER, ""
                        
                    'End If
                    
                End If
                
            'Impressão de Cheque de Outros Bancos
            Else
                            
                'Valor do cheque
                RecebeCampo = FunNulo(Format$(XValPag, "standard"))
                
                'Print #XLI_PRINTER, Space(54); Chr(27) + "E" + RecebeCampo 'Coloca a fonte em negrito e imprime o valor do cheque
                Print #XLI_PRINTER, Space(54), RecebeCampo 'Coloca a fonte em negrito e imprime o valor do cheque

                                
                'Valor do cheque por extenso
                
                RecebeCampo = funExtenso(XValPag)
                
                'em centimetros
                If (TDBGrid1.Columns("Col. Ext.") = "") Then
                    SubQOpenRecordset rs, "SELECT banc_vl_colext FROM Bancos WHERE banc_cd_codigo = " & TDBGrid1.Columns("Banco"), "Estatico"
                    
                    If rs.EOF And rs.BOF Then
                        TDBGrid1.Columns("Col. Ext.") = rs("banc_vl_colext").Value
                    Else
                        TDBGrid1.Columns("Col. Ext.") = "2,7"
                    End If
                    rs.Close
                End If
          
                XFim = 17 - TDBGrid1.Columns("Col. Ext.").Value  'em centimetros
                ' máximo suportado em uma linha de cheque com fonte 10
                If Len(RecebeCampo) <= 54 Then final = Len(RecebeCampo) Else final = 54
              
                If Len(RecebeCampo) > 54 Then
                    Do While Mid(RecebeCampo, final, 1) <> " "
                      final = final - 1
                    Loop
                    linha1 = Mid(RecebeCampo, 1, final)
                    linha2 = Mid(RecebeCampo, final + 1, Len(RecebeCampo) - final)
                Else
                    linha1 = RecebeCampo
                    linha2 = ""
                End If
                linha1 = Trim(linha1)
                linha2 = Trim(linha2)
                
                If Len(RecebeCampo) <= 54 And linha2 = "" Then
                    While Len(linha1) < 54
                        linha1 = linha1 + "*"
                    Wend
                End If
                
                If Len(RecebeCampo) > 54 And linha2 <> "" Then
                
                    While Len(linha2) < 56
                        linha2 = linha2 + "*"
                    Wend
                End If
                'Print #XLI_PRINTER, Chr(27) + "F", Chr(27) + "k0" + "" 'desativa negrito e seta fonte para Times
                
                Print #XLI_PRINTER, Space(2), linha1
                'Continuacao do cheque
                
                Print #XLI_PRINTER, ""
                Print #XLI_PRINTER, linha2
                
                'Texto para cheque nominal
                RecebeCampo = " " + FunNulo(UCase(TDBGrid1.Columns("Favorecido/Nominal").Value))
                
                Print #XLI_PRINTER, ""
                Print #XLI_PRINTER, funTiraAcento(RecebeCampo, True)

                'CidadeDia
                RecebeCampo = FunNulo(UCase(TxtCidade.Text))
                
                'DiA
                RecebeCampo = RecebeCampo + Space(5) & Format$(DtpEmissao.Value, "DD")
                
                'Mes
                RecebeCampo = RecebeCampo + Space(4) & funTiraAcento(funCalculaMes(Format$(DtpEmissao.Value, "MM")), True)
                
                'Ano
                RecebeCampo = "  " + RecebeCampo + Space(5) & Format$(DtpEmissao.Value, "YYYY")
                Print #XLI_PRINTER, ""
                Print #XLI_PRINTER, Space(25), RecebeCampo
                
                Print #XLI_PRINTER, ""
                Print #XLI_PRINTER, ""
                Print #XLI_PRINTER, ""
                Print #XLI_PRINTER, ""
                Print #XLI_PRINTER, ""
                Print #XLI_PRINTER, ""
                Print #XLI_PRINTER, ""
                Print #XLI_PRINTER, ""
                Print #XLI_PRINTER, ""
            End If


            XLL_NUMEROCHEQUE = XLL_NUMEROCHEQUE + 1
            TxtNroCheque.Text = XLL_NUMEROCHEQUE
        
        End If
        
        TDBGrid1.MoveNext
    Wend
    
    Close #XLI_PRINTER
    XLB_ARQUIVOABERTO = False

    

    Exit Sub

TrataErroImpressao:
    
    If XLB_ARQUIVOABERTO Then Close #XLI_PRINTER

    funTrataErros (ComMensagem)
End Sub
Sub subImpChSelANTIGA(NumCh As Double)

'Essa função imprime todos os cheques que foram selecionados

    On Error GoTo TrataErro:

    Dim TamanhoPapel As Single
    Dim LargPapel As Single, AltPapel As Single
    Dim contch As Double
    Dim XLT_VERSO As String
    Dim XLO_IMPRESSORA As Printer
    Dim XLT_IMPRESSORA As String

    contch = NumCh 'auxiliar na emissao dos versos

    'Nome da impressora padrão
    XLT_IMPRESSORA = Printer.DeviceName
    FrmImpressora.Show vbModal

    Printer.ScaleMode = 7  'vbCentimeters
    Printer.Orientation = 1  'Portrait

    LargPapel = 17.7
    AltPapel = 7.7

    If Printer.Height > 4400 Then
        Printer.Height = Printer.ScaleY(7.7, vbCentimeters, vbTwips) 'Seta a altura
        Printer.Width = Printer.ScaleX(17.7, vbCentimeters, vbTwips) 'Seta a largurar
    End If

    TamanhoPapel = Printer.PaperSize

    Dim RecebeCampo As String
    Dim ResPadrao As Object
    Dim GuardaY, GuardaX As Single
    Dim XValPag As Double 'Armazena o valor total do pagamento, com os acréscimos e saldos incluídos

    '***************CONTABILIDADE*******************
    'possui o módulo de contabilidade
    If XGB_PQUALICONT Then
        If funMesFechado(DtpEmissao.Value) <> "A" Then
            MsgBox "Não é possível efetivar o pagamento nessa data, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
    End If
    '***********************************************
    TDBGrid1.MoveFirst
    While Not (TDBGrid1.EOF)
        If (TDBGrid1.Columns("Seleção").Value = "S") And (TDBGrid1.Columns("Nº Doc. Pagto.") = "") Then
            'ImprimeCheque Formulario, TDBGrid1.Columns("Valor").Value, DatConta.Recordset.Fields("banc_cd_codigo"), TxtCidade.Text, TDBGrid1.Columns("Favorecido/Nominal").Value, MskEmissao.Text
            '***** Impressão do Cheque *****

            If TDBGrid1.Columns("Desconto/Acréscimo").Value <> "" Then
                XValPag = CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("Desconto/Acréscimo").Value)
            Else
                XValPag = TDBGrid1.Columns("Valor").Value
            End If

            SubQOpenRecordset ResPadrao, "SELECT * FROM Bancos WHERE banc_cd_codigo=" & DatConta.Recordset.Fields("banc_cd_codigo"), "Estatico"

            If ResPadrao.EOF And ResPadrao.BOF Then
                If MsgBox("O banco deve estar cadastrado!", vbInformation + vbOK, "ATENÇÃO") = vbOK Then
                    Exit Sub
                End If
            End If

            'Valor do cheque
            Printer.CurrentY = ResPadrao!banc_vl_linvalor - 0.5
            RecebeCampo = FunNulo(Format$(XValPag, "standard"))
            subQuebraTexto RecebeCampo, ResPadrao!banc_vl_colvalor, 4, 11, "TIMES", True, False

            'Valor do cheque por extenso
            Printer.CurrentY = ResPadrao!banc_vl_linext - 0.5
            GuardaY = Printer.CurrentY
            RecebeCampo = funExtenso(XValPag)

            Dim XFim As Single, final As Integer, x As Integer
            Dim linha1 As String
            Dim linha2 As String

            XFim = 17 - ResPadrao!banc_vl_colext 'em centimetros
            If Len(RecebeCampo) <= 68 Then ' máximo suportado em uma linha de cheque com fonte 10
                final = Len(RecebeCampo)
            Else
                final = 68
            End If

            If Printer.TextWidth(RecebeCampo) > XFim Then
               Do While Mid(RecebeCampo, final, 1) <> " " And (Printer.TextWidth(Left(RecebeCampo, (Len(RecebeCampo) - final))) > XFim)
                  final = final - 1
               Loop
               linha1 = Mid(RecebeCampo, 1, final)
               linha2 = Mid(RecebeCampo, final + 1, Len(RecebeCampo) - final)
            Else
               linha1 = RecebeCampo
               linha2 = ""
            End If
            linha1 = Trim(linha1)
            linha2 = Trim(linha2)
            If Printer.TextWidth(linha1) < XFim And linha2 = "" Then
                While Printer.TextWidth(linha1) < XFim
                    linha1 = linha1 + "*"
                Wend
            End If
            If Printer.TextWidth(linha2) < (XFim + 2) Then
                While Printer.TextWidth(linha2) < (XFim + 2)
                    linha2 = linha2 + "*"
                Wend
            End If

            subImprimeTexto linha1, ResPadrao!banc_vl_colext, Printer.CurrentY, 10, "arial", False, False

            'Continuacao do cheque
            Printer.CurrentY = GuardaY + 0.7
            GuardaY = Printer.CurrentY
            subImprimeTexto linha2, ResPadrao!banc_vl_colext - 2, Printer.CurrentY, 10, "arial", False, False

            'Texto para cheque nominal
            Printer.CurrentY = GuardaY + 0.8 '= 2.4
            RecebeCampo = FunNulo(UCase(TDBGrid1.Columns("Favorecido/Nominal").Value))
            subQuebraTexto RecebeCampo, 1, 15, 10, "ARIAL", False, False

            'CidadeDia
            Printer.CurrentY = ResPadrao!banc_vl_lindata - 0.5
            GuardaY = Printer.CurrentY
            Printer.CurrentX = ResPadrao!banc_vl_coldata
            GuardaX = Printer.CurrentX
            RecebeCampo = FunNulo(UCase(TxtCidade.Text))
            subQuebraTexto RecebeCampo, GuardaX, 2.8, 10, "Arial", False, False

            'Dia
            Printer.CurrentY = GuardaY
            GuardaX = GuardaX + 3
            RecebeCampo = Format$(DtpEmissao.Value, "DD")
            subQuebraTexto RecebeCampo, GuardaX, 1, 10, "Arial", False, False

            'Mes
            Printer.CurrentY = GuardaY
            GuardaX = GuardaX + 1.5
            RecebeCampo = funCalculaMes(Format$(DtpEmissao.Value, "MM"))
            subQuebraTexto RecebeCampo, GuardaX, 3.3, 10, "Arial", False, False

            'Ano
            Printer.CurrentY = GuardaY
            GuardaY = Printer.CurrentY
            GuardaX = GuardaX + 3.7
            RecebeCampo = Format$(DtpEmissao.Value, "YYYY")
            subQuebraTexto RecebeCampo, GuardaX, 1.2, 10, "ARIAL", False, False

            ResPadrao.Close

            Printer.NewPage

            Conexao.BeginTrans

            Conexao.Execute "UPDATE Duplicatas SET dupl_tx_docpagrec = '" & Format(NumCh, "0000000") & "', dupl_tx_status='R',dupl_dt_pagrec = " & FunNuloData(DtpEmissao.Value, NomeSgbd) & "," & _
                            "coco_cd_codigo='" & CboCCorrente2.BoundText & "' WHERE  dupl_cd_duplicata= " & TDBGrid1.Columns("Cód. Duplicata").Value
            TDBGrid1.Columns("Nº Doc. Pagto.") = Format(NumCh, "0000000")
            TDBGrid1.Columns("CodContaCorrente") = CboCCorrente2.BoundText
            TDBGrid1.Columns("Conta Corrente") = CboCCorrente2.Text

            'GRAVAÇÃO DO VERSO
            XLT_VERSO = TDBGrid1.Columns("RazaoSocial") + " - " + TDBGrid1.Columns("Nota Fiscal") + " - " + TDBGrid1.Columns("Descrição")
            Conexao.Execute "INSERT INTO VersoCheques(coco_cd_codigo,vech_tx_numcheque,vech_tx_descricaonominal,vech_tx_descricaoverso) " & _
            " VALUES (" & CboCCorrente2.BoundText & ",'" & Format(NumCh, "0000000") & "','" & FunTrataString(FunNulo(CboNominal.Text)) & "','" & FunTrataString(XLT_VERSO) & "')"

            If (TDBGrid1.Columns("Nº Doc. Pagto.")) = TxtNroCheque.Text Then
                TDBGrid1.Columns("Verso") = "S"
            End If

            subAtualizaNotasFiscais (TDBGrid1.Columns("Fatura"))

            Conexao.CommitTrans

            NumCh = NumCh + 1
        End If
        TDBGrid1.MoveNext
    Wend

    '**** Impressão do Verso ******
    TDBGrid1.MoveFirst
    While Not (TDBGrid1.EOF)
        If (TDBGrid1.Columns("Seleção").Value = "S") And (TDBGrid1.Columns("Nº Doc. Pagto.") = "") Then
            'Verso
            If Formulario.TxtVerso.Text <> "" Then
                Printer.EndDoc
                If MsgBox("Confirma impressão dos versos dos cheques?", vbQuestion + vbYesNo, "ATENÇÃO") = vbYes Then
                    Printer.CurrentY = Printer.CurrentY + 0.5
                    RecebeCampo = Formulario.TxtVerso.Text
                    subQuebraTexto RecebeCampo, 4, 13.5, 10, "ARIAL", False, False
                    Printer.EndDoc
                End If
            End If
        End If
        TDBGrid1.MoveNext
    Wend

    Printer.EndDoc
    'Retorna para a impressora padrão
    For Each XLO_IMPRESSORA In Printers
      If XLO_IMPRESSORA.DeviceName = XLT_IMPRESSORA Then
        Set Printer = XLO_IMPRESSORA
        Exit For
      End If
    Next
    
Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Conexao.RollbackTrans
    Exit Sub
End Sub

Sub subImpBordero1(XNumBordero As String)

    'Essa função imprime um Borderô para os registros selecionados

    On Error GoTo TrataErro:
    Dim GuardaY As Single
    Dim LargPapel As Single, AltPapel As Single, AreaImpressao As Single
    Dim TitRel As String
    Dim RecebeCampo As Variant
    Dim GuardaX As Single, GuardaYInicial As Single
    Dim QuebraY As Single
    Dim ImprimirLinha As Boolean
    Dim Xvalor As Double
        
    TitRel = "Borderô Nº: " + XNumBordero
    
    Printer.ScaleMode = 7  'vbCentimeters
    
    Printer.Orientation = 1  'Portrait
    LargPapel = Printer.Width / 567   'Convertendo Twips para Cms
    AltPapel = Printer.Height / 567   'Convertendo Twips para Cms
    
    subRodape 2, AltPapel, TitRel
    subCabecalho_Listagem_Relatorio TitRel
    GuardaY = Printer.CurrentY
    GuardaYInicial = Printer.CurrentY
    
    AreaImpressao = AltPapel - AltRodape      ' Variável setada em Rodape()
    
    subImprimeTexto "Autorizamos Solicitamos a emissão de DOC abaixo discriminado através de Débito em nossa Conta Corrente ", 2, GuardaY, 10, "Arial", False, False
    GuardaY = Printer.CurrentY + 0.1
    subImprimeTexto "Em: " & Format(DtpEmissao2.Value, "dd/mm/yy"), 2, GuardaY, 10, "Arial", False, False
    
    GuardaY = Printer.CurrentY + 0.1
    DatConta.Recordset.Bookmark = CboCCBordero.SelectedItem
    subImprimeTexto DatConta.Recordset.Fields("banc_tx_descricao") + " - AG: " + DatConta.Recordset.Fields("coco_cd_agencia") + " - C/C: " + DatConta.Recordset.Fields("coco_tx_conta"), 2, GuardaY, 10, "Arial", False, False
    
    GuardaY = Printer.CurrentY + 0.6
    Printer.CurrentY = GuardaY
    GuardaY = Printer.CurrentY + 0.2
    subImprimeLinha 2, 20, 3
    subImprimeTexto "NUM. DOC.", 2, GuardaY, 9, "Arial", True, False
    subImprimeTexto "PARCELA", 6.2, GuardaY, 9, "Arial", True, False
    subImprimeTexto "FAVORECIDO/NOMINAL", 9.2, GuardaY, 9, "Arial", True, False
    subImprimeTexto "VALOR", 17.2, GuardaY, 9, "Arial", True, False
    subImprimeLinha 11.6, 15.7, 1
    subImprimeLinha 15.9, 20, 1
    GuardaY = Printer.CurrentY + 0.2
    subImprimeLinha 2, 20, 3
    Printer.Print ""
    
    TDBGrid1.MoveFirst
    If Not (TDBGrid1.EOF And TDBGrid1.BOF) Then
        While Not (TDBGrid1.EOF)
            If (TDBGrid1.Columns("Seleção").Value = "S") Then
                If Printer.CurrentY >= (AreaImpressao - 0.35) Then
                    Printer.NewPage
                    subRodape 2, AltPapel, TitRel
                    subCabecalho_Listagem (TitRel)
                    
                    subImprimeLinha 2, 20, 3
                    GuardaY = Printer.CurrentY + 0.1
                    subImprimeTexto "NUM. DOC.", 2, GuardaY, 9, "Arial", True, False
                    subImprimeTexto "PARCELA", 6.2, GuardaY, 9, "Arial", True, False
                    subImprimeTexto "FAVORECIDO/NOMINAL", 9.2, GuardaY, 9, "Arial", True, False
                    subImprimeTexto "VALOR", 17.2, GuardaY, 9, "Arial", True, False
                    subImprimeLinha 11.6, 15.7, 1
                    subImprimeLinha 15.9, 20, 1
                    GuardaY = Printer.CurrentY + 0.1
                    subImprimeLinha 2, 20, 3
                    Printer.Print ""
                End If
                
                GuardaY = Printer.CurrentY
                RecebeCampo = TDBGrid1.Columns("Nota Fiscal")
                subQuebraTexto FunNulo(RecebeCampo), 2, 1.6, 8, "Arial", False, False
                QuebraY = Printer.CurrentY
    
                Printer.CurrentY = GuardaY
                RecebeCampo = TDBGrid1.Columns("Duplicata")
                subQuebraTexto FunNulo(RecebeCampo), 6.2, 4, 8, "Arial", False, False
                
                Printer.CurrentY = GuardaY
                RecebeCampo = TDBGrid1.Columns("Favorecido/Nominal")
                subQuebraTexto FunNulo(RecebeCampo), 9.2, 4, 8, "Arial", False, False
                
                If QuebraY < Printer.CurrentY Then
                    QuebraY = Printer.CurrentY
                End If
                
                Printer.CurrentY = GuardaY
                If TDBGrid1.Columns("Desconto/Acréscimo") <> "" Then
                    RecebeCampo = Format$((CDbl(TDBGrid1.Columns("valor")) + CDbl(TDBGrid1.Columns("Desconto/Acréscimo"))), "STANDARD")
                    Xvalor = Xvalor + (CDbl(TDBGrid1.Columns("valor")) + CDbl(TDBGrid1.Columns("Desconto/Acréscimo")))
                Else
                    RecebeCampo = Format$(TDBGrid1.Columns("valor"), "STANDARD")
                    Xvalor = Xvalor + CDbl(TDBGrid1.Columns("valor"))
                End If
                
                subQuebraTexto FunNulo(RecebeCampo), 17.2, 4, 8, "Arial", False, False
                
                Printer.CurrentY = QuebraY + 0.2
            End If
            TDBGrid1.MoveNext
        Wend
        
        GuardaY = Printer.CurrentY + 0.4
        subImprimeLinha 2, 20, 3
        GuardaY = Printer.CurrentY + 0.2
        Printer.CurrentY = GuardaY
        RecebeCampo = "TOTAL: "
        subQuebraTexto FunNulo(RecebeCampo), 2, 1.6, 9, "Arial", True, False
        QuebraY = Printer.CurrentY

        Printer.CurrentY = GuardaY
        RecebeCampo = Format$(Xvalor, "STANDARD")
        subQuebraTexto FunNulo(RecebeCampo), 17.2, 4, 8, "Arial", True, False
        
        If QuebraY < Printer.CurrentY Then
            QuebraY = Printer.CurrentY
        End If
        
        GuardaY = Printer.CurrentY + 1#
        Printer.CurrentY = GuardaY
    
        subImprimeLinha 12, 20, 3
        GuardaY = Printer.CurrentY + 0.3
        subImprimeTexto "ASSINATURA AUTORIZADA", 14, GuardaY, 9, "Arial", True, False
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

Sub subImpBordero3(XLT_BORDERO As String)
    Dim XLT_BANCO As String
       
    TelaCheques.MousePointer = vbHourglass
 
    XGT_SELECAO = ""
    XGT_CONJUNCAO = ""
    TDBGrid1.MoveFirst
    While Not TDBGrid1.EOF
        If TDBGrid1.Columns("Seleção").Value = "S" Then
            XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "(ConsFINRelFinanceiros.dupl_cd_duplicata = " & TDBGrid1.Columns("Cód. Duplicata").Value & ")"
            XGT_CONJUNCAO = " OR "

            XLT_BANCO = TDBGrid1.Columns("Conta Corrente") '"BANCO: " + DatConta.Recordset.Fields("banc_tx_descricao") + "  -  " + "AG: " + DatConta.Recordset.Fields("coco_cd_agencia") + "  -  " + "C/C: " + DatConta.Recordset.Fields("coco_tx_conta")
        End If
        TDBGrid1.MoveNext
    Wend
          
    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelFinanceiros WHERE " & XGT_SELECAO)
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        FrmRelPagtoRealizar.MousePointer = vbDefault
        Exit Sub
    End If
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
    'Carrega os relatórios
    FrmVisRelatorios.Caption = "Borderô 3"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\Bordero3.rpt")
  
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("NumBordero").Text = Chr(34) & XLT_BORDERO & Chr(34)
        .GetItemByName("CodEmpresa").Text = Chr(34) & CStr(PCodEmpresa) & Chr(34)
        .GetItemByName("Banco").Text = Chr(34) & CStr(XLT_BANCO) & Chr(34)
    End With
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    TelaCheques.MousePointer = vbDefault
End Sub

Sub subCreditoConta()
    Dim XLL_CODDUPL As Long
  
    
    On Error GoTo TrataErro:
    
    TelaCheques.MousePointer = vbHourglass
    
   
    '***************CONTABILIDADE*******************
    'possui o módulo de contabilidade
    If XGB_PQUALICONT Then
        If funMesFechado(DtpEmissao2.Value) <> "A" Then
            MsgBox "Não é possível efetivar o pagto/recebimento nessa data, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
    End If
    '***********************************************
    
    Conexao.BeginTrans
    
    TDBGrid1.MoveFirst
    While Not TDBGrid1.EOF
        If TDBGrid1.Columns("Seleção").Value = "S" And (TDBGrid1.Columns("Nº Doc. Pagto.") = "") Then
            Conexao.Execute "UPDATE Duplicatas SET " & _
                            " dupl_tx_docpagrec = '" & XFT_DOCPAGREC & "', " & _
                            " dupl_tx_status='R', " & _
                            " dupl_tx_Consolidado='S', " & _
                            " dupl_dt_pagrec = " & FunNuloData(DtpEmissao2.Value, NomeSgbd) & "," & _
                            " coco_cd_codigo='" & CboCCorrente2.BoundText & "' " & _
                            " WHERE  dupl_cd_duplicata= " & TDBGrid1.Columns("Cód. Duplicata").Value
            
            Me.TxtNroCheque.Text = XFT_DOCPAGREC
            subAtualizaNotasFiscais (TDBGrid1.Columns("Fatura"))
            TDBGrid1.Columns("Nº Doc. Pagto.") = TxtNroCheque.Text
            
            If XFT_TIPONEC = "0" Then
                XLL_CODDUPL = TDBGrid1.Columns("Cód. Duplicata").Value
            End If
                        
            '******************REGISTRA LOG DA OPERAÇÃO**************************
            ReDim XGM_MATRIZLOG(6, 2) As Variant
            
            XGM_MATRIZLOG(0, 0) = "Fatura"
            XGM_MATRIZLOG(1, 0) = "Duplicata" 'Número da duplicata
            XGM_MATRIZLOG(2, 0) = "Valor"
            XGM_MATRIZLOG(3, 0) = "Conta"
            XGM_MATRIZLOG(4, 0) = "Doc. Pagto/Rec"
            XGM_MATRIZLOG(5, 0) = "Data Pagto/Rec"
            XGM_MATRIZLOG(0, 1) = TDBGrid1.Columns("Fatura").Value
            XGM_MATRIZLOG(1, 1) = TDBGrid1.Columns("Duplicata").Value
            XGM_MATRIZLOG(2, 1) = TDBGrid1.Columns("Valor").Value
            XGM_MATRIZLOG(3, 1) = CboCCorrente2.Text
            XGM_MATRIZLOG(4, 1) = XFT_DOCPAGREC
            XGM_MATRIZLOG(5, 1) = FunNuloData(DtpEmissao2.Value, NomeSgbd)
            
            Call subRegistraLog("TelaDuplicatas", "1", funCriaDescricaoLog(XGM_MATRIZLOG, EFETIVAR_CONSOLIDADO, PAGAMENTO_DEBITO_CREDITO))
            '*******************************************************************
    
        End If
        
        TDBGrid1.MoveNext
    Wend
    
    SubContabilizarParcela XLL_CODDUPL, DtpEmissao2.Value, True, False
    
    Conexao.CommitTrans
    
    MsgBox "Efetivação realizada com sucesso!", vbInformation + vbOKOnly, "ATENÇÃO"

    TelaCheques.MousePointer = vbDefault
    
Exit Sub
    
TrataErro:
    funTrataErros (ComMensagem)
    Conexao.RollbackTrans
    Exit Sub
End Sub

Sub subImpBordero2(XNumBordero As String)
    'Essa função imprime um Borderô para os registros selecionados

    On Error GoTo TrataErro:
    Dim GuardaY As Single
    Dim LargPapel As Single, AltPapel As Single, AreaImpressao As Single
    Dim TitRel As String
    Dim RecebeCampo As Variant
    Dim GuardaX As Single, GuardaYInicial As Single
    Dim QuebraY As Single
    Dim ImprimirLinha As Boolean
    Dim Xvalor As Double
        
    'XNumBordero = CStr(FunPegaGuardaUltimo("B"))
    TitRel = "Borderô Nº: " + XNumBordero
    
    Printer.ScaleMode = 7  'vbCentimeters
    
    Printer.Orientation = 2  'Landscape
    LargPapel = Printer.Width / 567   'Convertendo Twips para Cms
    AltPapel = Printer.Height / 567   'Convertendo Twips para Cms
    
    subRodape 2, AltPapel, TitRel
    subCabecalho_Listagem_Relatorio TitRel
    GuardaY = Printer.CurrentY
    GuardaYInicial = Printer.CurrentY
    
    AreaImpressao = AltPapel - AltRodape      ' Variável setada em Rodape()
    
    subImprimeTexto "Solicitamos a emissão de DOC abaixo discriminado através de Débito em nossa Conta Corrente em: " & Format(DtpEmissao2.Value, "dd/mm/yy"), 2, GuardaY, 10, "Arial", False, False
    
    GuardaY = Printer.CurrentY + 0.1
    
    subImprimeTexto TDBGrid1.Columns("Conta Corrente"), 2, GuardaY, 10, "Arial", False, False

    GuardaY = Printer.CurrentY + 0.6
    Printer.CurrentY = GuardaY
    GuardaY = Printer.CurrentY + 0.2
    subImprimeLinha 2, 27.5, 3
    subImprimeTexto "NUM. DOC.", 2, GuardaY, 9, "Arial", True, False
    subImprimeTexto "PARCELA", 4.2, GuardaY, 9, "Arial", True, False
    subImprimeTexto "FAVORECIDO/NOMINAL", 6.4, GuardaY, 9, "Arial", True, False
    subImprimeTexto "BANCO", 13.6, GuardaY, 9, "Arial", True, False
    subImprimeTexto "AGÊNCIA", 17.4, GuardaY, 9, "Arial", True, False
    subImprimeTexto "Nº AGÊNCIA", 20.2, GuardaY, 9, "Arial", True, False
    subImprimeTexto "C/CORRENTE", 22.7, GuardaY, 9, "Arial", True, False
    subImprimeTexto "VALOR", 25.7, GuardaY, 9, "Arial", True, False
    subImprimeLinha 11.6, 15.7, 1
    subImprimeLinha 15.9, 20, 1
    GuardaY = Printer.CurrentY + 0.2
    subImprimeLinha 2, 27.5, 3
    Printer.Print ""
    
    If Not (TDBGrid1.EOF And TDBGrid1.BOF) Then
        TDBGrid1.MoveFirst
        While Not (TDBGrid1.EOF)
            If (TDBGrid1.Columns("Seleção").Value = "S") Then
                If Printer.CurrentY >= (AreaImpressao - 0.35) Then
                    Printer.NewPage
                    subRodape 2, AltPapel, TitRel
                    subCabecalho_Listagem (TitRel)
                    
                    subImprimeLinha 2, 27.5, 3
                    GuardaY = Printer.CurrentY + 0.1
                    subImprimeTexto "NUM. DOC.", 2, GuardaY, 9, "Arial", True, False
                    subImprimeTexto "PARCELA", 4.2, GuardaY, 9, "Arial", True, False
                    subImprimeTexto "FAVORECIDO/NOMINAL", 6.4, GuardaY, 9, "Arial", True, False
                    subImprimeTexto "BANCO", 13.6, GuardaY, 9, "Arial", True, False
                    subImprimeTexto "AGÊNCIA", 17.4, GuardaY, 9, "Arial", True, False
                    subImprimeTexto "Nº AGÊNCIA", 20.2, GuardaY, 9, "Arial", True, False
                    subImprimeTexto "C/CORRENTE", 22.7, GuardaY, 9, "Arial", True, False
                    subImprimeTexto "VALOR", 25.7, GuardaY, 9, "Arial", True, False
                    subImprimeLinha 11.6, 15.7, 1
                    subImprimeLinha 15.9, 20, 1
                    GuardaY = Printer.CurrentY + 0.1
                    subImprimeLinha 2, 27.5, 3
                    Printer.Print ""
                End If
                
                GuardaY = Printer.CurrentY
                RecebeCampo = TDBGrid1.Columns("Nota Fiscal")
                subQuebraTexto FunNulo(RecebeCampo), 2, 1.6, 8, "Arial", False, False
                QuebraY = Printer.CurrentY
    
                Printer.CurrentY = GuardaY
                RecebeCampo = TDBGrid1.Columns("Duplicata")
                subQuebraTexto FunNulo(RecebeCampo), 4.2, 4, 8, "Arial", False, False
                
                Printer.CurrentY = GuardaY
                RecebeCampo = TDBGrid1.Columns("Favorecido/Nominal")
                subQuebraTexto FunNulo(RecebeCampo), 6.4, 4, 8, "Arial", False, False
                
                If QuebraY < Printer.CurrentY Then
                    QuebraY = Printer.CurrentY
                End If
                
                Printer.CurrentY = GuardaY
                RecebeCampo = TDBGrid1.Columns("Banco Fornecedor")
                subQuebraTexto FunNulo(RecebeCampo), 13.6, 4, 8, "Arial", False, False
                
                If QuebraY < Printer.CurrentY Then
                    QuebraY = Printer.CurrentY
                End If

                Printer.CurrentY = GuardaY
                RecebeCampo = TDBGrid1.Columns("Agência Fornecedor")
                subQuebraTexto FunNulo(RecebeCampo), 17.4, 4, 8, "Arial", False, False
                If QuebraY < Printer.CurrentY Then
                    QuebraY = Printer.CurrentY
                End If

                Printer.CurrentY = GuardaY
                RecebeCampo = TDBGrid1.Columns("Nº Agência Fornecedor")
                subQuebraTexto FunNulo(RecebeCampo), 20.2, 4, 8, "Arial", False, False
                
                If QuebraY < Printer.CurrentY Then
                    QuebraY = Printer.CurrentY
                End If
                
                Printer.CurrentY = GuardaY
                RecebeCampo = TDBGrid1.Columns("C/C Fornecedor")
                subQuebraTexto FunNulo(RecebeCampo), 22.7, 4, 8, "Arial", False, False
                
                If QuebraY < Printer.CurrentY Then
                    QuebraY = Printer.CurrentY
                End If
                
                Printer.CurrentY = GuardaY
                If TDBGrid1.Columns("Desconto/Acréscimo") <> "" Then
                    RecebeCampo = Format$((CDbl(TDBGrid1.Columns("valor")) + CDbl(TDBGrid1.Columns("Desconto/Acréscimo"))), "STANDARD")
                    Xvalor = Xvalor + (CDbl(TDBGrid1.Columns("valor")) + CDbl(TDBGrid1.Columns("Desconto/Acréscimo")))
                Else
                    RecebeCampo = Format$(TDBGrid1.Columns("valor"), "STANDARD")
                    Xvalor = Xvalor + TDBGrid1.Columns("valor")
                End If
                
                subQuebraTexto FunNulo(RecebeCampo), 25.7, 4, 8, "Arial", False, False
                If QuebraY < Printer.CurrentY Then
                    QuebraY = Printer.CurrentY
                End If
                
                Printer.CurrentY = QuebraY + 0.2
                TDBGrid1.MoveNext
            End If
        Wend
        
        GuardaY = Printer.CurrentY + 0.4
        subImprimeLinha 2, 27.5, 3
        GuardaY = Printer.CurrentY + 0.2
        Printer.CurrentY = GuardaY
        RecebeCampo = "TOTAL: "
        subQuebraTexto FunNulo(RecebeCampo), 2, 1.6, 9, "Arial", True, False
        QuebraY = Printer.CurrentY

        Printer.CurrentY = GuardaY
        RecebeCampo = Format$(Xvalor, "STANDARD")
        subQuebraTexto FunNulo(RecebeCampo), 25.7, 4, 8, "Arial", True, False

        GuardaY = Printer.CurrentY + 1#
        Printer.CurrentY = GuardaY
    
        subImprimeLinha 15, 23, 3
        GuardaY = Printer.CurrentY + 0.3
        subImprimeTexto "ASSINATURA AUTORIZADA", 16, GuardaY, 9, "Arial", True, False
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

Sub subTelaValoresGlobais(GuardaOUPegaValores As String)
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

Private Sub subHabilitaBotoes()
    Dim SN As Boolean
    If (TDBGrid1.BOF And TDBGrid1.EOF) Then
        SN = False
    Else
        SN = True
    End If
    'Objetivo: Habilita os Botões da Tela
    
    CmdCheque.Enabled = SN
    CmdImprimir.Enabled = SN
    CmdSelTodos.Enabled = SN
    CmdImpVerso.Enabled = SN
    CmdVerso.Enabled = SN
    ChkPrevisto.Value = Checked
    If TipoPagto = "Ch" Or TipoPagto = "Dc" Or TipoPagto = "CC" Then
        CmdNominal.Enabled = SN
        CmdCopia.Enabled = SN
        CmdChSel.Enabled = SN
        CmdChConsol.Enabled = SN
    End If
End Sub

Private Sub subDesabilitaBotoes()
    'Objetivo: Desabilita os Botões da Tela
    CmdCheque.Enabled = False
    CmdImprimir.Enabled = False
    CmdSelTodos.Enabled = False
    CmdImpVerso.Enabled = False
    CmdVerso.Enabled = False
    If TipoPagto = "Ch" Then
        CmdCopia.Enabled = False
        CmdChSel.Enabled = False
        CmdChConsol.Enabled = False
        CmdNominal.Enabled = False
    End If
End Sub

Private Sub cboBanco_Click(Area As Integer)
    If cboBanco.Text <> "" Then
        DatBanco.Recordset.Bookmark = cboBanco.SelectedItem
        txtBanco.Text = cboBanco.BoundText
    End If
End Sub

Private Sub CboCCorrente_Change()
    If CboCCorrente.Text <> "" Then
        DatConta.Recordset.Bookmark = CboCCorrente.SelectedItem
        TxtCCorrente2.Text = CboCCorrente.BoundText
    End If
End Sub

Private Sub CboCCorrente2_Change()
    If CboCCorrente2.Text <> "" Then
        DatConta.Recordset.Bookmark = CboCCorrente2.SelectedItem
        TxtCCorrente.Text = CboCCorrente2.BoundText
    End If
End Sub

Private Sub CboNominal_Change()
    If CboNominal.Text <> "" And Not IsNull(CboNominal.SelectedItem) Then
        Datnominal.Recordset.Bookmark = CboNominal.SelectedItem
        TxtCodBanco.Text = CboNominal.BoundText
    End If
End Sub

Private Sub CboNominal_KeyPress(KeyAscii As Integer)
    If Len(CboNominal) = 50 Then
        If KeyAscii <> 8 And CboNominal.SelLength = 0 Then
            KeyAscii = 0
            Beep
        End If
    End If
End Sub

Private Sub CmdChConsol_Click()
    Dim ExisteSel As Boolean, XLB_TEMDIFERENTE As Boolean
    Dim ValorCons As Double
    Dim XLT_NOMINAL As String, XLT_PROXNOMINAL As String
    Dim XLO_CHEQUE As Object
    Dim XLT_SQL As String
    Dim Cont As Integer
    ExisteSel = False
    
    Cont = 0
    XLB_TEMDIFERENTE = False
    XLT_NOMINAL = "Primeiro"
    
    'FraImpressora.Visible = False
    FraImpressora.Visible = True
    
    CboCCorrente2.BoundText = TDBGrid1.Columns("CodContaCorrente")
    
    XLT_SQL = "SELECT max(dupl_tx_DocPagRec) as CHEQUE FROM Duplicatas WHERE " & _
                " coco_cd_Codigo = " & CboCCorrente2.BoundText & " and dupl_tx_tipopagrec = '1'"
    SubQOpenRecordset XLO_CHEQUE, XLT_SQL, Estatico
    If Not XLO_CHEQUE.EOF Then
        If IsNumeric(XLO_CHEQUE!cheque) Then
            TxtNroCheque.Text = Format(CLng(XLO_CHEQUE!cheque) + 1, "0000000")
        End If
    End If
    XLO_CHEQUE.Close
    
    TDBGrid1.MoveFirst
    While Not (TDBGrid1.EOF)
        If TDBGrid1.Columns("Seleção").Value = "S" And TDBGrid1.Columns("Nº Doc. Pagto.") = "" Then
            'Apresentar o nominal quando for o mesmo fornecedor e a Empresa quando for Transf. Bancária
            If XLT_NOMINAL = "Primeiro" Then
                If TDBGrid1.Columns("TipoDoc") = "TB" Then
                    XLT_NOMINAL = PEmpresa
                Else
                    XLT_NOMINAL = TDBGrid1.Columns("Favorecido/Nominal")
                End If
            Else
                If TDBGrid1.Columns("TipoDoc") = "TB" Then
                    XLT_PROXNOMINAL = PEmpresa
                Else
                    XLT_PROXNOMINAL = TDBGrid1.Columns("Favorecido/Nominal")
                End If
                If XLT_NOMINAL <> XLT_PROXNOMINAL And XLB_TEMDIFERENTE = False Then
                    XLT_NOMINAL = ""
                    XLB_TEMDIFERENTE = True
                End If
            End If
            If TDBGrid1.Columns("Desconto/Acréscimo") <> "" Then
                ValorCons = ValorCons + (CDbl(TDBGrid1.Columns("valor").Value) + CDbl(TDBGrid1.Columns("Desconto/Acréscimo").Value))
            Else
                ValorCons = ValorCons + CDbl(TDBGrid1.Columns("Valor").Value)
            End If
            Cont = Cont + 1
            ExisteSel = True
        End If
        TDBGrid1.MoveNext
    Wend
    
    TDBGrid1.MoveFirst
    If Not ExisteSel Then
        MsgBox "Não existem pagamentos selecionados.", vbCritical, "ATENÇÃO"
        subHabilitaBotoes
        CmdPesquisar.Enabled = True
        CmdSair.Enabled = True
        TDBGrid1.Enabled = True
        Exit Sub
    End If
    
    If Cont < 2 Then
        MsgBox "Para pagamento consolidado selecione mais de uma duplicata.", vbCritical, "ATENÇÃO"
        subHabilitaBotoes
        CmdPesquisar.Enabled = True
        CmdSair.Enabled = True
        TDBGrid1.Enabled = True
        Exit Sub
    End If
    
    TipoCh = "C"
    
    TDBGrid1.Enabled = False
    DtpData.Enabled = False
    DtpDataFim.Enabled = False
    CmdPesquisar.Enabled = False
    CmdSair.Enabled = False
    subDesabilitaBotoes
    
    PanCheque.Height = 3100
    PanCheque.Left = (TDBGrid1.Width - PanCheque.Width) / 2
    PanCheque.Top = (TDBGrid1.Height - PanCheque.Height) / 2
    
    PanCheque.Enabled = True
    
    TxtVerso.Visible = True
    TxtVerso.Enabled = True
    TxtVerso.Text = "PAGAMENTOS DIVERSOS"
    TxtCidade.Visible = True
    TxtNroCheque.Visible = True
    CboNominal.Visible = True
    TxtCodBanco.Visible = True
    CboNominal.Top = 1545
    CboCCorrente2.Visible = True
    CboCCorrente2.Top = 1170
    TxtCCorrente.Visible = True
    TxtCCorrente.Top = 1170
    LblVerso.Visible = True
    LblCidade.Visible = True
    LblNominal.Visible = True
    LblNominal.Top = 1590
    LblNroCheque.Visible = True
    LblCCorrente.Visible = True
    LblCCorrente.Top = 1200
    
    CmdImpCheque.Top = 2650
    CmdImpCheque.Left = 4920
    CmdRetornar.Top = 2650
    CmdRetornar.Left = 6105
    
    PanCheque.Caption = "Impressão do Cheque Consolidado"
    TxtCidade.Text = XCidade
    CboNominal.Text = XLT_NOMINAL
    LblEmissao.Visible = True
    DtpEmissao.Visible = True
    
    LblVlCons.Visible = True
    LblVlCons2.Visible = True
    LblVlCons2.Caption = Format(ValorCons, "standard")
    
    PanCheque.Visible = True
    TxtNroCheque.Enabled = True
    TxtNroCheque.SetFocus
End Sub

Private Sub CmdCheque_Click()
    Dim XLO_CHEQUE As Object
    Dim XLT_SQL As String
    
    'FraImpressora.Visible = False
    FraImpressora.Visible = True
    
    If TipoPagto = "Ch" Then
        CboCCorrente2.BoundText = TDBGrid1.Columns("CodContaCorrente")
        XLT_SQL = "SELECT max(dupl_tx_DocPagRec) as CHEQUE FROM Duplicatas WHERE " & _
                " coco_cd_Codigo = " & CboCCorrente2.BoundText & " and dupl_tx_tipopagrec = '1'"
        SubQOpenRecordset XLO_CHEQUE, XLT_SQL, Estatico
        If Not XLO_CHEQUE.EOF Then
            If IsNumeric(XLO_CHEQUE!cheque) Then
                TxtNroCheque.Text = Format(CLng(XLO_CHEQUE!cheque) + 1, "0000000")
            End If
        End If
        XLO_CHEQUE.Close
    
        If TDBGrid1.Columns("Nº Doc. Pagto.") <> "" Then
            MsgBox "Este cheque já foi emitido.", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
            
        TipoCh = "U"
        
        TDBGrid1.Enabled = False
        DtpData.Enabled = False
        DtpDataFim.Enabled = False
        CmdPesquisar.Enabled = False
        CmdSair.Enabled = False
        
        subDesabilitaBotoes
        PanCheque.Height = 3100
        PanCheque.Left = (TDBGrid1.Width - PanCheque.Width) / 2
        PanCheque.Top = (TDBGrid1.Height - PanCheque.Height) / 2
        LblVlCons.Visible = False
        LblVlCons2.Visible = False
        PanCheque.Enabled = True
        PanCheque.Visible = True
        PanCheque.Caption = "Painel de Impressão do Cheque"
        
        CmdImpCheque.Top = 2650
        CmdImpCheque.Left = 4920
        CmdRetornar.Top = 2650
        CmdRetornar.Left = 6105
        
        LblNroCheque.Visible = True
        LblNroCheque.Top = 510
        TxtNroCheque.Visible = True
        TxtNroCheque.Enabled = True
        TxtNroCheque.Top = 525
        TxtNroCheque.SetFocus
   
        LblEmissao.Visible = True
        LblEmissao.Top = 525
        DtpEmissao.Visible = True
        DtpEmissao.Top = 510

        TxtCidade.Visible = True
        TxtCidade.Text = XCidade
        TxtCidade.Top = 840
        LblCidade.Visible = True
        LblCidade.Top = 870
        
        LblCCorrente.Visible = True
        LblCCorrente.Top = 1200
        CboCCorrente2.Visible = True
        CboCCorrente2.Top = 1170
        TxtCCorrente.Visible = True
        TxtCCorrente.Top = 1170
        
        LblNominal.Visible = True
        LblNominal.Top = 1590
        TxtCodBanco.Top = 1545
        CboNominal.Visible = True
        TxtCodBanco.Visible = True
        CboNominal.Top = 1545
        If TDBGrid1.Columns("TipoDoc") = "TB" Then
            CboNominal.Text = PEmpresa
        Else
            CboNominal.Text = TDBGrid1.Columns("Favorecido/Nominal")
        End If
        
        TxtVerso.Visible = True
        TxtVerso.Enabled = True
        TxtVerso.Top = 1905
        TxtVerso.Text = TDBGrid1.Columns("RazaoSocial") + " - " + TDBGrid1.Columns("Nota Fiscal") + " - " + TDBGrid1.Columns("Descrição")
        LblVerso.Visible = True
        LblVerso.Top = 1935
    Else
        TDBGrid1.MoveFirst
        While Not (TDBGrid1.EOF) And ExisteSel <> True
            If TDBGrid1.Columns("Seleção").Value = "S" And TDBGrid1.Columns("Nº Doc. Pagto.") = "" Then
                ExisteSel = True
            End If
            TDBGrid1.MoveNext
        Wend
        TDBGrid1.MoveFirst
        If Not ExisteSel Then
            MsgBox "Não existem pagamentos selecionados.", vbCritical, "ATENÇÃO"
            subHabilitaBotoes
            CmdPesquisar.Enabled = True
            CmdSair.Enabled = True
            TDBGrid1.Enabled = True
            Exit Sub
        End If
    
        Select Case TipoPagto
            Case "B1"
                PanBordero.Left = (TDBGrid1.Width - PanBordero.Width) / 2
                PanBordero.Top = (TDBGrid1.Height - PanBordero.Height) / 2
                PanBordero.Enabled = True
                PanBordero.Visible = True
                CboCCBordero.BoundText = TDBGrid1.Columns("CodContaCorrente")
                CmdCheque.Enabled = False
            Case "B2"
                PanBordero.Left = (TDBGrid1.Width - PanBordero.Width) / 2
                PanBordero.Top = (TDBGrid1.Height - PanBordero.Height) / 2
                PanBordero.Enabled = True
                PanBordero.Visible = True
                CboCCBordero.BoundText = TDBGrid1.Columns("CodContaCorrente")
                CmdCheque.Enabled = False
            Case "B3"
                PanBordero.Left = (TDBGrid1.Width - PanBordero.Width) / 2
                PanBordero.Top = (TDBGrid1.Height - PanBordero.Height) / 2
                PanBordero.Enabled = True
                PanBordero.Visible = True
                CboCCBordero.BoundText = TDBGrid1.Columns("CodContaCorrente")
                CmdCheque.Enabled = False
            Case "DC" 'Débito em conta
                LblNroCheque.Caption = "Nº Doc:"
                LblCCorrente.Top = 930
                CboCCorrente2.Top = 900
                TxtCCorrente.Top = 900
                LblEmissao.Visible = False
                DtpEmissao.Visible = False
                LblCidade.Visible = False
                TxtCidade.Visible = False
                LblNominal.Visible = False
                CboNominal.Visible = False
                TxtCodBanco.Visible = False
                LblVerso.Visible = False
                TxtVerso.Visible = False
                LblVlCons.Visible = False
                LblVlCons2.Visible = False
                CmdImpCheque.Top = 1300
                CmdRetornar.Top = 1300
                PanCheque.Caption = "Efetivar Débito em Conta Corrente"
                PanCheque.Height = 1800
                PanCheque.Left = (TDBGrid1.Width - PanCheque.Width) / 2
                PanCheque.Top = (TDBGrid1.Height - PanCheque.Height) / 2
                PanCheque.Visible = True
                PanCheque.Enabled = True
                TipoCh = "DC"
            Case "CC" 'crédito em conta
                LblNroCheque.Caption = "Nº Doc:"
                LblCCorrente.Top = 930
                CboCCorrente2.Top = 900
                TxtCCorrente.Top = 900
                LblEmissao.Visible = False
                DtpEmissao.Visible = False
                LblCidade.Visible = False
                TxtCidade.Visible = False
                LblNominal.Visible = False
                CboNominal.Visible = False
                TxtCodBanco.Visible = False
                LblVerso.Visible = False
                TxtVerso.Visible = False
                LblVlCons.Visible = False
                LblVlCons2.Visible = False
                CmdImpCheque.Top = 1300
                CmdRetornar.Top = 1300
                PanCheque.Caption = "Efetivar Crédito em Conta Corrente"
                PanCheque.Height = 1800
                PanCheque.Left = (TDBGrid1.Width - PanCheque.Width) / 2
                PanCheque.Top = (TDBGrid1.Height - PanCheque.Height) / 2
                PanCheque.Visible = True
                PanCheque.Enabled = True
                TipoCh = "CC"
        End Select
    End If
End Sub

Private Sub CmdChSel_Click()
    Dim ExisteSel As Boolean
    Dim XLO_CHEQUE As Object
    Dim XLT_SQL As String

    ExisteSel = False
    
    TDBGrid1.MoveFirst
    While Not (TDBGrid1.EOF) And ExisteSel <> True
        If TDBGrid1.Columns("Seleção").Value = "S" And TDBGrid1.Columns("Nº Doc. Pagto.") = "" Then
            ExisteSel = True
            CboCCorrente2.BoundText = TDBGrid1.Columns("CodContaCorrente")
        End If
        TDBGrid1.MoveNext
    Wend
    If Not ExisteSel Then
        MsgBox "Não existem pagamentos selecionados.", vbCritical, "ATENÇÃO"
        Exit Sub
    End If
        
    FraImpressora.Visible = False
    If TipoPagto = "Ch" Then
        TipoCh = "S"
        XLT_SQL = "SELECT max(dupl_tx_DocPagRec) AS CHEQUE FROM Duplicatas WHERE coco_cd_Codigo = " & CboCCorrente2.BoundText & " and dupl_tx_tipopagrec = '1'"
        SubQOpenRecordset XLO_CHEQUE, XLT_SQL, Estatico
        If Not XLO_CHEQUE.EOF Then
            If IsNumeric(XLO_CHEQUE!cheque) Then
                TxtNroCheque.Text = Format(CLng(XLO_CHEQUE!cheque) + 1, "0000000")
            End If
        End If
        XLO_CHEQUE.Close
        FraImpressora.Visible = True
        FraImpressora.Top = 1540
           
        TDBGrid1.MoveFirst
    ElseIf TipoPagto = "DC" Then
        TipoCh = "SDC"
        
        TxtNroCheque.Text = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
        
        TDBGrid1.MoveFirst
    ElseIf TipoPagto = "CC" Then
         TipoCh = "SDC"
        
        XLT_SQL = "SELECT max(dupl_tx_DocPagRec) as CHEQUE FROM Duplicatas WHERE coco_cd_Codigo = " & CboCCorrente2.BoundText & " and dupl_tx_tipopagrec = '5'"
        SubQOpenRecordset XLO_CHEQUE, XLT_SQL, Estatico
        If Not XLO_CHEQUE.EOF Then
            If IsNumeric(XLO_CHEQUE!cheque) Then
                TxtNroCheque.Text = Format(CLng(XLO_CHEQUE!cheque) + 1, "0000000")
            Else
                TxtNroCheque.Text = Format(CLng(Mid((XLO_CHEQUE!cheque), 2)) + 1, "A00000")
            End If
        End If
        XLO_CHEQUE.Close
    
        TDBGrid1.MoveFirst
    End If
    
    
    TDBGrid1.Enabled = False
    DtpData.Enabled = False
    DtpDataFim.Enabled = False
    CmdSair.Enabled = False
    CmdPesquisar.Enabled = False
    
    subDesabilitaBotoes
    
    PanCheque.Height = 2100
    PanCheque.Left = (TDBGrid1.Width - PanCheque.Width) / 2
    PanCheque.Top = (TDBGrid1.Height - PanCheque.Height) / 2
    PanCheque.Caption = "Impressão Cheques Selecionados"
    
    CmdImpCheque.Top = 1620
    CmdImpCheque.Left = 4920
    CmdRetornar.Top = 1620
    CmdRetornar.Left = 6105
    
    CboNominal.Visible = False
    LblNominal.Visible = False
    TxtCodBanco.Visible = False
    
    TxtVerso.Visible = False
    LblVerso.Visible = False
 
    TxtNroCheque.Visible = True
    LblNroCheque.Visible = True
    LblNroCheque.Top = 525
    TxtNroCheque.Enabled = True
    TxtNroCheque.Top = 510
       
    LblEmissao.Visible = True
    LblEmissao.Top = 525
    DtpEmissao.Visible = True
    DtpEmissao.Top = 510
    
    TxtCidade.Visible = True
    TxtCidade.Text = XCidade
    TxtCidade.Top = 840
    LblCidade.Visible = True
    LblCidade.Top = 870
    
    LblCCorrente.Visible = True
    LblCCorrente.Top = 1200
    CboCCorrente2.Visible = True
    CboCCorrente2.Top = 1170
    TxtCCorrente.Visible = True
    TxtCCorrente.Top = 1170
    'CboCCorrente2.BoundText = CboCCorrente.BoundText
    
    LblVlCons.Visible = False
    LblVlCons2.Visible = False
    PanCheque.Visible = True
    PanCheque.Enabled = True
    TxtNroCheque.SetFocus
    
    If TipoCh = "SDC" Then
        Me.TxtNroCheque.Enabled = False
    End If
End Sub

Private Sub CmdCopia_Click()
  Dim Sql As String
  Dim NroCheque As String
  Dim XNominal As String
  Dim SelecaoCons, ConjuncaoCons As String
  Dim CodConta As Integer
  Dim ChSimples As Boolean, ChCons As Boolean
  Dim Posicao As Variant
  Dim XLA_SUBRELATORIO As ADODB.Recordset
  Dim XLO_SUBRELATORIO2 As ADODB.Recordset
  Dim VetCheques() As Variant
  Dim Cont_L As Integer
  Dim Cont As Integer
  Dim RestricaoConta As String
  Dim RestricaoCheque As String
  Dim XLO_EMPRESA As ADODB.Recordset 'Utilizado para verificar o cliente que está executando - Larissa Moura 21/05/08

  
  'Verificações
  If MsgBox("Confirma emissão da cópia do cheque?", vbQuestion + vbYesNo, "ATENÇÃO") = vbNo Then Exit Sub

  TelaCheques.MousePointer = vbHourglass

'*** Pega o nome da empresa que está executando o sistema
'** Início - Larissa Moura 21/05/08
  SubQOpenRecordset XLO_EMPRESA, "SELECT TOP 1 empr_tx_cliente FROM empresas WHERE empr_tx_cliente IS NOT NULL", Estatico
'** Fim - Larissa Moura 21/05/08


  
    XGT_SELECAO = ""
    XGT_CONJUNCAO = ""
    SelecaoCons = ""
    ConjuncaoCons = ""
  
  
'ReDim VetCheques(TDBGrid1.ApproxCount, TDBGrid1.Columns.Count)
  ReDim VetCheques(TDBGrid1.ApproxCount, 1) 'Vetor com x linhas e 2 colunas sendo que o índice da primeira = 0)
  TDBGrid1.MoveFirst
  Cont_L = 0 'Linha inserida em 20/05/08 Patrícia.
  While Not TDBGrid1.EOF
    If TDBGrid1.Columns("Nº Doc. Pagto.") <> "" Then
        '*** Patrícia 20/05/08 - No vetor VetCheques ficaram armazenados o número do cheque e a conta corrente de cada duplicata
        VetCheques(Cont_L, 0) = TDBGrid1.Columns("Nº Doc. Pagto.") 'Linha inserida em 20/05/08 Patrícia.
        VetCheques(Cont_L, 1) = TDBGrid1.Columns("CodContaCorrente") 'Linha inserida em 20/05/08 Patrícia.
      If TDBGrid1.Columns("Consolidado") = "" Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
          "(ConsFINCheques.dupl_tx_docpagrec = '" & Format(TDBGrid1.Columns("Nº Doc. Pagto."), "0000000") & _
          "' and ConsFINCheques.coco_cd_codigo = " & TDBGrid1.Columns("CodContaCorrente") & ")"
        XGT_CONJUNCAO = " OR "
        ChSimples = True
      ElseIf TDBGrid1.Columns("Consolidado") = "S" Then
        Posicao = TDBGrid1.Bookmark 'Posição do 1º cheque consolidado
        NroCheque = Format(TDBGrid1.Columns("Nº Doc. Pagto."), "0000000")
        CodConta = CInt(TDBGrid1.Columns("CodContaCorrente"))
        While Not (TDBGrid1.EOF)
          If NroCheque = Format(TDBGrid1.Columns("Nº Doc. Pagto."), "0000000") And _
             TDBGrid1.Columns("Consolidado") = "S" Then
            TDBGrid1.Columns("Consolidado") = "I" 'Marcar "I" para cheque que foi incluso na cópia
          End If
          TDBGrid1.MoveNext
        Wend
        SelecaoCons = SelecaoCons & ConjuncaoCons & _
          "(ConsFINCopiaConsolidado.dupl_tx_docpagrec = '" & NroCheque & _
          "' and ConsFINCopiaConsolidado.coco_cd_codigo = " & CodConta & " and ConsFINCopiaConsolidado.dupl_tx_debcred='D')"
        ConjuncaoCons = " OR "
        ChCons = True
        TDBGrid1.Bookmark = Posicao
      End If
    End If
    TDBGrid1.MoveNext
  Wend
  
  'Existem cheques simples
  If ChSimples Then
    XNominal = TDBGrid1.Columns("Favorecido/Nominal")
    
    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINCheques WHERE " & XGT_SELECAO)
    If XGO_RSRELATORIO.EOF Then
      MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
      Me.MousePointer = vbDefault
      Exit Sub
    End If
    
'*** Linhas de código inseridas para armazenamento das restrições para as consultas dos relatórios (referente ao campo dupl_tx_docpagrec (números de cheques envolvidos na consulta) e ao campo coco_cd_codigo (código das contas envolvidos na consulta)
'** Início Patrícia 20-05-08
    For Cont = 0 To Cont_L
        RestricaoCheque = RestricaoCheque + " dupl_tx_docpagrec= '" + VetCheques(Cont_L, 0) + "'"
        RestricaoConta = RestricaoConta + " coco_cd_codigo= '" + VetCheques(Cont_L, 1) + "'"
        If Cont <> Cont_L Then
            RestricaoConta = RestricaoConta + "OR"
            RestricaoCheque = RestricaoCheque + "OR"
        End If
    Next
    
    
    Set XLA_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINDistribCopiaCheque where (dupl_tx_debcred='D' and" & RestricaoConta & " and dupl_tx_TipoPagRec = '1' and (" & RestricaoCheque & " ) and (dupl_tx_Estorno<>'S' or (dupl_tx_estorno is null))) ORDER BY dupl_tx_docpagrec")
    Set XLO_SUBRELATORIO2 = ConexaoRelatorio.Execute("SELECT * FROM ConsFINCChequeDescAcresc where (dupl_tx_debcred='D' and" & RestricaoConta & " and dupl_tx_TipoPagRec = '1' and (" & RestricaoCheque & " ) and (dupl_tx_Estorno<>'S' or (dupl_tx_estorno is null))) ORDER BY dupl_tx_docpagrec")

'** Fim Patrícia 20-05-08

    'Abre o relatório
    FrmVisRelatoriosEXT.Caption = "Cópia de Cheque Simples"
    
'*** Verifica qual empresa está executando o sistema para selecionar o relatório que ela utiliza.
'** Início - Larissa Moura 21/05/08
    Select Case UCase(XLO_EMPRESA!empr_tx_cliente)
        Case "COSTA ANDRADE"
                Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\CopiaChequeCA.rpt")
        Case Else
                Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\CopiaCheque.rpt")
    End Select
'** Fim - Larissa Moura 21/05/08
    
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1

    'Ativa os Relatórios
    XGR_RELATORIO.FormulaFields.GetItemByName("Cidade").Text = Chr(34) + PCidade + Chr(34)
    XGR_RELATORIO.FormulaFields.GetItemByName("Nominal").Text = Chr(34) + XNominal + Chr(34)
    XGR_RELATORIO.FormulaFields.GetItemByName("Empresa").Text = Chr(34) + PEmpresa + Chr(34)
    FrmVisRelatoriosEXT.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLA_SUBRELATORIO, "ConsDistribCopiaCheque"
    FrmVisRelatoriosEXT.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_SUBRELATORIO2, "DescAcresc"
    FrmVisRelatoriosEXT.SubVerRelatorio XGR_RELATORIO, ""
    TelaCheques.MousePointer = vbDefault
  End If
  
  'Existem cheques consolidados
  If ChCons Then
    'Abre os recordsets e verifica se eles possuem dados
    
'** Verifica qual empresa está executando o sistema para fazer a consulta de acordo com o relatório utilizado por ela.
'** Início - Larissa Moura 21/05/08
    If ((UCase(XLO_EMPRESA!empr_tx_cliente) = "COSTA ANDRADE") Or (UCase(XLO_EMPRESA!empr_tx_cliente) = "RJ") Or (UCase(XLO_EMPRESA!empr_tx_cliente) = "EBISA")) Then
        Sql = "SELECT * FROM ConsFINCopiaConsolidado WHERE " & SelecaoCons & _
            " AND dist_vl_valor = (select MAX(dist_vl_valor) from ConsFINCopiaConsolidado cf Where cf.dupl_cd_duplicata = ConsFINCopiaConsolidado.dupl_cd_duplicata )"
    Else
        Sql = "SELECT * From ConsFINCopiaConsolidado Where" & SelecaoCons
    End If
    
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(Sql)
'** Fim Larissa Moura 21/05/08

    If XGO_RSRELATORIO.EOF Then
      MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
      Me.MousePointer = vbDefault
      Exit Sub
    End If
    Set XLO_SUBRELATORIO2 = ConexaoRelatorio.Execute("SELECT * FROM ConsFINCChequeDescAcresc")

    'Abre o relatório
    FrmVisRelatorios_2.Caption = "Cópia de Cheque Consolidado"
    
'** Verifica qual empresa está executando o sistema para selecionar o relatório que ela utiliza
'** Início - Larissa Moura 21/05/08
    Select Case UCase(XLO_EMPRESA!empr_tx_cliente)
        Case "QUALIDADOS"
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\CopiaChequeConsAPAE.rpt")
        Case "FRANISA"
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\CopiaChequeConsAPAE.rpt")
        Case "APAE"
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\CopiaChequeConsAPAE.rpt")
        Case "ALIANCA"
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\CopiaChequeConsAPAE.rpt")
        Case "PLENA"
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\CopiaChequeConsAPAE.rpt")
        Case Else 'Costa Andrade, RJ Construções, Ebisa e Temae
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\CopiaChequeCons.rpt")
    End Select
'** Fim - Larissa Moura 21/05/08

    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1

    'Ativa os Relatórios
    XGR_RELATORIO.FormulaFields.GetItemByName("Cidade").Text = Chr(34) + XCidade + Chr(34)
    'FrmVisRelatorios_2.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_SUBRELATORIO2, "DescAcresc"
    'FrmVisRelatorios_2.SubVerRelatorio XGR_RELATORIO, ""
    
    'Cássio Medeiros 17/12/2013
    'Essa visualização de relatório permiti selecionar as impressoras disponíveis antes da impressão
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_SUBRELATORIO2, "DescAcresc"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
  End If
  
  TelaCheques.MousePointer = vbDefault
End Sub


Function funChecarCampos(Tipo As String) As Boolean
    funChecarCampos = True
    
    If Tipo = "U" Or Tipo = "S" Or Tipo = "C" Then
        If FunObrigatorioTXT(TxtNroCheque, "Nº do cheque é obrigatório.") Then Exit Function
        If FunObrigatorioTXT(TxtCidade, "O campo Cidade é obrigatório.") Then Exit Function
        'If funObrigatorioCBO(CboCCorrente, "A Conta Corrente é obrigatória.") Then Exit Function
    ElseIf Tipo = "N" Then
        If FunObrigatorioCBO(CboNominal, "O campo Nominal é obrigatório.") Then Exit Function
    End If
    
    funChecarCampos = False
End Function

Private Sub CmdEfetivar_Click()
    Dim XLL_CODDUPL As Long
    
    On Error GoTo TrataErro:

    XFT_BORDERO = CStr(FunPegaGuardaUltimo("B"))
    '***************CONTABILIDADE*******************
    'possui o módulo de contabilidade
    If XGB_PQUALICONT Then
        If funMesFechado(DtpEmissao2.Value) <> "A" Then
            MsgBox "Não é possível efetivar o pagamento nessa data, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
    End If
    
    Conexao.BeginTrans
    
    TDBGrid1.MoveFirst
    While Not TDBGrid1.EOF
        If TDBGrid1.Columns("Seleção").Value = "S" Then
            Conexao.Execute "UPDATE Duplicatas SET " & _
                            " dupl_tx_docpagrec = '" & XFT_BORDERO & "', " & _
                            " dupl_tx_status='R'," & _
                            " dupl_tx_Consolidado='S', " & _
                            " dupl_dt_pagrec = " & FunNuloData(DtpEmissao2.Value, NomeSgbd) & "," & _
                            " coco_cd_codigo='" & CboCCBordero.BoundText & "'" & _
                            " WHERE dupl_cd_duplicata= " & TDBGrid1.Columns("Cód. Duplicata").Value
            subAtualizaNotasFiscais (TDBGrid1.Columns("Fatura"))
            XLL_CODDUPL = TDBGrid1.Columns("Cód. Duplicata").Value
            
        '******************REGISTRA LOG DA OPERAÇÃO**************************
        ReDim XGM_MATRIZLOG(6, 2) As Variant
        
        XGM_MATRIZLOG(0, 0) = "Fatura"
        XGM_MATRIZLOG(1, 0) = "Duplicata" 'Número da duplicata
        XGM_MATRIZLOG(2, 0) = "Valor"
        XGM_MATRIZLOG(3, 0) = "Conta"
        XGM_MATRIZLOG(4, 0) = "Doc. Pagto/Rec"
        XGM_MATRIZLOG(5, 0) = "Data Pagto/Rec"
        XGM_MATRIZLOG(0, 1) = TDBGrid1.Columns("Fatura").Value
        XGM_MATRIZLOG(1, 1) = TDBGrid1.Columns("Duplicata").Value
        XGM_MATRIZLOG(2, 1) = TDBGrid1.Columns("Valor").Value
        XGM_MATRIZLOG(3, 1) = CboCCBordero.Text
        XGM_MATRIZLOG(4, 1) = XFT_BORDERO
        XGM_MATRIZLOG(5, 1) = FunNuloData(DtpEmissao2.Value, NomeSgbd)
        
        Call subRegistraLog("TelaDuplicatas", "1", funCriaDescricaoLog(XGM_MATRIZLOG, EFETIVAR_CONSOLIDADO, PAGAMENTO_BORDERO))
        '*******************************************************************
            
            
        End If
        TDBGrid1.MoveNext
    Wend
    
    SubContabilizarParcela XLL_CODDUPL, DtpEmissao2.Value, True, False
    
    Conexao.CommitTrans
    
    Select Case TipoPagto
        Case "B1"
            If MsgBox("Borderô efetivado com sucesso. Deseja imprimir o Borderô ?", vbYesNo + vbQuestion + vbDefaultButton1, "Atenção") = vbYes Then
               Call subImpBordero1(XFT_BORDERO)
            End If
        Case "B2"
            If MsgBox("Borderô efetivado com sucesso. Deseja imprimir o Borderô ?", vbYesNo + vbQuestion + vbDefaultButton1, "Atenção") = vbYes Then
               Call subImpBordero2(XFT_BORDERO)
            End If
        Case "B3"
             Call subImpBordero3(XFT_BORDERO)
    End Select
    
    CmdEfetivar.Enabled = False
    
    Exit Sub
TrataErro:
    funTrataErros (ComMensagem)
    Conexao.RollbackTrans
    Exit Sub
End Sub

Private Sub CmdImpBordero_Click()
    XFT_BORDERO = ""
    Select Case TipoPagto
        Case "B1"
             Call subImpBordero1(XFT_BORDERO)
        Case "B2"
             Call subImpBordero2(XFT_BORDERO)
        Case "B3"
             Call subImpBordero3(XFT_BORDERO)
    End Select
End Sub

Private Sub CmdImpCheque_Click()
    Dim GuardY, GuardX As Single
    Dim TamanhoPapel As Single
    Dim Campo As String
    Dim LargPapel As Single, AltPapel As Single
    Dim XNominal As String
    Dim ResDoc As ADODB.Recordset
    
    XFT_DOCPAGREC = ""
    
    On Error GoTo TrataErro:
    
    If funChecarCampos(TipoCh) Then Exit Sub
    
    If TipoCh = "N" Then
        TDBGrid1.Columns("Favorecido/Nominal") = CboNominal.Text
        CmdRetornar_Click
        Exit Sub
    End If
    
    'TipoCh
    ' U - Único
    ' S - Sequência
    ' C - Consolidado
    ' CC - Crédito em Conta
    ' DC - Débito em Conta
    ' SDC - Sequência de Débito/Crédito
    
    If TipoCh = "U" Or TipoCh = "S" Or TipoCh = "C" Then
        If FunObrigatorioTXT(TxtNroCheque, "O preenchimento do Número do Cheque é Obrigatório!") Then
            TxtNroCheque.SetFocus
            Exit Sub
        End If
    
        If (TipoCh = "U") Or TipoCh = "C" Then
            
            'Verifica se o cheque já foi emitido
            SubQOpenRecordset ResDoc, "SELECT dupl_cd_duplicata FROM duplicatas WHERE dupl_tx_debcred = 'D' AND coco_cd_codigo = " & CboCCorrente2.BoundText & " AND dupl_tx_TipoPagRec = '1' AND dupl_tx_docpagrec ='" & TxtNroCheque.Text & "'", "Estatico"
            If Not ResDoc.EOF Then
                MsgBox "Este cheque já foi emitido!", vbCritical, "ATENÇÃO!"
                Exit Sub
            End If
            ResDoc.Close
            
        ElseIf (TipoCh = "S") Then
        
            Dim XLI_NUMCHEQUE As Long
            Dim XLT_SQL As String
            
            TDBGrid1.MoveFirst
            XLI_NUMCHEQUE = TxtNroCheque.Text
                        
            XLT_SQL = "SELECT DISTINCT dupl_tx_docpagrec FROM duplicatas WHERE dupl_tx_debcred = 'D' AND coco_cd_codigo = " & CboCCorrente2.BoundText & " AND dupl_tx_TipoPagRec = '1' AND dupl_tx_docpagrec IN ("
                
            While Not (TDBGrid1.EOF)
                If (TDBGrid1.Columns("Seleção").Value = "S") Then
                        XLT_SQL = XLT_SQL & "'" & Format(XLI_NUMCHEQUE, "0000000") & "',"
                        XLI_NUMCHEQUE = XLI_NUMCHEQUE + 1
                End If
                TDBGrid1.MoveNext
            Wend
            
            XLT_SQL = Mid(XLT_SQL, 1, Len(XLT_SQL) - 1) & ")"
                   
            SubQOpenRecordset ResDoc, XLT_SQL, "Estatico"
            
            If Not ResDoc.EOF Then
                
                Dim XLT_MENSAGEM As String
                
                ResDoc.MoveFirst
                While Not ResDoc.EOF
                    XLT_MENSAGEM = XLT_MENSAGEM & ResDoc("dupl_tx_docpagrec").Value & ", "
                    ResDoc.MoveNext
                Wend
                XLT_MENSAGEM = Mid(XLT_MENSAGEM, 1, Len(XLT_MENSAGEM) - 2)
                            
                MsgBox "Os cheques de número: " & XLT_MENSAGEM & " da conta corrente " & CboCCorrente2.BoundText & " que seriam impressos na sequência, já foram emitidos. Corrija", vbCritical, "ATENÇÃO"
                
                ResDoc.Close
                Exit Sub
            End If
        
        End If
        
        If MsgBox("Prepare o formulário e confirme a impressão.", vbOKCancel, "ATENÇÃO") = vbCancel Then
            XFB_IMPRIMECHEQUE = False
            Exit Sub
        Else
            XFB_IMPRIMECHEQUE = True
        End If
        
    ElseIf TipoCh = "CC" Or TipoCh = "DC" Then
        If TipoCh = "CC" And TxtNroCheque <> "" Then
            XFT_DOCPAGREC = TxtNroCheque.Text
            'Verifica se o nº do doc. pagto. já foi emitido
            SubQOpenRecordset ResDoc, "SELECT dupl_cd_duplicata FROM duplicatas WHERE dupl_tx_debcred = 'C' AND coco_cd_codigo = " & CboCCorrente2.BoundText & " AND dupl_tx_TipoPagRec = '5' AND dupl_tx_docpagrec = '" & XFT_DOCPAGREC & "'  AND dupl_dt_pagrec = " & FunNuloData(DtpEmissao2.Value, NomeSgbd) & "", "Estatico"
            If Not ResDoc.EOF Then
                MsgBox "Este nº doc. de crédito já foi registrado!", vbCritical, "ATENÇÃO!"
                Exit Sub
            End If
            ResDoc.Close
        ElseIf TipoCh = "CC" And TxtNroCheque = "" Then
            XFT_DOCPAGREC = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
        ElseIf TipoCh = "DC" And TxtNroCheque <> "" Then
            'Verifica se o nº do doc. pagto. já foi emitido
            XFT_DOCPAGREC = TxtNroCheque.Text
            SubQOpenRecordset ResDoc, "SELECT dupl_cd_duplicata FROM duplicatas WHERE dupl_tx_debcred='D' AND coco_cd_codigo = " & CboCCorrente2.BoundText & " AND dupl_tx_TipoPagRec = '4' AND dupl_tx_docpagrec ='" & XFT_DOCPAGREC & "' AND dupl_dt_pagrec = " & FunNuloData(DtpEmissao2.Value, NomeSgbd) & "", "Estatico"
            If Not ResDoc.EOF Then
                MsgBox "Este nº doc. de débito já foi registrado!", vbCritical, "ATENÇÃO!"
                Exit Sub
            End If
            ResDoc.Close
        ElseIf TipoCh = "DC" And TxtNroCheque = "" Then
            XFT_DOCPAGREC = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
        End If
    ElseIf TipoCh = "SDC" Then
        If FunObrigatorioTXT(TxtNroCheque, "O preenchimento do Número do Débito/Crédito é Obrigatório!") Then
            TxtNroCheque.SetFocus
            Exit Sub
        End If
     'Verifica se o nº do Débito/Crédito já foi emitido
        SubQOpenRecordset ResDoc, "SELECT dupl_cd_duplicata FROM duplicatas WHERE dupl_tx_debcred='D' AND coco_cd_codigo = " & CboCCorrente2.BoundText & " AND dupl_tx_TipoPagRec = '1' AND dupl_tx_docpagrec ='" & TxtNroCheque.Text & "'", "Estatico"
        If Not ResDoc.EOF Then
            MsgBox "Este Débito/Crédito já foi efetivado!", vbCritical, "ATENÇÃO!"
            Exit Sub
        End If
        ResDoc.Close
    End If
    
    Select Case TipoCh
        Case "U"
            Call subImpCheque
        Case "S"
            If OptMatricial.Value = True Then 'Enviar para impressora matricial
                Call subImpChSel(CDbl(TxtNroCheque.Text))
            Else 'Enviar para impressora a laser
                Call subImpChSel_IMP_LASER(CDbl(TxtNroCheque.Text))
            End If
        Case "SDC"
            Call subImpDCSel(CDbl(Mid((TxtNroCheque.Text), 2)))
        Case "C"
            Call subImpChCons
        Case "V"
            If FunObrigatorioTXT(TxtVerso, "O preenchimento do Verso é Obrigatório!") Then
                TxtVerso.Text = TDBGrid1.Columns("RazaoSocial") + " - " + TDBGrid1.Columns("Nota Fiscal") + " - " + TDBGrid1.Columns("Descrição")
                TxtVerso.SetFocus
                Exit Sub
            End If
            
            If TDBGrid1.Columns("Verso") <> "S" Then
                Dim Sql As String
                
                Sql = _
                "INSERT INTO " & _
                "VersoCheques(" & _
                "   coco_cd_codigo, " & _
                "   vech_tx_numcheque, " & _
                "   vech_tx_descricaonominal, " & _
                "   vech_tx_descricaoverso) " & _
                "VALUES (" & _
                    CboCCorrente2.BoundText & ",'" & _
                    Format(TxtNroCheque.Text, "0000000") & "','" & _
                    FunTrataString(FunNulo(TDBGrid1.Columns("Favorecido/Nominal"))) & "','" & _
                    FunTrataString(TxtVerso.Text) & _
                "')"
                
                Conexao.Execute Sql
                
                TDBGrid1.Columns("Verso") = "S"
            Else
                Conexao.Execute _
                "UPDATE VersoCheques " & _
                "   SET vech_tx_descricaoverso = '" & TxtVerso.Text & "' " & _
                "WHERE  " & _
                "   coco_cd_codigo = " & TDBGrid1.Columns("CodContaCorrente") & " AND " & _
                "   vech_tx_numcheque = '" & Format(TxtNroCheque.Text, "0000000") & "'"
                
            End If
        Case "CC"
            DtpEmissao.Value = DtpEmissao2.Value
            subCreditoConta
        Case "DC"
            DtpEmissao.Value = DtpEmissao2.Value
            subCreditoConta
    End Select

    CmdRetornar_Click
Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Conexao.RollbackTrans
    
    Exit Sub
End Sub

Private Sub CmdImprimeVerso_IMP_LASER_Click()
    On Error GoTo TrataErro:
    Dim RecebeCampo As String
    Dim ResVersoCheques As Object
        
    If FunObrigatorioTXT(TxtInicio, "O número do cheque é obrigatório!") Then
        TxtInicio.SetFocus
        Exit Sub
    End If
    
    If FunObrigatorioTXT(TxtFim, "O número do cheque é obrigatório!") Then
        TxtFim.SetFocus
        Exit Sub
    End If
    
    If FunObrigatorioCBO(CboCCorrente, "O Banco é obrigatório!") Then
        CboCCorrente.SetFocus
        Exit Sub
    End If
         
    'Abre os recordsets e verificar se eles possuem dados
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINVersoCheques WHERE coco_cd_codigo = " & CboCCorrente.BoundText & " AND vech_tx_numcheque >='" & TxtInicio.Text & "' AND vech_tx_numcheque <= '" & TxtFim.Text & "'")
    If XGO_RSRELATORIO.EOF Then
      MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
      FrmRelChEmitidos.MousePointer = vbDefault
      Exit Sub
    End If
    
    'Abre o relatório
    FrmVisRelatorios.Caption = "Versos"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\Versos.rpt")
          
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
         
    '********** Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields
      .GetItemByName("Empresa").Text = Chr(34) + PEmpresa + Chr(34)
    End With
  
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    
    CmdRetornaVerso_Click
    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Exit Sub
End Sub

Private Sub CmdImprimeVersoantigo_Click()
    On Error GoTo TrataErro:
    Dim RecebeCampo As String
    Dim ResVersoCheques As Object
    
    'Nome da impressora padrão
    XLT_IMPRESSORA = Printer.DeviceName
    FrmImpressora.Show vbModal
    
    Printer.ScaleMode = 7  'vbCentimeters
    Printer.Orientation = 1  'Portrait
    
    Printer.Height = Printer.ScaleY(7.7, vbCentimeters, vbTwips) 'Seta a altura
    Printer.Width = Printer.ScaleX(17.7, vbCentimeters, vbTwips) 'Seta a largurar
    
    If FunObrigatorioTXT(TxtInicio, "O número do cheque é obrigatório!") Then
        TxtInicio.SetFocus
        Exit Sub
    End If
    
    If FunObrigatorioTXT(TxtFim, "O número do cheque é obrigatório!") Then
        TxtFim.SetFocus
        Exit Sub
    End If
    
    If FunObrigatorioCBO(CboCCorrente, "O Banco é obrigatório!") Then
        CboCCorrente.SetFocus
        Exit Sub
    End If
         
    SubQOpenRecordset ResVersoCheques, "SELECT * FROM ConsFINVersoCheques WHERE coco_cd_codigo = " & CboCCorrente.BoundText & " AND vech_tx_numcheque >='" & TxtInicio.Text & "' AND vech_tx_numcheque <= '" & TxtFim.Text & "'", "Estatico"
    
    'Printer.CurrentY = 0
    If Not (ResVersoCheques.EOF And ResVersoCheques.BOF) Then
        If MsgBox("Confirma emissão dos versos dos cheques?", vbQuestion + vbYesNo, "ATENÇÃO") = vbNo Then Exit Sub
        ResVersoCheques.MoveFirst
        While Not (ResVersoCheques.EOF)
            Printer.CurrentY = 0
            Printer.CurrentY = Printer.CurrentY + 0.5
            RecebeCampo = FunNulo(ResVersoCheques!vech_tx_descricaoverso)
            subQuebraTexto RecebeCampo, 2, 13.5, 9, "ARIAL", False, False
            
            Printer.CurrentY = Printer.CurrentY + 1.5
            RecebeCampo = PEmpresa
            subQuebraTexto RecebeCampo, 2, 13.5, 9, "ARIAL", False, False
            
            Printer.NewPage
            ResVersoCheques.MoveNext
        Wend
    Else
        MsgBox "Não existe cheque para este banco com essa numeração.", vbCritical, "ATENÇÃO"
        Exit Sub
    End If
    
    ResVersoCheques.Close
    Printer.EndDoc
    
    'Retorna para a impressora padrão
    For Each XLO_IMPRESSORA In Printers
      If XLO_IMPRESSORA.DeviceName = XLT_IMPRESSORA Then
        Set Printer = XLO_IMPRESSORA
        Exit For
      End If
    Next
    
    CmdRetornaVerso_Click
    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Exit Sub
End Sub

Private Sub CmdImprimeVerso_Click()
    On Error GoTo TrataErro:
    Dim RecebeCampo As String
    Dim ResVersoCheques As Object
    Dim XLT_LINHA1 As String
    Dim XLT_LINHA2 As String
    Dim XLI_FINAL As String
    
  
    If FunObrigatorioTXT(TxtInicio, "O número do cheque é obrigatório!") Then
        TxtInicio.SetFocus
        Exit Sub
    End If
    
    If FunObrigatorioTXT(TxtFim, "O número do cheque é obrigatório!") Then
        TxtFim.SetFocus
        Exit Sub
    End If
    
    If FunObrigatorioCBO(CboCCorrente, "O Banco é obrigatório!") Then
        CboCCorrente.SetFocus
        Exit Sub
    End If
         
    SubQOpenRecordset ResVersoCheques, "SELECT * FROM ConsFINVersoCheques WHERE coco_cd_codigo = " & CboCCorrente.BoundText & " AND vech_tx_numcheque >='" & TxtInicio.Text & "' AND vech_tx_numcheque <= '" & TxtFim.Text & "' AND empr_cd_empresa = " & CStr(PCodEmpresa) & " ORDER BY vech_tx_numcheque", "Estatico"
    
    If Not (ResVersoCheques.EOF And ResVersoCheques.BOF) Then
        If MsgBox("Confirma emissão dos versos dos cheques?", vbQuestion + vbYesNo, "ATENÇÃO") = vbNo Then Exit Sub
        If OptMatricialVerso.Value = True Then 'Enviar para impressora matricial
        
            Dim XLI_PRINTER As Integer
            XLI_PRINTER = FreeFile
        
           Open "lpt1" For Output As #XLI_PRINTER
           
           ResVersoCheques.MoveFirst
           While Not (ResVersoCheques.EOF)
               
               RecebeCampo = FunNulo(ResVersoCheques!vech_tx_descricaoverso)
               Print #XLI_PRINTER, Chr(27) + "M" + ""
               
               If Len(RecebeCampo) > 68 Then
                  XLI_FINAL = 68
                  While Mid(RecebeCampo, XLI_FINAL, 1) <> " "
                     XLI_FINAL = XLI_FINAL - 1
                  Wend
                  XLT_LINHA1 = Mid(RecebeCampo, 1, XLI_FINAL)
                  XLT_LINHA2 = Mid(RecebeCampo, XLI_FINAL + 1, Len(RecebeCampo) - XLI_FINAL)
               Else
                  XLT_LINHA1 = RecebeCampo
                  XLT_LINHA2 = ""
               End If
               XLT_LINHA1 = Trim(XLT_LINHA1)
               XLT_LINHA2 = Trim(XLT_LINHA2)
               
               Print #XLI_PRINTER, ""
               Print #XLI_PRINTER, Space(2), funTiraAcento(XLT_LINHA1, True)
               Print #XLI_PRINTER, funTiraAcento(XLT_LINHA2, True)
               Print #XLI_PRINTER, ""
               RecebeCampo = PEmpresa
               Print #XLI_PRINTER, ""
               Print #XLI_PRINTER, ""
               Print #XLI_PRINTER, Space(2), funTiraAcento(RecebeCampo, True)
               Print #XLI_PRINTER, ""
               Print #XLI_PRINTER, ""
               Print #XLI_PRINTER, ""
               Print #XLI_PRINTER, ""
               Print #XLI_PRINTER, ""
               Print #XLI_PRINTER, ""
               Print #XLI_PRINTER, ""
               Print #XLI_PRINTER, ""
               Print #XLI_PRINTER, ""
               Print #XLI_PRINTER, Chr(27) + "P" + ""
               ResVersoCheques.MoveNext
           Wend
           Close #XLI_PRINTER
        Else 'Enviar para impressora a laser
           'Abre os recordsets e verificar se eles possuem dados
           Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINVersoCheques WHERE coco_cd_codigo = " & CboCCorrente.BoundText & " AND vech_tx_numcheque >='" & TxtInicio.Text & "' AND vech_tx_numcheque <= '" & TxtFim.Text & "' ORDER BY dupl_dt_vencimento, dupl_cd_duplicata")
           If XGO_RSRELATORIO.EOF Then
             MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
             FrmRelChEmitidos.MousePointer = vbDefault
             Exit Sub
           End If
          
           'Abre o relatório
           FrmVisRelatorios.Caption = "Versos"
           Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\Versos.rpt")
                
           'Passa o recordset para o relatório
           XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
               
           '********** Ativa os Relatórios
           With XGR_RELATORIO.FormulaFields
             .GetItemByName("Empresa").Text = Chr(34) + PEmpresa + Chr(34)
           End With
        
           FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
        End If
    Else
        MsgBox "Não existe cheque para este banco com essa numeração.", vbCritical, "ATENÇÃO"
        Exit Sub
    End If
    ResVersoCheques.Close
    
    CmdRetornaVerso_Click
    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Exit Sub
End Sub

Private Sub CmdImprimir_Click()
    If TipoPagto <> "B3" Then
        Call subImprimeListagemGRIDUnBound(2, TDBGrid1.PrintInfo, "Listagem de Pagamentos a Realizar")
    Else
       Dim XLT_BORDERO As String, XLT_BANCO As String

        While Not (TDBGrid1.EOF) And ExisteSel <> True
            If TDBGrid1.Columns("Seleção").Value = "S" And TDBGrid1.Columns("Nº Doc. Pagto.") = "" Then
                ExisteSel = True
            End If
            TDBGrid1.MoveNext
        Wend
        TDBGrid1.MoveFirst
        If Not ExisteSel Then
            MsgBox "Não existem pagamentos selecionados.", vbCritical, "ATENÇÃO"
            subHabilitaBotoes
            CmdPesquisar.Enabled = True
            CmdSair.Enabled = True
            TDBGrid1.Enabled = True
            Exit Sub
        End If
        
       TelaCheques.MousePointer = vbHourglass

       XGT_SELECAO = ""
       XGT_CONJUNCAO = ""
       TDBGrid1.MoveFirst
       While Not TDBGrid1.EOF
           If TDBGrid1.Columns("Seleção").Value = "S" Then
               XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "(ConsFINRelFinanceiros.dupl_cd_duplicata = " & TDBGrid1.Columns("Cód. Duplicata").Value & ")"
               XGT_CONJUNCAO = " OR "

               XLT_BANCO = TDBGrid1.Columns("Conta Corrente") '"BANCO: " + DatConta.Recordset.Fields("banc_tx_descricao") + "  -  " + "AG: " + DatConta.Recordset.Fields("coco_cd_agencia") + "  -  " + "C/C: " + DatConta.Recordset.Fields("coco_tx_conta")
           End If
           TDBGrid1.MoveNext
       Wend

       'Abre os recordsets e verifica se eles possuem dados
       Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelFinanceiros WHERE " & XGT_SELECAO)
       
       If XGO_RSRELATORIO.EOF Then
           MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
           FrmRelPagtoRealizar.MousePointer = vbDefault
           Exit Sub
       End If
       Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")

       'Carrega os relatórios
       FrmVisRelatorios.Caption = "Borderô 3"
       Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\Bordero3.rpt")

       'Passa o recordset para o relatório
       XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO

       'Ativa os Relatórios
       With XGR_RELATORIO.FormulaFields
           .GetItemByName("NumBordero").Text = Chr(34) & XLT_BORDERO & Chr(34)
           .GetItemByName("CodEmpresa").Text = Chr(34) & CStr(PCodEmpresa) & Chr(34)
           .GetItemByName("Banco").Text = Chr(34) & CStr(XLT_BANCO) & Chr(34)
       End With
       FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
       FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
       TelaCheques.MousePointer = vbDefault
    End If
End Sub

Private Sub CmdImpVerso_Click()
   TxtInicio.Text = TDBGrid1.Columns("Nº Doc. Pagto.")
   TxtFim.Text = TDBGrid1.Columns("Nº Doc. Pagto.")
   CboCCorrente.BoundText = TDBGrid1.Columns("CodContaCorrente")
   PanVerso.Enabled = True
   FraImpressoraVerso.Visible = True
   PanVerso.Visible = True
End Sub

Private Sub cmdLimparBanco_Click()
    cboBanco.BoundText = 0
    cboBanco.Text = ""
    txtBanco.Text = ""
End Sub

Private Sub CmdNominal_Click()
    TipoCh = "N"

    TDBGrid1.Enabled = False
    DtpData.Enabled = False
    DtpDataFim.Enabled = False
    CmdPesquisar.Enabled = False
    CmdSair.Enabled = False
        
    subDesabilitaBotoes
    PanCheque.Height = 1560
    PanCheque.Left = (TDBGrid1.Width - PanCheque.Width) / 2
    PanCheque.Top = (TDBGrid1.Height - PanCheque.Height) / 2
        
    CmdImpCheque.Top = 1050
    CmdImpCheque.Left = 4920
    CmdImpCheque.Caption = "&Confimar"
    CmdRetornar.Top = 1050
    CmdRetornar.Left = 6105
    
    LblVlCons.Visible = False
    LblVlCons2.Visible = False
    PanCheque.Enabled = True
    PanCheque.Visible = True
    
    TxtNroCheque.Visible = False
    DtpEmissao.Visible = False
    CboCCorrente2.Visible = False
    TxtCCorrente.Visible = False
    TxtVerso.Visible = False
    TxtVerso.Text = TDBGrid1.Columns("Favorecido/Nominal") + " - " + TDBGrid1.Columns("Nota Fiscal") + " - " + TDBGrid1.Columns("Descrição")
    TxtCidade.Visible = False
    CboNominal.Visible = True
    TxtCodBanco.Visible = True
    TxtCodBanco.Top = 600
    CboNominal.Top = 600
    LblNroCheque.Visible = False
    LblEmissao.Visible = False
    LblCCorrente.Visible = False
    LblVerso.Visible = False
    LblCidade.Visible = False
    LblNominal.Visible = True
    LblNominal.Top = 615
       
    PanCheque.Caption = "Alteração do Nominal"
    
    CboNominal.Text = TDBGrid1.Columns("Favorecido/Nominal")
    CboNominal.SetFocus
            
End Sub
Private Sub CmdLimparForn_Click()
    CboFornecedor.BoundText = 0
    CboFornecedor.Text = ""
End Sub
Private Sub CmdPesquisar_Click()
    Dim Sql As String
    Dim teste As Integer
    
    'Período
    If (Not IsNull(DtpData.Value)) And (Not IsNull(DtpDataFim.Value)) Then
        XGT_SELECAO = " AND (dupl_dt_vencimento >= " & FunNuloData(DtpData.Value, NomeSgbd) & " " & _
            " AND dupl_dt_vencimento <= " & FunNuloData(DtpDataFim.Value, NomeSgbd) & ")"
    ElseIf (Not IsNull(DtpData.Value) And IsNull(DtpDataFim.Value)) Then
        XGT_SELECAO = " AND (dupl_dt_vencimento >= " & FunNuloData(DtpData.Value, NomeSgbd) & ")"
    ElseIf (IsNull(DtpData.Value)) And (Not IsNull(DtpDataFim.Value)) Then
        XGT_SELECAO = " AND (dupl_dt_vencimento <= " & FunNuloData(DtpDataFim.Value, NomeSgbd) & ")"
    Else
        XGT_SELECAO = ""
    End If

    'Verificar status
    If ChkPrevisto.Value = 1 Then
        XGT_SELECAO = XGT_SELECAO & " AND dupl_tx_status <> 'R' "
    Else
        XGT_SELECAO = XGT_SELECAO & " AND dupl_tx_status = 'C' "
    End If
    
    'Verificar o Fornecedor/Cliente
    If CboFornecedor.Text <> "" Then
        XGT_SELECAO = XGT_SELECAO & " AND focl_cd_forncli = " & CboFornecedor.BoundText & " "
    End If
    
    'Verificar o Banco
    If cboBanco.Text <> "" Then
        XGT_SELECAO = XGT_SELECAO & " AND coco_cd_codigo = " & cboBanco.BoundText & " "
    End If
    
       
    If (PEmpresa <> "QUALIDADOS C. E SISTEMAS LTDA SALVADOR" And _
            PEmpresa <> "QUALINFO S. DE INFORMATICA LTDA - EPP SALVADOR") Then
            XGT_SELECAO = XGT_SELECAO & " and (Estoque is null or Estoque='N') "
    End If
    
    Select Case TipoPagto
        Case "Ch"
            Sql = "SELECT * FROM ConsFINCheques WHERE empr_cd_empresa = " & PCodEmpresa & " AND dupl_tx_debcred = 'D' AND dupl_tx_tipopagrec = '1' AND (dupl_tx_estorno is null or dupl_tx_estorno = '') " & XGT_SELECAO & " ORDER BY dupl_dt_vencimento, dupl_cd_duplicata"
        Case "B1"
            Sql = "SELECT * FROM ConsFINCheques WHERE empr_cd_empresa = " & PCodEmpresa & " AND dupl_tx_debcred = 'D' AND dupl_tx_tipopagrec = '2' AND (dupl_tx_estorno is null or dupl_tx_estorno = '')  " & XGT_SELECAO & " ORDER BY dupl_dt_vencimento, dupl_cd_duplicata"
        Case "B2"
            Sql = "SELECT * FROM ConsFINCheques WHERE empr_cd_empresa = " & PCodEmpresa & " AND dupl_tx_debcred = 'D' AND dupl_tx_tipopagrec = '3' AND (dupl_tx_estorno is null or dupl_tx_estorno = '')  " & XGT_SELECAO & " ORDER BY dupl_dt_vencimento, dupl_cd_duplicata"
        Case "B3"
            Sql = "SELECT * FROM ConsFINCheques WHERE empr_cd_empresa = " & PCodEmpresa & " AND dupl_tx_debcred = 'D' AND dupl_tx_tipopagrec = '7' AND (dupl_tx_estorno is null or dupl_tx_estorno = '')   " & XGT_SELECAO & " ORDER BY dupl_dt_vencimento, dupl_cd_duplicata"
        Case "DC"
            Sql = "SELECT * FROM ConsFINCheques WHERE empr_cd_empresa = " & PCodEmpresa & " AND dupl_tx_debcred = 'D' AND dupl_tx_tipopagrec = '4' AND (dupl_tx_estorno is null or dupl_tx_estorno = '')  " & XGT_SELECAO & " ORDER BY dupl_dt_vencimento, dupl_cd_duplicata"
        Case "CC"
            Sql = "SELECT * FROM ConsFINCheques WHERE empr_cd_empresa = " & PCodEmpresa & " AND dupl_tx_debcred = 'C' AND dupl_tx_tipopagrec = '5' AND (dupl_tx_estorno is null or dupl_tx_estorno = '')  " & XGT_SELECAO & " AND (tido_tx_Sigla <> 'NP' OR tido_tx_Sigla IS NULL) ORDER BY dupl_dt_vencimento, dupl_cd_duplicata"
    End Select
    
    subCarregaVetorGrid Sql, Array("dupl_dt_vencimento", "focl_tx_razaosocial", "historico", "nofi_nr_documento", "iden_tx_Descricao", "dupl_vl_valor", "DA", "selecao", "dupl_cd_duplicata", "bancofornecedor", "bafo_nm_agencia", "bafo_cd_agencia", "bafo_nr_conta", "NumDocumento", "dupl_nr_duplicata", "dupl_nr_fatura", "dupl_tx_docpagrec", "coco_cd_codigo", "BAEmpresa", "tido_tx_Sigla", "focl_tx_razaosocial", "banc_cd_codigo", "banc_vl_colext"), Vetor1, TDBGrid1
    
    If Vetor1(0, 0) = Empty Then
       TDBGrid1.Refresh
       subDesabilitaBotoes
       CmdSair.Enabled = True
    Else
        TDBGrid1.MoveFirst
        Do While Not TDBGrid1.EOF
           TDBGrid1.Columns("Seleção").Value = "N"
           TDBGrid1.MoveNext
        Loop
    End If
    
    LblTotBordero2.Caption = ""
    CmdSelTodos.Caption = "Sel. &Todos"
    TDBGrid1.SetFocus
    
    filtra_especial = True
    
    If Vetor1(0, 0) <> Empty Then
        subHabilitaBotoes
        TDBGrid1.MoveFirst
    End If
    
    CarregouGrid = True
   
End Sub

Private Sub CmdRetBordero_Click()
    TDBGrid1.Enabled = True
    DtpData.Enabled = True
    DtpDataFim.Enabled = True
    CmdPesquisar.Enabled = True
    PanBordero.Visible = False
    PanBordero.Enabled = False
    subHabilitaBotoes
    CmdSair.Enabled = True
End Sub

Private Sub CmdRetornar_Click()
    TDBGrid1.Enabled = True
    DtpData.Enabled = True
    DtpDataFim.Enabled = True
    CmdPesquisar.Enabled = True
    PanCheque.Visible = False
    PanCheque.Enabled = False
    subHabilitaBotoes
    TxtNroCheque.Text = ""
    TxtCidade.Text = ""
    CboNominal.Text = ""
    TxtVerso.Text = ""
    CmdSair.Enabled = True
End Sub

Private Sub CmdRetornaVerso_Click()
    TDBGrid1.Enabled = True
    DtpData.Enabled = True
    DtpDataFim.Enabled = True
    CmdPesquisar.Enabled = True
    PanVerso.Visible = False
    PanVerso.Enabled = False
    subHabilitaBotoes
    CmdSair.Enabled = True
End Sub

Private Sub CmdSair_Click()
    Unload TelaCheques

End Sub

Private Sub CmdSelTodos_Click()
  If (CmdSelTodos.Caption = "Sel. &Todos") Then '20/04/10
    LblTotBordero2 = "0"
  End If
  
  TDBGrid1.MoveFirst
  If Not TDBGrid1.EOF And Not TDBGrid1.BOF Then
     While Not TDBGrid1.EOF
         If CmdSelTodos.Caption = "Limpa &Todos" Then
             TDBGrid1.Columns("Seleção").Value = "N"
             LblTotBordero2 = Format(CDbl(FunNuloVal(LblTotBordero2)) - (CDbl(TDBGrid1.Columns("valor").Value) + CDbl(FunNuloVal(TDBGrid1.Columns("Desconto/Acréscimo").Value))), "standard")
         Else
             TDBGrid1.Columns("Seleção").Value = "S"
             LblTotBordero2 = Format(CDbl(FunNuloVal(LblTotBordero2)) + (CDbl(TDBGrid1.Columns("valor").Value) + CDbl(FunNuloVal(TDBGrid1.Columns("Desconto/Acréscimo").Value))), "standard")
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

Private Sub CmdVerso_Click()
Dim ResVerso As Object
    If TDBGrid1.Columns("Nº Doc. Pagto.") <> "" Then
        TipoCh = "V"
        
        PanCheque.Enabled = True
        PanCheque.Height = 2500
        PanCheque.Left = (TDBGrid1.Width - PanCheque.Width) / 2
        PanCheque.Top = (TDBGrid1.Height - PanCheque.Height) / 2
        PanCheque.Caption = "Cadastro de Verso do Cheque"
        
        CmdImpCheque.Top = 1930
        CmdImpCheque.Left = 4650
        CmdImpCheque.Caption = "Confirmar"
        CmdRetornar.Top = 1930
        CmdRetornar.Left = 5930
        
        LblEmissao.Visible = False
        DtpEmissao.Visible = False
        CboNominal.Visible = False
        LblNominal.Visible = False
        TxtCodBanco.Visible = False
        TxtCidade.Visible = False
        LblCidade.Visible = False
        LblCCorrente.Visible = False
        CboCCorrente2.Visible = False
        TxtCCorrente.Visible = False
        TxtVerso.Visible = True
        TxtVerso.Enabled = True
        
        SubQOpenRecordset ResVerso, "SELECT vech_tx_descricaoverso from VersoCheques WHERE coco_cd_codigo= " & TDBGrid1.Columns("CodContaCorrente") & " and vech_tx_numcheque = '" & TDBGrid1.Columns("Nº Doc. Pagto.") & "'", "Estatico"
        If Not ResVerso.EOF Then TxtVerso.Text = ResVerso!vech_tx_descricaoverso
        ResVerso.Close
        
        TxtVerso.Top = 1005
        LblVerso.Top = 1035
        LblVerso.Visible = True
        TxtNroCheque.Text = Right(TDBGrid1.Columns("Nº Doc. Pagto."), 7)
        TxtNroCheque.Enabled = False
        
        LblVlCons.Visible = False
        LblVlCons2.Visible = False
        PanCheque.Visible = True
        TxtVerso.SetFocus
    Else
        MsgBox "Este cheque ainda não foi emitido.", vbCritical, "ATENÇÃO"
        Exit Sub
    End If
End Sub

Private Sub mskBanco_LostFocus()
    If MskBanco.Text <> "" Then
        MskBanco.PromptInclude = True
        cboBanco.BoundText = MskBanco.Text
    End If
End Sub



Private Sub TDBGrid1_DblClick()
  If Not TDBGrid1.EOF And Not TDBGrid1.BOF Then
      If TDBGrid1.Columns("Seleção").Value = "N" Then
         TDBGrid1.Columns("Seleção").Value = "S"
         LblTotBordero2 = Format(CDbl(FunNuloVal(LblTotBordero2)) + (CDbl(TDBGrid1.Columns("valor").Value) + CDbl(FunNuloVal(TDBGrid1.Columns("Desconto/Acréscimo").Value))), "standard")
      Else
         TDBGrid1.Columns("Seleção").Value = "N"
         LblTotBordero2 = Format(CDbl(FunNuloVal(LblTotBordero2)) - (CDbl(TDBGrid1.Columns("valor").Value) + CDbl(FunNuloVal(TDBGrid1.Columns("Desconto/Acréscimo").Value))), "standard")
      End If
      TDBGrid1.Refresh
  End If
End Sub

Private Sub TDBGrid1_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueDBGrid70.StyleDisp)
    If TDBGrid1.Columns("Nº Doc. Pagto.").CellText(Bookmark) <> "" Then
        RowStyle.ForeColor = &HFF&
    End If
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = 2 Then   'Verifica se o botão da direita foi pressionado
        MsgBox "Esta tela não pode ser filtrada."
    End If
    
    subHabilitaBotoes

End Sub

Private Sub Form_Load()
    Dim ResPadrao As Object
    
    Set Formulario = TelaCheques
    
    XFB_IMPRIMECHEQUE = True
    
    subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'F' ORDER BY focl_tx_RazaoSocial ", Estatico

    If TipoPagto <> "Ch" Then
        LblTotBordero1.Visible = True
        LblTotBordero2.Caption = ""
        LblTotBordero2.Visible = True
        CmdCopia.Visible = False
        CmdChConsol.Visible = False
        CmdNominal.Visible = False
        CmdVerso.Visible = False
        CmdImpVerso.Visible = False
        CmdCheque.Caption = "&Borderô"
        CmdCheque.Top = 15
        CmdCheque.Left = 50
        CmdSelTodos.Top = 15
        CmdSelTodos.Left = 1750
        CmdImprimir.Top = 15
        CmdImprimir.Left = 3450
        CmdSair.Top = 15
        CmdSair.Left = 5165
        LblTotBordero1.Left = CmdSair.Left + 3300
        LblTotBordero2.Left = CmdSair.Left + 4000
        PanBotoes.Width = 10000
        PanBotoes.Height = 420
        PanBotoes.Top = 4500
        LblEmissao2(2).Visible = True
        LblEmissao2(2).Enabled = True
        DtpEmissao2.Visible = True
        DtpEmissao2.Enabled = True
        DtpEmissao2.Value = Format$(Now, "DD/MM/YY")
        
        If TipoPagto = "DC" Then
            CmdCheque.Caption = "&Efetivar"
            CmdSair.Left = CmdChSel.Left - 150
            CmdChSel.Left = 5165
            LblTotBordero1.Left = LblTotBordero1.Left - 150
            LblTotBordero2.Left = LblTotBordero2.Left - 150
        ElseIf TipoPagto = "CC" Then
            CmdCheque.Caption = "&Efetivar"
            TelaCheques.Caption = "Relação de Créditos Pendentes"
            subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'C' ORDER BY focl_tx_razaosocial ", Estatico
            
            CmdSair.Left = CmdChSel.Left - 150
            CmdChSel.Left = 5165
            LblTotBordero1.Left = LblTotBordero1.Left - 150
            LblTotBordero2.Left = LblTotBordero2.Left - 150
        End If
        If TipoPagto = "B1" Or TipoPagto = "B2" Or TipoPagto = "B3" Then
            CmdChSel.Visible = False
            LblTotBordero1.Left = CmdSair.Left + 1500
            LblTotBordero2.Left = CmdSair.Left + 2200
            PanBotoes.Width = 8400
        End If
    End If
    
    Call subAjustarTela
    
    subManutencaoJanelasAtivas "I", "TelaCheques"
    
    'Alteração busca por CGCRaiz - Samuel 27/09/18
    If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
        subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' AND coco_tx_status = 'A' ORDER BY coco_tx_Descricao", Estatico
    Else
        subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " AND coco_tx_status = 'A' ORDER BY coco_tx_Descricao", Estatico
    End If
    subConectarControleDadosNV Datnominal, "SELECT * FROM Bancos ", Estatico
    If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
        subConectarControleDadosNV DatBanco, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY DESCCOMBO", Estatico
    Else
        subConectarControleDadosNV DatBanco, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " ORDER BY DESCCOMBO", Estatico
    End If
    
    DtpData.Value = Format$(Now, "DD/MM/YY")
    DtpDataFim.Value = Format$(Now, "DD/MM/YY")
    
    SubQOpenRecordset ResPadrao, "SELECT Empr_tx_cidade FROM Empresas", "Estatico"
    XCidade = ResPadrao!empr_tx_cidade
    ResPadrao.Close
    
    subDesabilitaBotoes
    
    CarregouGrid = False
    
    DtpEmissao.Value = Format$(Now, "DD/MM/YY")
    
    subHabilitaBotoes
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
   subManutencaoJanelasAtivas "R", "TelaCheques"
   Unload Me
End Sub

Private Sub TDBGrid1_SelChange(Cancel As Integer)
'Rotina para somar um conjunto de campos selecionados de uma coluna

Dim XLD_TOTALSELECAO As Variant
    Dim i As Integer

    i = 0
    
    XLD_TOTALSELECAO = 0
       
    If TDBGrid1.SelRange Then
        If TDBGrid1.SelStartCol = TDBGrid1.SelEndCol And (TDBGrid1.SelEndCol = 3) Then
        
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
        CboCCorrente2.BoundText = TxtCCorrente.Text
        If CboCCorrente2.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            TxtCCorrente.SetFocus
        End If
    End If
End Sub

Private Sub txtBanco_GotFocus()
    Call subSelecionaTXT(txtBanco)
End Sub

Private Sub txtBanco_LostFocus()
    If txtBanco.Text <> "" Then
        cboBanco.BoundText = txtBanco.Text
        If cboBanco.Text = "" Then
            MsgBox "Não existe banco cadastrado com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtBanco.SetFocus
        End If
    End If
End Sub

Private Sub TxtCCorrente2_GotFocus()
    Call subSelecionaTXT(TxtCCorrente2)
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

Private Sub TxtCodBanco_GotFocus()
    Call subSelecionaTXT(TxtCodBanco)
End Sub

Private Sub TxtCodBanco_LostFocus()
    If TxtCodBanco.Text <> "" Then
        CboNominal.BoundText = TxtCodBanco.Text
        If CboNominal.Text = "" Then
            MsgBox "Não existe Banco com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            TxtCodBanco.SetFocus
        End If
        TxtCodBanco.Text = Format(TxtCodBanco.Text, "0000")
    End If
End Sub

Private Sub TxtFim_LostFocus()
    TxtFim.Text = Format(TxtFim, "0000000")
End Sub

Private Sub TxtInicio_LostFocus()
    TxtInicio.Text = Format(TxtInicio, "0000000")
End Sub

Private Sub TxtNroCheque_LostFocus()
    If TipoCh <> "CC" And TipoCh <> "DC" Then
        TxtNroCheque.Text = Format(TxtNroCheque, "0000000")
    End If
End Sub

Private Sub ImprimirVerso(Texto As String, TamCampo As Single)
    Dim Resto As String
    Dim ProcuraEspaco As Integer
    Dim iRetorno As Integer
    Resto = ""
    Texto = Trim$(Texto)
    
    While Texto <> ""
        'Enquanto o tamanho do Texto for maior que o tamanho do espaço reservado para ele
        'será retirado o último caractere do Texto e este será acrescido a variável Resto
        While Len(Texto) > TamCampo
            Resto = Mid$(Texto, Len(Texto), 1) + Resto
            Texto = Mid$(Texto, 1, (Len(Texto) - 1))
        Wend
        
    '*********************************************************************************************************
    'Esta parte da Sub é para impedir que se quebre uma palavra no meio
    '*********************************************************************************************************
        'Se Resto for igual a vazio significa que não existirá uma próxima linha
        If Resto <> "" Then
            If Mid$(Resto, 1, 1) = " " Then 'Resto possui espaço no início quebrou uma palavra completa
                Resto = LTrim$(Resto)
            ElseIf Mid$(Texto, Len(Texto), 1) = " " Then 'Texto possui espaço no fim
                Texto = RTrim$(Texto)                           'quebrou uma palavra completa
            Else 'Quebrou metade de uma palavra
                ProcuraEspaco = Len(Texto)
                'Verifica se Texto possui algum espaço para quebrar a palavra completa
                While Mid$(Texto, ProcuraEspaco, 1) <> " " And ProcuraEspaco <> 1
                    ProcuraEspaco = ProcuraEspaco - 1
                Wend
                If ProcuraEspaco <> 1 Then
                    Resto = Right$(Texto, Len(Texto) - ProcuraEspaco) & Resto
                    Texto = RTrim$(Left(Texto, ProcuraEspaco))
                End If
            End If
        End If
    '*********************************************************************************************************
        'retorno = retorno & Chr(13) & Space(5) & Texto
        'Imprime linha do verso
        iRetorno = cmdsSendEndosso(Space(5) & Texto)
        
        Texto = Resto
        Resto = ""
    Wend
    
    iRetorno = cmdsSendFormFeed()
    
End Sub




