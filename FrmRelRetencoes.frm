VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelRetencoes 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Retenções"
   ClientHeight    =   9165
   ClientLeft      =   3240
   ClientTop       =   2250
   ClientWidth     =   6825
   Icon            =   "FrmRelRetencoes.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9165
   ScaleWidth      =   6825
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtCodigoPIS 
      Height          =   375
      Left            =   2760
      TabIndex        =   51
      Top             =   3840
      Width           =   3615
   End
   Begin VB.TextBox txtCodigoIRRF 
      Height          =   375
      Left            =   120
      TabIndex        =   50
      Top             =   3840
      Width           =   2175
   End
   Begin VB.Frame Frame4 
      Caption         =   "Base Retenção"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   60
      TabIndex        =   42
      Top             =   2640
      Width           =   6735
      Begin VB.CheckBox chkCsll 
         Caption         =   "CSLL"
         Height          =   195
         Left            =   5640
         TabIndex        =   47
         Top             =   360
         Width           =   735
      End
      Begin VB.CheckBox chkCofins 
         Caption         =   "COFINS"
         Height          =   195
         Left            =   4080
         TabIndex        =   46
         Top             =   360
         Width           =   1095
      End
      Begin VB.CheckBox chkPis 
         Caption         =   "PIS"
         Height          =   255
         Left            =   3000
         TabIndex        =   45
         Top             =   360
         Width           =   615
      End
      Begin VB.CheckBox chkINSS 
         Caption         =   "INSS"
         Height          =   195
         Left            =   360
         TabIndex        =   44
         Top             =   360
         Width           =   855
      End
      Begin VB.CheckBox chkIRRF 
         Caption         =   "IRRF"
         Height          =   255
         Left            =   1680
         TabIndex        =   43
         Top             =   360
         Width           =   855
      End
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
      Height          =   1695
      Left            =   60
      TabIndex        =   39
      Top             =   920
      Width           =   6735
      Begin VB.CheckBox ChkSelecionarEmpresas 
         Caption         =   "Selecionar todas"
         Height          =   255
         Left            =   160
         TabIndex        =   41
         Top             =   240
         Width           =   2415
      End
      Begin VB.ListBox lsbEmpresas 
         Height          =   960
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   40
         Top             =   550
         Width           =   6495
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Período de Emissão"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   780
      Left            =   60
      TabIndex        =   34
      Top             =   5175
      Width           =   4350
      Begin MSComCtl2.DTPicker dtpInicioEmissao 
         Height          =   315
         Left            =   840
         TabIndex        =   35
         Top             =   300
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yy"
         DateIsNull      =   -1  'True
<<<<<<< HEAD
         Format          =   110034947
=======
<<<<<<< HEAD
         Format          =   112394243
=======
         Format          =   122290179
>>>>>>> remotes/origin/JS01_APAE_RELEASE_ORCADO_REALIZADO
>>>>>>> 89e66bd18fd8ea638af5bb93cc52914c3d21d025
         CurrentDate     =   37687.732337963
      End
      Begin MSComCtl2.DTPicker dtpFimEmissao 
         Height          =   315
         Left            =   2640
         TabIndex        =   38
         Top             =   300
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yy"
         DateIsNull      =   -1  'True
<<<<<<< HEAD
         Format          =   110034947
=======
<<<<<<< HEAD
         Format          =   112394243
=======
         Format          =   122290179
>>>>>>> remotes/origin/JS01_APAE_RELEASE_ORCADO_REALIZADO
>>>>>>> 89e66bd18fd8ea638af5bb93cc52914c3d21d025
         CurrentDate     =   37687.7326273148
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         Caption         =   "Fim:"
         Height          =   255
         Left            =   2160
         TabIndex        =   37
         Top             =   300
         Width           =   375
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Início:"
         Height          =   255
         Left            =   210
         TabIndex        =   36
         Top             =   300
         Width           =   480
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Período de Pag./Rec."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   780
      Left            =   60
      TabIndex        =   29
      Top             =   6000
      Width           =   4350
      Begin MSComCtl2.DTPicker dtpInicioPagamento 
         Height          =   315
         Left            =   840
         TabIndex        =   32
         Top             =   300
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yy"
         DateIsNull      =   -1  'True
<<<<<<< HEAD
         Format          =   110034947
=======
<<<<<<< HEAD
         Format          =   112394243
=======
         Format          =   122290179
>>>>>>> remotes/origin/JS01_APAE_RELEASE_ORCADO_REALIZADO
>>>>>>> 89e66bd18fd8ea638af5bb93cc52914c3d21d025
         CurrentDate     =   37687.7326273148
      End
      Begin MSComCtl2.DTPicker dtpFimPagamento 
         Height          =   315
         Left            =   2640
         TabIndex        =   33
         Top             =   300
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yy"
         DateIsNull      =   -1  'True
<<<<<<< HEAD
         Format          =   110034947
=======
<<<<<<< HEAD
         Format          =   112394243
=======
         Format          =   122290179
>>>>>>> remotes/origin/JS01_APAE_RELEASE_ORCADO_REALIZADO
>>>>>>> 89e66bd18fd8ea638af5bb93cc52914c3d21d025
         CurrentDate     =   37687.7326273148
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         Caption         =   "Fim:"
         Height          =   255
         Left            =   2160
         TabIndex        =   31
         Top             =   360
         Width           =   375
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Início:"
         Height          =   255
         Left            =   210
         TabIndex        =   30
         Top             =   360
         Width           =   480
      End
   End
   Begin VB.CheckBox chkComCentroCusto 
      Caption         =   "Com centro de custo"
      Height          =   255
      Left            =   120
      TabIndex        =   22
      Top             =   8400
      Width           =   1995
   End
   Begin VB.Frame Frame2 
      Height          =   75
      Left            =   60
      TabIndex        =   25
      Top             =   7680
      Width           =   6675
   End
   Begin VB.Frame fraStatus 
      Caption         =   "Status:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   780
      Left            =   2760
      TabIndex        =   3
      Top             =   60
      Width           =   4035
      Begin VB.CheckBox chkRecolher 
         Caption         =   "A Recolher"
         Height          =   255
         Left            =   1920
         TabIndex        =   5
         Top             =   360
         Value           =   1  'Checked
         Width           =   1455
      End
      Begin VB.CheckBox chkRecolhido 
         Caption         =   "Recolhido"
         Height          =   255
         Left            =   480
         TabIndex        =   4
         Top             =   360
         Value           =   1  'Checked
         Width           =   1275
      End
   End
   Begin VB.Frame FraRecolhimento 
      Caption         =   "Recolhimento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   780
      Left            =   4560
      TabIndex        =   11
      Top             =   4380
      Width           =   2230
      Begin MSComCtl2.DTPicker dtpMesAno 
         Height          =   315
         Left            =   675
         TabIndex        =   13
         Top             =   300
         Width           =   1260
         _ExtentX        =   2223
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "MM/yyyy"
         DateIsNull      =   -1  'True
<<<<<<< HEAD
         Format          =   110034947
=======
<<<<<<< HEAD
         Format          =   112394243
=======
         Format          =   122290179
>>>>>>> remotes/origin/JS01_APAE_RELEASE_ORCADO_REALIZADO
>>>>>>> 89e66bd18fd8ea638af5bb93cc52914c3d21d025
         CurrentDate     =   37460
      End
      Begin VB.Label LblMesRecolhimento 
         Alignment       =   1  'Right Justify
         Caption         =   "Mês:"
         Height          =   255
         Left            =   150
         TabIndex        =   12
         Top             =   345
         Width           =   480
      End
   End
   Begin VB.Frame FraPeriodo 
      Caption         =   "Período de Retenção"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   780
      Left            =   60
      TabIndex        =   6
      Top             =   4380
      Width           =   4350
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   840
         TabIndex        =   8
         Top             =   315
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yy"
         DateIsNull      =   -1  'True
<<<<<<< HEAD
         Format          =   110034947
=======
<<<<<<< HEAD
         Format          =   112394243
=======
         Format          =   122290179
>>>>>>> remotes/origin/JS01_APAE_RELEASE_ORCADO_REALIZADO
>>>>>>> 89e66bd18fd8ea638af5bb93cc52914c3d21d025
         CurrentDate     =   37687.732337963
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   2640
         TabIndex        =   10
         Top             =   300
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yy"
         DateIsNull      =   -1  'True
<<<<<<< HEAD
         Format          =   110034947
=======
<<<<<<< HEAD
         Format          =   112394243
=======
         Format          =   122290179
>>>>>>> remotes/origin/JS01_APAE_RELEASE_ORCADO_REALIZADO
>>>>>>> 89e66bd18fd8ea638af5bb93cc52914c3d21d025
         CurrentDate     =   37687.7326273148
      End
      Begin VB.Label LblInicio 
         Alignment       =   1  'Right Justify
         Caption         =   "Início:"
         Height          =   255
         Left            =   210
         TabIndex        =   7
         Top             =   360
         Width           =   480
      End
      Begin VB.Label LblFim 
         Alignment       =   2  'Center
         Caption         =   "Fim:"
         Height          =   255
         Left            =   2160
         TabIndex        =   9
         Top             =   360
         Width           =   375
      End
   End
   Begin VB.Frame FraTipoMovimentacao 
      Caption         =   "Tipo:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   780
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   2625
      Begin VB.OptionButton OptEntrada 
         Caption         =   "A Receber"
         Height          =   200
         Left            =   195
         TabIndex        =   1
         Top             =   390
         Width           =   1200
      End
      Begin VB.OptionButton OptSaida 
         Caption         =   "A Pagar"
         Height          =   200
         Left            =   1485
         TabIndex        =   2
         Top             =   390
         Value           =   -1  'True
         Width           =   870
      End
   End
   Begin Threed.SSCommand CmdImprimir 
      Height          =   360
      Left            =   4080
      TabIndex        =   23
      Top             =   8400
      Width           =   1200
      _Version        =   65536
      _ExtentX        =   2117
      _ExtentY        =   635
      _StockProps     =   78
      Caption         =   "&Imprimir"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      RoundedCorners  =   0   'False
   End
   Begin Threed.SSCommand CmdCancelar 
      Height          =   360
      Left            =   5520
      TabIndex        =   24
      Top             =   8400
      Width           =   1200
      _Version        =   65536
      _ExtentX        =   2117
      _ExtentY        =   635
      _StockProps     =   78
      Caption         =   "&Cancelar"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      RoundedCorners  =   0   'False
   End
   Begin MSAdodcLib.Adodc DatFornecedor 
      Height          =   330
      Left            =   1440
      Top             =   8760
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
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
      Bindings        =   "FrmRelRetencoes.frx":0442
      Height          =   315
      Left            =   1320
      TabIndex        =   20
      Top             =   7260
      Width           =   4950
      _ExtentX        =   8731
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "focl_tx_fantasia"
      BoundColumn     =   "focl_cd_forncli"
      Text            =   "CboFornecedor"
   End
   Begin MSAdodcLib.Adodc DatRetencao 
      Height          =   330
      Left            =   2100
      Top             =   6000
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
   Begin MSDataListLib.DataCombo CboRetencao 
      Bindings        =   "FrmRelRetencoes.frx":045E
      DataSource      =   "DatRetencao"
      Height          =   315
      Left            =   1320
      TabIndex        =   15
      Top             =   6855
      Width           =   2715
      _ExtentX        =   4789
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "DescricaoCombo"
      BoundColumn     =   "desc_cd_Desconto"
      Text            =   "CboRetencao"
   End
   Begin Threed.SSCommand CmdLimparRetencao 
      Height          =   315
      Left            =   4080
      TabIndex        =   16
      Top             =   6840
      Width           =   375
      _Version        =   65536
      _ExtentX        =   661
      _ExtentY        =   556
      _StockProps     =   78
      MouseIcon       =   "FrmRelRetencoes.frx":0478
      Picture         =   "FrmRelRetencoes.frx":08CA
   End
   Begin Threed.SSCommand CmdLimparForn 
      Height          =   315
      Left            =   6360
      TabIndex        =   21
      Top             =   7260
      Width           =   375
      _Version        =   65536
      _ExtentX        =   661
      _ExtentY        =   556
      _StockProps     =   78
      MouseIcon       =   "FrmRelRetencoes.frx":09DC
      Picture         =   "FrmRelRetencoes.frx":0E2E
   End
   Begin MSMask.MaskEdBox MskNumdocumento 
      Height          =   315
      Left            =   5640
      TabIndex        =   18
      Top             =   6855
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   10
      PromptChar      =   " "
   End
   Begin MSAdodcLib.Adodc DatIdentificador 
      Height          =   330
      Left            =   120
      Top             =   8760
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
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
   Begin MSDataListLib.DataCombo CboIdentificador 
      Bindings        =   "FrmRelRetencoes.frx":0F40
      Height          =   315
      Left            =   1320
      TabIndex        =   26
      Top             =   7920
      Width           =   4950
      _ExtentX        =   8731
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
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
      Left            =   6360
      TabIndex        =   28
      Top             =   7920
      Width           =   360
      _Version        =   65536
      _ExtentX        =   635
      _ExtentY        =   556
      _StockProps     =   78
      MouseIcon       =   "FrmRelRetencoes.frx":0F5F
      Picture         =   "FrmRelRetencoes.frx":13B1
   End
   Begin VB.Label Label8 
      Caption         =   "Código Retenção PIS/COFINS/CSLL"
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
      Left            =   2760
      TabIndex        =   49
      Top             =   3480
      Width           =   3495
   End
   Begin VB.Label Label6 
      Caption         =   "Código Retenção IRRF"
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
      TabIndex        =   48
      Top             =   3480
      Width           =   2055
   End
   Begin VB.Label Label1 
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
      Left            =   0
      TabIndex        =   27
      Top             =   7980
      Width           =   1185
   End
   Begin VB.Label LblDarf 
      Alignment       =   1  'Right Justify
      Caption         =   "Documento:"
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
      Left            =   4440
      TabIndex        =   17
      Top             =   6900
      Width           =   1140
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
      Height          =   225
      Left            =   105
      TabIndex        =   14
      Top             =   6900
      Width           =   990
   End
   Begin VB.Label LblNomeFantasia 
      Alignment       =   1  'Right Justify
      Caption         =   "Fornecedor:"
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
      Left            =   60
      TabIndex        =   19
      Top             =   7290
      Width           =   1050
   End
End
Attribute VB_Name = "FrmRelRetencoes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XLT_FILTROEMPRESA As String

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
  Dim XTipo As String
  Dim FiltroPeriodo As String, FiltroFornCli As String, FiltroEspecie As String, _
  FiltroDarf As String, XLT_FILTROSTATUS As String
  Dim FiltroRecolhimento As String
  Dim FiltroIdentificador As String
  Dim XLT_CAMPOSCONSULTA As String 'Variavel utilizada para definir os campos da consulta quando o usuário não selecionar a opção de impressão "Por centro de custo". 'Larissa - 04/06/2008
  Dim XLT_EMPRESASSELECIONADAS As String
  Dim XLT_Retencoes As String
  Dim XLT_Codigo_RetencoesIRRF As String
  Dim XLT_Codigo_RetencoesPIS As String
  Dim XLO_REGISTRO As ADODB.Recordset
  Dim XLT_SQL As String
  Dim PCEmpresaCNO As String
  
  FrmRelRetencoes.MousePointer = vbHourglass
  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""
  
  'Período de retenção da nota
  If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINRelRetencoes.dtentrada >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & _
                " AND ConsFINRelRetencoes.dtentrada <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período Retenção: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
  ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "ConsFINRelRetencoes.dtentrada >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período Retenção: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
  ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "ConsFINRelRetencoes.dtentrada <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período Retenção: Até " & Format$(dtpFim.Value, "dd/mm/yy")
  ElseIf IsNull(dtpInicioEmissao.Value) And IsNull(dtpFimEmissao.Value) And IsNull(dtpInicioPagamento.Value) And IsNull(dtpFimPagamento.Value) Then
    FiltroPeriodo = "Período Retenção: Geral"
  End If
  
  'Período de emissão da nota
  If (Not IsNull(dtpInicioEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINRelRetencoes.dtemissao >= " & FunNuloData(dtpInicioEmissao.Value, NomeSgbd) & "" & _
                " AND ConsFINRelRetencoes.dtemissao <= " & FunNuloData(dtpFimEmissao.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período Emissão: " & Format$(dtpInicioEmissao.Value, "dd/mm/yy") & " a " & Format$(dtpFimEmissao.Value, "dd/mm/yy")
  ElseIf (Not IsNull(dtpInicioEmissao.Value)) And (IsNull(dtpFimEmissao.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "ConsFINRelRetencoes.dtemissao >= " & FunNuloData(dtpInicioEmissao.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período Emissão: A partir de " & Format$(dtpInicioEmissao.Value, "dd/mm/yy")
  ElseIf (IsNull(dtpInicioEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "ConsFINRelRetencoes.dtemissao <= " & FunNuloData(dtpFimEmissao.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período Emissão: Até " & Format$(dtpFimEmissao.Value, "dd/mm/yy")
  ElseIf IsNull(dtpInicioPagamento.Value) And IsNull(dtpFimPagamento.Value) And IsNull(dtpInicio.Value) And IsNull(dtpFim.Value) Then
    FiltroPeriodo = "Período Emissão: Geral"
  End If
  
  
  'Período de pag.
  If (Not IsNull(dtpInicioPagamento.Value)) And (Not IsNull(dtpFimPagamento.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINRelRetencoes.dupl_dt_pagrec >= " & FunNuloData(dtpInicioPagamento.Value, NomeSgbd) & "" & _
                " AND ConsFINRelRetencoes.dupl_dt_pagrec <= " & FunNuloData(dtpFimPagamento.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período Pag./Rec.: " & Format$(dtpInicioPagamento.Value, "dd/mm/yy") & " a " & Format$(dtpFimPagamento.Value, "dd/mm/yy")
  ElseIf (Not IsNull(dtpInicioPagamento.Value)) And (IsNull(dtpFimPagamento.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "ConsFINRelRetencoes.dupl_dt_pagrec >= " & FunNuloData(dtpInicioPagamento.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período Pag./Rec.: A partir de " & Format$(dtpInicioPagamento.Value, "dd/mm/yy")
  ElseIf (IsNull(dtpInicioPagamento.Value)) And (Not IsNull(dtpFimPagamento.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "ConsFINRelRetencoes.dupl_dt_pagrec <= " & FunNuloData(dtpFimPagamento.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período Pag./Rec.: Até " & Format$(dtpFimPagamento.Value, "dd/mm/yy")
  ElseIf IsNull(dtpInicioEmissao.Value) And IsNull(dtpFimEmissao.Value) And IsNull(dtpInicio.Value) And IsNull(dtpFim.Value) Then
    FiltroPeriodo = "Período Pag.Rec.: Geral"
  End If
            
  'Tipo
  If OptSaida.Value = True Then
    XTipo = "S" 'Saida
  Else
    XTipo = "E" 'Entrada
  End If
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & " (ConsFINRelRetencoes.nofi_tx_tipomov) LIKE '" & XTipo & "' "
  XGT_CONJUNCAO = " AND "
    
    
    
    If Trim$(CboIdentificador.Text) <> "" Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "  iden_cd_projeto = " & CboIdentificador.BoundText & " "
        XGT_CONJUNCAO = " AND "
        
        FiltroIdentificador = "Identificador: " & Trim$(CboIdentificador.Text)
    Else
        FiltroIdentificador = "Identificador: Geral"
    End If
    
  'Status
  If fraStatus.Enabled Then
    If (chkRecolhido.Value = 1) And (chkRecolher.Value <> 1) Then
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "deen_dt_Recolhimento IS NOT NULL"
      XGT_CONJUNCAO = " AND "
      XLT_FILTROSTATUS = "Status: Impostos recolhidos"
    ElseIf (chkRecolhido.Value <> 1) And (chkRecolher.Value = 1) Then
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "deen_dt_Recolhimento IS NULL"
      XGT_CONJUNCAO = " AND "
      XLT_FILTROSTATUS = "Status: Impostos a recolher"
    Else
      XLT_FILTROSTATUS = "Status: Todos os impostos"
    End If
  End If
    
  'Fornecedor
  If Trim$(CboFornecedor.Text) <> "" Then
    XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINRelRetencoes.focl_cd_forncli = '" & CboFornecedor.BoundText & "'"
    If DatFornecedor.Recordset.Fields("focl_tx_classe") = "F" Then
        FiltroFornCli = "Fornecedor: " & Trim$(CboFornecedor.Text)
    Else
        FiltroFornCli = "Cliente: " & Trim$(CboFornecedor.Text)
    End If
    XGT_CONJUNCAO = " AND "
  Else
    If DatFornecedor.Recordset.Fields("focl_tx_classe") = "F" Then
        FiltroFornCli = "Fornecedor: Geral"
    Else
        FiltroFornCli = "Cliente: Geral"
    End If
  End If
        
  'Prev. Recolhimento
  If Not IsNull(dtpMesAno.Value) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "month(ConsFINRelRetencoes.deen_dt_PrevRecolhimento) = '" & Month(dtpMesAno.Value) & "'" & _
        " AND year(ConsFINRelRetencoes.deen_dt_PrevRecolhimento) = '" & Year(dtpMesAno.Value) & "'"
    XGT_CONJUNCAO = " AND "
    FiltroRecolhimento = "Prev. Recolhimento: " & Month(dtpMesAno.Value) & "/" & Year(dtpMesAno.Value)
  Else
    FiltroRecolhimento = "Prev. Recolhimento: Geral"
  End If
        
  'Espécie
  If Trim$(CboRetencao.Text) <> "" Then
    XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINRelRetencoes.desc_cd_desconto = '" & CboRetencao.BoundText & "'"
    XGT_CONJUNCAO = " AND "
    If DatRetencao.Recordset.Fields("desc_tx_classe") = "D" Then
        FiltroEspecie = "Desconto: " & Trim$(CboRetencao.Text)
    Else
        FiltroEspecie = "Imposto: " & Trim$(CboRetencao.Text)
    End If
  Else
    If Not DatRetencao.Recordset.EOF Then
      If DatRetencao.Recordset.Fields("desc_tx_classe") = "D" Then
          FiltroEspecie = "Desconto: Geral"
      Else
          FiltroEspecie = "Imposto: Geral"
      End If
    End If
  End If
  
  If Trim$(MskNumdocumento.Text) <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINRelRetencoes.deen_nr_DarfDam = '" & Right(MskNumdocumento.Text, 7) & "'"
    XGT_CONJUNCAO = " AND "
    FiltroDarf = "Documento: " & Trim$(MskNumdocumento.Text)
  Else
    FiltroDarf = "Documento: Geral"
  End If
    
    'Base Retenções
    XLT_Retencoes = "("
    If ChkIrrf.Value = Checked Then
        XLT_Retencoes = XLT_Retencoes & PreencheBaseFiltro(XLT_Retencoes, "2")
    End If
    If ChkInss.Value = Checked Then
        XLT_Retencoes = XLT_Retencoes & PreencheBaseFiltro(XLT_Retencoes, "3")
    End If
    If ChkPIS.Value = Checked Then
        XLT_Retencoes = XLT_Retencoes & PreencheBaseFiltro(XLT_Retencoes, "4")
    End If
    If ChkCofins.Value = Checked Then
        XLT_Retencoes = XLT_Retencoes & PreencheBaseFiltro(XLT_Retencoes, "5")
    End If
    If ChkCSLL.Value = Checked Then
        XLT_Retencoes = XLT_Retencoes & PreencheBaseFiltro(XLT_Retencoes, "6")
    End If
    XLT_Retencoes = XLT_Retencoes & ")"
    If Len(XLT_Retencoes) > 2 Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINRelRetencoes.desc_tx_tipobase IN " & XLT_Retencoes & ""
        XGT_CONJUNCAO = " AND "
    End If
    
    'Codigo Das Retenções
    If Trim$(txtCodigoIRRF.Text) <> "" Then
        XLT_Codigo_RetencoesIRRF = "(" & Trim$(txtCodigoIRRF.Text) & ")"
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "((ConsFINRelRetencoes.desc_nr_atividade_IRRF IN " & XLT_Codigo_RetencoesIRRF & ") OR (ConsFINRelRetencoes.desc_nr_atividade_IRRF IS NULL))"
        XGT_CONJUNCAO = " AND "
    End If
    If Trim$(txtCodigoPIS.Text) <> "" Then
        XLT_Codigo_RetencoesPIS = "(" & Trim$(txtCodigoPIS.Text) & ")"
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "((ConsFINRelRetencoes.desc_nr_atividade_PIS_COFINS_CSLL IN " & XLT_Codigo_RetencoesPIS & ") OR (ConsFINRelRetencoes.desc_nr_atividade_PIS_COFINS_CSLL IS NULL))"
        XGT_CONJUNCAO = " AND "
    End If
    
    XLT_SQL = "SELECT isnull(empr_tx_codigoCNO,'') as empr_tx_codigoCNO FROM empresas WHERE empr_cd_empresa = " & CStr(PCodEmpresa)
    SubQOpenRecordset XLO_REGISTRO, XLT_SQL, Estatico
<<<<<<< HEAD
    If XLO_REGISTRO!empr_tx_codigoCNO <> "" Then
=======
    If (Not (IsNull(XLO_REGISTRO!empr_tx_codigoCNO))) Then
>>>>>>> remotes/origin/JS01_APAE_RELEASE_ORCADO_REALIZADO
        PCEmpresaCNO = XLO_REGISTRO!empr_tx_codigoCNO
    End If
    
    
  '----------Alteração: 02/09/2016 - Filipe Roger----------
  XLT_EMPRESASSELECIONADAS = BuscaEmpresasSelecionadas
  
  If XGT_SELECAO <> "" Then
     XGT_SELECAO = XGT_SELECAO + " AND empr_cd_empresa IN (" & XLT_EMPRESASSELECIONADAS & ")"
  Else
     XGT_SELECAO = " empr_cd_empresa IN (" & XLT_EMPRESASSELECIONADAS & ")"
  End If
  '--------------------------------------------------------
  'Para evitar que notas canceladas entrem no relatório
  XGT_SELECAO = XGT_SELECAO & " AND (nofi_tx_status = 'P' or nofi_tx_status = 'C' or nofi_tx_status = 'R')"
        
 'Início - Larissa Moura 04/06/2008
  
  'Abre os recordsets e verifica se eles possuem dados
  If chkComCentroCusto.Value <> 1 Then
    'Exibe os impostos de forma agrupada, ignorando a distribuição da nota.
'    XLT_CAMPOSCONSULTA = "nofi_nr_documento, nofi_vl_valor, focl_tx_RazaoSocial, focl_tx_Tipo, " & _
'                        "focl_tx_classe, focl_nr_pis, focl_nr_nit, DtEntrada, dupl_tx_docPagRec, " & _
'                        "deen_vl_valor, deen_dt_PrevRecolhimento, deen_dt_Recolhimento, deen_nr_DarfDam," & _
'                        "cere_tx_Descricao"
                        
    If OptSaida.Value = True Then
    
        XLT_CAMPOSCONSULTA = "desc_tx_descricao, nofi_nr_documento, nofi_vl_valor, focl_tx_RazaoSocial, focl_tx_Tipo, " & _
                        "focl_tx_classe, focl_nr_pis, focl_nr_nit, DtEntrada, " & _
                        "deen_vl_valor, deen_dt_PrevRecolhimento, deen_dt_Recolhimento, deen_nr_DarfDam"
    
        Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT " & XLT_CAMPOSCONSULTA & " FROM ConsFINRelRetencoes WHERE " & XGT_SELECAO & " GROUP BY " & XLT_CAMPOSCONSULTA)
        
    Else
        
        XLT_CAMPOSCONSULTA = "desc_tx_descricao, nofi_nr_documento, nofi_vl_valor, focl_tx_RazaoSocial, focl_tx_Tipo, " & _
                    "focl_tx_classe, focl_nr_pis, focl_nr_nit, DtEntrada, DtEmissao, " & _
                    "deen_vl_valor, deen_dt_PrevRecolhimento, deen_dt_Recolhimento, deen_nr_DarfDam," & _
                    "cere_tx_Descricao"

        Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT " & XLT_CAMPOSCONSULTA & " FROM ConsFINRelRetencoes WHERE " & XGT_SELECAO & " GROUP BY " & XLT_CAMPOSCONSULTA)
        
    End If
    
  'Else 'Exibe retenções com os centros de custo onde a nota foi distribuida (isso faz com que o imposto se repita no relatório)
   ' Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelRetencoes WHERE " & XGT_SELECAO)
  'End If
 'Fim - Larissa Moura 04/06/2008
  
  ElseIf chkComCentroCusto.Value = 1 Then
    'Exibe os impostos de forma agrupada, ignorando a distribuição da nota.
    XLT_CAMPOSCONSULTA = "desc_tx_descricao, nofi_nr_documento, nofi_vl_valor, focl_tx_RazaoSocial, focl_tx_Tipo, " & _
                        "focl_tx_classe, focl_nr_pis, focl_nr_nit, DtEntrada, " & _
                        "deen_vl_valor, deen_dt_PrevRecolhimento, deen_dt_Recolhimento, deen_nr_DarfDam," & _
                        " cere_cd_Estruturado, cere_tx_Descricao"
    
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT " + XLT_CAMPOSCONSULTA + " FROM ConsFINRelRetencoes WHERE " & XGT_SELECAO + " GROUP BY " + XLT_CAMPOSCONSULTA)
    
'  Else 'Exibe retenções com os centros de custo onde a nota foi distribuida (isso faz com que o imposto se repita no relatório)
'      XLT_CAMPOSCONSULTA = "nofi_nr_documento, nofi_vl_valor, focl_tx_RazaoSocial, focl_tx_Tipo, " & _
'                        "focl_tx_classe, focl_nr_pis, focl_nr_nit, DtEntrada, dupl_tx_docPagRec, " & _
'                        "deen_vl_valor, deen_dt_PrevRecolhimento, deen_dt_Recolhimento, deen_nr_DarfDam"
'
'    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT DISTINCT " & XLT_CAMPOSCONSULTA & " FROM ConsFINRelRetencoes WHERE " & XGT_SELECAO)
  End If
 'Fim - Larissa Moura 04/06/2008
   
  If XGO_RSRELATORIO.EOF Then
    MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
    FrmRelRetencoes.MousePointer = vbDefault
    Exit Sub
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Carrega o relatório
  If OptSaida.Value = True Then
    FrmVisRelatorios.Caption = "Retenções (Contas a Pagar)"
    If chkComCentroCusto.Value = 1 Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelRetencoesCPagarCC.rpt")
    Else
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelRetencoesCPagar.rpt")
    End If
    
  Else
    FrmVisRelatorios.Caption = "Retenções (Contas a Receber)"
    If chkComCentroCusto.Value = 1 Then

         Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelRetencoesCReceberCC.rpt")
    Else
         If (Not IsNull(dtpInicioEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
            'Data de emissão
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelRetencoesCReceberEmissao.rpt")
         Else
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelRetencoesCReceber.rpt")
         End If

    End If
  End If
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
            
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("FiltroPeriodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
    .GetItemByName("FiltroFornecedor").Text = Chr(34) + FiltroFornCli + Chr(34)
    .GetItemByName("FiltroEspecie").Text = Chr(34) + FiltroEspecie + Chr(34)
    .GetItemByName("FiltroStatus").Text = Chr(34) + XLT_FILTROSTATUS + Chr(34)
    .GetItemByName("FiltroIdentificador").Text = Chr(34) + FiltroIdentificador + Chr(34)
    .GetItemByName("CodEmpresa").Text = Chr(34) + CStr(PCodEmpresa) + Chr(34)
    'Alteração: 23/09/2021 - Felipe Andrade - Incluído filtro por empresa, visto que somente Costa Andrade utiliza FiltroCNO no relatório (até o momento)
    If UCase(PCliente) = "COSTA ANDRADE" Then
        .GetItemByName("FiltroCNO").Text = Chr(34) + "CNO: " + CStr(PCEmpresaCNO) + Chr(34)
    End If
    '--------------------------------------------------------
    '----------Alteração: 02/09/2016 - Filipe Roger----------
    .GetItemByName("FiltroEmpresa").Text = Chr(34) & "Empresas: " & XLT_FILTROEMPRESA & Chr(34)
    '--------------------------------------------------------
    If OptSaida.Value = True Then
        .GetItemByName("FiltroDarf").Text = Chr(34) + FiltroDarf + Chr(34)
        .GetItemByName("FiltroRecolhimento").Text = Chr(34) + FiltroRecolhimento + Chr(34)
    End If
  End With
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
  FrmRelRetencoes.MousePointer = vbDefault
End Sub

Private Sub CmdLimparForn_Click()
    CboFornecedor.Text = ""
End Sub


Private Sub CmdLimparIdentif_Click()
    CboIdentificador.Text = ""
End Sub

Private Sub CmdLimparRetencao_Click()
    CboRetencao.Text = ""
End Sub


Private Sub dtpInicio_LostFocus()
    dtpMesAno.Value = DateAdd("m", 1, dtpInicio.Value)
End Sub


Private Sub Form_Activate()
     Set Formulario = FrmRelRetencoes
     
     subConectarControleDadosNV DatIdentificador, "SELECT * FROM Identificadores ORDER BY iden_tx_descricao", Estatico
     
     If (XGT_MESTRABALHO <> "00:00:00") Then
      dtpInicio.CheckBox = True
      dtpFim.CheckBox = True
      
      dtpInicio.Value = XGT_MESTRABALHO
      dtpFim.Value = DateAdd("d", -1, DateAdd("m", 1, XGT_MESTRABALHO))
      
    End If
End Sub

Private Sub Form_Load()
    subManutencaoJanelasAtivas "I", "FrmRelRetencoes"
    subConectarControleDados DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'F' ORDER BY focl_tx_fantasia ", Estatico
    subConectarControleDados DatRetencao, "SELECT * FROM DescontosImpostos WHERE desc_tx_classe = 'D' ORDER BY desc_tx_Descricao ", Estatico
    
    '----------Alteração: 02/09/2016 - Filipe Roger----------
    '    If XGT_ORDEMDESCONTO = "C" Then
    '        'Ordernar por código reduzido
    '        Sql = "SELECT (CASE WHEN plco_cd_CodReduzido IS NULL THEN desc_tx_descricao " & _
    '                " ELSE plco_cd_CodReduzido + ' - ' + desc_tx_descricao END) " & _
    '                " AS DescricaoCombo, * FROM ConsFINPlCDescImp " & _
    '                " WHERE desc_tx_classe = 'D' and (empr_cd_empresa= " & PCodEmpresa & " or (empr_cd_empresa is null)) AND NOT plco_cd_CodReduzido IS NULL ORDER BY plco_cd_CodReduzido"
    '    Else
    '        'Ordenar por Descrição
    '        Sql = "SELECT (CASE WHEN plco_cd_CodReduzido IS NULL THEN desc_tx_descricao " & _
    '                " ELSE desc_tx_descricao + ' (' + plco_cd_CodReduzido + ')' END) " & _
    '                " AS DescricaoCombo, * FROM ConsFINPlCDescImp " & _
    '                " WHERE desc_tx_classe = 'D' and (empr_cd_empresa= " & PCodEmpresa & " or (empr_cd_empresa is null)) ORDER BY desc_tx_descricao"
    '    End If
    '    subConectarControleDadosNV DatRetencao, Sql, "Estatico"
        
        CarregaListaEmpresas
        CarregaFiltros (PCodEmpresa)
    '--------------------------------------------------------
End Sub

Private Sub OptEntrada_Click()
  subConectarControleDados DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'C' ORDER BY focl_tx_fantasia ", Estatico
  subConectarControleDados DatRetencao, "SELECT * FROM DescontosImpostos WHERE desc_tx_classe = 'I' ORDER BY desc_tx_Descricao ", Estatico
  
  Sql = "SELECT (CASE WHEN plco_cd_CodReduzido IS NULL THEN desc_tx_descricao " & _
                " ELSE desc_tx_descricao + ' (' + plco_cd_CodReduzido + ')' END) " & _
                " AS DescricaoCombo, * FROM ConsFINPlCDescImp " & _
                " WHERE desc_tx_classe = 'I' and (empr_cd_empresa= " & PCodEmpresa & " or (empr_cd_empresa is null)) ORDER BY desc_tx_descricao"
  
  subConectarControleDadosNV DatRetencao, Sql, "Estatico"
  
  CboRetencao.Text = ""
  LblNomeFantasia.Caption = "Cliente: "
  LblTipo.Caption = "Imposto: "
  CboFornecedor.Text = ""
  LblDarf.Enabled = False
  MskNumdocumento.Enabled = False
  MskNumdocumento.Text = ""
  fraStatus.Enabled = False
  'CboRetencao.Enabled = False
  CboIdentificador.Text = ""
End Sub

Private Sub OptSaida_Click()
    subConectarControleDados DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'F' ORDER BY focl_tx_fantasia ", Estatico
    subConectarControleDados DatRetencao, "SELECT * FROM DescontosImpostos WHERE desc_tx_classe = 'D' ORDER BY desc_tx_Descricao ", Estatico
    
      Sql = "SELECT (CASE WHEN plco_cd_CodReduzido IS NULL THEN desc_tx_descricao " & _
                " ELSE desc_tx_descricao + ' (' + plco_cd_CodReduzido + ')' END) " & _
                " AS DescricaoCombo, * FROM ConsFINPlCDescImp " & _
                " WHERE desc_tx_classe = 'D' and (empr_cd_empresa= " & PCodEmpresa & " or (empr_cd_empresa is null)) ORDER BY desc_tx_descricao"
    
    subConectarControleDadosNV DatRetencao, Sql, "Estatico"
    LblNomeFantasia.Caption = "Fornecedor: "
    LblTipo.Caption = "Desconto: "
    CboFornecedor.Text = ""
    CboRetencao.Enabled = True
    LblDarf.Enabled = True
    fraStatus.Enabled = True
    MskNumdocumento.Enabled = True
    CboIdentificador.Text = ""
    
End Sub

Private Sub lsbEmpresas_Click()

    CarregaFiltros (BuscaEmpresasSelecionadas)

End Sub

Private Sub CarregaFiltros(XLT_EMPRESAS As String)
     Dim XLI_I As Integer
     Dim XLI_COUNT As Integer

     For XLI_I = 0 To lsbEmpresas.ListCount - 1
         If lsbEmpresas.Selected(XLI_I) Then
            XLI_COUNT = XLI_COUNT + 1
         End If
     Next XLI_I

     If XLI_COUNT = 1 Then
        CboRetencao.Enabled = True
        If XGT_ORDEMDESCONTO = "C" Then
            'Ordernar por código reduzido
            Sql = "SELECT (CASE WHEN plco_cd_CodReduzido IS NULL THEN desc_tx_descricao " & _
                    " ELSE plco_cd_CodReduzido + ' - ' + desc_tx_descricao END) " & _
                    " AS DescricaoCombo, * FROM ConsFINPlCDescImp " & _
                    " WHERE desc_tx_classe = 'D' and (empr_cd_empresa IN (" & XLT_EMPRESAS & ") or (empr_cd_empresa is null)) AND NOT plco_cd_CodReduzido IS NULL ORDER BY plco_cd_CodReduzido"
        Else
            'Ordenar por Descrição
            Sql = "SELECT (CASE WHEN plco_cd_CodReduzido IS NULL THEN desc_tx_descricao " & _
                    " ELSE desc_tx_descricao + ' (' + plco_cd_CodReduzido + ')' END) " & _
                    " AS DescricaoCombo, * FROM ConsFINPlCDescImp " & _
                    " WHERE desc_tx_classe = 'D' and (empr_cd_empresa IN (" & XLT_EMPRESAS & ") or (empr_cd_empresa is null)) ORDER BY desc_tx_descricao"
        End If
        subConectarControleDadosNV DatRetencao, Sql, "Estatico"
    Else
        CboRetencao.Enabled = False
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

Public Function BuscaEmpresasSelecionadas() As String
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

    BuscaEmpresasSelecionadas = XLT_CODEMPRESAS

End Function

Private Sub ChkSelecionarEmpresas_Click()

    Dim XLI_I As Integer
    For XLI_I = 0 To lsbEmpresas.ListCount - 1
        lsbEmpresas.Selected(XLI_I) = ChkSelecionarEmpresas.Value
    Next XLI_I

    If ChkSelecionarEmpresas.Value = 1 Then
        ChkSelecionarEmpresas.Caption = "Remover seleção"
    Else
        ChkSelecionarEmpresas.Caption = "Selecionar todas"
    End If
    
    CboRetencao.Enabled = False
End Sub


Private Function PreencheBaseFiltro(Xretencoes, XBase As String) As String
    Dim XRetorno As String
    If Len(Xretencoes) = 1 Then
        XRetorno = XRetorno & XBase
    Else
        XRetorno = XRetorno & "," & XBase
    End If
    PreencheBaseFiltro = XRetorno
End Function
