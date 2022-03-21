VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form FrmTransfCusto 
   Caption         =   "Transferência de Custo"
   ClientHeight    =   5385
   ClientLeft      =   60
   ClientTop       =   1365
   ClientWidth     =   9435
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   5385
   ScaleWidth      =   9435
   Begin Threed.SSPanel SSPanel1 
      Height          =   4785
      Left            =   75
      TabIndex        =   14
      Top             =   75
      Width           =   9300
      _Version        =   65536
      _ExtentX        =   16404
      _ExtentY        =   8440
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
      Begin VB.Frame FraGeral 
         Height          =   4560
         Left            =   150
         TabIndex        =   15
         Top             =   60
         Width           =   9000
         Begin Threed.SSFrame FraBcOrigem 
            Height          =   1380
            Left            =   165
            TabIndex        =   16
            Top             =   967
            Width           =   8670
            _Version        =   65536
            _ExtentX        =   15293
            _ExtentY        =   2434
            _StockProps     =   14
            Caption         =   "Débito"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ShadowStyle     =   1
            Begin MSMask.MaskEdBox MskConta 
               Height          =   330
               Left            =   1680
               TabIndex        =   4
               Top             =   855
               Width           =   855
               _ExtentX        =   1508
               _ExtentY        =   582
               _Version        =   393216
               PromptInclude   =   0   'False
               MaxLength       =   7
               PromptChar      =   "_"
            End
            Begin MSDataListLib.DataCombo CboPlanoContas 
               Bindings        =   "FrmAvisoLancamento.frx":0000
               Height          =   330
               Left            =   2610
               TabIndex        =   5
               Top             =   855
               Width           =   5955
               _ExtentX        =   10504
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
               Left            =   1680
               TabIndex        =   2
               Top             =   375
               Width           =   855
               _ExtentX        =   1508
               _ExtentY        =   582
               _Version        =   393216
               MaxLength       =   20
               PromptChar      =   " "
            End
            Begin MSDataListLib.DataCombo CboPcr 
               Bindings        =   "FrmAvisoLancamento.frx":0017
               Height          =   330
               Left            =   2610
               TabIndex        =   3
               Top             =   375
               Width           =   5955
               _ExtentX        =   10504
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
            Begin VB.Label Label9 
               Alignment       =   1  'Right Justify
               Caption         =   "Centro Custo:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Left            =   75
               TabIndex        =   18
               Top             =   420
               Width           =   1560
            End
            Begin VB.Label Label8 
               Alignment       =   1  'Right Justify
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
               Height          =   210
               Left            =   150
               TabIndex        =   17
               Top             =   900
               Width           =   1485
            End
         End
         Begin MSAdodcLib.Adodc DatHistorico 
            Height          =   330
            Left            =   2880
            Top             =   4035
            Visible         =   0   'False
            Width           =   2340
            _ExtentX        =   4128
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
            Caption         =   "DatHistorico"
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
         Begin MSDataListLib.DataCombo CboHistorico 
            Bindings        =   "FrmAvisoLancamento.frx":002C
            Height          =   315
            Left            =   1845
            TabIndex        =   10
            Top             =   4035
            Width           =   6585
            _ExtentX        =   11615
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            ListField       =   "hist_tx_descricao"
            BoundColumn     =   "hist_cd_historico"
            Text            =   ""
         End
         Begin Threed.SSCommand CmdLimparHistorico 
            Height          =   330
            Left            =   8460
            TabIndex        =   19
            Top             =   4020
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmAvisoLancamento.frx":0047
            Picture         =   "FrmAvisoLancamento.frx":0499
         End
         Begin Threed.SSFrame FraBcDestino 
            Height          =   1395
            Left            =   165
            TabIndex        =   20
            Top             =   2475
            Width           =   8685
            _Version        =   65536
            _ExtentX        =   15319
            _ExtentY        =   2461
            _StockProps     =   14
            Caption         =   "Crédito"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ShadowStyle     =   1
            Begin MSMask.MaskEdBox MskConta3 
               Height          =   330
               Left            =   1680
               TabIndex        =   8
               Top             =   870
               Width           =   855
               _ExtentX        =   1508
               _ExtentY        =   582
               _Version        =   393216
               PromptInclude   =   0   'False
               MaxLength       =   7
               PromptChar      =   "_"
            End
            Begin MSDataListLib.DataCombo CboPlanoContas3 
               Bindings        =   "FrmAvisoLancamento.frx":05AB
               Height          =   330
               Left            =   2610
               TabIndex        =   9
               Top             =   870
               Width           =   5955
               _ExtentX        =   10504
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
            Begin MSMask.MaskEdBox MskPcr3 
               Height          =   330
               Left            =   1680
               TabIndex        =   6
               Top             =   390
               Width           =   855
               _ExtentX        =   1508
               _ExtentY        =   582
               _Version        =   393216
               MaxLength       =   20
               PromptChar      =   " "
            End
            Begin MSDataListLib.DataCombo CboPcr3 
               Bindings        =   "FrmAvisoLancamento.frx":05C3
               Height          =   330
               Left            =   2610
               TabIndex        =   7
               Top             =   390
               Width           =   5955
               _ExtentX        =   10504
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
            Begin VB.Label Label11 
               Alignment       =   1  'Right Justify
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
               Height          =   210
               Left            =   150
               TabIndex        =   22
               Top             =   915
               Width           =   1485
            End
            Begin VB.Label Label10 
               Alignment       =   1  'Right Justify
               Caption         =   "Centro Custo:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Left            =   75
               TabIndex        =   21
               Top             =   435
               Width           =   1560
            End
         End
         Begin Threed.SSFrame SSFrame1 
            Height          =   675
            Left            =   165
            TabIndex        =   23
            Top             =   165
            Width           =   8655
            _Version        =   65536
            _ExtentX        =   15266
            _ExtentY        =   1191
            _StockProps     =   14
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ShadowStyle     =   1
            Begin VB.TextBox TxtVlTransf 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   5535
               MaxLength       =   50
               TabIndex        =   1
               Top             =   225
               Width           =   1485
            End
            Begin MSComCtl2.DTPicker DtpDtTransf 
               Height          =   315
               Left            =   2670
               TabIndex        =   0
               Top             =   225
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   556
               _Version        =   393216
               DateIsNull      =   -1  'True
               Format          =   94437377
               CurrentDate     =   37460
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               Caption         =   "Data Transferência:"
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
               Left            =   825
               TabIndex        =   25
               Top             =   255
               Width           =   1770
            End
            Begin VB.Label Label3 
               Alignment       =   1  'Right Justify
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
               Height          =   225
               Left            =   4830
               TabIndex        =   24
               Top             =   255
               Width           =   675
            End
         End
         Begin VB.Label Label7 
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
            Height          =   225
            Left            =   900
            TabIndex        =   26
            Top             =   4065
            Width           =   885
         End
      End
   End
   Begin Threed.SSCommand CmdGravar 
      Height          =   330
      Left            =   2295
      TabIndex        =   11
      Top             =   4965
      Width           =   1365
      _Version        =   65536
      _ExtentX        =   2408
      _ExtentY        =   582
      _StockProps     =   78
      Caption         =   "&Gravar"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSCommand CmdDesistir 
      Height          =   330
      Left            =   5550
      TabIndex        =   13
      Top             =   4965
      Width           =   1365
      _Version        =   65536
      _ExtentX        =   2413
      _ExtentY        =   593
      _StockProps     =   78
      Caption         =   "&Sair"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSAdodcLib.Adodc DatConta 
      Height          =   345
      Left            =   7095
      Top             =   4725
      Visible         =   0   'False
      Width           =   2265
      _ExtentX        =   3995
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
   Begin MSAdodcLib.Adodc DatPCR 
      Height          =   330
      Left            =   7095
      Top             =   5070
      Visible         =   0   'False
      Width           =   2265
      _ExtentX        =   3995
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
      Caption         =   "DatPCR"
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
   Begin Threed.SSCommand CmdImpAL 
      Height          =   330
      Left            =   3915
      TabIndex        =   12
      Top             =   4965
      Visible         =   0   'False
      Width           =   1365
      _Version        =   65536
      _ExtentX        =   2408
      _ExtentY        =   582
      _StockProps     =   78
      Caption         =   "&Imprimir AL"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSAdodcLib.Adodc DatConta3 
      Height          =   345
      Left            =   0
      Top             =   4920
      Visible         =   0   'False
      Width           =   2265
      _ExtentX        =   3995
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
End
Attribute VB_Name = "FrmTransfCusto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XContaOrigem As String 'Armazena o nº da conta origem
Dim XPcrOrigem As String 'Armazena o código do Pcr do banco origem
Dim XContaDestino As String 'Armazena o nº da conta destino
Dim XPcrDestino As String 'Armazena o código do Pcr do banco destino
Dim XPcrCompl As String 'Armazena o código do Pcr do complemento

'Variáveis utilizadas na gravação do formulário
Dim Sql As String
Dim XTipoDoc As Integer
Dim XControle As Long
Dim XLL_FATURA As Long

Dim XLT_CCUSTOORIGEM As String, XLT_CCUSTODESTINO As String
Dim XLT_CONTABILORIGEM As String, XLT_CONTABILDESTINO As String

'Variável utilizada para controle de Contas associadas a CRs (CboPcr/2 e CboPlanoContas/2) - 21/03/2022 - Paulo Garcia
Dim XFT_CR As String


Function funChecarCampos() As Boolean
    funChecarCampos = True
    
    If FunObrigatorioTXT(TxtVlTransf, "O valor da transferência é obrigatório!") Then
        TxtVlTransf.SetFocus
        Exit Function
    End If
    
    If FunObrigatorioMSK(MskPcr, "O Centro de Custo (Origem) é obrigatório!") Then
        MskPcr.SetFocus
        Exit Function
    End If
    
    If FunObrigatorioMSK(Mskconta, "A Conta Contábil (Origem) é obrigatória!") Then
        Mskconta.SetFocus
        Exit Function
    End If
    
    If FunObrigatorioMSK(MskPcr3, "O Centro de Custo (Destino) é obrigatório!") Then
        MskPcr3.SetFocus
        Exit Function
    End If
    
    If FunObrigatorioMSK(MskConta3, "A Conta Contábil (Destino) é obrigatória!") Then
        MskConta3.SetFocus
        Exit Function
    End If
        
    funChecarCampos = False
End Function

Sub subImprimeAL(XLT_NUMAVISO As String, XLT_DATA As String, XLT_CCUSTOORIGEM As String, XLT_CCUSTODESTINO As String, _
                XLT_CONTABILORIGEM As String, XLT_CONTABILDESTINO As String, XLT_HISTORICO As String, XLT_VALOR As String)
  Dim ResNF As Object
  Dim NumFat As Long
  Dim ResProc As Object
  Dim XFatura As Long
  Dim Qtd As Integer, X As Integer
  Dim XDtVenc As String, Xvalor As String
  Dim Xhistorico As String, Sql As String
  Dim XLD_VALORBRUTO As Double
  Dim XLT_EXISTE As String
  Dim XLT_PARCELA As String
              
  XGT_SELECAO = "ConsFINFluxoCaixa.dupl_nr_fatura = " & NumFat & ""
  
  'Abre os recordsets e verificar se eles possuem dados
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINFluxoCaixa WHERE " & XGT_SELECAO)
  
  'Abre o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\AvisoLancamento.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  '********** Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("NUMAVISO").Text = Chr(34) + XLT_NUMAVISO + Chr(34)
    .GetItemByName("DATA").Text = Chr(34) + XLT_DATA + Chr(34)
    .GetItemByName("CCUSTOORIGEM").Text = Chr(34) + XLT_CCUSTOORIGEM + Chr(34)
    .GetItemByName("CCUSTODESTINO").Text = Chr(34) + XLT_CCUSTODESTINO + Chr(34)
    .GetItemByName("Empresa").Text = Chr(34) + PEmpresa + Chr(34)
    .GetItemByName("CONTABILORIGEM").Text = Chr(34) + XLT_CONTABILORIGEM + Chr(34)
    .GetItemByName("CONTABILDESTINO").Text = Chr(34) + XLT_CONTABILDESTINO + Chr(34)
    .GetItemByName("HISTORICO").Text = Chr(34) + XLT_HISTORICO + Chr(34)
    .GetItemByName("VALOR").Text = Chr(34) + XLT_VALOR + Chr(34)
  End With
  FrmVisRelatoriosImprimeDireto.SubVerRelatorio XGR_RELATORIO, ""
End Sub

Private Sub CboHistorico_GotFocus()
    CboHistorico.Text = "Transferência de Custos"
End Sub

Private Sub CboHistorico_KeyPress(KeyAscii As Integer)
    If Len(CboHistorico) = 100 Then
        If KeyAscii <> 8 And CboHistorico.SelLength = 0 Then
            KeyAscii = 0
            Beep
        End If
    End If
End Sub

Private Sub CboPcr_Change()

    Dim XLO_CHECAR As ADODB.Recordset
    
    If CboPcr.Text <> "" Then
        DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
        
        If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
            MsgBox "Este item do Centro de Custo não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPcr.BoundText = MskPcr.Text
            CboPcr.SetFocus
            Exit Sub
        End If
        
        MskPcr.Text = CboPcr.BoundText
        XPcrOrigem = DatPcr.Recordset.Fields("cere_cd_pcr")
        
'        'Inserido em 31/07/08 - Larissa
'        If pVinculaCrCc = True Then
'            If (DtpDtTransf) >= CDate(Data_VinculoCRCC) Then
'                subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCVinculadaCombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' and cere_cd_Pcr = " & DatPCR.Recordset.Fields("cere_cd_Pcr") & " ORDER BY plco_tx_desccontabil", Estatico
'                MskConta.Text = ""
'                CboPlanoContas.Text = ""
'            Else
'                subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
'            End If
'
'            CboPlanoContas.Enabled = True
'            CboPlanoContas3.Enabled = True
'        End If
        
        
'        ' Se informação de vinculação a nível de empresa for verdadeira
'       If pVinculaCrCc = True Then
        
            ' inserido em 07/07/10 - Patrícia
            SubQOpenRecordset XLO_CHECAR, "SELECT cere_cd_Pcr FROM CR_CC where cere_cd_pcr = " & DatPcr.Recordset.Fields("cere_cd_pcr"), Estatico
            
            If Not (XLO_CHECAR.EOF) Then
                subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' AND plco_cd_Conta IN (SELECT plco_cd_Conta FROM CR_CC WHERE cere_cd_Pcr = " & DatPcr.Recordset.Fields("cere_cd_pcr") & ") AND plco_tx_status = 'A' ORDER BY plco_tx_desccontabil", Estatico
            End If
            
            XLO_CHECAR.Close
            Set XLO_CHECAR = Nothing
                
            ' Alterado em 21/03/22 - Paulo Garcia
            ' Força a (re)carga do CboPlanoContas sempre que haja mudança na opção do centro de custo,
            ' obrigando a escolha de nova conta que esteja associada ao centro de custo escolhido.
            ' Testa se o formulário está carregado, única garantia de que a execução desta subrotina
            ' será em função da opção do usuários
            ' ----------------------------------------------------------------------------------------
            If (CboPcr.Visible = True And CboPcr.Enabled = True) Then
            
                If (XFT_CR <> DatPcr.Recordset.Fields("cere_cd_pcr")) Then
                
                    Mskconta.Text = ""
                    CboPlanoContas.Text = ""
                    CboPlanoContas.BoundText = 0
                        
                End If
                    
                XFT_CR = DatPcr.Recordset.Fields("cere_cd_pcr")
                
            End If
            
        ' End If
                          
    End If
    
End Sub

Private Sub CboPcr3_Change()

    Dim XLO_CHECAR As ADODB.Recordset
    
    If CboPcr3.Text <> "" Then
        DatPcr.Recordset.Bookmark = CboPcr3.SelectedItem
        
        If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
            MsgBox "Este item do Centro de Custo não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPcr3.BoundText = MskPcr3.Text
            CboPcr3.SetFocus
            Exit Sub
        End If
        
        MskPcr3.Text = CboPcr3.BoundText
        XPcrDestino = DatPcr.Recordset.Fields("cere_cd_pcr")
        
'        'Inserido em 31/07/08 - Larissa verifica_DataTransferencia
'        If pVinculaCrCc = True Then
'            If (DtpDtTransf) >= CDate(Data_VinculoCRCC) Then
'                subConectarControleDadosNV DatConta3, "SELECT * FROM ConsGENPCVinculadaCombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' and cere_cd_Pcr = " & DatPCR.Recordset.Fields("cere_cd_Pcr") & " ORDER BY plco_tx_desccontabil", Estatico
'                MskConta3.Text = ""
'                CboPlanoContas3.Text = ""
'            Else
'                subConectarControleDadosNV DatConta3, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
'            End If
'
'            CboPlanoContas.Enabled = True
'            CboPlanoContas3.Enabled = True
'        End If


'        ' Se informação de vinculação a nível de empresa for verdadeira
'       If pVinculaCrCc = True Then
        
            ' inserido em 07/07/10 - Patrícia
            SubQOpenRecordset XLO_CHECAR, "SELECT cere_cd_Pcr FROM CR_CC where cere_cd_pcr = " & DatPcr.Recordset.Fields("cere_cd_pcr"), Estatico
            
            If Not (XLO_CHECAR.EOF) Then
                subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' AND plco_cd_Conta IN (SELECT plco_cd_Conta FROM CR_CC WHERE cere_cd_Pcr = " & DatPcr.Recordset.Fields("cere_cd_pcr") & ") AND plco_tx_status = 'A' ORDER BY plco_tx_desccontabil", Estatico
            End If
            
            XLO_CHECAR.Close
            Set XLO_CHECAR = Nothing
                
            ' Alterado em 21/03/22 - Paulo Garcia
            ' Força a (re)carga do CboPlanoContas sempre que haja mudança na opção do centro de custo,
            ' obrigando a escolha de nova conta que esteja associada ao centro de custo escolhido.
            ' Testa se o formulário está carregado, única garantia de que a execução desta subrotina
            ' será em função da opção do usuários
            ' ----------------------------------------------------------------------------------------
            If (CboPcr3.Visible = True And CboPcr3.Enabled = True) Then
            
                If (XFT_CR <> DatPcr.Recordset.Fields("cere_cd_pcr")) Then
                
                    MskConta3.Text = ""
                    CboPlanoContas3.Text = ""
                    CboPlanoContas3.BoundText = 0
                        
                End If
                    
                XFT_CR = DatPcr.Recordset.Fields("cere_cd_pcr")
                
            End If
            
        ' End If
                          
    End If
    
End Sub

Private Sub cboPlanoContas_Change()
    If CboPlanoContas.Text <> "" Then
        DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
        If DatConta.Recordset.Fields("plco_tx_tipo") <> "A" Then
            MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPlanoContas.BoundText = Mskconta.Text  '? Não deveria permitir gravar uma conta que não é analítica
            CboPlanoContas.SetFocus
            Exit Sub
        End If
        Mskconta.Text = CboPlanoContas.BoundText
    End If
End Sub

Private Sub CboPlanoContas3_Change()
    If CboPlanoContas3.Text <> "" Then
        DatConta3.Recordset.Bookmark = CboPlanoContas3.SelectedItem
        If DatConta3.Recordset.Fields("plco_tx_tipo") <> "A" Then
            MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPlanoContas3.BoundText = MskConta3.Text
            CboPlanoContas3.SetFocus
            Exit Sub
        End If
        MskConta3.Text = CboPlanoContas3.BoundText
    End If

End Sub

Private Sub CmdDesistir_Click()
    Unload Me
End Sub

Private Sub cmdGravar_Click()

    On Error GoTo TrataErro

    If funChecarCampos Then Exit Sub

    Dim xNumFat As Long
    Dim XNumDoc As String
    Dim XMovimentacao As String
    Dim Cont As Integer
    Dim ResFormulario As Object
    Dim ResDoc As Object
    Dim XConta As String
    Dim XContaDebito As String
    Dim XContaCredito As String
    Dim XPcr As String
    Dim XPcrDebito As String
    Dim XPcrCredito As String
    Dim Xdoc As String
    Dim XLT_NUMAVISO As String
    Dim XLI_LOTE As Integer
    Dim XLO_CHECK As Object
    Dim XLT_SQL As String
    Dim XLO_PARCELA As Object       'Recordset com os dados das parcelas
    Dim XLI_CODLANC As Integer      'Código para a tabela de Lançamentos
    Dim XLI_HISTORICO As String
    Dim XLI_VALOR As Currency
    Dim XLI_DATA As Date
    Dim XFB_PROVISIONA As Boolean   'Indica se a NF deve ou não ser provisionada
    Dim XNumDupl As Integer
    Dim Vetor2 As New XArray
    Dim RESDUPL As Object
    Dim XLL_CODDUPL As Long

    If cmdGravar.Caption = "&Gravar" Then
        If (CboPcr.BoundText = CboPcr3.BoundText) And (CboPlanoContas.BoundText = CboPlanoContas3.BoundText) Then
            MsgBox "Não é possível transferir para o mesmos Centro Custo e a mesma Conta Contábil!", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
        
        If XGB_PQUALICONT Then 'Se possui o módulo de contabilidade
            If funMesFechado(DtpDtTransf.Value) <> "A" Then
                MsgBox "Não é possível realizar a Transferência nessa data, pois o mês contábil já foi fechado. " _
                    + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
                Exit Sub
            End If
        End If

        'Obter o código do tipo de documento p/ transf.
        SubQOpenRecordset ResDoc, "SELECT tido_cd_tipodoc FROM TipoDocumentos WHERE tido_tx_sigla='TRCC'", "Estatico"
        XTipoDoc = ResDoc!tido_cd_TipoDoc
        ResDoc.Close
        
        XControle = FunPegaGuardaUltimo("C") 'Gera um nº de controle que será o mesmo para todos os registros desta gravação
        Cont = 0
        XMovimentacao = "E"

        While (Cont <= 1)
            'Insere o crédito e o débito na tabela de notas fiscais/duplicatas/distribuicao

            'Abre o banco de Dados
            SubQOpenRecordset ResFormulario, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
            ResFormulario.AddNew

            'Gera novo Nº de documento e de fatura
            xNumFat = FunPegaGuardaUltimo("F")
            XNumDoc = Format(FunPegaGuardaUltimo("D"), "A000000000")

            ResFormulario!nofi_tx_serie = "U"
            ResFormulario!nofi_tx_status = "R"
            ResFormulario!tido_cd_TipoDoc = XTipoDoc
            ResFormulario!nofi_dt_entrada = Format$(DtpDtTransf.Value, "DD/MM/YY")
            ResFormulario!nofi_dt_emissao = Format$(DtpDtTransf.Value, "DD/MM/YY")
            ResFormulario!nofi_tx_historico = FunNulo(CboHistorico.Text)
            ResFormulario!nofi_vl_valor = FunNuloVal(TxtVlTransf.Text)
            ResFormulario!nofi_tx_tipomov = XMovimentacao
            ResFormulario!nofi_nr_fatura = xNumFat
            ResFormulario!nofi_nr_documento = XNumDoc
            ResFormulario!nofi_tx_distribuir = "N"
            ResFormulario!nofi_tx_tipofatura = "1"
            ResFormulario!nofi_tx_controle = XControle
            ResFormulario!empr_cd_empresa = PCodEmpresa

            ResFormulario.Update

            Chave = ResFormulario!nofi_cd_notafiscal

            ResFormulario.Close

            If Cont = 1 Then
               XMovimentacao = "D"
               DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
               XConta = DatConta.Recordset.Fields("plco_cd_conta")
               XContaDebito = DatConta.Recordset.Fields("plco_cd_conta")
               DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
               XPcr = DatPcr.Recordset.Fields("cere_cd_pcr")
               XPcrDebito = DatPcr.Recordset.Fields("cere_cd_pcr")
               XLT_NUMAVISO = xNumFat
               XLT_CCUSTOORIGEM = DatPcr.Recordset.Fields("cere_cd_estruturado") + " - " + DatPcr.Recordset.Fields("cere_tx_Descricao")
               XLT_CONTABILORIGEM = DatConta.Recordset.Fields("plco_cd_codReduzido") + " - " + DatConta.Recordset.Fields("plco_tx_DescContabil")
            Else
               XMovimentacao = "C"
               DatConta3.Recordset.Bookmark = CboPlanoContas3.SelectedItem
               XConta = DatConta3.Recordset.Fields("plco_cd_conta")
               XContaCredito = DatConta3.Recordset.Fields("plco_cd_conta")
               DatPcr.Recordset.Bookmark = CboPcr3.SelectedItem
               XPcr = DatPcr.Recordset.Fields("cere_cd_pcr")
               XPcrCredito = DatPcr.Recordset.Fields("cere_cd_pcr")
               XLT_CCUSTODESTINO = DatPcr.Recordset.Fields("cere_cd_estruturado") + " - " + DatPcr.Recordset.Fields("cere_tx_Descricao")
               XLT_CONTABILDESTINO = DatConta3.Recordset.Fields("plco_cd_codReduzido") + " - " + DatConta3.Recordset.Fields("plco_tx_DescContabil")
            End If

            'Distribuição
            Sql = "INSERT INTO Distribuicao (nofi_cd_notafiscal,plco_cd_conta,cere_cd_pcr,dist_vl_valor)" & _
                              " VALUES (" & Chave & ",'" & XConta & "','" & XPcr & "'," & FunNuloVal(FunTrataFloat(TxtVlTransf.Text)) & ")"
            Conexao.Execute Sql

            'Duplicatas
            'Alterado em 11/06/2008 - Patrícia
            Sql = "INSERT INTO Duplicatas (dupl_nr_duplicata,dupl_tx_debcred,dupl_tx_status,dupl_dt_vencimento,dupl_vl_valor," & _
                  "dupl_dt_pagrec,dupl_nr_fatura, dupl_tx_DocPagRec)" & _
                  " VALUES ('U','" & XMovimentacao & "','R'," & FunNuloData(DtpDtTransf.Value, NomeSgbd) & "," & FunNuloVal(FunTrataFloat(TxtVlTransf.Text)) & "," & FunNuloData(DtpDtTransf.Value, NomeSgbd) & "," & _
                  "" & xNumFat & ", '" & XNumDoc & "')"
            Conexao.Execute Sql

            Cont = Cont + 1
            
            
            
            '******************REGISTRA LOG DA OPERAÇÃO**************************
            ReDim XGM_MATRIZLOG(5, 2) As Variant
        
            XGM_MATRIZLOG(0, 0) = "Nº Doc" 'Número de documento da nota fiscal.
            XGM_MATRIZLOG(1, 0) = "PP" 'Número de fatura da nota fiscal.
            XGM_MATRIZLOG(2, 0) = "Movimentação"  'Informa se a nota é débito ou crédito
            XGM_MATRIZLOG(3, 0) = "Valor" 'Valor da nota fiscal.
            XGM_MATRIZLOG(4, 0) = "Historico" 'Histórico da nota fiscal
            XGM_MATRIZLOG(0, 1) = XNumDoc
            XGM_MATRIZLOG(1, 1) = xNumFat
            XGM_MATRIZLOG(2, 1) = XMovimentacao
            XGM_MATRIZLOG(3, 1) = FunNuloVal(TxtVlTransf.Text)
            XGM_MATRIZLOG(4, 1) = FunNulo(CboHistorico.Text)
            
            Call subRegistraLog("frmavisolancamento", "1", funCriaDescricaoLog(XGM_MATRIZLOG, Transferencia, TRANSFERENCIA_CUSTO))
            '*******************************************************************
            
            XMovimentacao = "S"
        Wend
        
        '***********CONTABILIDADE************
        SubQOpenRecordset ResFormulario, "SELECT dupl_cd_duplicata FROM Duplicatas WHERE dupl_nr_fatura = " & xNumFat & "", Estatico
        XLL_CODDUPL = ResFormulario!dupl_cd_Duplicata
        ResFormulario.Close
        '************************************
        
        '***********************CONTABILIDADE************************
        'Pegar o número do Lote e Lancamento para cadastrar no mesmo lote do dia
        'Origem = FN - Financeiro Nota ou FD - Financeiro Duplicata
        
        'Cássio Medeiros - 14/03/2016
        'O teste abaixo foi deslocado para o início da rotina. Deve-se testar se a contabilidade está fechada
        'antes de gravar os registros no financeiro.
        
'        If XGB_PQUALICONT Then 'Se possui o módulo de contabilidade
'            If funMesFechado(DtpDtTransf.Value) <> "A" Then
'                MsgBox "Não é possível realizar a Transferência nessa data, pois o mês contábil já foi fechado. " _
'                    + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
'                Exit Sub
'            End If
'        End If
        
        XLI_DATA = DtpDtTransf.Value
        XLI_HISTORICO = CboHistorico.Text
        XLI_VALOR = TxtVlTransf.Text
     
        XLT_SQL = "SELECT * FROM Lancamentos " & _
                    "WHERE lanc_dt_data = " & FunNuloData(XLI_DATA, NomeSgbd) & " AND " & _
                        "lanc_tx_origem LIKE 'F%' AND " & _
                        "empr_cd_empresa = " & PCodEmpresa & _
                     " ORDER BY lanc_nr_lote DESC, lanc_cd_lanc DESC"
        SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico

        If XLO_CHECK.EOF Then
           XLI_LOTE = (FunDefinirUltimoLote(DtpDtTransf.Value))
        Else
           XLI_LOTE = XLO_CHECK!lanc_nr_Lote
        End If
        XLO_CHECK.Close

        XLI_CODLANC = funDefinirCodigoLanc(XLI_DATA, XLI_LOTE)
        
        'Lançando a perna de crédito
        XLT_SQL = "INSERT INTO Lancamentos (lanc_nr_Lote, lanc_cd_Lanc, " & _
                            " lanc_dt_Data, " & _
                            " cere_cd_pcrCreditar, " & _
                            " plco_cd_Credito," & _
                            " lanc_tx_historico, lanc_vl_valor," & _
                            " empr_cd_empresa, lanc_cd_OrigemFin, lanc_tx_desccustos, lanc_tx_Origem)" & _
                  " VALUES (" & XLI_LOTE & ", " & XLI_CODLANC & "," & _
                        "" & FunNuloData(XLI_DATA, NomeSgbd) & "," & _
                        "" & FunNuloBanco(XPcrCredito) & "," & _
                        "" & FunNuloBanco(XContaCredito) & "," & _
                        "'" & FunNulo(Left(FunTrataString(XLI_HISTORICO), 60)) & "'," & FunTrataFloat(XLI_VALOR) & "," & _
                        "" & PCodEmpresa & "," & FunNuloBanco(XLL_CODDUPL) & ",'" & FunNulo(Left(FunTrataString(XLI_HISTORICO), 60)) & "', 'FD')"
        Conexao.Execute XLT_SQL
        
        
        XLI_CODLANC = funDefinirCodigoLanc(XLI_DATA, XLI_LOTE)
        
        'Lançando a perna de débito
        XLT_SQL = "INSERT INTO Lancamentos (lanc_nr_Lote, lanc_cd_Lanc, " & _
                            " lanc_dt_Data, " & _
                            " cere_cd_pcrDebitar, " & _
                            " plco_cd_Debito," & _
                            " lanc_tx_historico, lanc_vl_valor," & _
                            " empr_cd_empresa, lanc_cd_OrigemFin, lanc_tx_desccustos, lanc_tx_Origem)" & _
                  " VALUES (" & XLI_LOTE & ", " & XLI_CODLANC & "," & _
                        "" & FunNuloData(XLI_DATA, NomeSgbd) & "," & _
                        "" & FunNuloBanco(XPcrDebito) & "," & _
                        "" & FunNuloBanco(XContaDebito) & "," & _
                        "'" & FunNulo(Left(FunTrataString(XLI_HISTORICO), 60)) & "'," & FunTrataFloat(XLI_VALOR) & "," & _
                        "" & PCodEmpresa & "," & FunNuloBanco(XLL_CODDUPL) & ",'" & FunNulo(Left(FunTrataString(XLI_HISTORICO), 60)) & "', 'FD')"
        Conexao.Execute XLT_SQL

        
        subImprimeAL XLT_NUMAVISO, CStr(DtpDtTransf.Value), XLT_CCUSTOORIGEM, XLT_CCUSTODESTINO, XLT_CONTABILORIGEM, XLT_CONTABILDESTINO, CboHistorico.Text, TxtVlTransf.Text
        cmdGravar.Caption = "&Novo"
    Else
        DtpDtTransf.Value = Format$(Now, "DD/MM/YY")
        TxtVlTransf.Text = ""
        CboHistorico.Text = ""
        MskPcr.Mask = ""
        MskPcr.Text = ""
        MskPcr.Mask = pPCRmascara
        CboPcr.Text = ""
        Mskconta.Mask = ""
        Mskconta.Text = ""
        CboPlanoContas.Text = ""
        MskPcr3.Mask = ""
        MskPcr3.Text = ""
        MskPcr3.Mask = pPCRmascara
        CboPcr3.Text = ""
        MskConta3.Mask = ""
        MskConta3.Text = ""
        CboPlanoContas3.Text = ""
        DtpDtTransf.SetFocus
        cmdGravar.Caption = "&Gravar"
    End If
Exit Sub
ResumoDoErro:
    Unload Me
    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Resume ResumoDoErro
End Sub

Private Sub CmdImpAL_Click()
    subImprimeAL CStr(XLL_FATURA), CStr(DtpDtTransf.Value), _
    XLT_CCUSTOORIGEM, _
    XLT_CCUSTODESTINO, _
    XLT_CONTABILORIGEM, _
    XLT_CONTABILDESTINO, _
    CboHistorico.Text, TxtVlTransf.Text
End Sub


Private Sub CmdLimparHistorico_Click()
    CboHistorico.BoundText = 0
    CboHistorico.Text = ""
End Sub

Private Sub DtpDtTransf_LostFocus()
    If pVinculaCrCc = True Then
        If (DtpDtTransf) >= CDate(Data_VinculoCRCC) Then
            If CboPcr.Text <> "" Then
                subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCVinculadaCombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' and cere_cd_Pcr = " & DatPcr.Recordset.Fields("cere_cd_Pcr") & " ORDER BY plco_tx_desccontabil", Estatico
                Mskconta.Text = ""
                CboPlanoContas.Text = ""
            End If
            If CboPcr3.Text <> "" Then
                subConectarControleDadosNV DatConta3, "SELECT * FROM ConsGENPCVinculadaCombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' and cere_cd_Pcr = " & DatPcr.Recordset.Fields("cere_cd_Pcr") & " ORDER BY plco_tx_desccontabil", Estatico
                MskConta3.Text = ""
                CboPlanoContas3.Text = ""
            End If
        Else
            subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
            subConectarControleDadosNV DatConta3, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
        End If
        
        CboPlanoContas.Enabled = True
        CboPlanoContas3.Enabled = True
    End If
End Sub

Private Sub Form_Activate()
    Set Formulario = FrmTransfCusto
    If XFormulario = "FrmTransfCusto" Then
        DtpDtTransf.SetFocus
    End If
End Sub

Private Sub Form_Load()
    
    subManutencaoJanelasAtivas "I", "FrmTransfCusto"
    subConectarControleDadosNV DatHistorico, "SELECT * FROM Historicos ORDER BY hist_tx_descricao", Estatico
    subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
    subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
    subConectarControleDadosNV DatConta3, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
        
    If XFormulario = "TelaNotasFiscais" Or XFormulario = "TelaFatura" Or XFormulario = "TelaDuplicatas" Then
        subPreencheCampos
    ElseIf XFormulario = "FrmTransfCusto" Then
        DtpDtTransf.Value = Format$(Now, "DD/MM/YY")
        TxtVlTransf.Text = ""
        CboHistorico.Text = ""
        MskPcr.Mask = ""
        MskPcr.Text = ""
        MskPcr.Mask = pPCRmascara
        MskPcr3.Mask = ""
        MskPcr3.Text = ""
        MskPcr3.Mask = pPCRmascara
    End If
    
End Sub

Sub subPreencheCampos()
    Dim Sql As String
    Dim ResTransf As Object
    Dim Status As String
    Dim xcompl As Boolean
    Dim X As Integer

    SubQOpenRecordset ResTransf, "SELECT * FROM ConsFINTransfBancaria WHERE nofi_tx_controle ='" & XControleTransf & "'  and empr_cd_empresa = " & PCodEmpresa & "", "Estatico"
    ResTransf.MoveFirst
    
    Do While Not ResTransf.EOF
        If ResTransf!nofi_tx_tipomov = "S" Then
            'Dados de NotasFiscais
            CboHistorico.Text = FunNulo(ResTransf!nofi_tx_historico)

            'Dados de Duplicatas
            DtpDtTransf.Value = Format(ResTransf!dupl_dt_vencimento, "dd/mm/yy")

            TxtVlTransf.Text = Format$(ResTransf!dupl_vl_valor, "standard")
                        
            'Dados de Distribuicao
            MskPcr.Text = ResTransf!cere_cd_estruturado
            CboPcr.BoundText = ResTransf!cere_cd_estruturado
            Mskconta.Text = ResTransf!plco_cd_CodReduzido
            CboPlanoContas.BoundText = ResTransf!plco_cd_CodReduzido
            
            XLL_FATURA = ResTransf!dupl_nr_fatura
            XLT_CCUSTOORIGEM = DatPcr.Recordset.Fields("cere_cd_estruturado") + " - " + DatPcr.Recordset.Fields("cere_tx_Descricao")
            XLT_CONTABILORIGEM = DatConta.Recordset.Fields("plco_cd_codReduzido") + " - " + DatConta.Recordset.Fields("plco_tx_DescContabil")
        Else
            'Dados de Distribuicao
            MskPcr3.Text = ResTransf!cere_cd_estruturado
            CboPcr3.BoundText = ResTransf!cere_cd_estruturado
            MskConta3.Text = ResTransf!plco_cd_CodReduzido
            CboPlanoContas3.BoundText = ResTransf!plco_cd_CodReduzido
            XLT_CCUSTODESTINO = DatPcr.Recordset.Fields("cere_cd_estruturado") + " - " + DatPcr.Recordset.Fields("cere_tx_Descricao")
            XLT_CONTABILDESTINO = DatConta.Recordset.Fields("plco_cd_codReduzido") + " - " + DatConta.Recordset.Fields("plco_tx_DescContabil")
        End If
        ResTransf.MoveNext
    Loop
    
    ResTransf.Close
    CmdImpAL.Visible = True
    FraGeral.Enabled = False
    cmdGravar.Enabled = False
    
    'Desabilita os combos de contas contábeis p/ fazer verificação do vínculo CC x CR - Larissa 31/07/08
    If pVinculaCrCc = True Then
        CboPlanoContas.Enabled = False
        CboPlanoContas3.Enabled = False
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "FrmTransfCusto"
End Sub

Private Sub MskConta_GotFocus()
    Call subSelecionaMSK(Mskconta)
End Sub

Private Sub mskConta_LostFocus()
    If Mskconta.Text <> "" Then
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            Mskconta.Text = Format(Mskconta.Text, XGT_MSKCODREDUZIDO)
        End If
        CboPlanoContas.BoundText = Mskconta.Text
        If CboPlanoContas.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            Mskconta.SetFocus
        End If
    End If
End Sub

Private Sub MskConta3_GotFocus()
    Call subSelecionaMSK(MskConta3)
End Sub

Private Sub MskConta3_LostFocus()
    If MskConta3.Text <> "" Then
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            MskConta3.Text = Format(MskConta3.Text, XGT_MSKCODREDUZIDO)
        End If
        CboPlanoContas3.BoundText = MskConta3.Text
        If CboPlanoContas3.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            MskConta3.SetFocus
        End If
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

Private Sub MskPcr3_GotFocus()
    Call subSelecionaMSK(MskPcr3)
End Sub

Private Sub MskPcr3_LostFocus()
    MskPcr3.PromptInclude = False
    If MskPcr3.Text <> "" Then
        If Len(MskPcr3.Text) <> Len(pPCRmascara) And pPCRnivel = 1 Then
            MskPcr3.Text = funFormataCCusto(MskPcr3.Text)
        End If
        MskPcr3.Mask = pPCRmascara
        MskPcr3.PromptInclude = True
        CboPcr3.BoundText = MskPcr3.Text
        If CboPcr3.Text = "" Then
            MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            If MskPcr3.Visible = True Then MskPcr3.SetFocus
        End If
    End If
    MskPcr3.PromptInclude = True

End Sub

Private Sub TxtVlTransf_KeyPress(KeyAscii As Integer)
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub TxtVlTransf_LostFocus()
    Dim X As String
    TxtVlTransf.Text = Format$(TxtVlTransf.Text, "standard")
End Sub
