VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmImportaFolha 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Importação de Folha"
   ClientHeight    =   3720
   ClientLeft      =   3705
   ClientTop       =   3540
   ClientWidth     =   8130
   Icon            =   "FrmImportaFolha.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3720
   ScaleWidth      =   8130
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
      Height          =   600
      Left            =   45
      TabIndex        =   20
      Top             =   2610
      Width           =   8010
      Begin VB.Frame FraOpcoes 
         Height          =   420
         Left            =   90
         TabIndex        =   24
         Top             =   120
         Width           =   2580
         Begin VB.CheckBox ChkMascara 
            Caption         =   "Cód. Reduzido sem Máscara"
            Height          =   240
            Left            =   135
            TabIndex        =   25
            Top             =   135
            Width           =   2400
         End
      End
      Begin VB.Frame FraProvisao 
         Height          =   420
         Left            =   6240
         TabIndex        =   21
         Top             =   135
         Width           =   1665
         Begin VB.CheckBox ChkProvisao 
            Caption         =   "Não Provisionar"
            Height          =   240
            Left            =   120
            TabIndex        =   22
            Top             =   120
            Width           =   1515
         End
      End
      Begin VB.Frame FraCondPagto 
         Height          =   420
         Left            =   2760
         TabIndex        =   23
         Top             =   120
         Width           =   3465
         Begin VB.OptionButton OptFerias 
            Caption         =   "Férias"
            Height          =   195
            Left            =   2520
            TabIndex        =   29
            Top             =   120
            Width           =   735
         End
         Begin VB.OptionButton Opt13Salario 
            Caption         =   "13º Salário"
            Height          =   195
            Left            =   120
            TabIndex        =   28
            Top             =   120
            Width           =   1095
         End
         Begin VB.OptionButton OptPis 
            Caption         =   "Pis"
            Height          =   195
            Left            =   1200
            TabIndex        =   27
            Top             =   120
            Width           =   615
         End
         Begin VB.OptionButton OptFgts 
            Caption         =   "Fgts"
            Height          =   195
            Left            =   1800
            TabIndex        =   26
            Top             =   120
            Width           =   735
         End
      End
   End
   Begin Threed.SSPanel PanBotoes 
      Height          =   480
      Left            =   3435
      TabIndex        =   16
      Top             =   3195
      Width           =   4620
      _Version        =   65536
      _ExtentX        =   8149
      _ExtentY        =   847
      _StockProps     =   15
      BackColor       =   14215660
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin Threed.SSCommand CmdImpFuncionarios 
         Height          =   330
         Left            =   240
         TabIndex        =   18
         Top             =   75
         Width           =   2115
         _Version        =   65536
         _ExtentX        =   3731
         _ExtentY        =   582
         _StockProps     =   78
         Caption         =   "&Importa Funcionários"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   1
         Outline         =   0   'False
      End
      Begin Threed.SSCommand CmdDesistir 
         Height          =   330
         Left            =   3600
         TabIndex        =   19
         Top             =   75
         Width           =   960
         _Version        =   65536
         _ExtentX        =   1693
         _ExtentY        =   582
         _StockProps     =   78
         Caption         =   "&Desistir"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   1
         Outline         =   0   'False
      End
      Begin Threed.SSCommand CmdConfirmar 
         Height          =   330
         Left            =   2520
         TabIndex        =   17
         Top             =   75
         Width           =   960
         _Version        =   65536
         _ExtentX        =   1693
         _ExtentY        =   582
         _StockProps     =   78
         Caption         =   "&Confirmar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   1
         Outline         =   0   'False
      End
   End
   Begin VB.Frame FraEscopo 
      Height          =   1890
      Left            =   45
      TabIndex        =   10
      Top             =   720
      Width           =   8010
      Begin VB.TextBox TxtHistorico 
         Height          =   315
         Left            =   1530
         MaxLength       =   4
         TabIndex        =   4
         Top             =   645
         Width           =   450
      End
      Begin VB.TextBox TxtCCorrente 
         Height          =   330
         Left            =   1530
         MaxLength       =   4
         TabIndex        =   7
         Top             =   1455
         Width           =   450
      End
      Begin VB.TextBox TxtCodTipoDoc 
         Height          =   315
         Left            =   1530
         MaxLength       =   4
         TabIndex        =   2
         Top             =   240
         Width           =   495
      End
      Begin MSAdodcLib.Adodc DatFornecedor 
         Height          =   345
         Left            =   2805
         Top             =   1005
         Visible         =   0   'False
         Width           =   1695
         _ExtentX        =   2990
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
         Bindings        =   "FrmImportaFolha.frx":0442
         Height          =   315
         Left            =   1530
         TabIndex        =   6
         Top             =   1050
         Width           =   6405
         _ExtentX        =   11298
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "focl_tx_razaosocial"
         BoundColumn     =   "focl_cd_forncli"
         Text            =   "CboFornecedor"
      End
      Begin MSAdodcLib.Adodc DatTipoDoc 
         Height          =   330
         Left            =   3120
         Top             =   285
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
         Caption         =   "DatTipoDoc"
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
         Bindings        =   "FrmImportaFolha.frx":045E
         Height          =   315
         Left            =   2055
         TabIndex        =   3
         Top             =   240
         Width           =   5850
         _ExtentX        =   10319
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "tido_tx_descricao"
         BoundColumn     =   "tido_cd_tipodoc"
         Text            =   "CboTipoDoc"
      End
      Begin MSDataListLib.DataCombo CboCCorrente 
         Bindings        =   "FrmImportaFolha.frx":0477
         Height          =   330
         Left            =   2010
         TabIndex        =   8
         Top             =   1455
         Width           =   5925
         _ExtentX        =   10451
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
      Begin MSAdodcLib.Adodc DatContaCorrente 
         Height          =   330
         Left            =   2205
         Top             =   1545
         Visible         =   0   'False
         Width           =   1800
         _ExtentX        =   3175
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
      Begin MSAdodcLib.Adodc DatHistorico 
         Height          =   330
         Left            =   2400
         Top             =   735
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
         Bindings        =   "FrmImportaFolha.frx":0496
         Height          =   315
         Left            =   2010
         TabIndex        =   5
         Top             =   645
         Width           =   5565
         _ExtentX        =   9816
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         ListField       =   "hist_tx_descricao"
         BoundColumn     =   "hist_cd_codigo"
         Text            =   ""
      End
      Begin Threed.SSCommand CmdLimparHistorico 
         Height          =   315
         Left            =   7560
         TabIndex        =   14
         Top             =   645
         Width           =   345
         _Version        =   65536
         _ExtentX        =   609
         _ExtentY        =   556
         _StockProps     =   78
         Enabled         =   0   'False
         MouseIcon       =   "FrmImportaFolha.frx":04B1
         Picture         =   "FrmImportaFolha.frx":0903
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
         Height          =   315
         Left            =   390
         TabIndex        =   15
         Top             =   660
         Width           =   1125
      End
      Begin VB.Label LblCCorrente 
         Alignment       =   1  'Right Justify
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
         Height          =   300
         Left            =   165
         TabIndex        =   13
         Top             =   1500
         Width           =   1365
      End
      Begin VB.Label LblTipoDoc 
         Caption         =   "Tipo Documento:"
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
         Left            =   60
         TabIndex        =   12
         Top             =   270
         Width           =   1470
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
         Height          =   270
         Left            =   405
         TabIndex        =   11
         Top             =   1095
         Width           =   1125
      End
   End
   Begin VB.Frame FraTipo 
      Caption         =   "Tipo de Importação"
      Height          =   600
      Left            =   60
      TabIndex        =   9
      Top             =   120
      Width           =   3225
      Begin VB.OptionButton OptFeriasRescisoes 
         Caption         =   "Por CPF"
         Height          =   210
         Left            =   1635
         TabIndex        =   1
         Top             =   285
         Width           =   1305
      End
      Begin VB.OptionButton OptNormal 
         Caption         =   "Geral"
         Height          =   210
         Left            =   375
         TabIndex        =   0
         Top             =   285
         Value           =   -1  'True
         Width           =   975
      End
   End
   Begin MSComDlg.CommonDialog DlgAbrirFigura 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "FrmImportaFolha"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Function funImportaFolhaNormal() As Boolean
    Dim XLT_PCR             As String          'Código do Centro de Custo
    Dim XLT_CCONTABIL       As String          'Código da Conta Contábil
    Dim XLT_TEXTO           As String          'Armazena o arquivo texto
    Dim XLT_HISTORICO       As String          'Historico do Registro
    Dim XLT_DEBCRED         As String          'Indica se o registro é de débito ou crédito
    Dim XLT_SQL             As String          'Prepara Select
    Dim XLT_NUMDOC          As String          'Nº do documento
    Dim XLT_DOCPAGREC       As String          'Nº do docto de pagto.
    Dim XLT_DESCPARCELA     As String          'Indica se é um Registro de Desconto ou se uma Parcela
    Dim XLF_VALORLIQUIDO    As Currency        'Valor Líquido Total
    Dim XLF_VALORDESC       As Currency        'Valor Total dos Descontos
    Dim XLF_VALORTOTAL      As Currency        'Valor do lançamento
    Dim XLF_VALORDISTRIB    As Currency        'Valor total distribuido
    Dim XLI_POSICAO         As Integer         'Posicao no registro
    Dim XLI_CODDESC         As Integer         'Código do Desconto
    Dim XLL_FATURA          As Long            'Nº da Fatura
    Dim XLL_CODDUPL         As Long            'Código da duplicata
    Dim XLD_DATA            As Date            'Data de Pagamento
    Dim XLB_GRAVOUNF        As Boolean         'Indica se já gravou a nota
    Dim XLB_AVANCA          As Boolean         'Indica se deve ou não avançar para o próximo registro
    Dim XLO_TABAUXILIAR     As ADODB.Recordset 'Recordset para abrir os descontos
    Dim XLO_REGISTRO        As ADODB.Recordset 'Recordset para abrir as tabelas
    Dim XLT_CODRM           As String          'Código do desconto ou do provento na RM
    Dim XLF_PERCENT         As Currency
    Dim XLF_VALORBRUTO As Currency
    Dim XLT_QTDIMPORTADA    As Integer
    '*****ESPECIFICAÇÃO DO ARQUIVO*****
    '01 - 10 CENTRO DE CUSTO
    '11 - 17 CODIGO DA VERBA. PROV/DESC
    '18 - 27 CONTA CONTABIL
    '28 - 35 DATA CONTABILIZACAO
    '36 - 80 DESCRICAO DA CONTA
    '81 - 95 VALOR DA CONTA
    '96 - 96 D=DESCONTO P=PROVENTO?
    '96 - 96 D=DEBITO C=CREDITO?
    '**********************************
    
    XLB_GRAVOUNF = False
    XLB_AVANCA = True
    
    On Error GoTo TrataErro
    
    Conexao.BeginTrans
    While Not EOF(1)
        Input #1, XLT_TEXTO
        
        XLD_DATA = CDate(Mid(XLT_TEXTO, 28, 2) + "/" + Mid(XLT_TEXTO, 30, 2) + "/" + Mid(XLT_TEXTO, 32, 4))
        
        If funMesFechado(XLD_DATA) <> "F" Then
          
            XLT_PCR = funFormataCCusto(Trim(Mid(XLT_TEXTO, 1, 10)))
            XLT_CODRM = Trim(Mid(XLT_TEXTO, 11, 7))
            
            If ChkMascara.Value = 1 Then
                XLT_CCONTABIL = FunTrataZero(Trim(Mid(XLT_TEXTO, 18, 10)))
            Else
                XLT_CCONTABIL = Format(Trim(Mid(XLT_TEXTO, 18, 10)), XGT_MSKCODREDUZIDO)
            End If
            
            'XLD_DATA = CDate(Mid(XLT_TEXTO, 28, 2) + "/" + Mid(XLT_TEXTO, 30, 2) + "/" + Mid(XLT_TEXTO, 32, 4))
            XLT_HISTORICO = Trim(Mid(XLT_TEXTO, 36, 44))
            XLF_VALORLIQUIDO = Format((Mid(XLT_TEXTO, 81, 13) + "," + Mid(XLT_TEXTO, 94, 2)), "standard")
            XLT_DEBCRED = Mid(XLT_TEXTO, 96, 1)
            
            If XLT_DEBCRED = "D" Then
                XLT_DESCPARCELA = "P" 'Parcela
            Else
                XLT_DESCPARCELA = "D" 'Desconto
            End If
                    
            If Not XLB_GRAVOUNF Then
                'GRAVAR NOTA FISCAL
                XLL_FATURA = FunPegaGuardaUltimo("F") 'Cria novo número de fatura
                XLT_NUMDOC = Format(FunPegaGuardaUltimo("D"), "A000000000") 'Cria um numero de documento e coloca no formato padrão
                
                SubQOpenRecordset XLO_REGISTRO, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal = -1", Dinamico
                XLO_REGISTRO.AddNew
                               
                XLO_REGISTRO!nofi_tx_tipomov = "S" 'Tipo de movimento
                XLO_REGISTRO!nofi_tx_status = "R" 'Registra no banco, o status da nota como realizado(que pode ser: previsto, comprimissado ou realizado). Obs: o status da nota para a importação de folha deverá ser sempre = realizado (pago)
                XLO_REGISTRO!nofi_tx_serie = "U" 'Se igual a "U", então a nota só possui uma duplicata
                XLO_REGISTRO!nofi_tx_distribuir = "S" 'Se "S", então a nota será distribuida para 1 ou vários centros de custo
                XLO_REGISTRO!nofi_tx_tipofatura = "2"
                XLO_REGISTRO!nofi_nr_documento = XLT_NUMDOC
                XLO_REGISTRO!nofi_nr_fatura = XLL_FATURA
                XLO_REGISTRO!focl_cd_FornCli = CboFornecedor.BoundText ' campo obrigatório para importação
                XLO_REGISTRO!tido_cd_TipoDoc = CboTipoDoc.BoundText
                XLO_REGISTRO!nofi_tx_historico = FunNulo(CboHistorico.Text) ' campo obrigatório para importação
                XLO_REGISTRO!nofi_dt_entrada = XLD_DATA
                XLO_REGISTRO!nofi_dt_emissao = XLD_DATA
                XLO_REGISTRO!nofi_vl_valor = XLF_VALORLIQUIDO
                XLO_REGISTRO!nofi_tx_FolhaPagto = "S"
                XLO_REGISTRO!empr_cd_empresa = PCodEmpresa
                
                XLO_REGISTRO.Update
                Chave = XLO_REGISTRO!nofi_cd_notafiscal
                XLO_REGISTRO.Close
                
                'GRAVAR PARCELA
                XLT_DOCPAGREC = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
                SubQOpenRecordset XLO_REGISTRO, "SELECT * FROM Duplicatas WHERE dupl_cd_duplicata = -1", Dinamico
                XLO_REGISTRO.AddNew
    
                XLO_REGISTRO!dupl_nr_duplicata = "U"
                XLO_REGISTRO!dupl_dt_vencimento = XLD_DATA
                XLO_REGISTRO!dupl_vl_GlosaDevolucao = 0
                XLO_REGISTRO!dupl_vl_valor = XLF_VALORLIQUIDO
                XLO_REGISTRO!dupl_tx_status = "R"
                XLO_REGISTRO!dupl_tx_TipoPagRec = "4"
                XLO_REGISTRO!dupl_tx_DocPagRec = XLT_DOCPAGREC
                XLO_REGISTRO!coco_cd_codigo = CboCCorrente.BoundText 'campo obrigatório para importação
                XLO_REGISTRO!dupl_tx_debcred = "D"
                XLO_REGISTRO!dupl_nr_fatura = XLL_FATURA
                XLO_REGISTRO!dupl_dt_pagRec = XLD_DATA
    
                XLO_REGISTRO.Update
                XLL_CODDUPL = XLO_REGISTRO!dupl_cd_Duplicata
                XLO_REGISTRO.Close
                
                XLB_GRAVOUNF = True
            End If
                
            If XLT_DESCPARCELA = "P" Then 'PARCELA
                'DISTRIBUICAO
                'Obter Código do Centro de Resultado
                XLT_SQL = "SELECT cere_cd_pcr FROM CentroResultados WHERE cere_cd_estruturado = '" & XLT_PCR & "' and empr_cd_empresa = " & PCodEmpresa & ""
                SubQOpenRecordset XLO_TABAUXILIAR, XLT_SQL, Estatico
                If Not XLO_TABAUXILIAR.EOF Then
                    XLT_PCR = XLO_TABAUXILIAR!cere_cd_Pcr
                Else
                    XLT_PCR = ""
                End If
                XLO_TABAUXILIAR.Close
                
                'Obter Código da Conta Contábil
                XLT_SQL = "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido = " & XLT_CCONTABIL & " and empr_cd_empresa = " & PCodEmpresa & ""
                SubQOpenRecordset XLO_TABAUXILIAR, XLT_SQL, Estatico
                If Not XLO_TABAUXILIAR.EOF Then
                    XLT_CCONTABIL = XLO_TABAUXILIAR!plco_cd_conta
                Else
                    XLT_CCONTABIL = ""
                End If
                XLO_TABAUXILIAR.Close
                                        
                'DISTRIBUIÇÃO
                SubQOpenRecordset XLO_REGISTRO, "SELECT * FROM Distribuicao WHERE nofi_cd_notafiscal = " & Chave & " AND cere_cd_pcr = '" & XLT_PCR & "' AND plco_cd_conta = '" & XLT_CCONTABIL & "'", Dinamico
                If Not XLO_REGISTRO.EOF Then
                    XLO_REGISTRO!dist_vl_valor = XLO_REGISTRO!dist_vl_valor + XLF_VALORLIQUIDO
                    XLO_REGISTRO.Update
                Else
                    XLT_SQL = "INSERT INTO Distribuicao(cere_cd_pcr,plco_cd_conta," & _
                                "dist_vl_valor,dist_vl_GlosaDevolucao,nofi_cd_notafiscal)" & _
                            " VALUES ('" & XLT_PCR & "','" & XLT_CCONTABIL & "'," & _
                                "" & FunTrataFloat(XLF_VALORLIQUIDO) & ",0," & Chave & ")"
                    Conexao.Execute XLT_SQL
                End If
                    
               
                XLO_REGISTRO.Close
                            
                'Totaliza os proventos
                XLF_VALORTOTAL = XLF_VALORTOTAL + XLF_VALORLIQUIDO
            Else 'DESCONTO
                'Obter código do desconto
                XLT_SQL = "SELECT plcDescontosImpostos.*, plco_cd_codreduzido " & _
                            " FROM DescontosImpostos, plcDescontosImpostos, planocontas " & _
                            " WHERE DescontosImpostos.desc_cd_desconto = plcDescontosImpostos.desc_cd_desconto " & _
                            " AND plcDescontosImpostos.plco_cd_conta = planocontas.plco_cd_conta AND convert(int, plco_cd_codreduzido) = " & XLT_CCONTABIL & " and plcDescontosImpostos.empr_cd_empresa = " & PCodEmpresa & " AND desc_cd_CodRM = '" & XLT_CODRM & "'"
    
                SubQOpenRecordset XLO_TABAUXILIAR, XLT_SQL, Estatico
                XLI_CODDESC = 0
                If Not XLO_TABAUXILIAR.EOF Then
                    XLI_CODDESC = XLO_TABAUXILIAR!desc_cd_desconto
                Else
                    MsgBox "Não existe Desconto com o código '" & XLT_CODRM & "' do sistema RM e conta contábil " & XLT_CCONTABIL, vbCritical, "Atenção"
                End If
                XLO_TABAUXILIAR.Close
            
                XLT_SQL = "INSERT INTO DescontosNF (deen_dt_prevrecolhimento,deen_vl_valor," & _
                                "desc_cd_desconto, deen_nr_fatura) " & _
                            "VALUES (" & FunNuloData(XLD_DATA, NomeSgbd) & ", " & FunTrataFloat(XLF_VALORLIQUIDO) & ", " & _
                                "" & XLI_CODDESC & "," & XLL_FATURA & ")"
    
                Conexao.Execute XLT_SQL
                
                'Totaliza os Descontos
                XLF_VALORDESC = XLF_VALORDESC + XLF_VALORLIQUIDO
            End If
        
            XLT_QTDIMPORTADA = XLT_QTDIMPORTADA + 1
        
        End If
        
    Wend
            
    If XLT_QTDIMPORTADA > 0 Then
        'Atualizar os valores da Distribuição com base no valor bruto
        XLF_VALORTOTAL = (((XLF_VALORTOTAL * 100) \ 1) / 100)
        XLF_VALORLIQUIDO = XLF_VALORTOTAL - XLF_VALORDESC
            
        'Atualizar o valor Total da Duplicata
        Conexao.Execute "UPDATE Duplicatas SET dupl_vl_valor = " & FunTrataFloat(XLF_VALORLIQUIDO) & " " & _
                            " WHERE dupl_cd_duplicata = " & XLL_CODDUPL & ""
                            
        'Atualizar o valor Total da NotaFiscal
        Conexao.Execute "UPDATE NotasFiscais SET nofi_vl_valor = " & FunTrataFloat(XLF_VALORTOTAL) & " " & _
                            " WHERE nofi_cd_notafiscal = " & Chave & ""
                            
        If XGT_TIPOEXPORTACAO = "PC" Then
            SubProvisao XLL_FATURA, XLD_DATA
        End If
        
        SubContabilizarParcela XLL_CODDUPL, XLD_DATA, False, False
        
        Conexao.CommitTrans
        funImportaFolhaNormal = True
        
        '******************REGISTRA LOG DA OPERAÇÃO**************************
        'Log do cadastro da nota fiscal
        ReDim XGM_MATRIZLOG(9, 2) As Variant
        
        XGM_MATRIZLOG(0, 0) = "Nº DOC"
        XGM_MATRIZLOG(1, 0) = "NUM FATURA"
        XGM_MATRIZLOG(2, 0) = "SERIE"
        XGM_MATRIZLOG(3, 0) = "VALOR"
        XGM_MATRIZLOG(4, 0) = "STATUS"
        XGM_MATRIZLOG(5, 0) = "FORNECEDOR"
        XGM_MATRIZLOG(6, 0) = "DATA COMPETENCIA"
        XGM_MATRIZLOG(7, 0) = "DATA EMISSÃO"
        XGM_MATRIZLOG(8, 0) = "HISTORICO"
        XGM_MATRIZLOG(0, 1) = XLT_NUMDOC
        XGM_MATRIZLOG(1, 1) = XLL_FATURA
        XGM_MATRIZLOG(2, 1) = "U"
        XGM_MATRIZLOG(3, 1) = FunTrataFloat(XLF_VALORTOTAL)
        XGM_MATRIZLOG(4, 1) = "Realizado"
        XGM_MATRIZLOG(5, 1) = CboFornecedor.Text
        XGM_MATRIZLOG(6, 1) = XLD_DATA
        XGM_MATRIZLOG(7, 1) = XLD_DATA
        XGM_MATRIZLOG(8, 1) = FunNulo(CboHistorico.Text)
        
        Call subRegistraLog("TelaImportacaoFolha", "2", funCriaDescricaoLog(XGM_MATRIZLOG, IMPORTAR_FOLHA_NORMAL, IMPORTACAO_FOLHA))
            
        'Log do cadastro da duplicata
        ReDim XGM_MATRIZLOG(9, 2) As Variant
        
        XGM_MATRIZLOG(0, 0) = "NUM FATURA"
        XGM_MATRIZLOG(1, 0) = "SERIE"
        XGM_MATRIZLOG(2, 0) = "VALOR"
        XGM_MATRIZLOG(3, 0) = "STATUS"
        XGM_MATRIZLOG(4, 0) = "DATA VENCIMENTO"
        XGM_MATRIZLOG(5, 0) = "DATA PAGAMENTO"
        XGM_MATRIZLOG(6, 0) = "DOC. PAGTO"
        XGM_MATRIZLOG(7, 0) = "TIPO PAGTO"
        XGM_MATRIZLOG(8, 0) = "CONTA CORRENTE"
        XGM_MATRIZLOG(0, 1) = XLL_FATURA
        XGM_MATRIZLOG(1, 1) = "U"
        XGM_MATRIZLOG(2, 1) = FunTrataFloat(XLF_VALORLIQUIDO)
        XGM_MATRIZLOG(3, 1) = "Realizado"
        XGM_MATRIZLOG(4, 1) = XLD_DATA
        XGM_MATRIZLOG(5, 1) = XLD_DATA
        XGM_MATRIZLOG(6, 1) = XLT_DOCPAGREC
        XGM_MATRIZLOG(7, 1) = "4"
        XGM_MATRIZLOG(8, 1) = CboCCorrente.Text
        
        Call subRegistraLog("TelaImportacaoFolha", "2", funCriaDescricaoLog(XGM_MATRIZLOG, IMPORTAR_FOLHA_NORMAL, IMPORTACAO_FOLHA))
        '*******************************************************************
        
    End If
    
    Exit Function
    
TrataErro:
    Conexao.RollbackTrans
    funImportaFolhaNormal = False
End Function

Function DataImpostoFolha(XLT_DATA As Date, XLT_BASE As String) As Date
Dim Ano As Integer
Dim Mes As Integer
Dim XMesPosterior As String
Dim XData As Date

  If XLT_BASE = "1" Then ' ISS
     Ano = Year(XLT_DATA)
     Mes = Month(XLT_DATA)
                      
     If Mes = 12 Then
        Mes = 1
        Ano = Ano + 1
     Else
        Mes = Mes + 1
     End If
    
    DataImpostoFolha = DateSerial(Ano, Mes, 5)
  
  ElseIf XLT_BASE = "3" Then 'INSS
     Ano = Year(XLT_DATA)
     Mes = Month(XLT_DATA)
                      
     If Mes = 12 Then
        Mes = 1
        Ano = Ano + 1
     Else
        Mes = Mes + 1
     End If
     DataImpostoFolha = DateSerial(Ano, Mes, 2)
                             
'Solicitado pela APAE para que o cálculo do IRRF fosse da mesma forma que PIS/COFINS e CSLL
  ElseIf XLT_BASE = "2" Or XLT_BASE = "4" Or XLT_BASE = "5" Or XLT_BASE = "6" Then
     
     'Nova regra do IRRF 2006
     Ano = Year(XLT_DATA)
     Mes = Month(XLT_DATA)
                      
     If Mes = 12 Then
        Mes = 1
        Ano = Ano + 1
     Else
        Mes = Mes + 1
     End If
     
     XMesPosterior = "10/" & Mes & "/" & Ano
                        
     If Weekday(XMesPosterior) = "7" Then
         DataImpostoFolha = "09/" & Mes & "/" & Ano
     ElseIf Weekday(XMesPosterior) = "1" Then
         DataImpostoFolha = "08/" & Mes & "/" & Ano
     Else
         DataImpostoFolha = XMesPosterior
     End If
  Else
  'OUTROS IMPOSTOS
    If Mes = 12 Then
        Mes = 1
        Ano = Ano + 1
     Else
        Mes = Mes + 1
     End If
        DataImpostoFolha = XLT_DATA
  End If
  
End Function

Function funImportaPisFgts() As Boolean
    Dim XLT_PCR             As String          'Código do Centro de Custo
    Dim XLT_CCONTABIL       As String          'Código da Conta Contábil
    Dim XLT_TEXTO           As String          'Armazena o arquivo texto
    Dim XLT_HISTORICO       As String          'Historico do Registro
    Dim XLT_DEBCRED         As String          'Indica se o registro é de débito ou crédito
    Dim XLT_SQL             As String          'Prepara Select
    Dim XLT_NUMDOC          As String          'Nº do documento
    Dim XLT_DOCPAGREC       As String          'Nº do docto de pagto.
    Dim XLT_DESCPARCELA     As String          'Indica se é um Registro de Desconto ou se uma Parcela
    Dim XLF_VALORLIQUIDO    As Currency        'Valor Líquido Total
    Dim XLF_VALORDESC       As Currency        'Valor Total dos Descontos
    Dim XLF_VALORTOTAL      As Currency        'Valor do lançamento
    Dim XLF_VALORDISTRIB    As Currency        'Valor total distribuido
    Dim XLI_POSICAO         As Integer         'Posicao no registro
    Dim XLI_CODDESC         As Integer         'Código do Desconto
    Dim XLL_FATURA          As Long            'Nº da Fatura
    Dim XLL_CODDUPL         As Long            'Código da duplicata
    Dim XLD_DATA            As Date            'Data de Pagamento
    Dim XLD_DATAIMPOSTO     As Date            'Data de Vencimento do Imposto
    Dim XLB_GRAVOUNF        As Boolean         'Indica se já gravou a nota
    Dim XLO_TABAUXILIAR     As ADODB.Recordset 'Recordset para abrir os descontos
    Dim XLO_REGISTRO        As ADODB.Recordset 'Recordset para abrir as tabelas
    Dim XLT_CODRM           As String          'Código do desconto ou do provento na RM
    Dim XLF_PERCENT         As Currency
    Dim XLF_VALORBRUTO As Currency
    Dim XLT_BASE As String
    Dim XLD_DATAVENC        As Date
    Dim XLT_QTDIMPORTADA As Integer
    
    '*****ESPECIFICAÇÃO DO ARQUIVO*****
    '01 - 10 CENTRO DE CUSTO
    '11 - 17 CODIGO DA VERBA. PROV/DESC
    '18 - 27 CONTA CONTABIL
    '28 - 35 DATA CONTABILIZACAO
    '36 - 80 DESCRICAO DA CONTA
    '81 - 95 VALOR DA CONTA
    '96 - 96 D=DESCONTO P=PROVENTO?
    '96 - 96 D=DEBITO C=CREDITO?
    '**********************************
    
    
    On Error GoTo TrataErro
    
    Conexao.BeginTrans
    
   
     'GRAVAR NOTA FISCAL
    XLL_FATURA = FunPegaGuardaUltimo("F")
    XLT_NUMDOC = Format(FunPegaGuardaUltimo("D"), "A000000000")
         
    SubQOpenRecordset XLO_REGISTRO, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal = -1", Dinamico
    XLO_REGISTRO.AddNew
                      
    XLO_REGISTRO!nofi_tx_tipomov = "S"
    XLO_REGISTRO!nofi_tx_status = "C"
    XLO_REGISTRO!nofi_tx_serie = "U"
    XLO_REGISTRO!nofi_tx_distribuir = "S"
    XLO_REGISTRO!nofi_tx_tipofatura = "2"
    XLO_REGISTRO!nofi_nr_documento = XLT_NUMDOC
    XLO_REGISTRO!nofi_nr_fatura = XLL_FATURA
    XLO_REGISTRO!focl_cd_FornCli = CboFornecedor.BoundText
    XLO_REGISTRO!tido_cd_TipoDoc = CboTipoDoc.BoundText
    XLO_REGISTRO!nofi_tx_historico = FunNulo(CboHistorico.Text)
    XLO_REGISTRO!nofi_tx_FolhaPagto = "S"
    XLO_REGISTRO!empr_cd_empresa = PCodEmpresa
        
    XLO_REGISTRO.Update
    Chave = XLO_REGISTRO!nofi_cd_notafiscal
    XLO_REGISTRO.Close
        
    'GRAVAR PARCELA
    XLT_DOCPAGREC = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
    SubQOpenRecordset XLO_REGISTRO, "SELECT * FROM Duplicatas WHERE dupl_cd_duplicata = -1", Dinamico
    XLO_REGISTRO.AddNew
        
    XLO_REGISTRO!dupl_nr_duplicata = "U"
    XLO_REGISTRO!dupl_vl_GlosaDevolucao = 0
    XLO_REGISTRO!dupl_tx_status = "C"
    XLO_REGISTRO!dupl_tx_TipoPagRec = "4"
    XLO_REGISTRO!coco_cd_codigo = CboCCorrente.BoundText
    XLO_REGISTRO!dupl_tx_debcred = "D"
    XLO_REGISTRO!dupl_nr_fatura = XLL_FATURA
    XLO_REGISTRO.Update
    XLL_CODDUPL = XLO_REGISTRO!dupl_cd_Duplicata
    XLO_REGISTRO.Close
                    
    While Not EOF(1)
        Input #1, XLT_TEXTO
        
        XLD_DATA = CDate(Mid(XLT_TEXTO, 28, 2) + "/" + Mid(XLT_TEXTO, 30, 2) + "/" + Mid(XLT_TEXTO, 32, 4))
        
        If funMesFechado(XLD_DATA) <> "F" Then
        
                XLT_DEBCRED = Mid(XLT_TEXTO, 96, 1)
                
                If XLT_DEBCRED = "D" Then
                    
                    XLT_PCR = funFormataCCusto(Trim(Mid(XLT_TEXTO, 1, 10)))
                    XLT_CODRM = Trim(Mid(XLT_TEXTO, 11, 7))
                    
                    If ChkMascara.Value = 1 Then
                        XLT_CCONTABIL = FunTrataZero(Trim(Mid(XLT_TEXTO, 18, 10)))
                    Else
                        XLT_CCONTABIL = Trim(Mid(XLT_TEXTO, 18, 10))
                    End If
                    
                    'XLD_DATA = CDate(Mid(XLT_TEXTO, 28, 2) + "/" + Mid(XLT_TEXTO, 30, 2) + "/" + Mid(XLT_TEXTO, 32, 4))
                    XLD_DATAVENC = DateAdd("d", 1, XLD_DATA)
                    XLT_HISTORICO = Trim(Mid(XLT_TEXTO, 36, 44))
                    XLF_VALORLIQUIDO = Format((Mid(XLT_TEXTO, 81, 13) + "," + Mid(XLT_TEXTO, 94, 2)), "standard")
                        
                        
                    '********************DISTRIBUICAO****************
                    
                    'Obter Código do Centro de Resultado
                    XLT_SQL = "SELECT cere_cd_pcr FROM CentroResultados WHERE cere_cd_estruturado = '" & XLT_PCR & "' and empr_cd_empresa = " & PCodEmpresa & ""
                    SubQOpenRecordset XLO_TABAUXILIAR, XLT_SQL, Estatico
                    If Not XLO_TABAUXILIAR.EOF Then
                        XLT_PCR = XLO_TABAUXILIAR!cere_cd_Pcr
                    Else
                        XLT_PCR = ""
                    End If
                    XLO_TABAUXILIAR.Close
                    
                    'Obter Código da Conta Contábil
                    XLT_SQL = "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido = '" & XLT_CCONTABIL & "' and empr_cd_empresa = " & PCodEmpresa & ""
                    SubQOpenRecordset XLO_TABAUXILIAR, XLT_SQL, Estatico
                    If Not XLO_TABAUXILIAR.EOF Then
                        XLT_CCONTABIL = XLO_TABAUXILIAR!plco_cd_conta
                    Else
                        XLT_CCONTABIL = ""
                    End If
                    XLO_TABAUXILIAR.Close
                                         
                    'DISTRIBUIÇÃO
                    SubQOpenRecordset XLO_REGISTRO, "SELECT * FROM Distribuicao WHERE nofi_cd_notafiscal = " & Chave & " AND cere_cd_pcr = '" & XLT_PCR & "' AND plco_cd_conta = '" & XLT_CCONTABIL & "'", Dinamico
                    If Not XLO_REGISTRO.EOF Then
                        XLO_REGISTRO!dist_vl_valor = XLO_REGISTRO!dist_vl_valor + XLF_VALORLIQUIDO
                        XLO_REGISTRO.Update
                    Else
                        XLT_SQL = "INSERT INTO Distribuicao(cere_cd_pcr,plco_cd_conta," & _
                                    "dist_vl_valor,dist_vl_GlosaDevolucao,nofi_cd_notafiscal)" & _
                                " VALUES ('" & XLT_PCR & "','" & XLT_CCONTABIL & "'," & _
                                    "" & FunTrataFloat(XLF_VALORLIQUIDO) & ",0," & Chave & ")"
                        Conexao.Execute XLT_SQL
                    End If
                    XLO_REGISTRO.Close
                                    
                    'Totaliza os proventos
                    XLF_VALORTOTAL = XLF_VALORTOTAL + XLF_VALORLIQUIDO
                    
                End If
                
            XLT_QTDIMPORTADA = XLT_QTDIMPORTADA + 1
            
        End If
        
    Wend
            
    If (XLT_QTDIMPORTADA > 0) Then
        'Atualizar os valores da Distribuição com base no valor bruto
        XLF_VALORTOTAL = (((XLF_VALORTOTAL * 100) \ 1) / 100)
        XLF_VALORLIQUIDO = XLF_VALORTOTAL - XLF_VALORDESC
    
        'Atualizar o valor Total da Duplicata
        Conexao.Execute "UPDATE Duplicatas SET dupl_vl_valor = " & FunTrataFloat(XLF_VALORLIQUIDO) & "," & "" & _
                        " dupl_dt_vencimento = " & FunNuloData(XLD_DATAVENC, NomeSgbd) & " " & _
                            " WHERE dupl_cd_duplicata = " & XLL_CODDUPL & " "
                    
    
        'Atualizar o valor Total da NotaFiscal
        Conexao.Execute "UPDATE NotasFiscais SET nofi_vl_valor = " & FunTrataFloat(XLF_VALORTOTAL) & "," & " " & _
                            " nofi_dt_emissao = " & FunNuloData(XLD_DATA, NomeSgbd) & "," & " " & _
                            " nofi_dt_entrada = " & FunNuloData(XLD_DATA, NomeSgbd) & "" & _
                            " WHERE nofi_cd_notafiscal = " & Chave & ""
    
        If XGT_TIPOEXPORTACAO = "PC" Then
            
            If ChkProvisao.Value = 0 Then
                SubProvisao XLL_FATURA, XLD_DATA
            End If
            
        End If
    
        Conexao.CommitTrans
        funImportaPisFgts = True
        
        
        '******************REGISTRA LOG DA OPERAÇÃO**************************
        'Log do cadastro da nota fiscal
        ReDim XGM_MATRIZLOG(9, 2) As Variant
        
        XGM_MATRIZLOG(0, 0) = "Nº DOC"
        XGM_MATRIZLOG(1, 0) = "NUM FATURA"
        XGM_MATRIZLOG(2, 0) = "SERIE"
        XGM_MATRIZLOG(3, 0) = "VALOR"
        XGM_MATRIZLOG(4, 0) = "STATUS"
        XGM_MATRIZLOG(5, 0) = "FORNECEDOR"
        XGM_MATRIZLOG(6, 0) = "DATA COMPETENCIA"
        XGM_MATRIZLOG(7, 0) = "DATA EMISSÃO"
        XGM_MATRIZLOG(8, 0) = "HISTORICO"
        XGM_MATRIZLOG(0, 1) = XLT_NUMDOC
        XGM_MATRIZLOG(1, 1) = XLL_FATURA
        XGM_MATRIZLOG(2, 1) = "U"
        XGM_MATRIZLOG(3, 1) = XLF_VALORTOTAL
        XGM_MATRIZLOG(4, 1) = "Compromissado"
        XGM_MATRIZLOG(5, 1) = CboFornecedor.Text
        XGM_MATRIZLOG(6, 1) = XLD_DATA
        XGM_MATRIZLOG(7, 1) = XLD_DATA
        XGM_MATRIZLOG(8, 1) = FunNulo(CboHistorico.Text)
        
        Call subRegistraLog("TelaImportacaoFolha", "2", funCriaDescricaoLog(XGM_MATRIZLOG, IMPORTAR_FOLHA_PIS_FGTS, IMPORTACAO_FOLHA))
            
        'Log do cadastro da duplicata
        ReDim XGM_MATRIZLOG(7, 2) As Variant
        
        XGM_MATRIZLOG(0, 0) = "NUM FATURA"
        XGM_MATRIZLOG(1, 0) = "SERIE"
        XGM_MATRIZLOG(2, 0) = "VALOR"
        XGM_MATRIZLOG(3, 0) = "STATUS"
        XGM_MATRIZLOG(4, 0) = "DATA VENCIMENTO"
        XGM_MATRIZLOG(5, 0) = "TIPO PAGTO"
        XGM_MATRIZLOG(6, 0) = "CONTA CORRENTE"
        XGM_MATRIZLOG(0, 1) = XLL_FATURA
        XGM_MATRIZLOG(1, 1) = "U"
        XGM_MATRIZLOG(2, 1) = XLF_VALORLIQUIDO
        XGM_MATRIZLOG(3, 1) = "Compromissado"
        XGM_MATRIZLOG(4, 1) = XLD_DATAVENC
        XGM_MATRIZLOG(5, 1) = "1"
        XGM_MATRIZLOG(6, 1) = CboCCorrente.Text
        
        Call subRegistraLog("TelaImportacaoFolha", "2", funCriaDescricaoLog(XGM_MATRIZLOG, IMPORTAR_FOLHA_PIS_FGTS, IMPORTACAO_FOLHA))
        '*******************************************************************
    End If
    
    Exit Function
    
TrataErro:
    Conexao.RollbackTrans
    funImportaPisFgts = False
End Function

Function funImportaFolhaNormalPorCR() As Boolean
    Dim XLT_PCR             As String          'Código do Centro de Custo
    Dim XLT_PCRANT          As String          'Código do Centro de Custo Anterior
    Dim XLT_CCONTABIL       As String          'Código da Conta Contábil
    Dim XLT_TEXTO           As String          'Armazena o arquivo texto
    Dim XLT_HISTORICO       As String          'Historico do Registro
    Dim XLT_DEBCRED         As String          'Indica se o registro é de débito ou crédito
    Dim XLT_SQL             As String          'Prepara Select
    Dim XLT_NUMDOC          As String          'Nº do documento
    Dim XLT_DOCPAGREC       As String          'Nº do docto de pagto.
    Dim XLT_DESCPARCELA     As String          'Indica se é um Registro de Desconto ou se uma Parcela
    Dim XLF_VALORLIQUIDO    As Currency        'Valor Líquido Total
    Dim XLF_VALORDESC       As Currency        'Valor Total dos Descontos
    Dim XLF_VALORTOTAL      As Currency        'Valor do lançamento
    Dim XLF_VALORDISTRIB    As Currency        'Valor total distribuido
    Dim XLI_POSICAO         As Integer         'Posicao no registro
    Dim XLI_CODDESC         As Integer         'Código do Desconto
    Dim XLL_FATURA          As Long            'Nº da Fatura
    Dim XLL_CODDUPL         As Long            'Código da duplicata
    Dim XLD_DATA            As Date            'Data de Pagamento
    Dim XLD_DATAIMPOSTO     As Date            'Data de Vencimento do Imposto
    Dim XLB_GRAVOUNF        As Boolean         'Indica se já gravou a nota
    Dim XLO_TABAUXILIAR     As ADODB.Recordset 'Recordset para abrir os descontos
    Dim XLO_REGISTRO        As ADODB.Recordset 'Recordset para abrir as tabelas
    Dim XLT_CODRM           As String          'Código do desconto ou do provento na RM
    Dim XLF_PERCENT         As Currency
    Dim XLF_VALORBRUTO As Currency
    Dim XLT_BASE As String
    Dim XLT_QTDIMPORTADA As Integer
    
    '*****ESPECIFICAÇÃO DO ARQUIVO*****
    '01 - 10 CENTRO DE CUSTO
    '11 - 17 CODIGO DA VERBA. PROV/DESC
    '18 - 27 CONTA CONTABIL
    '28 - 35 DATA CONTABILIZACAO
    '36 - 80 DESCRICAO DA CONTA
    '81 - 95 VALOR DA CONTA
    '96 - 96 D=DESCONTO P=PROVENTO?
    '96 - 96 D=DEBITO C=CREDITO?
    '**********************************
    
    XLB_GRAVOUNF = False
    XLT_PCRANT = ""
    XLT_QTDIMPORTADA = 0
    
    On Error GoTo TrataErro
    
    Conexao.BeginTrans
    
    While Not EOF(1)
        Input #1, XLT_TEXTO
        
        XLD_DATA = CDate(Mid(XLT_TEXTO, 28, 2) + "/" + Mid(XLT_TEXTO, 30, 2) + "/" + Mid(XLT_TEXTO, 32, 4))
        
        If funMesFechado(XLD_DATA) <> "F" Then
          
            XLT_PCR = funFormataCCusto(Trim(Mid(XLT_TEXTO, 1, 10)))
            
            If XLT_PCR <> XLT_PCRANT Then 'Deve gerar um novo registro de contas a pagar
                XLB_GRAVOUNF = False
                
                'Procedimentos de finalização do registro anterior
                If XLT_PCRANT <> "" Then
                    'Atualizar os valores da Distribuição com base no valor bruto
                    XLF_VALORTOTAL = (((XLF_VALORTOTAL * 100) \ 1) / 100)
                    XLF_VALORLIQUIDO = XLF_VALORTOTAL - XLF_VALORDESC
                        
                    'Atualizar o valor Total da Duplicata
                    Conexao.Execute "UPDATE Duplicatas SET dupl_vl_valor = " & FunTrataFloat(XLF_VALORLIQUIDO) & " " & _
                                        " WHERE dupl_cd_duplicata = " & XLL_CODDUPL & ""
                                        
                    'Atualizar o valor Total da NotaFiscal
                    Conexao.Execute "UPDATE NotasFiscais SET nofi_vl_valor = " & FunTrataFloat(XLF_VALORTOTAL) & " " & _
                                        " WHERE nofi_cd_notafiscal = " & Chave & ""
                                        
                    If XGT_TIPOEXPORTACAO = "PC" Then
                        If ChkProvisao.Value = 0 Then
                            SubProvisao XLL_FATURA, XLD_DATA
                        End If
                        
                        'Zerar o cód. da fatura e excluir a duplicata
                        'Não fiz isso antes porque preciso do xll_fatura para contabilizar a provisão
                        If Opt13Salario.Value = True Then
                            Conexao.Execute "UPDATE NotasFiscais SET nofi_nr_fatura = 0 WHERE nofi_nr_fatura = " & XLL_FATURA & ""
                            Conexao.Execute "DELETE FROM duplicatas WHERE dupl_nr_fatura = " & XLL_FATURA & ""
                        End If
                    End If
                    
                    XLF_VALORTOTAL = 0
                    XLF_VALORLIQUIDO = 0
                    XLF_VALORDESC = 0
                End If
            End If
            
            XLT_PCRANT = funFormataCCusto(Trim(Mid(XLT_TEXTO, 1, 10)))
            XLT_CODRM = Trim(Mid(XLT_TEXTO, 11, 7))
            
            If ChkMascara.Value = 1 Then
                XLT_CCONTABIL = FunTrataZero(Trim(Mid(XLT_TEXTO, 18, 10)))
            Else
                XLT_CCONTABIL = Format(Trim(Mid(XLT_TEXTO, 18, 10)), XGT_MSKCODREDUZIDO)
            End If
            
            'XLD_DATA = CDate(Mid(XLT_TEXTO, 28, 2) + "/" + Mid(XLT_TEXTO, 30, 2) + "/" + Mid(XLT_TEXTO, 32, 4))
            XLT_HISTORICO = Trim(Mid(XLT_TEXTO, 36, 44))
            XLF_VALORLIQUIDO = Format((Mid(XLT_TEXTO, 81, 13) + "," + Mid(XLT_TEXTO, 94, 2)), "standard")
            XLT_DEBCRED = Mid(XLT_TEXTO, 96, 1)
            
            If XLT_DEBCRED = "D" Then
                XLT_DESCPARCELA = "P" 'Parcela
            Else
                XLT_DESCPARCELA = "D" 'Desconto
            End If
                    
            If Not XLB_GRAVOUNF Then
                'GRAVAR NOTA FISCAL
                XLL_FATURA = FunPegaGuardaUltimo("F")
                XLT_NUMDOC = Format(FunPegaGuardaUltimo("D"), "A000000000")
                
                SubQOpenRecordset XLO_REGISTRO, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal = -1", Dinamico
                XLO_REGISTRO.AddNew
                               
                XLO_REGISTRO!nofi_tx_tipomov = "S"
                XLO_REGISTRO!nofi_tx_status = "C"
                XLO_REGISTRO!nofi_tx_serie = "U"
                XLO_REGISTRO!nofi_tx_distribuir = "S"
                XLO_REGISTRO!nofi_tx_tipofatura = "2"
                XLO_REGISTRO!nofi_nr_documento = XLT_NUMDOC
                XLO_REGISTRO!nofi_nr_fatura = XLL_FATURA
                XLO_REGISTRO!focl_cd_FornCli = CboFornecedor.BoundText
                XLO_REGISTRO!tido_cd_TipoDoc = CboTipoDoc.BoundText
                XLO_REGISTRO!nofi_tx_historico = FunNulo(CboHistorico.Text)
                XLO_REGISTRO!nofi_dt_entrada = XLD_DATA
                XLO_REGISTRO!nofi_dt_emissao = XLD_DATA
                XLO_REGISTRO!nofi_vl_valor = XLF_VALORLIQUIDO
                XLO_REGISTRO!nofi_tx_FolhaPagto = "S"
                XLO_REGISTRO!empr_cd_empresa = PCodEmpresa
                
                XLO_REGISTRO.Update
                Chave = XLO_REGISTRO!nofi_cd_notafiscal
                XLO_REGISTRO.Close
                
                
                'GRAVAR PARCELA
                XLT_DOCPAGREC = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
                SubQOpenRecordset XLO_REGISTRO, "SELECT * FROM Duplicatas WHERE dupl_cd_duplicata = -1", Dinamico
                XLO_REGISTRO.AddNew
    
                XLO_REGISTRO!dupl_nr_duplicata = "U"
                
                If ChkProvisao.Value = 1 Then 'Não provisionar.
                    XLO_REGISTRO!dupl_dt_vencimento = XLD_DATA
                Else
                    XLO_REGISTRO!dupl_dt_vencimento = DateAdd("d", 1, XLD_DATA)
                End If
                
                XLO_REGISTRO!dupl_vl_GlosaDevolucao = 0
                XLO_REGISTRO!dupl_vl_valor = XLF_VALORLIQUIDO
                XLO_REGISTRO!dupl_tx_status = "C"
                XLO_REGISTRO!dupl_tx_TipoPagRec = "4"
                XLO_REGISTRO!coco_cd_codigo = CboCCorrente.BoundText
                XLO_REGISTRO!dupl_tx_debcred = "D"
                XLO_REGISTRO!dupl_nr_fatura = XLL_FATURA
                XLO_REGISTRO.Update
                XLL_CODDUPL = XLO_REGISTRO!dupl_cd_Duplicata
                XLO_REGISTRO.Close
                
                XLB_GRAVOUNF = True
            End If
                
            If XLT_DESCPARCELA = "P" Then 'PARCELA
                
                'DISTRIBUICAO
                
                'Obter Código do Centro de Resultado
                XLT_SQL = "SELECT cere_cd_pcr FROM CentroResultados WHERE cere_cd_estruturado = '" & XLT_PCR & "' and empr_cd_empresa = " & PCodEmpresa & ""
                SubQOpenRecordset XLO_TABAUXILIAR, XLT_SQL, Estatico
                
                If Not XLO_TABAUXILIAR.EOF Then
                    XLT_PCR = XLO_TABAUXILIAR!cere_cd_Pcr
                Else
                    XLT_PCR = ""
                End If
                
                XLO_TABAUXILIAR.Close
                
                'Obter Código da Conta Contábil
                XLT_SQL = "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido = '" & XLT_CCONTABIL & "' and empr_cd_empresa = " & PCodEmpresa & ""
                SubQOpenRecordset XLO_TABAUXILIAR, XLT_SQL, Estatico
                
                If Not XLO_TABAUXILIAR.EOF Then
                    XLT_CCONTABIL = XLO_TABAUXILIAR!plco_cd_conta
                Else
                    XLT_CCONTABIL = ""
                End If
                
                XLO_TABAUXILIAR.Close
                            
                SubQOpenRecordset XLO_REGISTRO, "SELECT * FROM Distribuicao WHERE nofi_cd_notafiscal = " & Chave & " AND cere_cd_pcr = '" & XLT_PCR & "' AND plco_cd_conta = '" & XLT_CCONTABIL & "'", Dinamico
                
                If Not XLO_REGISTRO.EOF Then
                    XLO_REGISTRO!dist_vl_valor = XLO_REGISTRO!dist_vl_valor + XLF_VALORLIQUIDO
                    XLO_REGISTRO.Update
                Else
                    If XLT_PCR = "" Or XLT_CCONTABIL = "" Then
                        MsgBox "Não existe Desconto com o código '" & XLT_CODRM & "' do sistema RM e conta contábil " & XLT_CCONTABIL, vbCritical, "Atenção"
                     Else
                        XLT_SQL = "INSERT INTO Distribuicao(cere_cd_pcr,plco_cd_conta," & _
                                  "dist_vl_valor,dist_vl_GlosaDevolucao,nofi_cd_notafiscal)" & _
                                  " VALUES ('" & XLT_PCR & "','" & XLT_CCONTABIL & "'," & _
                                  "" & FunTrataFloat(XLF_VALORLIQUIDO) & ",0," & Chave & ")"
                        Conexao.Execute XLT_SQL
                    End If
                    
                End If
                XLO_REGISTRO.Close
                            
                'Totaliza os proventos
                XLF_VALORTOTAL = XLF_VALORTOTAL + XLF_VALORLIQUIDO
            Else
                'DESCONTO
                
                'Não marcou "Não Gerar Cond. Pagto" nem "Não Provisionar"
                If Opt13Salario.Value = False And ChkProvisao.Value = 0 Then 'Se não possui cond. pagto também não possui descontos
                    
                    'Obter código do desconto
                    XLT_SQL = "SELECT plcDescontosImpostos.*, plco_cd_codreduzido, desc_tx_tipobase " & _
                                " FROM DescontosImpostos, plcDescontosImpostos, planocontas " & _
                                " WHERE DescontosImpostos.desc_cd_desconto = plcDescontosImpostos.desc_cd_desconto " & _
                                " AND plcDescontosImpostos.plco_cd_conta = planocontas.plco_cd_conta AND plco_cd_codreduzido = '" & XLT_CCONTABIL & "' and plcDescontosImpostos.empr_cd_empresa = " & PCodEmpresa & " AND desc_cd_CodRM = '" & XLT_CODRM & "'"
        
                    SubQOpenRecordset XLO_TABAUXILIAR, XLT_SQL, Estatico
                    XLI_CODDESC = 0
                    
                    If Not XLO_TABAUXILIAR.EOF Then
                        XLI_CODDESC = XLO_TABAUXILIAR!desc_cd_desconto
                        If IsNull(XLO_TABAUXILIAR!desc_tx_tipobase) Then
                            XLT_BASE = ""
                        Else
                            XLT_BASE = XLO_TABAUXILIAR!desc_tx_tipobase
                        End If
                        XLD_DATAIMPOSTO = DataImpostoFolha((XLD_DATA), XLT_BASE)
                    Else
                        MsgBox "Não existe Desconto com o código '" & XLT_CODRM & "' do sistema RM e conta contábil " & XLT_CCONTABIL, vbCritical, "Atenção"
                    End If
                    
                    XLO_TABAUXILIAR.Close
                
                    XLT_SQL = "INSERT INTO DescontosNF (deen_dt_prevrecolhimento,deen_vl_valor," & _
                                    "desc_cd_desconto, deen_nr_fatura) " & _
                                "VALUES (" & FunNuloData(XLD_DATAIMPOSTO, NomeSgbd) & ", " & FunTrataFloat(XLF_VALORLIQUIDO) & ", " & _
                                    "" & XLI_CODDESC & "," & XLL_FATURA & ")"
        
                    Conexao.Execute XLT_SQL
                    
                    'Totaliza os Descontos
                    XLF_VALORDESC = XLF_VALORDESC + XLF_VALORLIQUIDO
                End If
            End If
            
            XLT_QTDIMPORTADA = XLT_QTDIMPORTADA + 1
            
        End If
    Wend
            
    If XLT_QTDIMPORTADA > 0 Then
        'Atualizar os valores da Distribuição com base no valor bruto
        XLF_VALORTOTAL = (((XLF_VALORTOTAL * 100) \ 1) / 100)
        XLF_VALORLIQUIDO = XLF_VALORTOTAL - XLF_VALORDESC
    
        'Atualizar o valor Total da Duplicata
        Conexao.Execute "UPDATE Duplicatas SET dupl_vl_valor = " & FunTrataFloat(XLF_VALORLIQUIDO) & " " & _
                            " WHERE dupl_cd_duplicata = " & XLL_CODDUPL & ""
    
        'Atualizar o valor Total da NotaFiscal
        Conexao.Execute "UPDATE NotasFiscais SET nofi_vl_valor = " & FunTrataFloat(XLF_VALORTOTAL) & " " & _
                            " WHERE nofi_cd_notafiscal = " & Chave & ""
    
        
        If XGT_TIPOEXPORTACAO = "PC" Then
            If ChkProvisao.Value = 0 Then
                SubProvisao XLL_FATURA, XLD_DATA
            End If
            
            'Zerar o cód. da fatura e excluir a duplicata
            'Não fiz isso antes porque preciso do xll_fatura para contabilizar a provisão
            If Opt13Salario.Value = True Then
                Conexao.Execute "UPDATE NotasFiscais SET nofi_nr_fatura = 0 WHERE nofi_nr_fatura = " & XLL_FATURA & ""
                Conexao.Execute "DELETE FROM duplicatas WHERE dupl_nr_fatura = " & XLL_FATURA & ""
            End If
        End If
        
        
        Conexao.CommitTrans
        funImportaFolhaNormalPorCR = True
        
        '******************REGISTRA LOG DA OPERAÇÃO**************************
        'Log do cadastro da nota fiscal
        ReDim XGM_MATRIZLOG(9, 2) As Variant
        
        XGM_MATRIZLOG(0, 0) = "Nº DOC"
        XGM_MATRIZLOG(1, 0) = "NUM FATURA"
        XGM_MATRIZLOG(2, 0) = "SERIE"
        XGM_MATRIZLOG(3, 0) = "VALOR"
        XGM_MATRIZLOG(4, 0) = "STATUS"
        XGM_MATRIZLOG(5, 0) = "FORNECEDOR"
        XGM_MATRIZLOG(6, 0) = "DATA COMPETENCIA"
        XGM_MATRIZLOG(7, 0) = "DATA EMISSÃO"
        XGM_MATRIZLOG(8, 0) = "HISTORICO"
        XGM_MATRIZLOG(0, 1) = XLT_NUMDOC
        If XGT_TIPOEXPORTACAO = "PC" And Opt13Salario.Value = True Then
            XGM_MATRIZLOG(1, 1) = 0
        Else
            XGM_MATRIZLOG(1, 1) = XLL_FATURA
        End If
        XGM_MATRIZLOG(2, 1) = "U"
        XGM_MATRIZLOG(3, 1) = XLF_VALORTOTAL
        XGM_MATRIZLOG(4, 1) = "Compromissado"
        XGM_MATRIZLOG(5, 1) = CboFornecedor.Text
        XGM_MATRIZLOG(6, 1) = XLD_DATA
        XGM_MATRIZLOG(7, 1) = XLD_DATA
        XGM_MATRIZLOG(8, 1) = FunNulo(CboHistorico.Text)
        
        Call subRegistraLog("TelaImportacaoFolha", "2", funCriaDescricaoLog(XGM_MATRIZLOG, IMPORTAR_FOLHA_CR, IMPORTACAO_FOLHA))
            
        'Log do cadastro da duplicata
        If Not (XGT_TIPOEXPORTACAO = "PC" And Opt13Salario.Value = True) Then
            ReDim XGM_MATRIZLOG(7, 2) As Variant
            
            XGM_MATRIZLOG(0, 0) = "NUM FATURA"
            XGM_MATRIZLOG(1, 0) = "SERIE"
            XGM_MATRIZLOG(2, 0) = "VALOR"
            XGM_MATRIZLOG(3, 0) = "STATUS"
            XGM_MATRIZLOG(4, 0) = "DATA VENCIMENTO"
            XGM_MATRIZLOG(5, 0) = "TIPO PAGTO"
            XGM_MATRIZLOG(6, 0) = "CONTA CORRENTE"
            
            XGM_MATRIZLOG(0, 1) = XLL_FATURA
            XGM_MATRIZLOG(1, 1) = "U"
            XGM_MATRIZLOG(2, 1) = XLF_VALORLIQUIDO
            XGM_MATRIZLOG(3, 1) = "Compromissado"
            
            If ChkProvisao.Value = 1 Then
                XGM_MATRIZLOG(4, 1) = XLD_DATA
            Else
                XGM_MATRIZLOG(4, 1) = DateAdd("d", 1, XLD_DATA)
            End If
            
            XGM_MATRIZLOG(5, 1) = "4"
            XGM_MATRIZLOG(6, 1) = CboCCorrente.Text
            
            Call subRegistraLog("TelaImportacaoFolha", "2", funCriaDescricaoLog(XGM_MATRIZLOG, IMPORTAR_FOLHA_CR, IMPORTACAO_FOLHA))
        End If
        '*******************************************************************
    
    End If
        
    Exit Function
    
TrataErro:
    Conexao.RollbackTrans
    funImportaFolhaNormalPorCR = False
End Function

Function funImportaProvisaoPorCR() As Boolean
    Dim XLT_PCRC            As String          'Código do Centro de Custo
    Dim XLT_PCRD            As String          'Código do Centro de Custo
    Dim XLT_CCONTABILC      As String          'Código da Conta Contábil Crédito
    Dim XLT_CCONTABILD      As String          'Código da Conta Contábil Débito
    Dim XLT_TEXTO           As String          'Armazena o arquivo texto
    Dim XLT_HISTORICO       As String          'Historico do Registro
    Dim XLT_DEBCRED         As String          'Indica se o registro é de débito ou crédito
    Dim XLT_SQL             As String          'Prepara Select
    Dim XLT_NUMDOC          As String          'Nº do documento
    Dim XLT_DOCPAGREC       As String          'Nº do docto de pagto.
    Dim XLT_DESCPARCELA     As String          'Indica se é um Registro de Desconto ou se uma Parcela
    Dim XLF_VALORLIQUIDO    As Currency        'Valor Líquido Total
    Dim XLF_VALORDESC       As Currency        'Valor Total dos Descontos
    Dim XLF_VALORTOTAL      As Currency        'Valor do lançamento
    Dim XLF_VALORDISTRIB    As Currency        'Valor total distribuido
    Dim XLI_POSICAO         As Integer         'Posicao no registro
    Dim XLI_CODDESC         As Integer         'Código do Desconto
    Dim XLL_FATURA          As Long            'Nº da Fatura
    Dim XLL_CODDUPL         As Long            'Código da duplicata
    Dim XLD_DATA            As Date            'Data de Pagamento
    Dim XLD_DATAIMPOSTO     As Date            'Data de Vencimento do Imposto
    Dim XLB_GRAVOUNF        As Boolean         'Indica se já gravou a nota
    Dim XLO_TABAUXILIAR     As ADODB.Recordset 'Recordset para abrir os descontos
    Dim XLO_REGISTRO        As ADODB.Recordset 'Recordset para abrir as tabelas
    Dim XLT_CODRM           As String          'Código do desconto ou do provento na RM
    Dim XLF_PERCENT         As Currency
    Dim XLF_VALORBRUTO As Currency
    Dim XLT_BASE As String
    Dim XLI_LOTE            As Integer
    Dim XLI_CODLANC         As Integer
    Dim XLT_QTDIMPORTADA    As Integer

    '*****ESPECIFICAÇÃO DO ARQUIVO*****
    '01 - 10 CENTRO DE CUSTO
    '11 - 17 CODIGO DA VERBA. PROV/DESC
    '18 - 27 CONTA CONTABIL
    '28 - 35 DATA CONTABILIZACAO
    '36 - 80 DESCRICAO DA CONTA
    '81 - 95 VALOR DA CONTA
    '96 - 96 D=DESCONTO P=PROVENTO?
    '96 - 96 D=DEBITO C=CREDITO?
    '**********************************
    
    On Error GoTo TrataErro
    
    Conexao.BeginTrans
    While Not EOF(1)
        Input #1, XLT_TEXTO
        
        XLD_DATA = CDate(Mid(XLT_TEXTO, 28, 2) + "/" + Mid(XLT_TEXTO, 30, 2) + "/" + Mid(XLT_TEXTO, 32, 4))
        
        If funMesFechado(XLD_DATA) <> "F" Then
        

            XLT_DEBCRED = Mid(XLT_TEXTO, 96, 1)
            
            If XLT_DEBCRED = "D" Then
                XLT_PCRD = funFormataCCusto(Trim(Mid(XLT_TEXTO, 1, 10)))
                
                'Obter Código do Centro de Resultado
                XLT_SQL = "SELECT cere_cd_pcr FROM CentroResultados WHERE cere_cd_estruturado = '" & XLT_PCRD & "' and empr_cd_empresa = " & PCodEmpresa & ""
                SubQOpenRecordset XLO_TABAUXILIAR, XLT_SQL, Estatico
                If Not XLO_TABAUXILIAR.EOF Then
                    XLT_PCRD = XLO_TABAUXILIAR!cere_cd_Pcr
                Else
                    XLT_PCRD = ""
                End If
            Else
                XLT_PCRC = funFormataCCusto(Trim(Mid(XLT_TEXTO, 1, 10)))
                
                'Obter Código do Centro de Resultado
                XLT_SQL = "SELECT cere_cd_pcr FROM CentroResultados WHERE cere_cd_estruturado = '" & XLT_PCRC & "' and empr_cd_empresa = " & PCodEmpresa & ""
                SubQOpenRecordset XLO_TABAUXILIAR, XLT_SQL, Estatico
                If Not XLO_TABAUXILIAR.EOF Then
                    XLT_PCRC = XLO_TABAUXILIAR!cere_cd_Pcr
                Else
                    XLT_PCRC = ""
                End If
            End If
            XLO_TABAUXILIAR.Close
            
            If XLT_DEBCRED = "D" Then
                If ChkMascara.Value = 1 Then
                    XLT_CCONTABILD = FunTrataZero(Trim(Mid(XLT_TEXTO, 18, 10)))
                Else
                    XLT_CCONTABILD = Trim(Mid(XLT_TEXTO, 18, 10))
                End If
                
                'Obter Código da Conta Contábil
                XLT_SQL = "SELECT plco_cd_conta,natu_cd_natureza FROM PlanoContas WHERE plco_cd_codreduzido = '" & XLT_CCONTABILD & "' and empr_cd_empresa = " & PCodEmpresa & ""
                SubQOpenRecordset XLO_TABAUXILIAR, XLT_SQL, Estatico
                If Not XLO_TABAUXILIAR.EOF Then
                    XLT_CCONTABILD = XLO_TABAUXILIAR!plco_cd_conta
                    XLT_CCONTABILC = ""
                    XLT_PCRC = ""
                    
                    If (XLO_TABAUXILIAR!natu_cd_natureza = 1 Or XLO_TABAUXILIAR!natu_cd_natureza = 2) And XGB_APROPRIACRATIVOPASS = False Then
                        XLT_PCRD = ""
                    End If
                Else
                    XLT_CCONTABILD = ""
                    XLT_PCRD = ""
                End If
            Else
                If ChkMascara.Value = 1 Then
                    XLT_CCONTABILC = FunTrataZero(Trim(Mid(XLT_TEXTO, 18, 10)))
                Else
                    XLT_CCONTABILC = Trim(Mid(XLT_TEXTO, 18, 10))
                End If
                
                'Obter Código da Conta Contábil
                XLT_SQL = "SELECT plco_cd_conta,natu_cd_natureza FROM PlanoContas WHERE plco_cd_codreduzido = '" & XLT_CCONTABILC & "' and empr_cd_empresa = " & PCodEmpresa & ""
                SubQOpenRecordset XLO_TABAUXILIAR, XLT_SQL, Estatico
                If Not XLO_TABAUXILIAR.EOF Then
                    XLT_CCONTABILC = XLO_TABAUXILIAR!plco_cd_conta
                    XLT_CCONTABILD = ""
                    XLT_PCRD = ""
                    
                    If (XLO_TABAUXILIAR!natu_cd_natureza = 1 Or XLO_TABAUXILIAR!natu_cd_natureza = 2) And XGB_APROPRIACRATIVOPASS = False Then
                        XLT_PCRC = ""
                    End If
                Else
                    XLT_CCONTABILC = ""
                    XLT_PCRC = ""
                End If
            End If
            
            XLO_TABAUXILIAR.Close
            
            'XLD_DATA = CDate(Mid(XLT_TEXTO, 28, 2) + "/" + Mid(XLT_TEXTO, 30, 2) + "/" + Mid(XLT_TEXTO, 32, 4))
            XLT_HISTORICO = Trim(Mid(XLT_TEXTO, 36, 44))
            XLF_VALORLIQUIDO = Format((Mid(XLT_TEXTO, 81, 13) + "," + Mid(XLT_TEXTO, 94, 2)), "standard")
                                                             
            'Contabiliza a provisão
            'verificar se grava cr
            'Pegar o número do Lote e Lancamento para cadastrar no mesmo lote do dia
            'Origem = FN - Financeiro Nota ou FD - Financeiro Duplicata
            XLT_SQL = "SELECT * FROM Lancamentos " & _
                        "WHERE lanc_dt_data = " & FunNuloData(XLD_DATA, NomeSgbd) & " AND " & _
                            "lanc_tx_origem LIKE 'F%' AND " & _
                            "empr_cd_empresa = " & PCodEmpresa & _
                         " ORDER BY lanc_nr_lote DESC, lanc_cd_lanc DESC"
            SubQOpenRecordset XLO_TABAUXILIAR, XLT_SQL, Estatico
            If XLO_TABAUXILIAR.EOF Then
                XLI_LOTE = (FunDefinirUltimoLote(XLD_DATA))
            Else
                XLI_LOTE = XLO_TABAUXILIAR!lanc_nr_Lote
            End If
            XLO_TABAUXILIAR.Close
                    
            XLI_CODLANC = funDefinirCodigoLanc(XLD_DATA, XLI_LOTE)
        
            XLT_SQL = "INSERT INTO Lancamentos(lanc_nr_Lote, lanc_cd_Lanc, " & _
                            " lanc_dt_Data, " & _
                            " plco_cd_Credito, cere_cd_PcrCreditar, " & _
                            " plco_cd_Debito, cere_cd_PcrDebitar, " & _
                            " lanc_tx_historico, lanc_vl_valor," & _
                            " empr_cd_empresa, lanc_tx_DescCustos, " & _
                            " lanc_tx_Origem) " & _
                        " VALUES (" & XLI_LOTE & ", " & XLI_CODLANC & "," & _
                            "" & FunNuloData(XLD_DATA, NomeSgbd) & "," & _
                            "" & FunNuloBanco(XLT_CCONTABILC) & "," & FunNuloBanco(XLT_PCRC) & "," & _
                            "" & FunNuloBanco(XLT_CCONTABILD) & "," & FunNuloBanco(XLT_PCRD) & "," & _
                            "'" & FunNulo(FunTrataString(XLT_HISTORICO)) & "'," & FunTrataFloat(XLF_VALORLIQUIDO) & "," & _
                            "" & PCodEmpresa & ",'" & FunNulo(FunTrataString(XLT_HISTORICO)) & "'," & _
                            "'FN')"
    
            Conexao.Execute XLT_SQL
            
             XLT_QTDIMPORTADA = XLT_QTDIMPORTADA + 1
        
        End If
        
    Wend
    If XLT_QTDIMPORTADA > 0 Then
        Conexao.CommitTrans
        funImportaProvisaoPorCR = True
        Exit Function
    End If
    
TrataErro:
    Conexao.RollbackTrans
    funImportaProvisaoPorCR = False
End Function

Function funImportaFolhaPorCPF() As Boolean
    Dim XLT_PCR             As String          'Código do Centro de Custo
    Dim XLT_CPF             As String          'CPF do funcionário
    Dim XLT_CCONTABIL       As String          'Código da Conta Contábil
    Dim XLT_TEXTO           As String          'Armazena o arquivo texto
    Dim XLT_HISTORICO       As String          'Historico do Registro
    Dim XLT_DEBCRED         As String          'Indica se o registro é de débito ou crédito
    Dim XLT_SQL             As String          'Prepara Select
    Dim XLT_NUMDOC          As String          'Nº do documento
    Dim XLT_DOCPAGREC       As String          'Nº do docto de pagto.
    Dim XLT_DESCPARCELA     As String          'Indica se é um Registro de Desconto ou se uma Parcela
    Dim XLF_VALORLIQUIDO    As Currency        'Valor Líquido Total
    Dim XLF_VALORDESC       As Currency        'Valor Total dos Descontos
    Dim XLF_VALORTOTAL      As Currency        'Valor do lançamento
    Dim XLI_POSICAO         As Integer         'Posicao no registro
    Dim XLI_CODDESC         As Integer         'Código do Desconto
    Dim XLL_FATURA          As Long            'Nº da Fatura
    Dim XLL_CODFORN         As Long            'Código do Fornecedor
    Dim XLD_DATA            As Date            'Data de Pagamento
    Dim XLB_GRAVOUNF        As Boolean         'Indica se já gravou a nota
    Dim XLB_AVANCA          As Boolean         'Indica se deve ou não avançar para o próximo registro
    Dim XLO_TABAUXILIAR     As ADODB.Recordset 'Recordset para abrir os descontos
    Dim XLO_REGISTRO        As ADODB.Recordset 'Recordset para abrir as tabelas
    Dim XLO_CHECAR          As ADODB.Recordset 'Recordset para abrir os funcionários
    Dim XLT_QTDIMPORTADA    As Integer
    
    '*****ESPECIFICAÇÃO DO ARQUIVO*****
    '01 - 11 CPF
    '12 - 20 BRANCO
    '21 - 26 CONTA CONTABIL
    '27 - 31 CENTRO DE CUSTO
    '32 - 51 DESCRICAO
    '52 - 66 VALOR LIQUIDO. 99999,99
    '67 - 71 BRANCO
    '72 - 81 DATA
    '**********************************
    
    On Error GoTo TrataErro
    
    Conexao.BeginTrans
    While Not EOF(1)
        Line Input #1, XLT_TEXTO
        
        XLD_DATA = CDate(Mid(XLT_TEXTO, 72, 10))
        
        If funMesFechado(XLD_DATA) <> "F" Then
        
            If XLT_TEXTO <> "" Then
                XLT_CPF = Mid(XLT_TEXTO, 1, 3) + "." + Mid(XLT_TEXTO, 4, 3) + "." + Mid(XLT_TEXTO, 7, 3) + "-" + Mid(XLT_TEXTO, 10, 2)
                
                SubQOpenRecordset XLO_CHECAR, "SELECT * FROM fornClientes WHERE focl_tx_CGCCPF = '" & XLT_CPF & "' and focl_tx_classe = 'F' and focl_tx_Tipo = 'F'", Estatico
                
                'Se retornar EOF, o funcionário ainda não existe no cadastro do Qualifin
                If Not XLO_CHECAR.EOF Then
                    XLL_CODFORN = XLO_CHECAR!focl_cd_FornCli
                    XLT_CCONTABIL = Format(Trim(Mid(XLT_TEXTO, 21, 6)), XGT_MSKCODREDUZIDO)
                    XLT_PCR = funFormataCCusto(Trim(Mid(XLT_TEXTO, 27, 5)))
                    XLT_HISTORICO = Trim(Mid(XLT_TEXTO, 32, 20))
                    XLF_VALORLIQUIDO = Format(Trim(Mid(XLT_TEXTO, 52, 15)), "standard")
                    'XLD_DATA = CDate(Mid(XLT_TEXTO, 72, 10))
                    
                    'GRAVA NOTA FISCAL
                    XLL_FATURA = FunPegaGuardaUltimo("F")
                    XLT_NUMDOC = Format(FunPegaGuardaUltimo("D"), "A000000000")
                    
                    SubQOpenRecordset XLO_REGISTRO, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal = -1", Dinamico
                    XLO_REGISTRO.AddNew
                    
                    XLO_REGISTRO!nofi_tx_tipomov = "S"
                    XLO_REGISTRO!nofi_tx_status = "C"
                    XLO_REGISTRO!nofi_tx_serie = "U"
                    XLO_REGISTRO!nofi_tx_distribuir = "S"
                    XLO_REGISTRO!nofi_tx_tipofatura = "2"
                    XLO_REGISTRO!nofi_nr_documento = XLT_NUMDOC
                    XLO_REGISTRO!nofi_nr_fatura = XLL_FATURA
                    XLO_REGISTRO!focl_cd_FornCli = XLL_CODFORN
                    XLO_REGISTRO!tido_cd_TipoDoc = CboTipoDoc.BoundText
                    XLO_REGISTRO!nofi_tx_historico = XLT_HISTORICO
                    XLO_REGISTRO!nofi_dt_entrada = XLD_DATA
                    XLO_REGISTRO!nofi_dt_emissao = XLD_DATA
                    XLO_REGISTRO!nofi_vl_valor = XLF_VALORLIQUIDO
                    XLO_REGISTRO!nofi_tx_FolhaPagto = "S"
                    XLO_REGISTRO!empr_cd_empresa = PCodEmpresa
                    
                    XLO_REGISTRO.Update
                    Chave = XLO_REGISTRO!nofi_cd_notafiscal
                    XLO_REGISTRO.Close
                    
                    'DISTRIBUICAO
                    'Obter Código do Centro de Resultado
                    XLT_SQL = "SELECT cere_cd_pcr FROM CentroResultados WHERE cere_cd_estruturado = '" & XLT_PCR & "' and empr_cd_empresa = " & PCodEmpresa & ""
                    SubQOpenRecordset XLO_TABAUXILIAR, XLT_SQL, Estatico
                    If Not XLO_TABAUXILIAR.EOF Then
                        XLT_PCR = XLO_TABAUXILIAR!cere_cd_Pcr
                    End If
                    XLO_TABAUXILIAR.Close
                    
                    'Obter Código da Conta Contábil
                    XLT_SQL = "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido = '" & XLT_CCONTABIL & "' and empr_cd_empresa = " & PCodEmpresa & ""
                    SubQOpenRecordset XLO_TABAUXILIAR, XLT_SQL, Estatico
                    If Not XLO_TABAUXILIAR.EOF Then
                        XLT_CCONTABIL = XLO_TABAUXILIAR!plco_cd_conta
                    End If
                    XLO_TABAUXILIAR.Close
                    
                    XLT_SQL = "INSERT INTO Distribuicao(cere_cd_pcr,plco_cd_conta," & _
                                "dist_vl_valor,dist_vl_GlosaDevolucao,nofi_cd_notafiscal)" & _
                            " VALUES ('" & XLT_PCR & "','" & XLT_CCONTABIL & "'," & _
                                "" & FunTrataFloat(XLF_VALORLIQUIDO) & ",0," & Chave & ")"
                    Conexao.Execute XLT_SQL
                                
                    'DUPLICATA
                    XLT_SQL = "INSERT INTO Duplicatas(dupl_nr_duplicata,dupl_dt_vencimento," & _
                                "dupl_vl_GlosaDevolucao,dupl_vl_valor,dupl_tx_status," & _
                                "dupl_tx_tipopagrec,coco_cd_codigo," & _
                                "dupl_tx_debcred,dupl_nr_fatura)" & _
                          " VALUES ('U'," & FunNuloData(XLD_DATA, NomeSgbd) & "," & _
                                "0," & FunTrataFloat(XLF_VALORLIQUIDO) & ",'C'," & _
                                "'1'," & CboCCorrente.BoundText & "," & _
                                "'D'," & XLL_FATURA & ")"
                    Conexao.Execute XLT_SQL
                    
                    
                    '******************REGISTRA LOG DA OPERAÇÃO**************************
                    'Log do cadastro da nota fiscal
                    ReDim XGM_MATRIZLOG(9, 2) As Variant
                    
                    XGM_MATRIZLOG(0, 0) = "Nº DOC"
                    XGM_MATRIZLOG(1, 0) = "NUM FATURA"
                    XGM_MATRIZLOG(2, 0) = "SERIE"
                    XGM_MATRIZLOG(3, 0) = "VALOR"
                    XGM_MATRIZLOG(4, 0) = "STATUS"
                    XGM_MATRIZLOG(5, 0) = "FORNECEDOR"
                    XGM_MATRIZLOG(6, 0) = "DATA COMPETENCIA"
                    XGM_MATRIZLOG(7, 0) = "DATA EMISSÃO"
                    XGM_MATRIZLOG(8, 0) = "HISTORICO"
                    XGM_MATRIZLOG(0, 1) = XLT_NUMDOC
                    XGM_MATRIZLOG(1, 1) = XLL_FATURA
                    XGM_MATRIZLOG(2, 1) = "U"
                    XGM_MATRIZLOG(3, 1) = XLF_VALORLIQUIDO
                    XGM_MATRIZLOG(4, 1) = "Compromissado"
                    XGM_MATRIZLOG(5, 1) = CboFornecedor.Text
                    XGM_MATRIZLOG(6, 1) = XLD_DATA
                    XGM_MATRIZLOG(7, 1) = XLD_DATA
                    XGM_MATRIZLOG(8, 1) = FunNulo(CboHistorico.Text)
                    
                    Call subRegistraLog("TelaImportacaoFolha", "2", funCriaDescricaoLog(XGM_MATRIZLOG, IMPORTAR_FOLHA_CPF, IMPORTACAO_FOLHA))
                        
                    'Log do cadastro da duplicata
                    ReDim XGM_MATRIZLOG(7, 2) As Variant
                    
                    XGM_MATRIZLOG(0, 0) = "NUM FATURA"
                    XGM_MATRIZLOG(1, 0) = "SERIE"
                    XGM_MATRIZLOG(2, 0) = "VALOR"
                    XGM_MATRIZLOG(3, 0) = "STATUS"
                    XGM_MATRIZLOG(4, 0) = "DATA VENCIMENTO"
                    XGM_MATRIZLOG(5, 0) = "TIPO PAGTO"
                    XGM_MATRIZLOG(6, 0) = "CONTA CORRENTE"
                    XGM_MATRIZLOG(0, 1) = XLL_FATURA
                    XGM_MATRIZLOG(1, 1) = "U"
                    XGM_MATRIZLOG(2, 1) = XLF_VALORLIQUIDO
                    XGM_MATRIZLOG(3, 1) = "Compromissado"
                    XGM_MATRIZLOG(4, 1) = XLD_DATA
                    XGM_MATRIZLOG(5, 1) = "1"
                    XGM_MATRIZLOG(6, 1) = CboCCorrente.Text
                    
                    Call subRegistraLog("TelaImportacaoFolha", "2", funCriaDescricaoLog(XGM_MATRIZLOG, IMPORTAR_FOLHA_CPF, IMPORTACAO_FOLHA))
                    '*******************************************************************
                Else
                    MsgBox "CPF " & XLT_CPF & " não cadastrado!", vbCritical, "Atenção"
                    Conexao.RollbackTrans
                    funImportaFolhaPorCPF = False
                    Exit Function
                End If
            End If
            
            XLT_QTDIMPORTADA = XLT_QTDIMPORTADA + 1
            
        End If
    Wend
    
    If XLT_QTDIMPORTADA > 0 Then
    Conexao.CommitTrans
    funImportaFolhaPorCPF = True
    End If
    
    Exit Function
    
TrataErro:
    Conexao.RollbackTrans
    funImportaFolhaPorCPF = False
End Function

Private Sub CboCCorrente_Change()
    If CboCCorrente.Text <> "" Then
        DatContaCorrente.Recordset.Bookmark = CboCCorrente.SelectedItem
        TxtCCorrente.Text = CboCCorrente.BoundText
    End If
End Sub

Private Sub CboHistorico_Change()
    If CboHistorico.Text <> "" And Not IsNull(CboHistorico.SelectedItem) Then
        DatHistorico.Recordset.Bookmark = CboHistorico.SelectedItem
        TxtHistorico.Text = CboHistorico.BoundText
    End If
End Sub

Private Sub CboHistorico_KeyPress(KeyAscii As Integer)
    If Len(CboHistorico) = 50 Then
        If KeyAscii <> 8 And CboHistorico.SelLength = 0 Then
            KeyAscii = 0
            Beep
        End If
    End If
End Sub

Private Sub CboTipoDoc_Change()
    If CboTipoDoc.Text <> "" Then
        DatTipoDoc.Recordset.Bookmark = CboTipoDoc.SelectedItem
        TxtCodTipoDoc.Text = CboTipoDoc.BoundText
    End If
End Sub

Private Sub chkQualiFin_Click()
End Sub

Private Sub CmdConfirmar_Click()
    Dim ImportaArquivo As Boolean
    
    Dim iArq As Integer
    
    Set Formulario = Me

    DlgAbrirFigura.CancelError = False
    DlgAbrirFigura.FileName = DlgAbrirFigura.Filter
    DlgAbrirFigura.ShowOpen

    If DlgAbrirFigura.FileName = "" Then
        Exit Sub
    Else
        XGT_LOCALARQ = DlgAbrirFigura.FileName
        XGT_ARQUIVO = DlgAbrirFigura.FileTitle
    End If
    
    FrmMostraArquivo.Show vbModal
    ImportaArquivo = FrmMostraArquivo.ConfirmaImportacao
        
    If ImportaArquivo = True Then ' se a função for negativa, significa que já foi mostrado o flexgrid com o arquivo e o usuário cliclou sobre o botão retornar
        iArq = FreeFile
        Open XGT_LOCALARQ For Input Access Read As iArq
    Else
            Exit Sub
    End If
    
    Me.MousePointer = vbHourglass
    
    If OptNormal.Value = True Then
        If XGT_TIPOEXPFOLHA = "CR" Then 'Importação por CR (será gerado um contas a Pagar para cada CR do arquivo)
            If funImportaFolhaNormalPorCR Then
                MsgBox ("Importacao realizada c/ sucesso !")
                Unload Me
                Exit Sub
            Else
                MsgBox ("Não foi possível concluir a importacao !")
            End If
        ElseIf XGT_TIPOEXPFOLHA = "PROVISAO" Then 'Importação de Provisão por CR
            If Opt13Salario.Value = True Then 'Provisão de 13º
                If funImportaFolhaNormalPorCR Then
                    MsgBox ("Importacao realizada c/ sucesso !")
                    Unload Me
                    Exit Sub
                Else
                    MsgBox ("Não foi possível concluir a importacao !")
                End If
            ElseIf OptFerias.Value = True Then
                    If funImportaProvisaoPorCR Then
                        MsgBox ("Importacao realizada c/ sucesso !")
                        Unload Me
                        Exit Sub
                    Else
                        MsgBox ("Não foi possível concluir a importacao !")
                    End If
            ElseIf OptPis.Value = True Or OptFgts.Value = True Then  'Provisão de 13º
                If funImportaPisFgts Then
                    MsgBox ("Importacao realizada c/ sucesso !")
                    Unload Me
                    Exit Sub
                Else
                    MsgBox ("Não foi possível concluir a importacao !")
                End If
            End If
        Else
            If funImportaFolhaNormal Then
                MsgBox ("Importacao realizada c/ sucesso !")
                Unload Me
                Exit Sub
            Else
                MsgBox ("Não foi possível concluir a importacao !")
            End If
        End If
    Else
        If funImportaFolhaPorCPF = True Then
            MsgBox ("Importacao realizada c/ sucesso !")
            Unload Me
            Exit Sub
        Else
            MsgBox ("Não foi possível concluir a importacao !")
        End If
    End If
                   
    Close #1
    
    Me.MousePointer = vbDefault
End Sub

Private Sub CmdDesistir_Click()
    Unload Me
End Sub

Private Sub CmdImpFuncionarios_Click()
    Dim XLT_CPF             As String
    Dim XLT_NOME            As String
    Dim XLT_NOMECOMPLETO    As String
    Dim XLT_RUA             As String
    Dim XLT_NUMERO          As String
    Dim XLT_BAIRRO          As String
    Dim XLT_CIDADE          As String
    Dim XLT_UF              As String
    Dim XLT_CEP             As String
    Dim XLT_EMAIL           As String
    Dim XLT_FONERES         As String
    Dim XLT_FONECOM         As String
    Dim XLT_FAX             As String
    Dim XLT_CELULAR         As String
    Dim XLT_BANCO           As String
    Dim XLT_NUMAGENCIA      As String
    Dim XLT_DVAG            As String
    Dim XLT_NOMEAGENCIA     As String
    Dim XLT_CCORRENTE       As String
    Dim XLT_DVCC            As String
    Dim XLT_TEXTO           As String
    Dim XLT_TEXTOTEMP       As String
    Dim XLL_CODFORN         As Long
    Dim XLO_REGISTRO        As ADODB.Recordset
    Dim XLO_CHECAR          As ADODB.Recordset
    Dim XLO_ALTERA          As ADODB.Recordset
    Dim XLT_SQL             As String
    
    DlgAbrirFigura.CancelError = False
    DlgAbrirFigura.FileName = DlgAbrirFigura.Filter
    DlgAbrirFigura.ShowOpen
    
    If DlgAbrirFigura.FileName = "" Then
        Unload Me
        Exit Sub
    Else
        XGT_LOCALARQ = DlgAbrirFigura.FileName
        XGT_ARQUIVO = DlgAbrirFigura.FileTitle
    End If

    Open XGT_LOCALARQ For Input Access Read As #1

    '*****ESPECIFICAÇÃO DO ARQUIVO*****
    'CPF             12  001-012
    'NOME            15  013-027
    'NOME COMPLETO   40  028-067
    'RUA             35  068-102
    'NUMERO          06  103-108
    'BAIRRO          20  109-128
    'CIDADE          20  129-148
    'UF              05  149-153
    'CEP             10  154-163
    'E-MAIL          35  164-198
    'TEL RESIDENC    15  199-213
    'TEL COMERCIAL   15  214-228
    'FAX             15  229-243
    'CELULAR         15  244-258
    'BANCO           03  259-261
    'AGENCIA         08  262-269
    'DV AGENCIA      01  270-270
    'NOME AGENCIA    15  271-285
    'CONTA CORRENTE  14  286-299
    'DV C/C          01  300-300
    '***********************************

    While Not EOF(1)
        Line Input #1, XLT_TEXTO
        
        XLT_NOME = Trim(Mid(XLT_TEXTO, 13, 15))
        XLT_NOMECOMPLETO = Trim(Mid(XLT_TEXTO, 28, 40))
        XLT_RUA = Trim(Mid(XLT_TEXTO, 68, 35))
        XLT_NUMERO = Trim(Mid(XLT_TEXTO, 103, 6))
        XLT_BAIRRO = Trim(Mid(XLT_TEXTO, 109, 20))
        XLT_CIDADE = Trim(Mid(XLT_TEXTO, 129, 20))
        XLT_UF = Trim(Mid(XLT_TEXTO, 149, 5))
        XLT_CEP = Trim(Mid(XLT_TEXTO, 154, 10))
        XLT_EMAIL = Trim(Mid(XLT_TEXTO, 164, 35))
        XLT_FONERES = Trim(Mid(XLT_TEXTO, 199, 15))
        XLT_FONECOM = Trim(Mid(XLT_TEXTO, 214, 15))
        XLT_FAX = Trim(Mid(XLT_TEXTO, 229, 15))
        XLT_CELULAR = Trim(Mid(XLT_TEXTO, 244, 15))
        XLT_BANCO = Trim(Mid(XLT_TEXTO, 259, 3))
        XLT_NUMAGENCIA = Trim(Mid(XLT_TEXTO, 262, 8))
        XLT_DVAG = Trim(Mid(XLT_TEXTO, 270, 1))
        XLT_NOMEAGENCIA = Trim(Mid(XLT_TEXTO, 271, 15))
        XLT_CCORRENTE = Trim(Mid(XLT_TEXTO, 286, 14))
        XLT_DVCC = Trim(Mid(XLT_TEXTO, 300, 1))

          
        XLT_CPF = Mid(XLT_TEXTO, 1, 3) + "." + Mid(XLT_TEXTO, 4, 3) + "." + Mid(XLT_TEXTO, 7, 3) + "-" + Mid(XLT_TEXTO, 10, 2)
        
        SubQOpenRecordset XLO_CHECAR, "SELECT * FROM fornClientes WHERE focl_tx_CGCCPF = '" & XLT_CPF & "' and focl_tx_classe = 'F' and focl_tx_Tipo = 'F'", Estatico
        
        'Se retornar EOF, o funcionário ainda não existe no cadastro do Qualifin
        If XLO_CHECAR.EOF Then
            XLO_CHECAR.Close
        
            'GRAVAR FORNECEDOR
            SubQOpenRecordset XLO_REGISTRO, "SELECT * FROM fornClientes WHERE focl_cd_forncli = -1", Dinamico
            XLO_REGISTRO.AddNew
                           
            XLO_REGISTRO!focl_tx_CgcCpf = XLT_CPF
            XLO_REGISTRO!focl_tx_TipoPag = 0
            XLO_REGISTRO!focl_tx_Classe = "F"
            XLO_REGISTRO!focl_tx_tipo = "F"
            XLO_REGISTRO!focl_tx_fantasia = XLT_NOME
            XLO_REGISTRO!focl_tx_RazaoSocial = XLT_NOMECOMPLETO
            XLO_REGISTRO!focl_tx_endereco = FunTrataString(XLT_RUA)
            XLO_REGISTRO!focl_nr_porta = Mid(XLT_NUMERO, 1, 5)
            XLO_REGISTRO!focl_tx_Bairro = XLT_BAIRRO
            XLO_REGISTRO!focl_tx_cidade = XLT_CIDADE
            XLO_REGISTRO!focl_tx_email = XLT_EMAIL
            XLO_REGISTRO!focl_tx_estado = XLT_UF
            XLO_REGISTRO!focl_tx_cep = XLT_CEP
            XLO_REGISTRO!focl_tx_fone = XLT_FONERES
            XLO_REGISTRO!focl_tx_fone1 = XLT_FONECOM
            XLO_REGISTRO!focl_tx_fax = XLT_FAX
            XLO_REGISTRO!focl_tx_Celular = XLT_CELULAR
                
            XLO_REGISTRO.Update
            XLL_CODFORN = XLO_REGISTRO!focl_cd_FornCli
            XLO_REGISTRO.Close
    
            'GRAVA BANCO DO FORNECEDOR
            If XLT_BANCO <> "" Then
                'Verificar se o banco existe
                SubQOpenRecordset XLO_CHECAR, "SELECT banc_cd_codigo FROM Bancos WHERE banc_cd_codigo = " & CInt(XLT_BANCO) & "", Estatico
                If XLO_CHECAR.EOF Then
                    Conexao.Execute ("INSERT INTO Bancos (banc_cd_codigo,banc_tx_descricao,banc_vl_LinValor,banc_vl_ColValor,banc_vl_LinExt,banc_vl_ColExt,banc_vl_LinNom,banc_vl_ColNom,banc_vl_LinData,banc_vl_ColData) " & _
                                    "VALUES (" & CInt(XLT_BANCO) & ",'" & XLT_BANCO & "',0,0,0,0,0,0,0,0)")
                End If
                XLO_CHECAR.Close
                
                Conexao.Execute ("INSERT INTO Bancofornecedor" & _
                                    "(banc_cd_codigo," & _
                                    "bafo_cd_agencia," & _
                                    "bafo_nr_dag, " & _
                                    "bafo_nm_agencia, " & _
                                    "bafo_nr_conta, " & _
                                    "bafo_nr_dac, " & _
                                    "bafo_tx_padrao, " & _
                                    "focl_cd_forncli)" & _
                                " VALUES (" & CInt(XLT_BANCO) & "," & _
                                    "'" & XLT_NUMAGENCIA & "'," & _
                                    "'" & XLT_DVAG & "'," & _
                                    "'" & XLT_NOMEAGENCIA & "'," & _
                                    "'" & XLT_CCORRENTE & "'," & _
                                    "'" & XLT_DVCC & "'," & _
                                    "'S'," & _
                                    "" & XLL_CODFORN & ")")
            End If
                                
            'GRAVA PLCCUSTOSFORNCLI
            'Prepara o novo fornecedor para ser acessado por todas as empresas
            'Copia tabela de relacionamento PlCCustoFornCli atualizando os códigos para a nova empresa
            SubQOpenRecordset XLO_REGISTRO, "SELECT empr_cd_empresa FROM Empresas", Estatico
                        
            While Not XLO_REGISTRO.EOF
                Conexao.Execute ("INSERT INTO PlccustoForncli " & _
                                    "(focl_cd_forncli," & _
                                    "empr_cd_empresa) " & _
                                "VALUES (" & XLL_CODFORN & "," & _
                                    "" & XLO_REGISTRO!empr_cd_empresa & ")")
                
                XLO_REGISTRO.MoveNext
            Wend
            XLO_REGISTRO.Close
            
        Else
            'Início - Linhas de código inseridas em 27/01/09 - Patrícia
            'ATUALIZA FORNECEDOR
            
            XLT_SQL = "UPDATE fornClientes SET focl_tx_CgcCpf = '" & FunTrataString(XLT_CPF) & "', focl_tx_TipoPag = 0, focl_tx_Classe = 'F', focl_tx_tipo = 'F', " & _
                        "focl_tx_fantasia = '" & FunTrataString(XLT_NOME) & "', focl_tx_RazaoSocial =  '" & FunTrataString(XLT_NOMECOMPLETO) & "', focl_tx_endereco = '" & FunTrataString(XLT_RUA) & "', " & _
                        "focl_nr_porta = '" & Mid(XLT_NUMERO, 1, 5) & "', focl_tx_Bairro = '" & FunTrataString(XLT_BAIRRO) & "', focl_tx_cidade = '" & FunTrataString(XLT_CIDADE) & "', " & _
                        "focl_tx_email = '" & FunTrataString(XLT_EMAIL) & "', focl_tx_estado = '" & FunTrataString(XLT_UF) & "', focl_tx_cep = '" & XLT_CEP & "', focl_tx_fone = '" & XLT_FONERES & "', " & _
                        "focl_tx_fone1 = '" & XLT_FONECOM & "', focl_tx_fax = '" & XLT_FAX & "', focl_tx_Celular = '" & XLT_CELULAR & "'" & _
                        " WHERE focl_tx_CGCCPF = '" & XLT_CPF & "' and focl_tx_classe = 'F' and focl_tx_Tipo = 'F'"
            Conexao.Execute XLT_SQL
            
    
            'ATUALIZA BANCO DO FORNECEDOR
            If XLT_BANCO <> "" Then
                'Verificar se o banco existe
                SubQOpenRecordset XLO_ALTERA, "SELECT banc_cd_codigo FROM Bancos WHERE banc_cd_codigo = " & CInt(XLT_BANCO) & "", Estatico
                If XLO_ALTERA.EOF Then
                    Conexao.Execute ("INSERT INTO Bancos (banc_cd_codigo,banc_tx_descricao,banc_vl_LinValor,banc_vl_ColValor,banc_vl_LinExt,banc_vl_ColExt,banc_vl_LinNom,banc_vl_ColNom,banc_vl_LinData,banc_vl_ColData) " & _
                                    "VALUES (" & CInt(XLT_BANCO) & ",'" & XLT_BANCO & "',0,0,0,0,0,0,0,0)")
                End If
                XLO_ALTERA.Close
                
                XLT_SQL = ("UPDATE Bancofornecedor" & _
                          " SET banc_cd_codigo = " & XLT_BANCO & ", " & _
                          "bafo_cd_agencia = '" & XLT_NUMAGENCIA & "', " & _
                          "bafo_nr_dag = '" & XLT_DVAG & "', " & _
                          "bafo_nm_agencia = '" & XLT_NOMEAGENCIA & "', " & _
                          "bafo_nr_conta = '" & XLT_CCORRENTE & "', " & _
                          "bafo_nr_dac = '" & XLT_DVCC & "', " & _
                          "bafo_tx_padrao = 's' " & _
                          "WHERE focl_cd_forncli = " & XLL_CODFORN)
                
                XLT_SQL = funTrataSql(XLT_SQL)
                Conexao.Execute XLT_SQL
                          
            End If
            'Fim 27/01/09 - Patrícia
            XLO_CHECAR.Close
        End If
        
        '******************REGISTRA LOG DA OPERAÇÃO**************************
        ReDim XGM_MATRIZLOG(5, 2) As Variant
        
        XGM_MATRIZLOG(0, 0) = "CPF/CNPJ"
        XGM_MATRIZLOG(1, 0) = "Razão Social"
        XGM_MATRIZLOG(2, 0) = "Banco"
        XGM_MATRIZLOG(3, 0) = "Agência"
        XGM_MATRIZLOG(4, 0) = "Conta Corrente"
        XGM_MATRIZLOG(0, 1) = XLT_CPF
        XGM_MATRIZLOG(1, 1) = XLT_NOMECOMPLETO
        XGM_MATRIZLOG(2, 1) = XLT_BANCO
        XGM_MATRIZLOG(3, 1) = XLT_NOMEAGENCIA & " - " & XLT_NUMAGENCIA & "-" & XLT_DVAG
        XGM_MATRIZLOG(4, 1) = XLT_CCORRENTE & "-" & XLT_DVCC
        
        Call subRegistraLog("TelaImportacaoFolha", "1", funCriaDescricaoLog(XGM_MATRIZLOG, IMPORTACAO_FOLHA_FUNCIONARIOS, IMPORTACAO_FOLHA))
        '*******************************************************************

    Wend
    
    MsgBox ("Importacao de funcionários realizada c/ sucesso !")
    Close #1
End Sub

Private Sub CmdLimparHistorico_Click()
  CboHistorico.BoundText = 0
  CboHistorico.Text = ""
End Sub

Private Sub Form_Activate()
  Set Formulario = Me

  If XGT_TIPOEXPFOLHA = "Geral" Then
    FraCondPagto.Visible = False
    FraOpcoes.Visible = False
    FraProvisao.Visible = False
  ElseIf XGT_TIPOEXPFOLHA = "PROVISAO" Then
    ChkMascara.Value = 1
    FraProvisao.Visible = False
    FrmImportaFolha.Caption = "Importação de Provisão"
  ElseIf XGT_TIPOEXPFOLHA = "CR" Then
    ChkMascara.Value = 1
    FrmImportaFolha.Caption = "Importação de Folha de Pagto por CR"
    FraProvisao.Left = FraCondPagto.Left
    FraCondPagto.Visible = False
    FraProvisao.Visible = True
  End If
End Sub

Private Sub Form_Load()
    Dim XLT_SQL As String
  
    subManutencaoJanelasAtivas "I", "FrmImportaFolha"
  
    subConectarControleDadosNV DatTipoDoc, "SELECT * FROM Tipodocumentos WHERE ((tido_tx_sigla IS NULL) or tido_tx_sigla='RA' or tido_tx_sigla='NF' or tido_tx_sigla='NFCF' or tido_tx_sigla='NFF' or tido_tx_sigla='NFS'  or tido_tx_sigla='NFFS') ORDER BY tido_tx_descricao", Estatico
    subConectarControleDadosNV DatContaCorrente, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    subConectarControleDadosNV DatHistorico, "SELECT * FROM Historicos WHERE hist_tx_Tipo = 'D' ORDER BY hist_tx_descricao", Estatico
    subConectarControleDadosNV DatFornecedor, "SELECT * FROM ConsGENFornCli WHERE focl_tx_classe = 'F' and empr_cd_empresa = " & PCodEmpresa & " ORDER BY focl_tx_razaosocial ", Estatico
End Sub

Private Sub Opt13Salario_Click()
    CboTipoDoc.Enabled = True
    TxtCodTipoDoc.Enabled = True
    TxtHistorico.Enabled = True
    CboHistorico.Enabled = True
    CboFornecedor.Enabled = True
    TxtCCorrente.Enabled = True
    CboCCorrente.Enabled = True
    LblNomeFantasia.Enabled = True
    LblHistorico.Enabled = True
    LblCCorrente.Enabled = True
    LblTipoDoc.Enabled = True
End Sub

Private Sub OptFerias_Click()
    CboTipoDoc.Enabled = False
    TxtCodTipoDoc.Enabled = False
    TxtHistorico.Enabled = False
    CboHistorico.Enabled = False
    CboFornecedor.Enabled = False
    TxtCCorrente.Enabled = False
    CboCCorrente.Enabled = False
    LblNomeFantasia.Enabled = False
    LblHistorico.Enabled = False
    LblCCorrente.Enabled = False
    LblTipoDoc.Enabled = False
End Sub

Private Sub OptFeriasRescisoes_Click()
    CboFornecedor.Enabled = False
    CboHistorico.Enabled = False
End Sub

Private Sub OptFgts_Click()
    CboTipoDoc.Enabled = True
    TxtCodTipoDoc.Enabled = True
    TxtHistorico.Enabled = True
    CboHistorico.Enabled = True
    CboFornecedor.Enabled = True
    TxtCCorrente.Enabled = True
    CboCCorrente.Enabled = True
    LblNomeFantasia.Enabled = True
    LblHistorico.Enabled = True
    LblCCorrente.Enabled = True
    LblTipoDoc.Enabled = True
End Sub

Private Sub OptNormal_Click()
    CboFornecedor.Enabled = True
    CboHistorico.Enabled = True
End Sub

Private Sub OptPis_Click()
    CboTipoDoc.Enabled = True
    TxtCodTipoDoc.Enabled = True
    TxtHistorico.Enabled = True
    CboHistorico.Enabled = True
    CboFornecedor.Enabled = True
    TxtCCorrente.Enabled = True
    CboCCorrente.Enabled = True
    LblNomeFantasia.Enabled = True
    LblHistorico.Enabled = True
    LblCCorrente.Enabled = True
    LblTipoDoc.Enabled = True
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

Private Sub TxtCodTipoDoc_GotFocus()
    Call subSelecionaTXT(TxtCodTipoDoc)
End Sub

Private Sub TxtCodTipoDoc_LostFocus()
    If TxtCodTipoDoc.Text <> "" Then
        CboTipoDoc.BoundText = TxtCodTipoDoc.Text
        If CboTipoDoc.Text = "" Then
            MsgBox "Não existe Tipo de Documento com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            TxtCodTipoDoc.SetFocus
        End If
    End If
End Sub
