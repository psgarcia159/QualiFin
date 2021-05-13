VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmImportaCA 
   Caption         =   "Importação de dados do MFIN para o QUALIFIN"
   ClientHeight    =   3030
   ClientLeft      =   2205
   ClientTop       =   3000
   ClientWidth     =   6585
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   3030
   ScaleWidth      =   6585
   Begin Threed.SSPanel PanEmpresas 
      Height          =   1740
      Left            =   600
      TabIndex        =   2
      Top             =   510
      Visible         =   0   'False
      Width           =   5385
      _Version        =   65536
      _ExtentX        =   9499
      _ExtentY        =   3069
      _StockProps     =   15
      BackColor       =   12640511
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.CommandButton CmdProcuraBD 
         Caption         =   "&Procura"
         Height          =   270
         Left            =   3240
         TabIndex        =   8
         Top             =   1365
         Width           =   1005
      End
      Begin VB.CommandButton CmdContinua 
         Caption         =   "Continuar"
         Enabled         =   0   'False
         Height          =   270
         Left            =   4290
         TabIndex        =   5
         Top             =   1365
         Width           =   1005
      End
      Begin MSDataListLib.DataCombo CboEmpresas 
         Bindings        =   "FrmImportaCA.frx":0000
         Height          =   315
         Left            =   1350
         TabIndex        =   3
         Top             =   390
         Width           =   3960
         _ExtentX        =   6985
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "empr_tx_fantasia"
         BoundColumn     =   "empr_cd_empresa"
         Text            =   "CboEmpresas"
      End
      Begin MSAdodcLib.Adodc DatEmpresas 
         Height          =   330
         Left            =   135
         Top             =   1350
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
         Caption         =   "DatEmpresas"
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
      Begin Threed.SSPanel TxtArquivoBD 
         DataField       =   "RaizBanco"
         DataSource      =   "DataPadroes"
         Height          =   375
         Left            =   1350
         TabIndex        =   6
         Top             =   870
         Width           =   3945
         _Version        =   65536
         _ExtentX        =   6959
         _ExtentY        =   661
         _StockProps     =   15
         BackColor       =   12640511
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BorderWidth     =   1
         BevelOuter      =   1
         BevelInner      =   1
         Alignment       =   1
      End
      Begin MSComDlg.CommonDialog DlgAbrirFigura 
         Left            =   0
         Top             =   0
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin MSMask.MaskEdBox MskPlanoC 
         Height          =   285
         Left            =   3495
         TabIndex        =   9
         Top             =   45
         Visible         =   0   'False
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   503
         _Version        =   393216
         MaxLength       =   8
         Mask            =   "99.99.99"
         PromptChar      =   " "
      End
      Begin MSMask.MaskEdBox MskPcr 
         Height          =   285
         Left            =   0
         TabIndex        =   10
         Top             =   0
         Visible         =   0   'False
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   503
         _Version        =   393216
         MaxLength       =   8
         Mask            =   "99.99.99"
         PromptChar      =   " "
      End
      Begin MSMask.MaskEdBox MskCep 
         Height          =   315
         Left            =   0
         TabIndex        =   11
         Top             =   0
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Mask            =   "##.###-###"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MskTelefone 
         Height          =   315
         Left            =   0
         TabIndex        =   12
         Top             =   0
         Width           =   1740
         _ExtentX        =   3069
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   15
         Mask            =   "(####)####-####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox TxtCgc 
         Height          =   315
         Left            =   0
         TabIndex        =   13
         Top             =   0
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   19
         PromptChar      =   "_"
      End
      Begin VB.Label Label19 
         BackColor       =   &H00C0E0FF&
         Caption         =   "Nome Arquivo:"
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
         TabIndex        =   7
         Top             =   915
         Width           =   1290
      End
      Begin VB.Label LblEmpresas 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         Caption         =   "Empresas:"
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
         Left            =   390
         TabIndex        =   4
         Top             =   435
         Width           =   915
      End
   End
   Begin Threed.SSPanel PanMensagem 
      Height          =   690
      Left            =   1485
      TabIndex        =   1
      Top             =   900
      Width           =   3585
      _Version        =   65536
      _ExtentX        =   6324
      _ExtentY        =   1217
      _StockProps     =   15
      Caption         =   "Importando Banco de Dados"
      ForeColor       =   12582912
      BackColor       =   12632256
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
   Begin VB.CommandButton CmdDesistir 
      Caption         =   "Desistir"
      Height          =   345
      Left            =   3435
      TabIndex        =   0
      Top             =   2595
      Width           =   1335
   End
End
Attribute VB_Name = "FrmImportaCA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmdContinua_Click()
    Dim XLT_CODESTRUT   As String
    Dim XLT_CODREDUZIDO As String
    Dim XLT_DESCCONTABIL As String
    Dim XLT_TIPO        As String
    Dim XLT_RECDESP     As String
    Dim XLI_ULTNIVEL    As Integer
    Dim XLI_TAMNIVEL    As Integer
    Dim XLT_CODESTRUTSM As String
    Dim XLI_X           As Integer
    Dim XLT_CARACTER    As String
    Dim XLT_NATUREZA    As String
    Dim XLT_ORCAMENTO   As String
    Dim XLT_EMPRESA     As String
    Dim XLT_ULTCR       As String
    Dim ResPadrao       As Object
    
    'PanEmpresas.Visible = False
    
    XLT_EMPRESA = CboEmpresas.BoundText
    
    'Gravação do Plano de Contas
    PanMensagem.Caption = "Importando Plano de Contas"
    subQOpenRecordset2 ResPadrao, "SELECT * FROM PContas-CA ORDER BY CodEstruturado", Estatico
    
    While Not ResPadrao.EOF
        XLT_CODESTRUT = ResPadrao!CodEstruturado
        XLT_CODREDUZIDO = ResPadrao!CodReduzido
        XLT_DESCCONTABIL = ResPadrao!DescContabil
        XLT_TIPO = ResPadrao!Anal_Sint
        XLT_RECDESP = ResPadrao!Deb_Cred
        XLI_ULTNIVEL = FunDefineUltimoNivel(XLT_CODESTRUT)
        XLI_TAMNIVEL = FunTamanhoNivel(XLT_CODESTRUT, XLI_ULTNIVEL)
        XLT_CODESTRUTSM = ""
        For XLI_X = 1 To Len(Trim(XLT_CODESTRUT))
            XLT_CARACTER = Mid(XLT_CODESTRUT, XLI_X, 1)
            If XLT_CARACTER <> "." Then
                XLT_CODESTRUTSM = XLT_CODESTRUTSM & XLT_CARACTER
            End If
        Next
        If Left(XLT_CODESTRUT, 1) = "1" Then
            XLT_NATUREZA = "1"
        ElseIf Left(XLT_CODESTRUT, 1) = "2" Then
            XLT_NATUREZA = "2"
        ElseIf Left(XLT_CODESTRUT, 1) = "3" Then
            XLT_NATUREZA = "3"
        ElseIf Left(XLT_CODESTRUT, 1) = "4" Then
            XLT_NATUREZA = "4"
        Else
            XLT_NATUREZA = "4"
        End If
        XLT_ORCAMENTO = "N"
        
        XLT_ULTCR = Trim(Str(FunPegaUltimo("ulti_cd_planoccr")))
        Call subGuardaUltimo("ulti_cd_planoccr", CLng(XLT_ULTCR))
        XGT_SQL = "INSERT INTO PlanoContas (" & _
                     "plco_cd_conta, " & _
                     "plco_cd_CodReduzido, " & _
                     "plco_cd_estruturado, " & _
                     "plco_tx_desccontabil, " & _
                     "plco_tx_recdesp, " & _
                     "plco_cd_ultnivel, " & _
                     "plco_tx_tipo, " & _
                     "empr_cd_empresa, " & _
                     "plco_nr_TamNivel, " & _
                     "natu_cd_Natureza, " & _
                     "plco_cd_EstrutSM, " & _
                     "plco_tx_orcamento) "
         XGT_SQL = XGT_SQL + "VALUES ('" & _
                     XLT_ULTCR & "', '" & _
                     XLT_CODREDUZIDO & "','" & _
                     XLT_CODESTRUT & "','" & _
                     XLT_DESCCONTABIL & "','" & _
                     XLT_RECDESP & "'," & _
                     XLI_ULTNIVEL & ",'" & _
                     XLT_TIPO & "', " & _
                     XLT_EMPRESA & ", " & _
                     XLI_TAMNIVEL & ", " & _
                     XLT_NATUREZA & ", '" & _
                     XLT_CODESTRUTSM & "', '" & _
                     XLT_ORCAMENTO & "')"
        Conexao.Execute XGT_SQL
        
        ResPadrao.MoveNext
    Wend
    PanMensagem.Caption = "Importação Realizada com Sucesso!"
    CmdDesistir.Caption = "&Sair"
End Sub

Private Sub CmdDesistir_Click()
    Unload Me
End Sub



Private Sub CmdProcuraBD_Click()
    Dim GuardaCaminho As String
    DlgAbrirFigura.Action = 1
    GuardaCaminho = TxtArquivoBD.Caption
    If DlgAbrirFigura.FileName <> "" Then
        GuardaCaminho = DlgAbrirFigura.FileName
    End If
        
    'If UCase$(Mid(GuardaCaminho, (Len(GuardaCaminho) - 11), 12)) = "QUALIFIN.MDB" Then
        TxtArquivoBD.Caption = GuardaCaminho
    'End If

    ConexaoMfin.Provider = "Microsoft.Jet.OLEDB.4.0"
    'ConexaoMfin.Open App.Path & "\mfin.mdb", "admin", ""
    ConexaoMfin.Open GuardaCaminho, "admin", ""

    CmdContinua.Enabled = True
End Sub
Private Sub Form_Load()
    MskPlanoC.Mask = ""
    MskPlanoC.Text = ""
    MskPlanoC.Mask = pPlanoCmascara
    
    MskPcr.Mask = ""
    MskPcr.Text = ""
    MskPcr.Mask = pPCRmascara
      
    subConectarControleDadosNV DatEmpresas, "SELECT * FROM Empresas", Estatico

End Sub








