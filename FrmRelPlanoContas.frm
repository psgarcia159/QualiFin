VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FrmRelPlanoContas 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Plano de Contas"
   ClientHeight    =   3000
   ClientLeft      =   1740
   ClientTop       =   2760
   ClientWidth     =   8205
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelPlanoContas.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3000
   ScaleWidth      =   8205
   StartUpPosition =   2  'CenterScreen
   Begin Threed.SSPanel PanNumPagina 
      Height          =   810
      Left            =   60
      TabIndex        =   11
      Top             =   1560
      Width           =   8055
      _Version        =   65536
      _ExtentX        =   14208
      _ExtentY        =   1429
      _StockProps     =   15
      BackColor       =   14215660
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.Frame FraLivro 
         Caption         =   "Paginação especial para livros (Razão/Diário)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   600
         Left            =   120
         TabIndex        =   12
         Top             =   120
         Width           =   7830
         Begin VB.TextBox TxtNumPagina 
            Height          =   285
            Left            =   2205
            TabIndex        =   13
            Top             =   225
            Width           =   780
         End
         Begin VB.Label LblNumPagina 
            Caption         =   "Nº da 1ª página:"
            Height          =   240
            Left            =   945
            TabIndex        =   14
            Top             =   270
            Width           =   1230
         End
      End
   End
   Begin MSAdodcLib.Adodc DatContaFim 
      Height          =   330
      Left            =   3000
      Top             =   840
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
      Caption         =   "DatContaFim"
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
   Begin MSAdodcLib.Adodc DatContaIni 
      Height          =   330
      Left            =   3000
      Top             =   480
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
      Caption         =   "DatContaIni"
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
   Begin VB.Frame FraContas 
      Caption         =   "Contas:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1275
      Left            =   60
      TabIndex        =   8
      Top             =   120
      Width           =   8055
      Begin Threed.SSPanel pnlContas 
         Height          =   975
         Left            =   120
         TabIndex        =   9
         Top             =   240
         Width           =   7815
         _Version        =   65536
         _ExtentX        =   13785
         _ExtentY        =   1720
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
         BorderWidth     =   1
         BevelOuter      =   0
         Begin Threed.SSCommand CmdLimparIni 
            Height          =   330
            Left            =   7440
            TabIndex        =   6
            Top             =   120
            Width           =   345
            _Version        =   65536
            _ExtentX        =   609
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmRelPlanoContas.frx":2AFA
            Picture         =   "FrmRelPlanoContas.frx":2F4C
         End
         Begin MSMask.MaskEdBox MskcontaIni 
            Height          =   330
            Left            =   1080
            TabIndex        =   0
            Top             =   120
            Width           =   795
            _ExtentX        =   1402
            _ExtentY        =   582
            _Version        =   393216
            PromptInclude   =   0   'False
            MaxLength       =   7
            PromptChar      =   "_"
         End
         Begin Threed.SSCommand CmdLimparFim 
            Height          =   330
            Left            =   7440
            TabIndex        =   7
            Top             =   540
            Width           =   345
            _Version        =   65536
            _ExtentX        =   609
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmRelPlanoContas.frx":305E
            Picture         =   "FrmRelPlanoContas.frx":34B0
         End
         Begin MSMask.MaskEdBox MskcontaFim 
            Height          =   330
            Left            =   1080
            TabIndex        =   2
            Top             =   540
            Width           =   795
            _ExtentX        =   1402
            _ExtentY        =   582
            _Version        =   393216
            PromptInclude   =   0   'False
            MaxLength       =   7
            PromptChar      =   "_"
         End
         Begin MSDataListLib.DataCombo CboContasIni 
            Bindings        =   "FrmRelPlanoContas.frx":35C2
            Height          =   330
            Left            =   1920
            TabIndex        =   1
            Top             =   120
            Width           =   5505
            _ExtentX        =   9710
            _ExtentY        =   582
            _Version        =   393216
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
         Begin MSDataListLib.DataCombo CboContasFim 
            Bindings        =   "FrmRelPlanoContas.frx":35DC
            Height          =   330
            Left            =   1920
            TabIndex        =   3
            Top             =   540
            Width           =   5505
            _ExtentX        =   9710
            _ExtentY        =   582
            _Version        =   393216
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
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Conta Inicial:"
            Height          =   195
            Left            =   0
            TabIndex        =   15
            Top             =   120
            Width           =   1035
         End
         Begin VB.Label LblContaPL 
            Alignment       =   1  'Right Justify
            Caption         =   "Conta Final:"
            Height          =   195
            Left            =   90
            TabIndex        =   10
            Top             =   600
            Width           =   915
         End
      End
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   5600
      TabIndex        =   4
      Top             =   2520
      Width           =   1215
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   6900
      TabIndex        =   5
      Top             =   2520
      Width           =   1215
   End
End
Attribute VB_Name = "FrmRelPlanoContas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()

'Configurando o formulário de acordo com o relatório escolhido.
  Set Formulario = Me


subConectarControleDados DatContaIni, _
  "SELECT * FROM ConsGENPCcombo_CodEst where empr_cd_empresa = " & PCodEmpresa & " ORDER BY plco_cd_Estruturado", Estatico
subConectarControleDados DatContaFim, _
  "SELECT * FROM ConsGENPCcombo_CodEst where empr_cd_empresa = " & PCodEmpresa & " ORDER BY plco_cd_Estruturado", Estatico

End Sub

Private Sub CboContasFim_Change()
  If CboContasFim.Text <> "" Then
    DatContaFim.Recordset.Bookmark = CboContasFim.SelectedItem
    MskcontaFim.Text = CboContasFim.BoundText
  End If
End Sub

Private Sub CboContasIni_Change()
  If CboContasIni.Text <> "" Then
    DatContaIni.Recordset.Bookmark = CboContasIni.SelectedItem
    MskcontaIni.Text = CboContasIni.BoundText
  End If
End Sub

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub CmdImprimir_Click()
  
  Dim XLT_FiltroContas As String
  
  XGT_SELECAO = ""
  
  
  'CONTA INICIAL E FINAL
  If CboContasIni <> "" And CboContasFim <> "" Then
    XGT_SELECAO = XGT_SELECAO & "  AND plco_cd_estruturado >= '" & DatContaIni.Recordset("plco_cd_estruturado").Value & "' " & _
      "AND plco_cd_estruturado <= '" & DatContaFim.Recordset("plco_cd_estruturado").Value & "'"
    XLT_FiltroContas = "CONTA INICIAL: " & CboContasIni.Text & "    -    CONTA FINAL: " & CboContasFim.Text
  ElseIf CboContasIni <> "" And CboContasFim = "" Then
    XGT_SELECAO = XGT_SELECAO & " AND plco_cd_estruturado >= '" & DatContaIni.Recordset("plco_cd_estruturado").Value & "' "
    XLT_FiltroContas = "CONTA INICIAL: " & CboContasIni.Text
  ElseIf CboContasIni = "" And CboContasFim <> "" Then
    XGT_SELECAO = XGT_SELECAO & " AND plco_cd_estruturado <= '" & DatContaFim.Recordset("plco_cd_estruturado").Value & "' "
    XLT_FiltroContas = "CONTA FINAL: " & CboContasFim.Text
 Else
    XLT_FiltroContas = "Todas as Contas"
  End If
  
  XGT_CONJUNCAO = " AND"
  
'  'Filtro da empresa
'  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & " empr_cd_empresa = " & PCodEmpresa
  
  'Abre o recordset
  If XGT_SELECAO = "" Then
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM PlanoContas WHERE empr_cd_empresa = " & PCodEmpresa & " order by plco_cd_estruturado")
  Else
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM PlanoContas WHERE empr_cd_empresa = " & PCodEmpresa & XGT_SELECAO & " order by plco_cd_estruturado")
  End If
  
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existe nenhuma conta cadastrada!", vbInformation, _
      "Relatório sem dados"
    Exit Sub
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Carrega o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelPlanoContas.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FiltroContas").Text = Chr(34) & XLT_FiltroContas & Chr(34)
    .GetItemByName("NumPagina1").Text = Chr(34) & TxtNumPagina.Text & Chr(34)
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With

End Sub

Private Sub CmdLimparFim_Click()
  CboContasFim.BoundText = 0
  CboContasFim.Text = ""
  MskcontaFim.Text = ""
End Sub

Private Sub CmdLimparIni_Click()
  CboContasIni.BoundText = 0
  CboContasIni.Text = ""
  MskcontaIni.Text = ""
End Sub

Private Sub MskcontaFim_LostFocus()
  If MskcontaFim.Text <> "" Then
    CboContasFim.BoundText = MskcontaFim.Text
    If CboContasFim.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
      MskcontaFim.SetFocus
    End If
  End If
End Sub

Private Sub MskcontaIni_LostFocus()
  If MskcontaIni.Text <> "" Then
    CboContasIni.BoundText = MskcontaIni.Text
    If CboContasIni.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
      MskcontaIni.SetFocus
    End If
  End If
End Sub
