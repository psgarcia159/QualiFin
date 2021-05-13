VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelLog 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "LOG das principais rotinas"
   ClientHeight    =   2760
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5445
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelLog.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2760
   ScaleWidth      =   5445
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtPalavraChave 
      Height          =   285
      Left            =   1440
      TabIndex        =   14
      Top             =   1920
      Width           =   3495
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   285
      Left            =   4185
      TabIndex        =   9
      Top             =   2400
      Width           =   1080
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   285
      Left            =   2880
      TabIndex        =   8
      Top             =   2400
      Width           =   1200
   End
   Begin VB.ComboBox CboModulo 
      Height          =   315
      ItemData        =   "FrmRelLog.frx":2AFA
      Left            =   780
      List            =   "FrmRelLog.frx":2B07
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   1425
      Width           =   4215
   End
   Begin VB.Frame fraPeriodo 
      Caption         =   "Periodo"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   795
      Left            =   105
      TabIndex        =   0
      Top             =   105
      Width           =   5280
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   900
         TabIndex        =   1
         Top             =   300
         Width           =   1500
         _ExtentX        =   2646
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
         CustomFormat    =   "dd/MM/yyyy"
         Format          =   68681729
         CurrentDate     =   38601.6883912037
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3420
         TabIndex        =   2
         Top             =   300
         Width           =   1500
         _ExtentX        =   2646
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
         CustomFormat    =   "dd/MM/yyyy"
         Format          =   68681729
         CurrentDate     =   38601.6878935185
      End
      Begin VB.Label LblInicio 
         Alignment       =   1  'Right Justify
         Caption         =   "Inicio:"
         Height          =   195
         Left            =   300
         TabIndex        =   4
         Top             =   360
         Width           =   495
      End
      Begin VB.Label LblFim 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         Height          =   195
         Left            =   3000
         TabIndex        =   3
         Top             =   360
         Width           =   315
      End
   End
   Begin Threed.SSCommand CmdLimpaModulo 
      Height          =   330
      Left            =   5010
      TabIndex        =   6
      Top             =   1425
      Width           =   345
      _Version        =   65536
      _ExtentX        =   609
      _ExtentY        =   582
      _StockProps     =   78
      MouseIcon       =   "FrmRelLog.frx":2B34
      Picture         =   "FrmRelLog.frx":2F86
   End
   Begin Threed.SSCommand CmdLimpaUsuario 
      Height          =   330
      Left            =   5010
      TabIndex        =   10
      Top             =   990
      Width           =   345
      _Version        =   65536
      _ExtentX        =   609
      _ExtentY        =   582
      _StockProps     =   78
      MouseIcon       =   "FrmRelLog.frx":3098
      Picture         =   "FrmRelLog.frx":34EA
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   1935
      Top             =   900
      Visible         =   0   'False
      Width           =   2220
      _ExtentX        =   3916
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
      Caption         =   "Adodc1"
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
   Begin MSDataListLib.DataCombo CboUsuario 
      Bindings        =   "FrmRelLog.frx":35FC
      DataField       =   "func_cd_Operador"
      Height          =   330
      Left            =   780
      TabIndex        =   12
      Top             =   990
      Width           =   4215
      _ExtentX        =   7435
      _ExtentY        =   582
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "func_tx_Nome"
      BoundColumn     =   "func_cd_Operador"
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
      Caption         =   "Palavra - Chave:"
      Height          =   255
      Left            =   120
      TabIndex        =   13
      Top             =   1920
      Width           =   1335
   End
   Begin VB.Label LblUsuario 
      Alignment       =   1  'Right Justify
      Caption         =   "Usuário:"
      Height          =   195
      Left            =   120
      TabIndex        =   11
      Top             =   1050
      Width           =   615
   End
   Begin VB.Label LblModulo 
      Alignment       =   1  'Right Justify
      Caption         =   "Módulo:"
      Height          =   195
      Left            =   120
      TabIndex        =   5
      Top             =   1485
      Width           =   615
   End
End
Attribute VB_Name = "FrmRelLog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CboUsuario_Click(Area As Integer)
    If CboUsuario.Text <> "" Then
        Adodc1.Recordset.Bookmark = CboUsuario.SelectedItem
    End If
End Sub

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub CmdImprimir_Click()
  Dim XLT_FILTROPERIODO As String
  Dim XLT_FiltroModulo As String
  Dim XLT_FiltroUsuario As String
   Dim XLT_PalavraChave As String
  Dim XLT_DTINICIO As String
  Dim XLT_DTFIM As String

  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""

  XLT_DTINICIO = funNuloDataHora(dtpInicio.Value, NomeSgbd, "I")
  XLT_DTFIM = funNuloDataHora(dtpFim.Value, NomeSgbd, "F")
    
  'FILTRO DO PERÍODO
  If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = "log_dt_Hora >= " & XLT_DTINICIO & " AND log_dt_Hora <= " & XLT_DTFIM & " AND "
    XLT_FILTROPERIODO = "De " & Format(dtpInicio.Value, "dd/MM/yyyy") & " até " & Format(dtpFim.Value, "dd/MM/yyyy")
  ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
    XGT_SELECAO = "log_dt_Hora >= " & XLT_DTINICIO & " AND "
    XLT_FILTROPERIODO = "A partir de " & Format(dtpInicio.Value, "dd/MM/yyyy")
  ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = " log_dt_Hora <= " & XLT_DTFIM & " AND "
    XLT_FILTROPERIODO = "Até " & Format(dtpFim.Value, "dd/MM/yyyy")
  Else
    XLT_FILTROPERIODO = "Geral"
  End If
  
  'FILTRO DO MÓDULO
  If CboModulo.ListIndex <> 0 Then
    XGT_SELECAO = XGT_SELECAO & "roti_tx_Modulo = '" & CboModulo.Text & "' AND "
    XLT_FiltroModulo = "Módulo: " & CboModulo.Text
  Else
    XLT_FiltroModulo = "Todos os Módulos"
  End If
  
  
  'FILTRO DO USUÁRIO
  If CboUsuario.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & " func_cd_Operador = '" & CboUsuario.BoundText & "' AND "
    XLT_FiltroUsuario = "Usuário: " & CboUsuario.Text
  Else
    XLT_FiltroUsuario = "Todos os Usuários"
  End If
  
  If txtPalavraChave.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & " log_tx_descricao like '%" & txtPalavraChave.Text & "%' AND "
    XLT_PalavraChave = "Palavra Chave: " & txtPalavraChave.Text
  End If
  
  
  'Abre o recordset
  If XGT_SELECAO = "" Then
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsGENLog")
  Else
    XGT_SELECAO = Mid(XGT_SELECAO, 1, Len(XGT_SELECAO) - 4)
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsGENLog WHERE " & XGT_SELECAO)
  End If
  
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem lançamentos para o período escolhido", vbInformation, _
      "Relatório sem dados"
    Exit Sub
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Carrega o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelLog.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FiltroPeriodo").Text = Chr(34) & XLT_FILTROPERIODO & Chr(34)
    .GetItemByName("FiltroModulo").Text = Chr(34) & XLT_FiltroModulo & Chr(34)
    .GetItemByName("FiltroUsuario").Text = Chr(34) & XLT_FiltroUsuario & Chr(34)
    .GetItemByName("PalavraChave").Text = Chr(34) & XLT_PalavraChave & Chr(34)
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
End Sub

Private Sub CmdLimpaModulo_Click()
  CboModulo.ListIndex = 0
End Sub

Private Sub CmdLimpaUsuario_Click()
    CboUsuario.Text = ""
End Sub

Private Sub Form_Load()
  Set Formulario = Me
  dtpInicio.Value = Now
  dtpFim.Value = Now
  If XGB_PCAPI Then CboModulo.AddItem "QualiCAPI"
  If XGB_PQUALIFIN Then CboModulo.AddItem "QualiFin"
  If XGB_PQUALIEST Then CboModulo.AddItem "QualiMat"
  CboModulo.ListIndex = 0
  
  subConectarControleDadosNV Adodc1, "SELECT func_cd_Operador, func_tx_Nome " & _
                        "FROM FUNCIONARIOS ORDER BY func_tx_Nome", Estatico
End Sub
