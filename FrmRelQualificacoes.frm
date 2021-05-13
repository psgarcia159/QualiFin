VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmRelQualificacoes 
   Caption         =   "Qualificações"
   ClientHeight    =   2520
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7335
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   2520
   ScaleWidth      =   7335
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton BtnCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   6000
      TabIndex        =   8
      Top             =   2040
      Width           =   1215
   End
   Begin VB.CommandButton BtnImprimir 
      Caption         =   "Imprimir..."
      Height          =   375
      Left            =   4560
      TabIndex        =   7
      Top             =   2040
      Width           =   1335
   End
   Begin MSAdodcLib.Adodc DatFornecedor 
      Height          =   330
      Left            =   360
      Top             =   2160
      Visible         =   0   'False
      Width           =   2055
      _ExtentX        =   3625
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
   Begin VB.Frame FrmQualificacoes 
      Caption         =   "Qualificações"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   7095
      Begin VB.CheckBox ChkDesmarcarTodas 
         Caption         =   "Desmarcar Todas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   255
         Left            =   5160
         TabIndex        =   11
         Top             =   720
         Visible         =   0   'False
         Width           =   1815
      End
      Begin VB.CheckBox ChkMarcarTodas 
         Caption         =   "Marcar Todas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   255
         Left            =   5160
         TabIndex        =   10
         Top             =   720
         Width           =   1815
      End
      Begin VB.CheckBox ChkFornExclusivo 
         Caption         =   "Fornecedor Exclusivo"
         Height          =   195
         Left            =   3240
         TabIndex        =   4
         Top             =   720
         Width           =   1935
      End
      Begin VB.CheckBox ChkNQualificado 
         Caption         =   "Não Qualificado"
         Height          =   195
         Left            =   3240
         TabIndex        =   3
         Top             =   360
         Width           =   1575
      End
      Begin VB.CheckBox ChkRQualificado 
         Caption         =   "Qualificado com Restrinção"
         Height          =   195
         Left            =   840
         TabIndex        =   2
         Top             =   720
         Width           =   2415
      End
      Begin VB.CheckBox ChkQualificado 
         Caption         =   "Qualificado"
         Height          =   195
         Left            =   840
         TabIndex        =   1
         Top             =   360
         Width           =   1335
      End
   End
   Begin Threed.SSCommand CmdLimpar 
      Height          =   315
      Left            =   6960
      TabIndex        =   9
      Top             =   1560
      Width           =   315
      _Version        =   65536
      _ExtentX        =   556
      _ExtentY        =   556
      _StockProps     =   78
      MouseIcon       =   "FrmRelQualificacoes.frx":0000
      Picture         =   "FrmRelQualificacoes.frx":0452
   End
   Begin MSDataListLib.DataCombo CboFornecedor 
      Bindings        =   "FrmRelQualificacoes.frx":0564
      DataSource      =   "DatFornecedor"
      Height          =   315
      Left            =   1200
      TabIndex        =   5
      Top             =   1560
      Width           =   5625
      _ExtentX        =   9922
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "focl_tx_RazaoSocial"
      BoundColumn     =   "focl_cd_forncli"
      Text            =   "CboFornecedor"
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
   Begin VB.Label LblFornecedor 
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
      Height          =   375
      Left            =   120
      TabIndex        =   6
      Top             =   1560
      Width           =   1095
   End
End
Attribute VB_Name = "FrmRelQualificacoes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub BtnCancelar_Click()
    Unload Me
End Sub

Private Sub BtnImprimir_Click()
  
  Dim FiltroForn As String
  Dim FiltroStatus As String  'Armazenar filtro do status p/ relatório
  Dim XLT_STATUS As String
  Dim XLT_STATUS2 As String
  Dim XLT_STATUS3 As String
  
    
  FrmRelQualificacoes.MousePointer = vbHourglass
  XGT_CONJUNCAO = ""
  XGT_SELECAO = ""
  XGT_SELECAO = "focl_tx_Classe = 'F'"
  
  
  
'Fornecedor
  If Trim$(CboFornecedor.Text) <> "" Then
     XGT_CONJUNCAO = " AND "
     XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "focl_cd_forncli = " & CboFornecedor.BoundText
     FiltroForn = "Fornecedor: " & Trim$(CboFornecedor.Text)
  Else
     FiltroForn = "Fornecedor: Geral"
  End If

'Qualificações
    If ChkQualificado.Value = ChkRQualificado.Value And ChkQualificado.Value = ChkNQualificado.Value And ChkQualificado.Value = ChkFornExclusivo.Value _
Or ChkQualificado.Value = 1 And ChkNQualificado.Value = 1 And ChkRQualificado.Value = 1 And ChkFornExclusivo.Value = 1 Then
        FiltroStatus = "Qualificação: Geral"
        XLT_STATUS = "T" 'Todos
    Else
    
    If ChkQualificado.Value = 1 Then
            If ChkRQualificado.Value = 1 Then  'Qualificado e Qualificado com Restrinção
                XLT_STATUS = "Q"
                XLT_STATUS2 = "QR"
                FiltroStatus = "Qualificação: Qualificado e Qualificado com Restrinção"
            ElseIf ChkNQualificado.Value = 1 Then  'Qualificado e Não Qualificado
                XLT_STATUS = "Q"
                XLT_STATUS2 = "NQ"
                FiltroStatus = "Qualificação: Qualificado e Não Qualificado"
            ElseIf ChkFornExclusivo.Value = 1 Then  'Qualificado e Fornecedor Exclusivo
                XLT_STATUS = "Q"
                XLT_STATUS2 = "FE"
                FiltroStatus = "Qualificação: Qualificado e Fornecedor Exclusivo"
            Else
                XLT_STATUS = "Q" 'Qualificado
                FiltroStatus = "Qualificação: Qualificado"
            End If
      ElseIf ChkRQualificado.Value = 1 Then
            If ChkNQualificado.Value = 1 Then   'Qualificado com Restrinção e Não Qualificado
                XLT_STATUS = "QR"
                XLT_STATUS2 = "NQ"
                FiltroStatus = "Qualificação: Qualificado com Restrinção e Não Qualificado"
             ElseIf ChkFornExclusivo.Value = 1 Then  'Qualificado com Restrinção e Fornecedor Exclusivo
                XLT_STATUS = "QR"
                XLT_STATUS2 = "FE"
                FiltroStatus = "Qualificação: Qualificado com Restrinção e Fornecedor Exclusivo"
            Else
                XLT_STATUS = "QR" 'Qualificado com Restrinção
                FiltroStatus = "Qualificação: Qualificado com Restrinção"
            End If
      ElseIf ChkFornExclusivo.Value = 1 Then 'Não Qualificado e Fornecedor Exclusivo
            If ChkNQualificado.Value = 1 Then
                XLT_STATUS = "NQ"
                XLT_STATUS2 = "FE"
                FiltroStatus = "Qualificação: Não Qualificado e Fornecedor Exclusivo"
             End If
      Else
      If ChkQualificado.Value = 0 And ChkNQualificado.Value = 1 And ChkRQualificado.Value = 0 And ChkFornExclusivo.Value = 0 Then
               XLT_STATUS = "NQ" 'Não Qualificado
               FiltroStatus = "Qualificação: Não Qualificado"
            End If
        End If
            
      If ChkFornExclusivo.Value = 1 And XLT_STATUS2 = "" And XLT_STATUS3 = "" Then
                XLT_STATUS = "FE" 'Fornecedor Exclusivo
                FiltroStatus = "Qualificação: Fornecedor Exclusivo"
        
      End If
      End If
       
   If XLT_STATUS <> "T" Then
        If ChkQualificado.Value = 1 Then
            If ChkRQualificado.Value = 1 Then
              If ChkFornExclusivo.Value = 1 Then  'Qualificado, Qualificado com Restrinção e Fornecedor Exclusivo
                XLT_STATUS = "Q"
                XLT_STATUS2 = "QR"
                XLT_STATUS3 = "FE"
                FiltroStatus = "Qualificação: Qualificado, Qualificado com Restrinção e Fornecedor Exclusivo"
               End If
               End If
            If ChkNQualificado.Value = 1 Then
              If ChkFornExclusivo.Value = 1 Then  'Qualificado, Não Qualificado e Fornecedor Exclusivo
                XLT_STATUS = "Q"
                XLT_STATUS2 = "NQ"
                XLT_STATUS3 = "FE"
                FiltroStatus = "Qualificação: Qualificado, Não Qualificado e Fornecedor Exclusivo"
              End If
            If ChkNQualificado.Value = 1 Then
              If ChkRQualificado.Value = 1 Then  'Qualificado, Não Qualificado e Qualificado com Restrinção
                XLT_STATUS = "Q"
                XLT_STATUS2 = "NQ"
                XLT_STATUS3 = "QR"
                FiltroStatus = "Qualificação: Qualificado, Não Qualificado e Qualificado com Restrinção"
              End If
            End If
            End If
         End If
        End If
        If XLT_STATUS <> "T" Then
        If ChkRQualificado.Value = 1 Then
            If ChkNQualificado.Value = 1 Then
              If ChkFornExclusivo.Value = 1 Then  'Não Qualificado e Qualificado com Restrinção e Fornecedor Exclusivo
                XLT_STATUS = "QR"
                XLT_STATUS2 = "NQ"
                XLT_STATUS3 = "FE"
               FiltroStatus = "Qualificação: Não Qualificado, Qualificado com Restrinção e Fornecedor Exclusivo"
              End If
            End If
            End If
        End If
         
        If XLT_STATUS3 <> "" Then 'Foram escolhidos três status
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "(focl_tx_qualificacoes = '" & XLT_STATUS & "'" & _
            " OR focl_tx_qualificacoes = '" & XLT_STATUS2 & "' or focl_tx_qualificacoes = '" & XLT_STATUS3 & "')"
        ElseIf XLT_STATUS2 <> "" Then 'Foram escolhidos dois status
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "(focl_tx_qualificacoes = '" & XLT_STATUS & "'" & _
            " OR focl_tx_qualificacoes = '" & XLT_STATUS2 & "')"
        ElseIf XLT_STATUS <> "" And XLT_STATUS <> "T" Then 'Foi escolhido apenas um status
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "focl_tx_qualificacoes = '" & XLT_STATUS & "'"
        End If
        
        
    'Para todos os status
       '  If XLT_STATUS = "T" Then
       '     XGT_CONJUNCAO = " AND "
      '      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & ("focl_tx_qualificacoes = 'Q'OR focl_tx_qualificacoes = 'NQ'OR focl_tx_qualificacoes = 'QR'OR focl_tx_qualificacoes = 'FE'")
      '   End If
  
  'Filtra a empresa Ativa
  'XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa = " & CStr(PCodEmpresa)


  'Abre os recordsets e verifica se eles possuem dados
   Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
    
    'Ordenação
   XGT_SELECAO = XGT_SELECAO + " ORDER BY focl_tx_RazaoSocial"
   Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM FornClientes WHERE " & XGT_SELECAO)
  
   If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        FrmRelQualificacoes.MousePointer = vbDefault
     Exit Sub
  End If
             
  'Carrega os relatórios
  FrmVisRelatorios.Caption = "Qualificações dos Fornecedores"
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelQualificacoes.rpt")

  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FiltroStatus").Text = Chr(34) & FiltroStatus & Chr(34)
    .GetItemByName("FiltroForn").Text = Chr(34) + FiltroForn + Chr(34)
  End With
  
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
  
  Me.MousePointer = vbDefault
End Sub

Private Sub ChkDesmarcarTodas_Click()
    
    ChkQualificado.Value = 0
    ChkRQualificado.Value = 0
    ChkNQualificado.Value = 0
    ChkFornExclusivo.Value = 0
    
    ChkMarcarTodas.Visible = True
    ChkDesmarcarTodas.Visible = False
      
          
End Sub

Private Sub ChkMarcarTodas_Click()

    ChkQualificado.Value = 1
    ChkRQualificado.Value = 1
    ChkNQualificado.Value = 1
    ChkFornExclusivo.Value = 1
    ChkMarcarTodas.Value = 0
    ChkMarcarTodas.Visible = False
    ChkDesmarcarTodas.Visible = True
           
 End Sub

Private Sub CmdLimpar_Click()
CboFornecedor.Text = ""
End Sub


Private Sub Form_Load()
Set Formulario = FrmRelQualificacoes
subManutencaoJanelasAtivas "I", "FrmRelQualificacoes"
subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'F' ORDER BY focl_tx_razaosocial", Estatico
    
End Sub
