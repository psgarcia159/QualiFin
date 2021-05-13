VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FrmImportaPlanoContas 
   Caption         =   "Importação de Plano de Contas"
   ClientHeight    =   4155
   ClientLeft      =   1995
   ClientTop       =   1515
   ClientWidth     =   5085
   Icon            =   "FrmImportaPlanoContas.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   4155
   ScaleWidth      =   5085
   WindowState     =   2  'Maximized
   Begin MSComDlg.CommonDialog DlgAbrirFigura 
      Left            =   2302
      Top             =   1837
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSMask.MaskEdBox MskPlanoC 
      Height          =   315
      Left            =   345
      TabIndex        =   0
      Top             =   765
      Width           =   2370
      _ExtentX        =   4180
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   8
      Mask            =   "99.99.99"
      PromptChar      =   " "
   End
End
Attribute VB_Name = "FrmImportaPlanoContas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Caminho As String

Sub subImprimePendencias(XLT_LOTE As String)
  Dim XLT_FiltroLote As String
  
  'Abre o recordset
  Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM ConsFINOcorreciasImportacao WHERE reoc_nr_Lote = '" & XLT_LOTE & "'")
  Set XGO_RSCABECALHO = Conexao.Execute("SELECT * FROM Empresas")
  
  'Verifica se o recordset possui registros
  If XGO_RSRELATORIO.EOF Then
    MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
    Exit Sub
  End If
  
  'Carrega o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelOcorrencias.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("Codigo").Text = PCodEmpresa
    .GetItemByName("FiltroLote").Text = Chr(34) & XLT_LOTE & Chr(34)
  End With
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
End Sub

Private Sub Form_Activate()
    Set Formulario = FrmImportaPlanoContas
    
    Dim XLI_NATUREZA As Integer     'Armazena a natureza Contábil
    Dim XLT_NATUREZAFIN As String   'Armazena a natureza Financeira
    Dim XLT_ULTCR As String         'Último código de conta contábil
    Dim XLI_I As Integer            'Contador
    Dim XLT_CODESTRUTURADO As String 'Código estruturado da conta contábil
    Dim XLT_CODREDUZIDO As String   'Código reduzido da conta contábil
    Dim XLT_DESCRICAO As String     'Descrição da conta contábil
    Dim XLT_TIPO As String          'Analítico ou Sintético
    Dim XLB_INFO1 As Boolean        'Indica se já leu o cod estruturado
    Dim XLB_INFO2 As Boolean        'Indica de já leu o cod reduzido
    Dim XLB_INFO3 As Boolean        'Indica de já leu a descriçao
    Dim XLT_TEXTO As String         'Armazena uma linha do arquivo texto
    Dim XLT_CODESTRUTSM As String   'Código da conta sem máscara
    Dim XLI_ULTNIVEL As Integer     'Último nível
    Dim XLI_TAMNIVEL As Integer     'Tamanho do nível
       
    DlgAbrirFigura.CancelError = False
    DlgAbrirFigura.FileName = DlgAbrirFigura.Filter
    DlgAbrirFigura.ShowOpen
    
    If DlgAbrirFigura.FileName = "" Then
        Unload Me
        Exit Sub
    End If
    
    If DlgAbrirFigura.FileName <> "" Then
        XGT_LOCALARQ = DlgAbrirFigura.FileName
        XGT_ARQUIVO = DlgAbrirFigura.FileTitle
    End If

    Open XGT_LOCALARQ For Input Access Read As #1
    While Not EOF(1)
        Input #1, XLT_TEXTO
        
        If IsNumeric(Mid(XLT_TEXTO, 1, 1)) Then
            XLB_INFO1 = False
            XLB_INFO2 = False
            XLB_INFO3 = False
            XLT_CODESTRUTURADO = ""
            XLT_CODREDUZIDO = ""
            XLT_DESCRICAO = ""
            XLT_CODESTRUTSM = ""
            For XLI_I = 1 To Len(XLT_TEXTO)
                If Mid(XLT_TEXTO, XLI_I, 1) <> " " And Not XLB_INFO1 Then
                    XLT_CODESTRUTURADO = XLT_CODESTRUTURADO & Mid(XLT_TEXTO, XLI_I, 1)
                    If Mid(XLT_TEXTO, XLI_I, 1) <> "." Then
                        XLT_CODESTRUTSM = XLT_CODESTRUTSM & Mid(XLT_TEXTO, XLI_I, 1)
                    End If
                Else
                    XLB_INFO1 = True
                    If Mid(XLT_TEXTO, XLI_I, 1) <> " " And Not XLB_INFO2 Then
                    'If Mid(XLT_TEXTO, XLI_I, 1) <> " " And XLI_I <= 30 And Not XLB_INFO2 Then 'EBISA EMPREENDIMENTO
                        XLT_CODREDUZIDO = XLT_CODREDUZIDO & Mid(XLT_TEXTO, XLI_I, 1)
                    Else
                        If XLT_CODREDUZIDO <> "" Then
                            XLB_INFO2 = True
                        End If
                        If Mid(XLT_TEXTO, XLI_I, 1) <> " " And Not XLB_INFO3 Then
                            XLT_DESCRICAO = Mid(XLT_TEXTO, XLI_I, 40)
                            XLI_I = Len(XLT_TEXTO)
                        'Else
'                            If XLT_DESCRICAO <> "" Then
'                                XLB_INFO3 = True
'                                XLI_I = Len(XLT_TEXTO)
'                            End If
                        End If
                    End If
                End If
            Next
            
            XLT_ULTCR = Trim(Str(FunPegaUltimo("ulti_cd_planoccr")))
            Call subGuardaUltimo("ulti_cd_planoccr", CLng(XLT_ULTCR))
            XLI_ULTNIVEL = FunDefineUltimoNivel(XLT_CODESTRUTURADO)
            XLI_TAMNIVEL = FunTamanhoNivel(XLT_CODESTRUTURADO, XLI_ULTNIVEL)
            
            If XLI_ULTNIVEL = 5 Then
                XLT_TIPO = "A"
            Else 'Sintético
                XLT_TIPO = "S"
            End If
            
            Select Case (Mid(XLT_TEXTO, 1, 1))
                Case "1" 'Ativo
                    XLI_NATUREZA = 1
                    XLT_NATUREZAFIN = "G"
                Case "2" 'Passivo
                    XLI_NATUREZA = 2
                    XLT_NATUREZAFIN = "G"
                Case "3" 'Receita
                    XLI_NATUREZA = 3
                    XLT_NATUREZAFIN = "R"
                Case "4" 'Despesa
                    XLI_NATUREZA = 4
                    XLT_NATUREZAFIN = "D"
            End Select
            
            MskPlanoC.PromptInclude = False
            MskPlanoC.Text = XLT_CODESTRUTURADO
            MskPlanoC.PromptInclude = True
            XLT_CODESTRUTURADO = MskPlanoC.Text
            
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
                         "plco_tx_orcamento, plco_tx_TaxaAdm) "
             XGT_SQL = XGT_SQL & " VALUES ('" & XLT_ULTCR & "'," & _
                        "'" & XLT_CODREDUZIDO & "'," & _
                        "'" & XLT_CODESTRUTURADO & "'," & _
                        "'" & FunTrataString(XLT_DESCRICAO) & "'," & _
                        "'" & XLT_NATUREZAFIN & "'," & _
                        "" & XLI_ULTNIVEL & "," & _
                        "'" & XLT_TIPO & "'," & _
                        "" & PCodEmpresa & "," & _
                        "" & XLI_TAMNIVEL & "," & _
                        "" & XLI_NATUREZA & "," & _
                        "'" & XLT_CODESTRUTSM & "'," & _
                        "'N', '')"
            Conexao.Execute XGT_SQL
        End If
    Wend
    MsgBox ("Importacao realizada c/ sucesso !")
    Close #1
End Sub




Private Sub Form_Load()
    MskPlanoC.Mask = ""
    MskPlanoC.Text = ""
    MskPlanoC.Mask = pPlanoCmascara
End Sub


