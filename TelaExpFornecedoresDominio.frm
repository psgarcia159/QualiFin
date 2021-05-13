VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form TelaExpFornecedoresDominio 
   Caption         =   "Exportação Fornecedor e Cliente Domínio"
   ClientHeight    =   9270
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7155
   LinkTopic       =   "Form1"
   ScaleHeight     =   9270
   ScaleWidth      =   7155
   StartUpPosition =   3  'Windows Default
   Begin MSComDlg.CommonDialog DlgSalvar 
      Left            =   3240
      Top             =   8760
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.OptionButton optClienteJuridico 
      Caption         =   "Cliente Jurídico"
      Height          =   255
      Left            =   5520
      TabIndex        =   10
      Top             =   600
      Width           =   1455
   End
   Begin MSAdodcLib.Adodc DatFornClientes 
      Height          =   375
      Left            =   1920
      Top             =   120
      Visible         =   0   'False
      Width           =   2775
      _ExtentX        =   4895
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
      Caption         =   "DatFornClientes"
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
   Begin VB.OptionButton optClienteFisico 
      Caption         =   "Cliente Físico"
      Height          =   255
      Left            =   3960
      TabIndex        =   8
      Top             =   600
      Width           =   1335
   End
   Begin VB.OptionButton optFornJuridico 
      Caption         =   "Fornecedor Jurídico"
      Height          =   255
      Left            =   1920
      TabIndex        =   7
      Top             =   600
      Width           =   1815
   End
   Begin VB.OptionButton optFornFisico 
      Caption         =   "Fornecedor Físico"
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   600
      Value           =   -1  'True
      Width           =   1620
   End
   Begin VB.CommandButton cmdExportar 
      Caption         =   "Exportar"
      Height          =   375
      Left            =   3960
      TabIndex        =   5
      Top             =   8760
      Width           =   1455
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   5520
      TabIndex        =   4
      Top             =   8760
      Width           =   1455
   End
   Begin VB.CommandButton cmdLimparTodos 
      Caption         =   "Limpar Todos"
      Height          =   375
      Left            =   1680
      TabIndex        =   3
      Top             =   8760
      Width           =   1455
   End
   Begin VB.CommandButton cmdMarcarTodos 
      Caption         =   "Marcar Todos"
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   8760
      Width           =   1455
   End
   Begin VB.ListBox lsbFornCliente 
      Height          =   7035
      Left            =   0
      Style           =   1  'Checkbox
      TabIndex        =   1
      Top             =   1320
      Width           =   6975
   End
   Begin VB.Label lblTipoForncedor 
      Caption         =   "Tipo Pesquisa:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   9
      Top             =   120
      Width           =   1695
   End
   Begin VB.Label lblFornCliente 
      Caption         =   "Fornecedores e Clientes:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   0
      TabIndex        =   0
      Top             =   960
      Width           =   2775
   End
End
Attribute VB_Name = "TelaExpFornecedoresDominio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdExportar_Click()
On Error GoTo TrataErro
    Dim XLT_SQL             As String
    Dim XLO_EXPORTACAO      As ADODB.Recordset
    Dim XLB_ARQUIVOABERTO   As Boolean
    Dim XLT_TIPOIMPORTA     As String
    
    XLB_ARQUIVOABERTO = False
    
    Dim XLI_I As Integer
    XLT_FORNCLIENTES = ""
    For XLI_I = 0 To lsbFornCliente.ListCount - 1
        If lsbFornCliente.Selected(XLI_I) Then
              XLT_FORNCLIENTES = XLT_FORNCLIENTES & RTrim(LTrim(Split(lsbFornCliente.List(XLI_I), "-")(0))) & ","
              
              'If lsbFornCliente.SelCount = 1 Then
                 'DatFornClientes.Recordset.Move (XLI_I)
              'End If
        End If
    Next XLI_I
    
    If (XLT_FORNCLIENTES = "" Or IsNull(XLT_FORNCLIENTES)) Then
        XLT_FORNCLIENTES = "null"
    Else
        XLT_FORNCLIENTES = Mid(XLT_FORNCLIENTES, 1, Len(XLT_FORNCLIENTES) - 1)
        XLT_FORNCLIENTES = "'" & XLT_FORNCLIENTES & "'"
    End If
    
    XLT_SQL = "pr_sel_exportaFornClienteDominio " & XLT_FORNCLIENTES & ", " & PCodEmpresa & ""
    
    SubQOpenRecordset XLO_EXPORTACAO, XLT_SQL, Estatico
    If (XLO_EXPORTACAO.EOF) Then
        XLO_EXPORTACAO.Close
        MsgBox "Favor selecionar algum Fornecedor.", vbInformation, "ATENÇÃO"
    Else
        DlgSalvar.Filter = "Text (*.txt)|*.txt"
        If (optClienteJuridico.Value = True Or optClienteFisico.Value = True) Then
            DlgSalvar.FileName = "Exportação Domínio Cliente_" + Replace(Format(Now, "dd/MM/yyyy"), "/", "-")
            '**********IDENTIFICADOR - CLIENTES**********
            XLT_TIPOIMPORTA = "0010"
        ElseIf (optFornFisico.Value = True Or optFornJuridico.Value = True) Then
            DlgSalvar.FileName = "Exportação Domínio Fornecedor_" + Replace(Format(Now, "dd/MM/yyyy"), "/", "-")
            '**********IDENTIFICADOR - FORNECEDORES**********
            XLT_TIPOIMPORTA = "0020"
        End If
        DlgSalvar.DialogTitle = "Arquivo de Exportação de Fornecedor para o Domínio"
        DlgSalvar.InitDir = XGT_LOCALARQ
        DlgSalvar.CancelError = True
        DlgSalvar.ShowSave
        
        If DlgSalvar.FileName <> "" Then
            XGT_LOCALARQ = DlgSalvar.FileName
        ElseIf (optClienteJuridico.Value = True Or optClienteFisico.Value = True) Then
            XGT_LOCALARQ = "Exportação Domínio Cliente_" + Replace(Format(Now, "dd/MM/yyyy"), "/", "-")
            '**********IDENTIFICADOR - CLIENTES**********
            XLT_TIPOIMPORTA = "0010"
        ElseIf (optFornFisico.Value = True Or optFornJuridico.Value = True) Then
            XGT_LOCALARQ = "Exportação Domínio Fornecedor_" + Replace(Format(Now, "dd/MM/yyyy"), "/", "-")
            '**********IDENTIFICADOR - FORNECEDORES**********
            XLT_TIPOIMPORTA = "0020"
        End If
        
        XGT_ARQUIVO = DlgSalvar.FileTitle
    
        Open XGT_LOCALARQ For Output As #1
        XLB_ARQUIVOABERTO = True
        
        If (optClienteJuridico.Value = True Or optClienteFisico.Value = True) Then
            While Not XLO_EXPORTACAO.EOF
                Print #1, REGISTRO0010(XLO_EXPORTACAO, XLT_TIPOIMPORTA)
                XLO_EXPORTACAO.MoveNext
            Wend
        ElseIf (optFornFisico.Value = True Or optFornJuridico.Value = True) Then
            While Not XLO_EXPORTACAO.EOF
                Print #1, REGISTRO0020(XLO_EXPORTACAO, XLT_TIPOIMPORTA)
                XLO_EXPORTACAO.MoveNext
            Wend
        End If
        
        XLO_EXPORTACAO.Close
        If (XLB_ARQUIVOABERTO) Then
            Close #1
            XLB_ARQUIVOABERTO = False
        End If
        
        MsgBox "Exportação realizada com sucesso!", vbInformation + vbOKOnly, "ATENÇÃO"
    End If
Exit Sub

TrataErro:
    If XLB_ARQUIVOABERTO Then
        Close #1
    End If
    'ERRO 32755 OCORRE QUANDO O USUÁRIO CLICA EM CANCELAR NA CAIXA DE DIÁLOGO DE SALVAR O ARQUIVO.
    If Err.Number <> 32755 Then
        MsgBox "Ocorreu um erro inesperado. Entre em contato com o suporte. Detalhe do Erro: " & vbCrLf & Err.Description, vbCritical, "Erro"
    Else
        MsgBox "Você cancelou a exportação!", vbExclamation, "Aviso"
    End If
End Sub

Private Sub CmdLimparTodos_Click()
Dim XLI_I As Integer
    For XLI_I = 0 To lsbFornCliente.ListCount - 1
        lsbFornCliente.Selected(XLI_I) = False
    Next XLI_I
End Sub

Private Sub CmdMarcarTodos_Click()
    Dim XLI_I As Integer
    For XLI_I = 0 To lsbFornCliente.ListCount - 1
        lsbFornCliente.Selected(XLI_I) = True
    Next XLI_I
End Sub

Private Sub Form_Load()
    Set Formulario = Me
    
    subManutencaoJanelasAtivas "I", "FrmTelaExpFornecedoresDominio"
    
    Pessoa = "F"
    FornClie = "F"
    subCarregaDadosNV DatFornClientes, "", "focl_tx_fantasia", "", "SELECT * FROM ConsGENFornCli WHERE focl_tx_tipo = '" & Pessoa & "' and focl_tx_classe='" & FornClie & "' and (empr_cd_empresa = " & PCodEmpresa & " or (empr_cd_empresa is null))"
    
    CarregarListBox
    
End Sub

Public Function REGISTRO0010(XLO_FORNECEDOR As ADODB.Recordset, XLT_TIPOIMPORTA As String) As String
    Dim XLT_TEXTO As String
    
    '**********IDENTIFICADOR - FORNECEDORES**********
    XLT_TEXTO = XLT_TIPOIMPORTA & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!CNPJ_FORN) = "", "", (XLO_FORNECEDOR!CNPJ_FORN)) & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!RAZAO_SOCIAL) = "", "", Mid((XLO_FORNECEDOR!RAZAO_SOCIAL), 1, 150)) & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!NOME_FANTASIA) = "", "", Mid((XLO_FORNECEDOR!NOME_FANTASIA), 1, 40)) & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!ENDERECO_FORN) = "", "", (XLO_FORNECEDOR!ENDERECO_FORN)) & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!ENDERECO_NUM_FORN) = "", "", (XLO_FORNECEDOR!ENDERECO_NUM_FORN)) & "|" & _
        "" & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!BAIRRO_FORN) = "", "", (XLO_FORNECEDOR!BAIRRO_FORN)) & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!COD_MUNICIPIO) = "", "", (XLO_FORNECEDOR!COD_MUNICIPIO)) & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!ESTADO_FORN) = "", "", (XLO_FORNECEDOR!ESTADO_FORN)) & "|" & _
        "" & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!CEP_FORN) = "", "", (XLO_FORNECEDOR!CEP_FORN)) & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!INSCRICAO_ESTADUAL) = "", "", (XLO_FORNECEDOR!INSCRICAO_ESTADUAL)) & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!INSCRICAO_MUNICIPIO) = "", "", (XLO_FORNECEDOR!INSCRICAO_MUNICIPIO)) & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        Format(Now, "dd/MM/yyyy") & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!CONTA_CUSTO_FORN) = "", "", (XLO_FORNECEDOR!CONTA_CUSTO_FORN)) & "|" & _
        "" & "|" & _
        "N" & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!NATUREZA_JURI_FORN) = "", "", (XLO_FORNECEDOR!NATUREZA_JURI_FORN)) & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!REGIME_APURACAO_FORN) = "", "", (XLO_FORNECEDOR!REGIME_APURACAO_FORN)) & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!CONTRI_ICMS_FORN) = "", "", (XLO_FORNECEDOR!CONTRI_ICMS_FORN)) & "|"
    XLT_TEXTO = XLT_TEXTO & _
        IIf(FunNulo(XLO_FORNECEDOR!VAL_ICMS_FORN) = "", "", (XLO_FORNECEDOR!VAL_ICMS_FORN)) & "|" & _
        "" & "|" & _
        "N" & "|" & _
        "" & "|" & _
        "N" & "|" & _
        "" & "|" & _
        "" & "|"
    REGISTRO0010 = XLT_TEXTO
End Function

Public Function REGISTRO0020(XLO_FORNECEDOR As ADODB.Recordset, XLT_TIPOIMPORTA As String) As String

    Dim XLT_TEXTO As String
    
    '**********IDENTIFICADOR - FORNECEDORES**********
    XLT_TEXTO = XLT_TIPOIMPORTA & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!CNPJ_FORN) = "", "", (XLO_FORNECEDOR!CNPJ_FORN)) & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!RAZAO_SOCIAL) = "", "", Mid((XLO_FORNECEDOR!RAZAO_SOCIAL), 1, 150)) & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!NOME_FANTASIA) = "", "", Mid((XLO_FORNECEDOR!NOME_FANTASIA), 1, 40)) & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!ENDERECO_FORN) = "", "", (XLO_FORNECEDOR!ENDERECO_FORN)) & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!ENDERECO_NUM_FORN) = "", "", (XLO_FORNECEDOR!ENDERECO_NUM_FORN)) & "|" & _
        "" & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!BAIRRO_FORN) = "", "", (XLO_FORNECEDOR!BAIRRO_FORN)) & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!COD_MUNICIPIO) = "", "", (XLO_FORNECEDOR!COD_MUNICIPIO)) & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!ESTADO_FORN) = "", "", (XLO_FORNECEDOR!ESTADO_FORN)) & "|" & _
        "" & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!CEP_FORN) = "", "", (XLO_FORNECEDOR!CEP_FORN)) & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!INSCRICAO_ESTADUAL) = "", "", (XLO_FORNECEDOR!INSCRICAO_ESTADUAL)) & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!INSCRICAO_MUNICIPIO) = "", "", (XLO_FORNECEDOR!INSCRICAO_MUNICIPIO)) & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        Format(Now, "dd/MM/yyyy") & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!CONTA_CUSTO_FORN) = "", "", (XLO_FORNECEDOR!CONTA_CUSTO_FORN)) & "|" & _
        "" & "|" & _
        "N" & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!NATUREZA_JURI_FORN) = "", "", (XLO_FORNECEDOR!NATUREZA_JURI_FORN)) & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!REGIME_APURACAO_FORN) = "", "", (XLO_FORNECEDOR!REGIME_APURACAO_FORN)) & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!CONTRI_ICMS_FORN) = "", "", (XLO_FORNECEDOR!CONTRI_ICMS_FORN)) & "|"
    XLT_TEXTO = XLT_TEXTO & _
        IIf(FunNulo(XLO_FORNECEDOR!VAL_ICMS_FORN) = "", "", (XLO_FORNECEDOR!VAL_ICMS_FORN)) & "|" & _
        "" & "|" & _
        "" & "|" & _
        IIf(FunNulo(XLO_FORNECEDOR!EMAIL_FORN) = "", "", (XLO_FORNECEDOR!EMAIL_FORN)) & "|" & _
        "N" & "|" & _
        "N" & "|" & _
        "" & "|" & _
        "" & "|"
    REGISTRO0020 = XLT_TEXTO
End Function

Private Sub optClienteFisico_Click()
    Pessoa = "F"
    FornClie = "C"
    subCarregaDadosNV DatFornClientes, "", "focl_tx_fantasia", "", "SELECT * FROM ConsGENFornCli WHERE focl_tx_tipo = '" & Pessoa & "' and focl_tx_classe='" & FornClie & "' and (empr_cd_empresa = " & PCodEmpresa & " or (empr_cd_empresa is null))"
    CarregarListBox
End Sub

Private Sub optClienteJuridico_Click()
    Pessoa = "J"
    FornClie = "C"
    subCarregaDadosNV DatFornClientes, "", "focl_tx_fantasia", "", "SELECT * FROM ConsGENFornCli WHERE focl_tx_tipo = '" & Pessoa & "' and focl_tx_classe='" & FornClie & "' and (empr_cd_empresa = " & PCodEmpresa & " or (empr_cd_empresa is null))"
    CarregarListBox
End Sub

Private Sub optFornFisico_Click()
    Pessoa = "F"
    FornClie = "F"
    subCarregaDadosNV DatFornClientes, "", "focl_tx_fantasia", "", "SELECT * FROM ConsGENFornCli WHERE focl_tx_tipo = '" & Pessoa & "' and focl_tx_classe='" & FornClie & "' and (empr_cd_empresa = " & PCodEmpresa & " or (empr_cd_empresa is null))"
    CarregarListBox
End Sub

Private Sub optFornJuridico_Click()
    Pessoa = "J"
    FornClie = "F"
    subCarregaDadosNV DatFornClientes, "", "focl_tx_fantasia", "", "SELECT * FROM ConsGENFornCli WHERE focl_tx_tipo = '" & Pessoa & "' and focl_tx_classe='" & FornClie & "' and (empr_cd_empresa = " & PCodEmpresa & " or (empr_cd_empresa is null))"
    CarregarListBox
End Sub

Private Sub CarregarListBox()

    lsbFornCliente.Clear
    
    If Not DatFornClientes.Recordset.EOF Then
        DatFornClientes.Recordset.MoveFirst
        While Not DatFornClientes.Recordset.EOF
          
          lsbFornCliente.AddItem (DatFornClientes.Recordset("focl_cd_FornCli") & " - " & DatFornClientes.Recordset("DESC_FORNCLIENTE"))
        
          DatFornClientes.Recordset.MoveNext
        Wend
    End If
End Sub
