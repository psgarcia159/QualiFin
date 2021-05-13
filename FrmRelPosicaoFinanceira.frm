VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelPosicaoFinanceira 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Relatório de Posição Financeira"
   ClientHeight    =   3420
   ClientLeft      =   1815
   ClientTop       =   2895
   ClientWidth     =   8685
   Icon            =   "FrmRelPosicaoFinanceira.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3420
   ScaleWidth      =   8685
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox ChkTipoData 
      Caption         =   "Mostrar data de vencimento"
      Height          =   255
      Left            =   120
      TabIndex        =   21
      Top             =   3000
      Width           =   3255
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   7560
      TabIndex        =   9
      Top             =   2970
      Width           =   1035
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   375
      Left            =   6420
      TabIndex        =   8
      Top             =   2970
      Width           =   1035
   End
   Begin VB.Frame FraEscopo 
      Caption         =   "Escopo"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1920
      Left            =   60
      TabIndex        =   15
      Top             =   945
      Width           =   8550
      Begin VB.TextBox TxtCCorrente 
         Height          =   315
         Left            =   1320
         MaxLength       =   4
         TabIndex        =   1
         Top             =   270
         Width           =   450
      End
      Begin MSAdodcLib.Adodc DatBanco 
         Height          =   330
         Left            =   3060
         Top             =   240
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
      Begin MSAdodcLib.Adodc DatConta 
         Height          =   330
         Left            =   3060
         Top             =   1410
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
      Begin MSAdodcLib.Adodc DatPcr 
         Height          =   330
         Left            =   3060
         Top             =   1020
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
         Caption         =   "DatPcr"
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
      Begin MSAdodcLib.Adodc DatFornecedor 
         Height          =   330
         Left            =   3060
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
         Bindings        =   "FrmRelPosicaoFinanceira.frx":2AFA
         Height          =   315
         Left            =   1320
         TabIndex        =   3
         Top             =   630
         Width           =   6690
         _ExtentX        =   11800
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "focl_tx_fantasia"
         BoundColumn     =   "focl_cd_forncli"
         Text            =   ""
      End
      Begin Threed.SSCommand CmdLimparBcInicio 
         Height          =   315
         Left            =   8040
         TabIndex        =   10
         Top             =   270
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelPosicaoFinanceira.frx":2B16
         Picture         =   "FrmRelPosicaoFinanceira.frx":2F68
      End
      Begin Threed.SSCommand CmdLimparForn 
         Height          =   315
         Left            =   8040
         TabIndex        =   11
         Top             =   630
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelPosicaoFinanceira.frx":307A
         Picture         =   "FrmRelPosicaoFinanceira.frx":3096
      End
      Begin MSMask.MaskEdBox MskPcr 
         Height          =   330
         Left            =   1320
         TabIndex        =   4
         Top             =   1005
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPcr 
         Bindings        =   "FrmRelPosicaoFinanceira.frx":31A8
         Height          =   330
         Left            =   2205
         TabIndex        =   5
         Top             =   1005
         Width           =   5805
         _ExtentX        =   10239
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
      Begin MSMask.MaskEdBox MskConta 
         Height          =   330
         Left            =   1320
         TabIndex        =   6
         Top             =   1395
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboConta 
         Bindings        =   "FrmRelPosicaoFinanceira.frx":31BD
         Height          =   330
         Left            =   2205
         TabIndex        =   7
         Top             =   1395
         Width           =   5805
         _ExtentX        =   10239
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
      Begin MSDataListLib.DataCombo CboCCorrente 
         Bindings        =   "FrmRelPosicaoFinanceira.frx":31D4
         Height          =   315
         Left            =   1815
         TabIndex        =   2
         Top             =   270
         Width           =   6195
         _ExtentX        =   10927
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "coco_cd_codigo"
         Text            =   ""
      End
      Begin Threed.SSCommand cmdLimpaPcr 
         Height          =   315
         Left            =   8040
         TabIndex        =   12
         Top             =   1005
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelPosicaoFinanceira.frx":31EB
         Picture         =   "FrmRelPosicaoFinanceira.frx":3207
      End
      Begin Threed.SSCommand cmdLimpaConta 
         Height          =   315
         Left            =   8040
         TabIndex        =   13
         Top             =   1395
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelPosicaoFinanceira.frx":3319
         Picture         =   "FrmRelPosicaoFinanceira.frx":3335
      End
      Begin VB.Label LblConta 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Contábil:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   60
         TabIndex        =   20
         Top             =   1470
         Width           =   1200
      End
      Begin VB.Label LblPcr 
         Alignment       =   1  'Right Justify
         Caption         =   "Centro Custo:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   60
         TabIndex        =   19
         Top             =   1065
         Width           =   1200
      End
      Begin VB.Label LblNomeFantasia 
         Alignment       =   1  'Right Justify
         Caption         =   "Fornecedor:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   60
         TabIndex        =   18
         Top             =   690
         Width           =   1200
      End
      Begin VB.Label LblBanco 
         Alignment       =   1  'Right Justify
         Caption         =   "C/C:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   60
         TabIndex        =   17
         Top             =   330
         Width           =   1200
      End
   End
   Begin VB.Frame FraPeriodo 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   1875
      TabIndex        =   14
      Top             =   60
      Width           =   4545
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   1860
         TabIndex        =   0
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   126877697
         CurrentDate     =   37459
      End
      Begin VB.Label LblFim 
         Alignment       =   1  'Right Justify
         Caption         =   "Posição em:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   825
         TabIndex        =   16
         Top             =   345
         Width           =   990
      End
   End
End
Attribute VB_Name = "FrmRelPosicaoFinanceira"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CboCCorrente_Change()
    If CboCCorrente.Text <> "" Then
        DatBanco.Recordset.Bookmark = CboCCorrente.SelectedItem
        TxtCCorrente.Text = CboCCorrente.BoundText
    End If
End Sub

Private Sub CboConta_Change()
  If CboConta.Text <> "" Then
    DatConta.Recordset.Bookmark = CboConta.SelectedItem
    If DatConta.Recordset.Fields("plco_tx_tipo") <> "A" Then
      MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
      CboConta.BoundText = Mskconta.Text
      CboConta.SetFocus
      Exit Sub
    End If
    Mskconta.Text = CboConta.BoundText
  End If
End Sub

Private Sub CboPcr_Change()
    If CboPcr.Text <> "" Then
        DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
        If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
            MsgBox "Este item do Centro de Custo não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPcr.BoundText = MskPcr.Text
            CboPcr.SetFocus
            Exit Sub
        End If
        MskPcr.Text = CboPcr.BoundText
    End If
End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
    Dim FiltroStatus As String          'Filtro do Status que será apresentado no Relatório
    Dim FiltroPeriodo As String         'Filtro do Período que será apresentado no Relatório
    Dim FiltroBanco As String           'Filtro do Banco que será apresentado no Relatório
    Dim FiltroFornCli As String         'Filtro do Fonrcliente que será apresentado no Relatório
    Dim FiltroEmissao As String         'Filtro da Dt Emissão que será apresentado no Relatório
    Dim FiltroContaContabil As String   'Filtro da C.Contábil que será apresentado no Relatório
    Dim FiltroCentroCusto As String     'Filtro do C.Custo que será apresentado no Relatório
    Dim XStatus As String               'Status Escolhido
    Dim XStatus2 As String              'Status Escolhido
    Dim XLT_TITULO As String            'Título enviado para o relatório
    Dim XLT_CONSULTA As String          'Campos da Consulta
        
    
    If IsNull(dtpFim.Value) Then
        MsgBox "É necessário selecionar uma data para a posição financeira.", vbInformation, "Informação"
        Exit Sub
    End If
    
    FrmRelPagtoRealizar.MousePointer = vbHourglass
    
    
    'Pagamento ou Recebimento
    If XFormulario = "FrmRelPosicaoFinanceira" Then
        XGT_SELECAO = "(ConsFINRelFinanceiros.dupl_tx_debcred = 'D')"
    Else
        XGT_SELECAO = "(ConsFINRelFinanceiros.dupl_tx_debcred = 'C')"
    End If
    XGT_CONJUNCAO = " AND "
    
    'Período
    '-Registros que vencem no mês escolhido e status compromissado;
    '-Registros que vencem no mês seguinte, mas o mês de competência é <= ao mês escolhido e status compromissado;
    '-Registros com pagto no mês seguinte, mas mês de competência <= ao mês escolhido;
    '-Registros que vencem no mês anterior ao da competência e status compromissado.
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "((month(ConsFINRelFinanceiros.dupl_dt_vencimento) = " & Month(dtpFim.Value) & " AND year(ConsFINRelFinanceiros.dupl_dt_vencimento) = " & Year(dtpFim.Value) & " AND dupl_tx_Status = 'C')" & _
        " OR (ConsFINRelFinanceiros.dupl_dt_vencimento > " & FunNuloData(dtpFim.Value, NomeSgbd) & " AND ConsFINRelFinanceiros.nofi_dt_entrada <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " AND dupl_tx_Status = 'C')" & _
        " OR ((ConsFINRelFinanceiros.dupl_dt_pagrec > " & FunNuloData(dtpFim.Value, NomeSgbd) & " AND  ConsFINRelFinanceiros.nofi_dt_entrada  <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ") " & _
        " OR (ConsFINRelFinanceiros.dupl_dt_vencimento <  " & FunNuloData(dtpFim.Value, NomeSgbd) & " AND dupl_tx_Status = 'C')))"
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Posição Financeira até: " & Format$(dtpFim.Value, "dd/mm/yy")

    'Fornecedor
    If Trim$(CboFornecedor.Text) <> "" Then
        XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINRelFinanceiros.focl_tx_fantasia = '" & CboFornecedor.Text & "'"
        If DatFornecedor.Recordset.Fields("focl_tx_classe") = "F" Then
            FiltroFornCli = "Fornecedor: " & Trim$(CboFornecedor.Text)
        Else
            FiltroFornCli = "Cliente: " & Trim$(CboFornecedor.Text)
        End If
    Else
        If DatFornecedor.Recordset.Fields("focl_tx_classe") = "F" Then
            FiltroFornCli = "Fornecedor: Geral"
        Else
            FiltroFornCli = "Cliente: Geral"
        End If
    End If
            
    'Banco
    If Trim$(CboCCorrente.Text) <> "" Then
        DatBanco.Recordset.Bookmark = CboCCorrente.SelectedItem
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "ConsFINRelFinanceiros.coco_cd_codigo = " + CStr(CboCCorrente.BoundText)
        FiltroBanco = "Banco Início: " & Trim$(DatBanco.Recordset.Fields("banc_tx_descricao")) & _
            " Agência: " & Trim$(DatBanco.Recordset.Fields("coco_nm_agencia")) & " Conta: " _
            & Trim$(DatBanco.Recordset.Fields("coco_tx_conta")) & ""
    Else
        FiltroBanco = "Banco, Agência e Conta: Geral"
        XGT_SELECAO = XGT_SELECAO & " AND (ConsFINRelFinanceiros.dupl_tx_NaoRelFinanceiro IS NULL OR " & _
                      "ConsFINRelFinanceiros.dupl_tx_NaoRelFinanceiro <> 'X')"
    End If
    
    'Centro de Custo
    If Trim$(CboPcr.Text) <> "" Then
        DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "ConsFINRelFinanceiros.cere_cd_pcr = '" & DatPcr.Recordset.Fields("cere_cd_pcr") & "'"
        FiltroCentroCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
            " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
    Else
        FiltroCentroCusto = "Centro de Custo: Geral"
    End If
    
    'Conta Contábil
    If Trim$(CboConta.Text) <> "" Then
        DatConta.Recordset.Bookmark = CboConta.SelectedItem
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "ConsFINRelFinanceiros.plco_cd_conta = '" & DatConta.Recordset.Fields("plco_cd_conta") & "'"
        FiltroContaContabil = "Conta Contábil: " + DatConta.Recordset.Fields("plco_tx_desccontabil").Value
    Else
        FiltroContaContabil = "Conta Contábil: Geral"
    End If
    
    'Filtra a empresa Ativa
    XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINRelFinanceiros.empr_cd_empresa = " & CStr(PCodEmpresa)
      
    XLT_CONSULTA = "dupl_dt_vencimento,focl_cd_FornCli,nofi_tx_historico,ConsFINRelFinanceiros.nofi_nr_documento," & _
                        " dupl_cd_duplicata,ORDEM,dupl_nr_duplicata,ConsFINRelFinanceiros.nofi_dt_entrada,nofi_dt_emissao,cere_cd_Pcr," & _
                        " plco_cd_Conta,dist_vl_GlosaDevolucao,dist_vl_valor,ConsFINRelFinanceiros.nofi_vl_valor," & _
                        " CASE WHEN tab.nofi_dt_entrada >= " & FunNuloData(dtpFim.Value, NomeSgbd) & " AND tab.nofi_tx_origemqualifat = 'S' THEN tab.nofi_vl_valor" & _
                        " ELSE ConsFINRelFinanceiros.dupl_vl_valor END AS dupl_vl_valor,  DESCONTO,ACRESCIMO,dupl_tx_status," & _
                        " dupl_tx_debcred,cere_tx_Descricao,plco_tx_DescContabil,nofi_tx_TipoFatura,nofi_tx_PendEstoque," & _
                        " focl_tx_Fantasia,nofi_nr_fatura,tido_tx_Financeiro,empr_cd_empresa,dupl_dt_PagRec,dupl_tx_Estorno," & _
                        " coco_cd_codigo,focl_tx_RazaoSocial,dupl_tx_TipoPagRec,dupl_tx_NaoRelFinanceiro FROM ConsFINRelFinanceiros" & _
                        " LEFT OUTER JOIN (SELECT DISTINCT N.nofi_tx_origemqualifat , N.nofi_nr_documento, N.nofi_vl_valor, g.nofi_dt_entrada " & _
                        " FROM notasfiscais n INNER JOIN notasfiscais g ON n.nofi_nr_documento = g.nofi_nr_documento AND n.focl_cd_FornCli = " & _
                        " g.focl_cd_FornCli and n.nofi_cd_notafiscal <> g.nofi_cd_notafiscal and n.nofi_tx_historico <> g.nofi_tx_historico and " & _
                        " n.nofi_tx_tipomov = 'E' AND g.nofi_tx_tipomov = 'S') tab ON tab.nofi_nr_documento = ConsFINRelFinanceiros.nofi_nr_documento "
    
    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT DISTINCT " & XLT_CONSULTA & " WHERE " & XGT_SELECAO)
   
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        FrmRelPagtoRealizar.MousePointer = vbDefault
        Exit Sub
    End If
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
        
    FrmVisRelatorios.Caption = "Relação de Posição Financeira"
    If XFormulario = "FrmRelPosicaoFinanceira" Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelPosicaoFinanceira.rpt")
    Else
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelPosicaoFinanceiraRecebimento.rpt")
    End If
    
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
    
    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("Periodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
        .GetItemByName("Banco").Text = Chr(34) & FiltroBanco & Chr(34)
        .GetItemByName("Fornecedor").Text = Chr(34) & FiltroFornCli & Chr(34)
        .GetItemByName("CodEmpresa").Text = PCodEmpresa
        .GetItemByName("FiltroCentroCusto").Text = Chr(34) + FiltroCentroCusto + Chr(34)
        .GetItemByName("FiltroContaContabil").Text = Chr(34) & FiltroContaContabil & Chr(34)
        .GetItemByName("Titulo").Text = Chr(34) & XLT_TITULO & Chr(34)
        .GetItemByName("TipoData").Text = Chr(34) + IIf(ChkTipoData.Value = Checked, "V", "C") + Chr(34)
        
    End With
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    FrmRelPagtoRealizar.MousePointer = vbDefault
End Sub

Private Sub CmdLimpaConta_Click()
  CboConta.BoundText = 0
  CboConta.Text = ""
  Mskconta = ""
End Sub

Private Sub CmdLimpaPcr_Click()
    CboPcr.BoundText = 0
    CboPcr.Text = ""
    MskPcr.Text = ""
End Sub

Private Sub CmdLimparBcInicio_Click()
    CboCCorrente.BoundText = 0
    CboCCorrente.Text = ""
End Sub

Private Sub CmdLimparForn_Click()
    CboFornecedor.BoundText = 0
    CboFornecedor.Text = ""
End Sub

Private Sub Form_Load()
  Dim Diferencial As Integer
  
  subManutencaoJanelasAtivas "I", "FrmRelPagtoRealizar"
  'Alteração filtro CC por CGC Raiz - Samuel 27/09/18
  If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
    subConectarControleDadosNV DatBanco, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
  Else
    subConectarControleDadosNV DatBanco, "SELECT * FROM ConsGENCCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
  End If
  subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and cere_tx_tipo = 'A' ORDER BY cere_cd_estruturado", Estatico
  subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo where empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
  
  Set Formulario = FrmRelPagtoRealizar
  Diferencial = 0
  
  'Pagamentos
  If XFormulario = "FrmRelPosicaoFinanceira" Then
    FrmRelPagtoRealizar.Caption = "Relação de Posição Financeira"
    subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'F' ORDER BY focl_tx_fantasia ", Estatico
  'Recebimentos
  Else
    subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'C' ORDER BY focl_tx_fantasia ", Estatico
    FrmRelPagtoRealizar.Caption = "Relação de Posição Financeira"
    LblNomeFantasia.Caption = "Cliente: "
  End If
  
End Sub

Private Sub MskConta_GotFocus()
'  Call SelecionaMSK(Mskconta)
End Sub

Private Sub MskConta_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then mskConta_LostFocus
End Sub

Private Sub mskConta_LostFocus()
  If Mskconta.Text <> "" Then
    If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
        Mskconta.Text = Format(Mskconta.Text, XGT_MSKCODREDUZIDO)
    End If
    CboConta.BoundText = Mskconta.Text
    If CboConta.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
      Mskconta.SetFocus
    End If
  End If
End Sub

Private Sub MskPcr_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then MskPcr_LostFocus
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
