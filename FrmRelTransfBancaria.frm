VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelTransfBancaria 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Relatório de Transferências Bancárias"
   ClientHeight    =   2760
   ClientLeft      =   1815
   ClientTop       =   2895
   ClientWidth     =   8205
   Icon            =   "FrmRelTransfBancaria.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2760
   ScaleWidth      =   8205
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   285
      Left            =   7110
      TabIndex        =   7
      Top             =   2430
      Width           =   1035
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   285
      Left            =   5970
      TabIndex        =   6
      Top             =   2430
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
      Height          =   1425
      Left            =   60
      TabIndex        =   10
      Top             =   945
      Width           =   8055
      Begin VB.TextBox TxtCCorrente 
         Height          =   315
         Left            =   825
         MaxLength       =   4
         TabIndex        =   4
         Top             =   900
         Width           =   450
      End
      Begin MSAdodcLib.Adodc DatBanco 
         Height          =   330
         Left            =   2610
         Top             =   960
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
      Begin Threed.SSFrame FraStatus 
         Height          =   615
         Left            =   1650
         TabIndex        =   11
         Top             =   195
         Width           =   4245
         _Version        =   65536
         _ExtentX        =   7488
         _ExtentY        =   1085
         _StockProps     =   14
         Caption         =   "Status"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.CheckBox ChkCompromissado 
            Caption         =   "Compromissado"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   780
            TabIndex        =   2
            Top             =   285
            Value           =   1  'Checked
            Width           =   1425
         End
         Begin VB.CheckBox ChkRealizado 
            Caption         =   "Realizado"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   2640
            TabIndex        =   3
            Top             =   285
            Value           =   1  'Checked
            Width           =   990
         End
      End
      Begin Threed.SSCommand CmdLimparBcInicio 
         Height          =   315
         Left            =   7545
         TabIndex        =   8
         Top             =   900
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelTransfBancaria.frx":2AFA
         Picture         =   "FrmRelTransfBancaria.frx":2F4C
      End
      Begin MSDataListLib.DataCombo CboCCorrente 
         Bindings        =   "FrmRelTransfBancaria.frx":305E
         Height          =   315
         Left            =   1320
         TabIndex        =   5
         Top             =   900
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
         Left            =   195
         TabIndex        =   14
         Top             =   960
         Width           =   570
      End
   End
   Begin VB.Frame FraPeriodo 
      Caption         =   "Período (Vencimento/Pagamento)"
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
      Left            =   1380
      TabIndex        =   9
      Top             =   60
      Width           =   5490
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1080
         TabIndex        =   0
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   95682561
         CurrentDate     =   37459
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3480
         TabIndex        =   1
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   95682561
         CurrentDate     =   37459
      End
      Begin VB.Label LblInicio 
         Alignment       =   1  'Right Justify
         Caption         =   "Início:"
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
         Left            =   540
         TabIndex        =   13
         Top             =   345
         Width           =   495
      End
      Begin VB.Label LblFim 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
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
         Left            =   2940
         TabIndex        =   12
         Top             =   345
         Width           =   495
      End
   End
End
Attribute VB_Name = "FrmRelTransfBancaria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CboCCorrente_Change()
    If CboCCorrente.Text <> "" Then
        DatBanco.Recordset.bookmark = CboCCorrente.SelectedItem
        TxtCCorrente.Text = CboCCorrente.BoundText
    End If
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdImprimir_Click()
    Dim FiltroStatus As String          'Filtro do Status que será apresentado no Relatório
    Dim FiltroPeriodo As String         'Filtro do Período que será apresentado no Relatório
    Dim FiltroBanco As String           'Filtro do Banco que será apresentado no Relatório

    Me.MousePointer = vbHourglass
    
    XGT_SELECAO = ""
    XGT_CONJUNCAO = ""
    
    'Período
    If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        XGT_SELECAO = "(ConsFINRelTransfBancaria.DATA >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & _
                        " AND ConsFINRelTransfBancaria.DATA <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
        XGT_CONJUNCAO = " AND "
        FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
    ElseIf (Not IsNull(dtpInicio.Value) And IsNull(dtpFim.Value)) Then
        XGT_SELECAO = "ConsFINRelTransfBancaria.DATA >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ""
        XGT_CONJUNCAO = " AND "
        FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
    ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        XGT_SELECAO = "ConsFINRelTransfBancaria.DATA <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ""
        XGT_CONJUNCAO = " AND "
        FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "dd/mm/yy")
    Else
        FiltroPeriodo = "Período: Geral"
    End If
                            
    'Status
    If ChkCompromissado.Value = ChkRealizado.Value Then
        FiltroStatus = "Status: Geral"
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "(ConsFINRelTransfBancaria.nofi_tx_status = 'C' OR ConsFINRelTransfBancaria.nofi_tx_status = 'R')"
        XGT_CONJUNCAO = " AND "
    Else
        If ChkCompromissado.Value = 1 Then 'Compromissado
            FiltroStatus = "Status: Compromissado"
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "(ConsFINRelTransfBancaria.nofi_tx_status = 'C')"
            XGT_CONJUNCAO = " AND "
        Else
            FiltroStatus = "Status: Realizado"
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "(ConsFINRelTransfBancaria.nofi_tx_status = 'R')"
            XGT_CONJUNCAO = " AND "
        End If
    End If
                    
    'Banco
    If Trim$(CboCCorrente.Text) <> "" Then
        DatBanco.Recordset.bookmark = CboCCorrente.SelectedItem
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "ConsFINRelTransfBancaria.coco_cd_codigo = " + CStr(CboCCorrente.BoundText)
        FiltroBanco = "Banco: " & Trim$(DatBanco.Recordset.Fields("banc_tx_descricao")) & _
            " Agência: " & Trim$(DatBanco.Recordset.Fields("coco_nm_agencia")) & " Conta: " _
            & Trim$(DatBanco.Recordset.Fields("coco_tx_conta")) & ""
    Else
        FiltroBanco = "Banco, Agência e Conta: Geral"
    End If
    
    'Filtra a empresa Ativa
    XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINRelTransfBancaria.empr_cd_empresa = " & CStr(PCodEmpresa)
    
    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelTransfBancaria WHERE " & XGT_SELECAO & " ORDER BY DATA")
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        FrmRelTransfBancaria.MousePointer = vbDefault
        Exit Sub
    End If
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
    
    'Carrega os relatórios
    FrmVisRelatorios.Caption = "Relação de Transferências Bancárias"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelTransferencia.rpt")
            
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
    
    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("Periodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
        .GetItemByName("Banco").Text = Chr(34) & FiltroBanco & Chr(34)
        .GetItemByName("CodEmpresa").Text = PCodEmpresa
        .GetItemByName("Status").Text = Chr(34) & FiltroStatus & Chr(34)
    End With
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    Me.MousePointer = vbDefault
End Sub

Private Sub CmdLimparBcInicio_Click()
    CboCCorrente.BoundText = 0
    CboCCorrente.Text = ""
End Sub

Private Sub Form_Load()
    Dim Diferencial As Integer
  
    subManutencaoJanelasAtivas "I", "FrmRelTransfBancaria"
    'Alteração filtro CC por CGC Raiz - Samuel 27/09/18
    If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
        subConectarControleDadosNV DatBanco, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
    Else
        subConectarControleDadosNV DatBanco, "SELECT * FROM ConsGENCCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    End If
    
    Set Formulario = FrmRelTransfBancaria
  
    FrmRelTransfBancaria.Caption = "Relação de Transferências Bancárias"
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
