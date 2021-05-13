VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelCartaTransferencia 
   Caption         =   "Impressão de Carta de Transferência Bancária"
   ClientHeight    =   3030
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7185
   LinkTopic       =   "Form1"
   ScaleHeight     =   3030
   ScaleWidth      =   7185
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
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
      Left            =   120
      TabIndex        =   11
      Top             =   1800
      Width           =   6930
      Begin VB.TextBox txtEmissor 
         Height          =   315
         Left            =   1320
         TabIndex        =   12
         Top             =   240
         Width           =   5430
      End
      Begin VB.Label LbLEmissor 
         Caption         =   "Emissor:"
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
         Left            =   120
         TabIndex        =   13
         Top             =   240
         Width           =   855
      End
   End
   Begin VB.Frame Frame1 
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
      Left            =   120
      TabIndex        =   7
      Top             =   960
      Width           =   6930
      Begin VB.OptionButton optModelo1 
         Caption         =   "Modelo 1"
         Height          =   375
         Left            =   120
         TabIndex        =   10
         Top             =   240
         Value           =   -1  'True
         Width           =   1335
      End
      Begin VB.OptionButton optModelo2 
         Caption         =   "Modelo 2"
         Height          =   375
         Left            =   2520
         TabIndex        =   9
         Top             =   240
         Width           =   1335
      End
      Begin VB.OptionButton optModelo3 
         Caption         =   "Modelo 3"
         Height          =   375
         Left            =   4920
         TabIndex        =   8
         Top             =   240
         Width           =   1335
      End
   End
   Begin VB.Frame FraPeriodo 
      Caption         =   "Período (Data da Transferência)"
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
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   6930
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1560
         TabIndex        =   3
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   57212929
         CurrentDate     =   37459
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3960
         TabIndex        =   4
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   57212929
         CurrentDate     =   37459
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
         Left            =   3420
         TabIndex        =   6
         Top             =   345
         Width           =   495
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
         Left            =   1020
         TabIndex        =   5
         Top             =   345
         Width           =   495
      End
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   285
      Left            =   4710
      TabIndex        =   1
      Top             =   2610
      Width           =   1035
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   285
      Left            =   5850
      TabIndex        =   0
      Top             =   2610
      Width           =   1035
   End
   Begin MSAdodcLib.Adodc DatBanco 
      Height          =   330
      Left            =   1800
      Top             =   2640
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
End
Attribute VB_Name = "FrmRelCartaTransferencia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Modelo As Integer ' Indica qual o tipo de carta a ser impresso
Private Sub CmdCancelar_Click()
    Unload Me
End Sub
Private Sub CmdImprimir_Click()
'****************************************************************************************************************
    Dim XLO_TIPODOC As ADODB.Recordset
    Dim XLT_SQL As String
    Dim XLT_HISTORICO As String
    Dim XLO_RSEMPRESA As ADODB.Recordset ' Declaração em 24/09/08 - Patrícia
    Dim XLO_RSNOTAFISCAL As ADODB.Recordset ' Declaração em 20/10/08 - Patrícia
    
    Dim FiltroStatus As String          'Filtro do Status que será apresentado no Relatório
    Dim FiltroPeriodo As String         'Filtro do Período que será apresentado no Relatório
    Dim FiltroBanco As String           'Filtro do Banco que será apresentado no Relatório
    
    Modelo = 1
    txtEmissor.Enabled = True


    Me.MousePointer = vbHourglass
    
    XGT_SELECAO = ""
    XGT_CONJUNCAO = ""
    
    'Período
    If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        XGT_SELECAO = "(ConsFINRelCartaTransfBancaria.dupl_dt_vencimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & _
                        " AND ConsFINRelCartaTransfBancaria.dupl_dt_vencimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
        XGT_CONJUNCAO = " AND "
        FiltroPeriodo = "Período: de ... a"
    ElseIf (Not IsNull(dtpInicio.Value) And IsNull(dtpFim.Value)) Then
        XGT_SELECAO = "ConsFINRelCartaTransfBancaria.dupl_dt_vencimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ""
        XGT_CONJUNCAO = " AND "
        FiltroPeriodo = "Período: A partir de "
    ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        XGT_SELECAO = "ConsFINRelCartaTransfBancaria.dupl_dt_vencimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ""
        XGT_CONJUNCAO = " AND "
        FiltroPeriodo = "Período: Até "
    Else
        FiltroPeriodo = "Período: Geral"
    End If
                            
    ImprimeCartaTransferencia (XGT_SELECAO)
    
'*********************************************************************************************************
    Me.MousePointer = vbDefault
End Sub
Private Sub Form_Load()
    Dim Diferencial As Integer
  
    subManutencaoJanelasAtivas "I", "FrmRelTransfBancaria"
    subConectarControleDadosNV DatBanco, "SELECT * FROM ConsGENCCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    
    Set Formulario = FrmRelTransfBancaria
  
    FrmRelTransfBancaria.Caption = "Relação de Transferências Bancárias"
End Sub
Private Sub ImprimeCartaTransferencia(sPeriodo As String)
    Dim XLT_CIDADE As String
    Dim XLT_HISTORICO As String
    Dim XLT_EXTENSO As String
    Dim XLT_TEMDESC As String
    Dim XLD_VALOR As Double
    Dim XLF_VLBRUTO As Double
    Dim XLF_VALORGLOSA As Double
    Dim XLO_SUBRELATORIO As ADODB.Recordset
    Dim XLO_SUBRELATORIO2 As ADODB.Recordset
    Dim XLO_SUBRELATORIO3 As ADODB.Recordset
    Dim XLO_RSEMPRESA     As ADODB.Recordset
    Dim XLO_NOTA As ADODB.Recordset
    Dim XLO_RSCCDESTINO     As ADODB.Recordset '16/10/08-Patrícia
    Dim XLO_EMPRESA  As ADODB.Recordset '16/10/08-Patrícia
    Dim XLO_RSDUPLICATA     As ADODB.Recordset '20/10/08-Patrícia
    
        
    If optModelo1.Value = True Then '02/10/08 - Patrícia
       Modelo = 1
    ElseIf optModelo2.Value = True Then
       Modelo = 2
    Else
       Modelo = 3
    End If
    
    FrmRelCartaTransferencia.MousePointer = vbHourglass
    
    SubQOpenRecordset XLO_EMPRESA, "SELECT * FROM Empresas Where empr_cd_empresa = " & PCodEmpresa, Estatico
    XLT_CIDADE = FunNulo(XLO_EMPRESA!empr_tx_cidade)
    XLT_CIDADE = UCase(Mid(FunNulo(XLO_EMPRESA!empr_tx_cidade), 1, 1)) & LCase(Mid(FunNulo(XLO_EMPRESA!empr_tx_cidade), 2, Len(FunNulo(XLO_EMPRESA!empr_tx_cidade))))
    XLO_EMPRESA.Close
    
    If sPeriodo <> "" Then
        SubQOpenRecordset XLO_NOTA, "SELECT * FROM ConsFINRelCartaTransfBancaria WHERE " & sPeriodo, Estatico
    Else
        SubQOpenRecordset XLO_NOTA, "SELECT * FROM ConsFINRelCartaTransfBancaria", Estatico
    End If
               
    If Not (XLO_NOTA.EOF) Then
            'Se a duplicata não tiver fornecedor é porque é uma transferência bancária.
            If Not (IsNull(XLO_NOTA!focl_cd_FornCli)) Then
                    Set XLO_SUBRELATORIO3 = ConexaoRelatorio.Execute("SELECT * FROM FornClientes WHERE focl_cd_Forncli = " & XLO_NOTA!focl_cd_FornCli & "")
            Else
                    Set XLO_SUBRELATORIO3 = ConexaoRelatorio.Execute("SELECT empr_tx_razaoSocial FROM Empresas WHERE empr_cd_empresa = " & PCodEmpresa)
            End If
                        
            FrmVisRelatoriosEXT.Caption = "Carta de Transferência"
                     
            Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas Where empr_cd_empresa = " & PCodEmpresa)
                        
                If sPeriodo <> "" Then
                        Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCartaTransfBancaria WHERE " & sPeriodo)
                Else
                        Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelCartaTransfBancaria")
                End If
                        
            Select Case Modelo '30/09/08 - Patrícia
            Case Is = 1
                Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\CartaTransferenciaBancariaModelo1.rpt")
            Case Is = 2
                Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\CartaTransferenciaBancariaModelo2.rpt")
            Case Is = 3
                Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\CartaTransferenciaBancariaModelo3.rpt")
            End Select
                           
            'Passa o recordset para o relatório
            XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
                    
            'Ativa os Relatórios
            With XGR_RELATORIO.FormulaFields
                    .GetItemByName("Empresa").Text = Chr(34) + CStr(PCodEmpresa) + Chr(34)
                    .GetItemByName("NomeEmpresa").Text = Chr(34) + CStr(PEmpresa) + Chr(34)
                    .GetItemByName("Cidade").Text = Chr(34) + XLT_CIDADE + "," + Chr(34)
                    .GetItemByName("Emissor").Text = Chr(34) + Trim(txtEmissor) + Chr(34)
                    .GetItemByName("CnpjEmpresa").Text = Chr(34) & "CNPJ: " & Trim(XGO_RSCABECALHO!empr_tx_CGC) & Chr(34)
            End With
        
            FrmRelCartaTransferencia.MousePointer = vbDefault
            txtEmissor.Text = ""
                
            FrmVisRelatoriosEXT.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
            FrmVisRelatoriosEXT.SubVerRelatorio XGR_RELATORIO, ""
    
            XLO_NOTA.Close
    Else
            MsgBox "Não existem Transferência para o período informado.", vbCritical + vbOKOnly, "ATENÇÃO"
    End If

End Sub

Private Sub optModelo1_Click()
    Modelo = 1
    txtEmissor.Enabled = True
    optModelo2.Value = False
    optModelo3.Value = False
End Sub
Private Sub optModelo2_Click()
    Modelo = 2
    txtEmissor.Enabled = False
    optModelo1.Value = False
    optModelo3.Value = False

End Sub
Private Sub optModelo3_Click()
    Modelo = 3
    txtEmissor.Enabled = False
    optModelo1.Value = False
    optModelo2.Value = False

End Sub

