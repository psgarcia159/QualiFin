VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelIndicadorContasAtraso 
   Caption         =   "Indicador de Contas a Pagar/Receber"
   ClientHeight    =   2385
   ClientLeft      =   3090
   ClientTop       =   3630
   ClientWidth     =   5430
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "FrmRelIndicadorContasAtraso"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2316.465
   ScaleMode       =   0  'User
   ScaleWidth      =   6690
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FraTipoMovimentacao 
      Caption         =   "Tipo:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   660
      Left            =   240
      TabIndex        =   0
      Top             =   1080
      Width           =   4995
      Begin VB.OptionButton OptSaida 
         Caption         =   "A Pagar"
         Height          =   200
         Left            =   840
         TabIndex        =   4
         Top             =   240
         Value           =   -1  'True
         Width           =   1470
      End
      Begin VB.OptionButton OptEntrada 
         Caption         =   "A Receber"
         Height          =   200
         Left            =   3045
         TabIndex        =   5
         Top             =   255
         Width           =   1335
      End
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   4200
      TabIndex        =   7
      Top             =   1920
      Width           =   1035
   End
   Begin VB.Frame FraPeriodo 
      Caption         =   "Período"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   780
      Left            =   240
      TabIndex        =   1
      Top             =   240
      Width           =   4995
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3120
         TabIndex        =   3
         Top             =   255
         Width           =   1515
         _ExtentX        =   2672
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
         DateIsNull      =   -1  'True
         Format          =   194838529
         CurrentDate     =   37456
      End
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   840
         TabIndex        =   2
         Top             =   255
         Width           =   1515
         _ExtentX        =   2672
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
         DateIsNull      =   -1  'True
         Format          =   194838529
         CurrentDate     =   39884.5823263889
      End
      Begin VB.Label Lblinicio 
         Alignment       =   2  'Center
         Caption         =   "Início:"
         Height          =   255
         Left            =   240
         TabIndex        =   9
         Top             =   300
         Width           =   735
      End
      Begin VB.Label Lblfim 
         Alignment       =   2  'Center
         Caption         =   "Fim:"
         Height          =   255
         Left            =   2760
         TabIndex        =   8
         Top             =   300
         Width           =   375
      End
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir..."
      Height          =   375
      Left            =   3000
      TabIndex        =   6
      Top             =   1920
      Width           =   1035
   End
End
Attribute VB_Name = "FrmRelIndicadorContasAtraso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub Option1_Click()

End Sub

Private Sub Option2_Click()

End Sub

Private Sub Tipo_DragDrop(Source As Control, X As Single, Y As Single)

End Sub

Private Sub CmdImprimir_Click()
    'Henrique Lima 20/03/2009 -- Início
    Dim xNomeSistema As String
    Dim ResTotal As Object
    
    FrmRelIndicadorContasAtraso.MousePointer = vbHourglass
    
    XGT_SELECAO = ""
    XGT_CONJUNCAO = " "
    
    If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "(dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
        " AND dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
        FiltroPeriodo = "Período (Data Pagamento): " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
        XGT_CONJUNCAO = " AND "
    ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "(dupl_dt_pagrec >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ")"
        FiltroPeriodo = "Período (Data Pagamento): A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
        XGT_CONJUNCAO = " AND "
    ElseIf IsNull(dtpInicio.Value) And (Not IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "(dupl_dt_pagrec <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
        FiltroPeriodo = "Período (Data Pagamento): Até " & Format$(dtpFim.Value, "dd/mm/yy")
        XGT_CONJUNCAO = " AND "
    Else
        FiltroPeriodo = "Período: Geral"
    End If
    
    'Nos outros itens o tipo de movimentação é somente de saída
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_Empresa = " & PCodEmpresa
    
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
    
    'Abre os recordsets e verifica se eles possuem dados
    If OptEntrada = True Then
        Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFinIndicadorContasReceber WHERE " & XGT_SELECAO)
    Else
        Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFinIndicadorContasPagar WHERE " & XGT_SELECAO)
    End If
    
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        FrmRelIndicadorContasAtraso.MousePointer = vbDefault
        Exit Sub
    End If
    
    'Carrega o relatório
    If OptEntrada = True Then
        FrmVisRelatorios.Caption = "Indicador - Contas a Receber"
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelIndicadorRec.rpt")
    Else
        FrmVisRelatorios.Caption = "Indicador - Contas a Pagar"
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelIndicadorPag.rpt")
    End If
    
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
    
    SubQOpenRecordset ResTotal, "SELECT roti_tx_modulo From Rotinas WHERE Rotinas.roti_tx_Programa = 'FrmRelIndicadorContasAtraso'", Estatico
    xNomeSistema = FunNuloVal(ResTotal!roti_tx_modulo)
    ResTotal.Close
     
    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("Periodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
        .GetItemByName("CodEmpresa").Text = Chr(34) & CStr(PCodEmpresa) & Chr(34)
        .GetItemByName("Sistema").Text = Chr(34) & xNomeSistema & Chr(34)
    End With
    
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    FrmRelIndicadorContasAtraso.MousePointer = vbDefault
    'Henrique Lima 20/03/2009 -- Fim
End Sub
Private Sub Form_Load()
    'Henrique Lima 20/03/2009
    Set Formulario = FrmRelIndicadorContasAtraso
    subManutencaoJanelasAtivas "I", "FrmRelIndicadorContasAtraso"
    
    If (XGT_MESTRABALHO <> "00:00:00") Then
      dtpInicio.CheckBox = True
      dtpFim.CheckBox = True
      
      dtpInicio.Value = XGT_MESTRABALHO
      dtpFim.Value = DateAdd("d", -1, DateAdd("m", 1, XGT_MESTRABALHO))
      
    End If
    'Henrique Lima 20/03/2009
End Sub
