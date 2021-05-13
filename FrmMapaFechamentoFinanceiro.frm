VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelMapaFechamentoFinanceiro 
   Caption         =   "Mapa de Fechamento Financeiro"
   ClientHeight    =   1950
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6735
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1950
   ScaleWidth      =   6735
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   5500
      TabIndex        =   6
      Top             =   1320
      Width           =   1035
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   4300
      TabIndex        =   5
      Top             =   1320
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
      Left            =   200
      TabIndex        =   0
      Top             =   240
      Width           =   6375
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   4080
         TabIndex        =   1
         Top             =   360
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   63373313
         CurrentDate     =   37456
      End
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1200
         TabIndex        =   2
         Top             =   360
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   63373313
         CurrentDate     =   37456
      End
      Begin VB.Label Lblfim 
         Alignment       =   2  'Center
         Caption         =   "Fim:"
         Height          =   255
         Left            =   3660
         TabIndex        =   4
         Top             =   345
         Width           =   375
      End
      Begin VB.Label Lblinicio 
         Alignment       =   2  'Center
         Caption         =   "Início:"
         Height          =   255
         Left            =   300
         TabIndex        =   3
         Top             =   345
         Width           =   735
      End
   End
End
Attribute VB_Name = "FrmRelMapaFechamentoFinanceiro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
     Set XGR_RELATORIO = Nothing
    Dim XLO_COMANDO As New ADODB.Command
    Dim FiltroPeriodo As String
    
    If IsNull(dtpInicio.Value) Or IsNull(dtpFim.Value) Then
         MsgBox "É obrigatório informar a data de início e fim do período.", vbInformation, "Informação"
         Exit Sub
    End If
    
          
    With XLO_COMANDO
        .CommandText = "sp_FechamentoMesFinanceiro"
        .CommandType = adCmdStoredProc
        Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
        .Parameters.Refresh
    End With
    
    Screen.MousePointer = vbHourglass
     
    XLO_COMANDO.Parameters(1).Value = PCodEmpresa

    If dtpInicio.Value Then
        XLO_COMANDO.Parameters(2).Value = Format(dtpInicio.Value, "dd/mm/yyyy")
    End If
    If dtpFim.Value Then
        XLO_COMANDO.Parameters(3).Value = Format(dtpFim.Value, "dd/mm/yyyy")
    End If

    'Período
    If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
    ElseIf (Not IsNull(dtpInicio.Value) And IsNull(dtpFim.Value)) Then
        FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
    ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "dd/mm/yy")
    Else
        FiltroPeriodo = "Período: Geral"
    End If
    
    'Abre o recordset
    Set XGO_RSRELATORIO = XLO_COMANDO.Execute
    If XGO_RSRELATORIO.EOF Then
      MsgBox "Não foram encontrados lançamentos.", vbInformation, _
        "Relatório sem dados"
      Exit Sub
    End If
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
    
    'Carrega o relatório
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelMapaFechamentoFinanceiro.rpt")
    FrmVisRelatorios.Caption = FrmRelMapaFechamentoFinanceiro.Caption
    
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
    
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("CodEmpresa").Text = PCodEmpresa
        .GetItemByName("FiltroPeriodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
    End With
    
    With FrmVisRelatorios
        .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
        FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    End With
    
    Screen.MousePointer = Default
    
End Sub

Private Sub Form_Load()
    
    dtpInicio.Value = Format("01/" & Format(Now, "MM/YYYY"))
    dtpFim.Value = DateAdd("D", -1, DateAdd("M", 1, Format("01/" & Format(Now, "MM/YYYY"))))

End Sub
