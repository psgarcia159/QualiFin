VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelImpostos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Emissão de DARF"
   ClientHeight    =   4305
   ClientLeft      =   4065
   ClientTop       =   3510
   ClientWidth     =   4545
   Icon            =   "FrmRelImpostos.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4305
   ScaleWidth      =   4545
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox TxtObservacao 
      Height          =   1215
      Left            =   120
      MultiLine       =   -1  'True
      TabIndex        =   14
      Top             =   2520
      Width           =   4335
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   375
      Left            =   2160
      TabIndex        =   6
      Top             =   3840
      Width           =   1035
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   3360
      TabIndex        =   7
      Top             =   3840
      Width           =   1035
   End
   Begin Threed.SSFrame FraApuracao 
      Height          =   750
      Left            =   75
      TabIndex        =   13
      Top             =   885
      Width           =   4365
      _Version        =   65536
      _ExtentX        =   7699
      _ExtentY        =   1323
      _StockProps     =   14
      Caption         =   "Período de Apuração"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Enabled         =   0   'False
      Begin MSComCtl2.DTPicker dtpInicio2 
         Height          =   315
         Left            =   1320
         TabIndex        =   2
         Top             =   300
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
         CurrentDate     =   37460
      End
   End
   Begin MSAdodcLib.Adodc DatImposto 
      Height          =   330
      Left            =   1245
      Top             =   1755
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
      Caption         =   "DatImposto"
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
   Begin MSDataListLib.DataCombo CboImposto 
      Bindings        =   "FrmRelImpostos.frx":2AFA
      Height          =   330
      Left            =   630
      TabIndex        =   5
      Top             =   1755
      Width           =   3795
      _ExtentX        =   6694
      _ExtentY        =   582
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "DarfDam"
      BoundColumn     =   "nofi_nr_documento"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSFrame FraRecolhimento 
      Height          =   750
      Left            =   75
      TabIndex        =   10
      Top             =   90
      Width           =   4365
      _Version        =   65536
      _ExtentX        =   7699
      _ExtentY        =   1323
      _StockProps     =   14
      Caption         =   "Período de Recolhimento"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   660
         TabIndex        =   0
         Top             =   300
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
         CurrentDate     =   37460
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   2700
         TabIndex        =   1
         Top             =   300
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
         CurrentDate     =   37460
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Até:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2190
         TabIndex        =   12
         Top             =   330
         Visible         =   0   'False
         Width           =   480
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "De:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   165
         TabIndex        =   11
         Top             =   330
         Visible         =   0   'False
         Width           =   435
      End
   End
   Begin Threed.SSFrame Fraperiodo 
      Height          =   750
      Left            =   75
      TabIndex        =   3
      Top             =   885
      Width           =   4365
      _Version        =   65536
      _ExtentX        =   7699
      _ExtentY        =   1323
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Enabled         =   0   'False
      Begin MSComCtl2.DTPicker dtpApuracao 
         Height          =   315
         Left            =   2100
         TabIndex        =   4
         Top             =   240
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "MM/yyyy"
         DateIsNull      =   -1  'True
         Format          =   194838531
         CurrentDate     =   37460
      End
      Begin VB.Label LblPeriodo 
         Alignment       =   1  'Right Justify
         Caption         =   "Competência:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   75
         TabIndex        =   9
         Top             =   300
         Visible         =   0   'False
         Width           =   1920
      End
   End
   Begin VB.Label LblObservacao 
      Caption         =   "Histórico do DARF"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   15
      Top             =   2280
      Width           =   1815
   End
   Begin VB.Label LblImposto 
      Alignment       =   1  'Right Justify
      Caption         =   "DARF:"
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
      Left            =   60
      TabIndex        =   8
      Top             =   1815
      Width           =   525
   End
End
Attribute VB_Name = "FrmRelImpostos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Cboimposto_Change()
    If CboImposto.Text <> "" Then
        DatImposto.Recordset.Bookmark = CboImposto.SelectedItem
    End If
End Sub

Private Sub CboImposto_LostFocus()
Dim ResImposto As Object
If CboImposto.Text <> "" Then
    SubQOpenRecordset ResImposto, "SELECT nofi_tx_historico FROM NotasFiscais " & _
                    " WHERE nofi_nr_documento = " & "'" & CboImposto.Text & "'" & "", Estatico
    
    TxtObservacao.Text = ResImposto!nofi_tx_historico
    ResImposto.Close
End If
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
  Dim FiltroCodAtividade As String, FiltroTotFatura As String, FiltroApuracao As String
  Dim ResCodAtiv As Object
  Dim TotalFat As Double
  Dim Xhistorico As String
  Dim FornCli As Object
  FrmRelImpostos.MousePointer = vbHourglass
  
  'Verificações
  If XFormulario = "RelDARF" Then
    Xhistorico = TxtObservacao.Text
    If IsNull(dtpInicio2.Value) Then
      MsgBox "Período de Apuração é Obrigatório Ex: (05/01)", vbCritical, "CAMPO OBRIGATÓRIO"
      Me.MousePointer = vbDefault
      If IsNull(dtpInicio2.Value) Then dtpInicio2.SetFocus
      Exit Sub
    End If
  End If
  
  'Seleções
  XGT_SELECAO = "(ConsFINFluxoCaixa.tido_tx_sigla = '" & TipoRecolhi & _
    "') AND ConsFINFluxoCaixa.NumDocumento = '" & CboImposto.BoundText & "'"
    
  SubQOpenRecordset FornCli, "SELECT focl_tx_CgcCpf FROM ConsFINFluxoCaixa WHERE " & XGT_SELECAO, "Estatico"
  If (IsNull(FornCli!focl_tx_CgcCpf)) Then
    MsgBox "Não é possível gerar GPS pois existe mais de um INSS associado à conta!", vbInformation
    FornCli.Close
    Exit Sub
  End If
  
  'Abre os recordsets e verifica se eles possuem dados
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINFluxoCaixa WHERE " & XGT_SELECAO)
  If XGO_RSRELATORIO.EOF Then
    MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
    Me.MousePointer = vbDefault
    FrmRelFluxoCaixa.MousePointer = vbDefault
    Exit Sub
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Abre os relatórios
  If XFormulario = "RelDARF" Then
    FrmVisRelatorios.Caption = "Emissão de DARF"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\DARF.rpt")
    FiltroApuracao = Format(dtpInicio2.Value, "dd/mm/yyyy")
  ElseIf XFormulario = "RelDAM" Then
    FrmVisRelatorios.Caption = "Emissão de DAM"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\DAM.rpt")
  ElseIf XFormulario = "RelINSS" Then
    FrmVisRelatorios.Caption = "Emissão de GPS"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\INSS.rpt")
  End If
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
          
  SubQOpenRecordset ResCodAtiv, "SELECT NotasFiscais.nofi_vl_valor,DescontosNF.deen_nr_fatura,DescontosNF.deen_nr_DarfDam, DescontosImpostos.desc_nr_atividade FROM DescontosNF LEFT OUTER JOIN DescontosImpostos ON DescontosNF.desc_cd_desconto = DescontosImpostos.desc_cd_desconto LEFT OUTER JOIN NotasFiscais ON DescontosNF.deen_nr_fatura = NotasFiscais.nofi_nr_fatura WHERE DescontosNF.deen_nr_darfdam = '" & Right(CboImposto.BoundText, 7) & "'", Estatico
  FiltroCodAtividade = FunNulo(ResCodAtiv!desc_nr_atividade)
  If XFormulario = "RelDAM" Then 'Total das Faturas
    While Not ResCodAtiv.EOF
      TotalFat = TotalFat + ResCodAtiv!nofi_vl_valor
      ResCodAtiv.MoveNext
    Wend
    FiltroTotFatura = CStr(Format(TotalFat, "standard"))
  End If
  ResCodAtiv.Close
          
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CodAtividade").Text = Chr(34) + FiltroCodAtividade + Chr(34)
    If XFormulario = "RelDARF" Then
      .GetItemByName("PeriodoApuracao").Text = Chr(34) + FiltroApuracao + Chr(34)
      .GetItemByName("Historico").Text = Chr(34) + Xhistorico + Chr(34)
    ElseIf XFormulario = "RelDAM" Then
      .GetItemByName("TotalFatura").Text = Chr(34) + FiltroTotFatura + Chr(34)
    ElseIf XFormulario = "RelINSS" Then
      .GetItemByName("PeriodoApuracao").Text = Chr(34) + Format(dtpApuracao.Value, "dd/mm/yyyy") + Chr(34)
    End If
    .GetItemByName("CodEmpresa").Text = Chr(34) + CStr(PCodEmpresa) + Chr(34)
  End With
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
  FrmRelImpostos.MousePointer = vbDefault
End Sub

Private Sub dtpFim_LostFocus()
  If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    subConectarControleDadosNV DatImposto, "select ConsFINNotasFiscais.nofi_nr_documento as DarfDam from ConsFINNotasFiscais LEFT JOIN Duplicatas ON Duplicatas.dupl_nr_fatura = ConsFINNotasFiscais.nofi_nr_fatura where nofi_tx_status = 'Compromissado' and tido_tx_sigla = '" & TipoRecolhi & "' and Duplicatas.dupl_dt_vencimento >= " & (FunNuloData(dtpInicio.Value, NomeSgbd)) & " AND Duplicatas.dupl_dt_vencimento <= " & (FunNuloData(dtpFim.Value, NomeSgbd)) & "", Estatico
  ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
    subConectarControleDadosNV DatImposto, "select ConsFINNotasFiscais.nofi_nr_documento as DarfDam from ConsFINNotasFiscais LEFT JOIN Duplicatas ON Duplicatas.dupl_nr_fatura = ConsFINNotasFiscais.nofi_nr_fatura where nofi_tx_status = 'Compromissado' and tido_tx_sigla = '" & TipoRecolhi & "' and Duplicatas.dupl_dt_vencimento >= " & (FunNuloData(dtpInicio.Value, NomeSgbd)) & "", Estatico
  ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    subConectarControleDadosNV DatImposto, "select ConsFINNotasFiscais.nofi_nr_documento as DarfDam from ConsFINNotasFiscais LEFT JOIN Duplicatas ON Duplicatas.dupl_nr_fatura = ConsFINNotasFiscais.nofi_nr_fatura where nofi_tx_status = 'Compromissado' and tido_tx_sigla = '" & TipoRecolhi & "' AND Duplicatas.dupl_dt_vencimento <= " & (FunNuloData(dtpFim.Value, NomeSgbd)) & "", Estatico
  End If
  CboImposto.Enabled = True
  CmdImprimir.Enabled = True
End Sub



Private Sub Form_Load()
  Dim Diferencial As Integer
  
  subManutencaoJanelasAtivas "I", "FrmRelImpostos"
  Set Formulario = FrmRelImpostos
  Diferencial = 0
  If XFormulario = "RelDARF" Then
    FrmRelImpostos.Caption = "Emissão de DARF"
    Fraperiodo.Visible = False
    Fraperiodo.Enabled = True
    FraApuracao.Enabled = True
  ElseIf XFormulario = "RelDAM" Then
    Diferencial = CboImposto.Top - FraApuracao.Top
    FrmRelImpostos.Caption = "Emissão de DAM"
    Fraperiodo.Visible = False
    Fraperiodo.Enabled = True
    FraApuracao.Visible = False
    FraApuracao.Enabled = True
    LblImposto.Caption = "DAM:"
    LblImposto.Top = LblImposto.Top - Diferencial
    CboImposto.Top = CboImposto.Top - Diferencial
    CmdImprimir.Top = CmdImprimir.Top - Diferencial
    CmdCancelar.Top = CmdCancelar.Top - Diferencial
    FrmRelImpostos.Height = FrmRelImpostos.Height - Diferencial
  ElseIf XFormulario = "RelINSS" Then
    FrmRelImpostos.Caption = "Emissão de GPS(INSS)"
    FraApuracao.Visible = False
    Fraperiodo.Enabled = False
    Fraperiodo.Visible = False
    LblImposto.Caption = "GPS(INSS):"
    LblPeriodo.Visible = True
  End If
  
  If (XGT_MESTRABALHO <> "00:00:00") Then
    dtpInicio.CheckBox = True
    dtpFim.CheckBox = True
    
    dtpInicio.Value = XGT_MESTRABALHO
    dtpFim.Value = DateAdd("d", -1, DateAdd("m", 1, XGT_MESTRABALHO))
    
  End If
End Sub

