VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmExpContabilidade 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Exportação para Contabilidade"
   ClientHeight    =   1965
   ClientLeft      =   2520
   ClientTop       =   3435
   ClientWidth     =   7755
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmExpContabilidade.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1965
   ScaleWidth      =   7755
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtEmpresa 
      Height          =   315
      Left            =   1080
      MaxLength       =   3
      TabIndex        =   9
      Top             =   1500
      Width           =   540
   End
   Begin VB.TextBox TxtFilial 
      Height          =   315
      Left            =   2385
      MaxLength       =   3
      TabIndex        =   10
      Top             =   1500
      Width           =   540
   End
   Begin VB.CommandButton CmdExportar 
      Caption         =   "&Exportar"
      Height          =   345
      Left            =   5520
      TabIndex        =   11
      Top             =   1470
      Width           =   1020
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   345
      Left            =   6600
      TabIndex        =   12
      Top             =   1470
      Width           =   1020
   End
   Begin VB.Frame FraPeriodo 
      Caption         =   " Período de Lançamento: "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   750
      Left            =   75
      TabIndex        =   14
      Top             =   645
      Width           =   7560
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1365
         TabIndex        =   7
         Top             =   285
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yyyy"
         Format          =   81854465
         CurrentDate     =   40092
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   4440
         TabIndex        =   8
         Top             =   285
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yyyy"
         Format          =   81854465
         CurrentDate     =   40092
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         Caption         =   "Fim:"
         Height          =   255
         Left            =   3960
         TabIndex        =   16
         Top             =   330
         Width           =   375
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         Caption         =   "Início:"
         Height          =   255
         Left            =   705
         TabIndex        =   15
         Top             =   330
         Width           =   735
      End
   End
   Begin Threed.SSPanel SSPanel3 
      Height          =   495
      Left            =   60
      TabIndex        =   13
      Top             =   105
      Width           =   7575
      _Version        =   65536
      _ExtentX        =   13361
      _ExtentY        =   873
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.OptionButton OptDominio 
         Caption         =   "Domínio"
         Height          =   255
         Left            =   6480
         TabIndex        =   6
         Top             =   120
         Width           =   975
      End
      Begin VB.OptionButton OptAlterdata 
         Caption         =   "Alterdata"
         Height          =   255
         Left            =   5265
         TabIndex        =   5
         Top             =   135
         Width           =   975
      End
      Begin VB.OptionButton OptRMWin 
         Caption         =   "RM CONT"
         Height          =   255
         Left            =   1440
         TabIndex        =   1
         Top             =   120
         Width           =   1080
      End
      Begin VB.OptionButton OptPC 
         Caption         =   "PC D/C"
         Height          =   255
         Left            =   4380
         TabIndex        =   4
         Top             =   120
         Width           =   840
      End
      Begin VB.OptionButton OptHercules 
         Caption         =   "HÉRCULES"
         Height          =   255
         Left            =   2505
         TabIndex        =   2
         Top             =   120
         Width           =   1155
      End
      Begin VB.OptionButton OptRMCont 
         Caption         =   "RM CONT DOS"
         Height          =   255
         Left            =   60
         TabIndex        =   0
         Top             =   120
         Value           =   -1  'True
         Width           =   1410
      End
      Begin VB.OptionButton OptXTDC 
         Caption         =   "XTDC"
         Height          =   255
         Left            =   3660
         TabIndex        =   3
         Top             =   120
         Width           =   765
      End
   End
   Begin MSComDlg.CommonDialog DlgSalvar 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Empresa:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   120
      TabIndex        =   18
      Top             =   1545
      Width           =   855
   End
   Begin VB.Label LblFilial 
      Alignment       =   1  'Right Justify
      Caption         =   "Filial:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   1860
      TabIndex        =   17
      Top             =   1545
      Width           =   495
   End
End
Attribute VB_Name = "FrmExpContabilidade"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim XBanco As String
Dim XAgencia As String, XConta As String


Private Sub CmdCancelar_Click()
    Unload Me
End Sub


Private Sub CmdExportar_Click()
    Dim XLT_SQL As String
    Dim XLO_EXPORTA As ADODB.Recordset
    Dim XLO_COMANDO                     As New ADODB.Command
    Dim XLT_TEXTO As String
    Dim XLT_TEXTO_CC As String
    Dim XCCDebito As String
    Dim XNumArq As String, XData As String, XCCCredito As String
    Dim XLocalArq As String, xdebito As String, Xvalor As String
    Dim xcredito As String, xcc As String, xdescricao As String
    Dim XLT_NUMDOC As String
    Dim XLI_VALOR As Integer
    Dim XLL_CODNOTA As Long

   If OptDominio.Value = True Then
            
            With XLO_COMANDO
                .CommandTimeout = 0
                .CommandText = "sp_ExportacaoContabilDominio"
                .CommandType = adCmdStoredProc
                Set XLO_COMANDO.ActiveConnection = Conexao
                'Cria automaticamente todos os parâmetros dentro do objeto Comando
                .Parameters.Refresh
            End With

            'Adiciona os parâmetros a procedure
            XLO_COMANDO.Parameters(1).Value = PCodEmpresa
            XLO_COMANDO.Parameters(2).Value = dtpInicio.Value
            XLO_COMANDO.Parameters(3).Value = dtpFim.Value
            If (Len(Trim(txtEmpresa.Text)) > 0) Then
                XLO_COMANDO.Parameters(4).Value = CInt(txtEmpresa.Text)
            Else
                XLO_COMANDO.Parameters(4).Value = 0
            End If
             
            Set XLO_EXPORTA = XLO_COMANDO.Execute
            
    ElseIf (OptAlterdata.Value = True) Then
        'Período
        If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
            XLT_SQL = "SELECT * FROM ConsFINExpContabilSistAlterData " & _
                        " WHERE lanc_dt_Data >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & _
                        " AND lanc_dt_Data <= " & FunNuloData(dtpFim.Value, NomeSgbd) & "" & _
                        " AND empr_cd_empresa = " & PCodEmpresa & " "
        ElseIf (Not IsNull(dtpInicio.Value) And IsNull(dtpFim.Value)) Then
            XLT_SQL = "SELECT * FROM ConsFINExpContabilSistAlterData " & _
                        " WHERE lanc_dt_Data >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & _
                        " AND empr_cd_empresa = " & PCodEmpresa & " "
        ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
            XLT_SQL = "SELECT * FROM ConsFINExpContabilSistAlterData " & _
                        " WHERE lanc_dt_Data <= " & FunNuloData(dtpFim.Value, NomeSgbd) & "" & _
                        " AND empr_cd_empresa = " & PCodEmpresa & " "
        Else
            XLT_SQL = "SELECT * FROM ConsFINExpContabilSistAlterData " & _
                        " WHERE empr_cd_empresa = " & PCodEmpresa & " "
        End If

        SubQOpenRecordset XLO_EXPORTA, XLT_SQL, Estatico
    Else
        'Período
        If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
            XLT_SQL = "SELECT * FROM ConsFINExpContabilSistExterno " & _
                        " WHERE lanc_dt_Data >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & _
                        " AND lanc_dt_Data <= " & FunNuloData(dtpFim.Value, NomeSgbd) & "" & _
                        " AND empr_cd_empresa = " & PCodEmpresa & " ORDER BY lanc_dt_data"
        ElseIf (Not IsNull(dtpInicio.Value) And IsNull(dtpFim.Value)) Then
            XLT_SQL = "SELECT * FROM ConsFINExpContabilSistExterno " & _
                        " WHERE lanc_dt_Data >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & _
                        " AND empr_cd_empresa = " & PCodEmpresa & " ORDER BY lanc_dt_data"
        ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
            XLT_SQL = "SELECT * FROM ConsFINExpContabilSistExterno " & _
                        " WHERE lanc_dt_Data <= " & FunNuloData(dtpFim.Value, NomeSgbd) & "" & _
                        " AND empr_cd_empresa = " & PCodEmpresa & " ORDER BY lanc_dt_data"
        Else
            XLT_SQL = "SELECT * FROM ConsFINExpContabilSistExterno " & _
                        " WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY lanc_dt_data"
        End If
    
        SubQOpenRecordset XLO_EXPORTA, XLT_SQL, Estatico
    End If

    
    
    DlgSalvar.Filter = "Text (*.txt)|*.txt"
    DlgSalvar.FileName = "Exportação Contábil"
    DlgSalvar.DialogTitle = "Arquivo de Exportação Contábil"
    DlgSalvar.InitDir = XGT_LOCALARQ
    DlgSalvar.CancelError = False
    DlgSalvar.ShowSave
    
    If DlgSalvar.FileName = "" Then
        Exit Sub
    End If
    
    If DlgSalvar.FileName <> "" Then
        XGT_LOCALARQ = DlgSalvar.FileName
        XGT_ARQUIVO = DlgSalvar.FileTitle
    End If
    
    Open XGT_LOCALARQ For Output As #1
        
    While Not XLO_EXPORTA.EOF
        'RM CONT
        If OptRMCont.Value = True Then
            XData = Format(XLO_EXPORTA!lanc_dt_Data, "DDMMYYYY")
            If Not IsNull(XLO_EXPORTA!plco_cd_Debito) Then
                xdebito = Space(8 - Len(Trim(Str(CLng(XLO_EXPORTA!plco_cd_CodReduzDebito))))) + Trim(Str(CLng(XLO_EXPORTA!plco_cd_CodReduzDebito)))
            Else
                xdebito = Space(8)
            End If
            If Not IsNull(XLO_EXPORTA!plco_cd_credito) Then
                xcredito = Space(20 - Len(Trim(Str(CLng(XLO_EXPORTA!plco_cd_CodReduzCredito))))) + Trim(Str(CLng(XLO_EXPORTA!plco_cd_CodReduzCredito)))
            Else
                xcredito = Space(20)
            End If
            If Not IsNull(XLO_EXPORTA!cere_cd_pcrDebitar) Then
                XCCDebito = Trim(XLO_EXPORTA!cere_cd_EstrutDebito) + Space(10 - Len(XLO_EXPORTA!cere_cd_EstrutDebito))
            Else
                XCCDebito = ""
            End If
            If Not IsNull(XLO_EXPORTA!cere_cd_pcrCreditar) Then
                XCCCredito = Trim(XLO_EXPORTA!cere_cd_EstrutCredito) + Space(10 - Len(XLO_EXPORTA!cere_cd_EstrutCredito))
            Else
                XCCCredito = ""
            End If
            'xdescricao = XLO_EXPORTA!lanc_tx_historico + Space(66)
            If Len(XLO_EXPORTA!lanc_tx_historico) < 186 Then
                xdescricao = XLO_EXPORTA!lanc_tx_historico + Space(186 - Len(XLO_EXPORTA!lanc_tx_historico))
            Else
                xdescricao = Mid(XLO_EXPORTA!lanc_tx_historico, 1, 186)
            End If
            Xvalor = (XLO_EXPORTA!lanc_vl_valor * 100 \ 1) / 100
            'Xvalor = FunTrataFloat(XLO_EXPORTA!lanc_vl_valor)
            Xvalor = FunTrataFloat(Xvalor)
            If Mid(Right(Xvalor, 3), 1, 1) <> "." Then 'Não tem duas casas decimais
                If Mid(Right(Xvalor, 2), 1, 1) = "." Then
                    'tem 1 casa decimal
                    Xvalor = Xvalor + "0"
                Else
                    'não tem nenhuma casa decimal
                    Xvalor = Xvalor + ".00"
                End If
            End If
            Xvalor = Space(18 - Len(Trim(Xvalor))) + Trim(Xvalor)
            If XCCCredito <> "" Then
                XLT_TEXTO = XData + Space(8) + xdebito + xcredito + Space(32) + Xvalor + Space(8) + xdescricao + Space(3) + XCCCredito
            ElseIf XCCDebito <> "" Then
                XLT_TEXTO = XData + Space(8) + xdebito + xcredito + Space(32) + Xvalor + Space(8) + xdescricao + Space(3) + XCCDebito
            Else
                XLT_TEXTO = XData + Space(8) + xdebito + xcredito + Space(32) + Xvalor + Space(8) + xdescricao + Space(3) + Space(10)
            End If
            Print #1, XLT_TEXTO
            
        'RM CONT - WINDOWS
        ElseIf OptRMWin.Value = True Then
            XData = Format(XLO_EXPORTA!lanc_dt_Data, "DDMMYYYY")
            If Not IsNull(XLO_EXPORTA!plco_cd_Debito) Then
                'xdebito = Space(20 - Len(XLO_EXPORTA!plco_cd_CodReduzDebito)) + Trim(XLO_EXPORTA!plco_cd_Debito)
                xdebito = Trim(XLO_EXPORTA!plco_cd_estrutdebito) + Space(20 - Len(XLO_EXPORTA!plco_cd_estrutdebito))
            Else
                xdebito = Space(20)
            End If
            If Not IsNull(XLO_EXPORTA!plco_cd_credito) Then
                'xcredito = Space(20 - Len(XLO_EXPORTA!plco_cd_CodReduzcredito)) + Trim(XLO_EXPORTA!plco_cd_contacredito)
                xcredito = Trim(XLO_EXPORTA!plco_cd_estrutcredito) + Space(20 - Len(XLO_EXPORTA!plco_cd_estrutcredito))
            Else
                xcredito = Space(20)
            End If
            If Not IsNull(XLO_EXPORTA!cere_cd_pcrDebitar) Then
                XCCDebito = Trim(XLO_EXPORTA!cere_cd_EstrutDebito) + Space(10 - Len(XLO_EXPORTA!cere_cd_EstrutDebito))
            Else
                XCCDebito = Space(10)
            End If
            If Not IsNull(XLO_EXPORTA!cere_cd_pcrCreditar) Then
                XCCCredito = Trim(XLO_EXPORTA!cere_cd_EstrutCredito) + Space(10 - Len(XLO_EXPORTA!cere_cd_EstrutCredito))
            Else
                XCCCredito = Space(10)
            End If
            If Len(XLO_EXPORTA!lanc_tx_historico) < 186 Then
                xdescricao = (XLO_EXPORTA!lanc_tx_historico) + Space(186 - Len(XLO_EXPORTA!lanc_tx_historico))
            Else
                xdescricao = Mid(XLO_EXPORTA!lanc_tx_historico, 1, 186)
            End If
            Xvalor = XLO_EXPORTA!lanc_vl_valor * 100 \ 1
            If Len(Xvalor) > 2 Then
                Xvalor = Format(Left(Xvalor, Len(Xvalor) - 2), "000000000000000") + "." + Right(Xvalor, 2)
            Else
                Xvalor = "000000000000000" + "." + Format(Xvalor, "00")
            End If
            
            If Trim(XCCCredito) <> "" Then
                XLT_TEXTO = XData + Space(8) + xdebito + xcredito + Space(20) + Xvalor + _
                            Space(8) + xdescricao + TxtFilial.Text + XCCCredito + XData + Space(14) + "0.00"
            Else
                XLT_TEXTO = XData + Space(8) + xdebito + xcredito + Space(20) + Xvalor + _
                            Space(8) + xdescricao + TxtFilial.Text + XCCDebito + XData + Space(14) + "0.00"
            End If
            
            Print #1, XLT_TEXTO
            
        'ALTERDATA (NOVO - MODELO 2)
        ElseIf OptAlterdata.Value = True Then
            If Not IsNull(XLO_EXPORTA!plco_cd_CodReduzDebito) Then
                xdebito = Chr(34) + Trim(XLO_EXPORTA!plco_cd_CodReduzDebito) + Chr(34)
            Else
                xdebito = Chr(34) + Chr(34)
            End If
            If Not IsNull(XLO_EXPORTA!plco_cd_CodReduzCredito) Then
                xcredito = Chr(34) + Trim(XLO_EXPORTA!plco_cd_CodReduzCredito) + Chr(34)
            Else
                xcredito = Chr(34) + Chr(34)
            End If
            
            If Not IsNull(XLO_EXPORTA!CR_DEBITO) Then
                XCCDebito = Chr(34) + Trim(XLO_EXPORTA!CR_DEBITO) + Chr(34)
            Else
                XCCDebito = Chr(34) + Chr(34)
            End If
            If Not IsNull(XLO_EXPORTA!CR_CREDITO) Then
                XCCCredito = Chr(34) + Trim(XLO_EXPORTA!CR_CREDITO) + Chr(34)
            Else
                XCCCredito = Chr(34) + Chr(34)
            End If
                
            Xvalor = (XLO_EXPORTA!lanc_vl_valor * 100 \ 1) / 100
            Xvalor = FunTrataFloat(Xvalor)
            If Mid(Right(Xvalor, 3), 1, 1) <> "." Then 'Não tem duas casas decimais
                If Mid(Right(Xvalor, 2), 1, 1) = "." Then
                    'tem 1 casa decimal
                    Xvalor = Xvalor + "0"
                'Else
                '    'não tem nenhuma casa decimal
                '    Xvalor = Xvalor + ".00"
                End If
            End If
            Xvalor = Trim(Xvalor)
            XData = Format(XLO_EXPORTA!lanc_dt_Data, "DD/MM/YYYY")
            xdescricao = Trim(XLO_EXPORTA!lanc_tx_historico)
            
            XLT_TEXTO = Chr(34) + Chr(34) + "," + xdebito + "," + xcredito + "," + Chr(34) + XData + Chr(34) + "," + Chr(34) + Xvalor + Chr(34) + "," + XCCDebito + "," + XCCCredito + "," + Chr(34) + Chr(34) + "," + Chr(34) + xdescricao + Chr(34) + "," + Chr(34) + Chr(34)
            Print #1, XLT_TEXTO
            
'        'ALTERDATA (ANTIGO)
'        ElseIf OptAlterdata.Value = True Then
'            If Not IsNull(XLO_EXPORTA!plco_cd_CodReduzDebito) Then
'                xdebito = Chr(34) + Trim(XLO_EXPORTA!plco_cd_CodReduzDebito) + Chr(34)
'            Else
'                xdebito = Chr(34) + Chr(34)
'            End If
'            If Not IsNull(XLO_EXPORTA!plco_cd_CodReduzCredito) Then
'                xcredito = Chr(34) + Trim(XLO_EXPORTA!plco_cd_CodReduzCredito) + Chr(34)
'            Else
'                xcredito = Chr(34) + Chr(34)
'            End If
'
'            Xvalor = (XLO_EXPORTA!lanc_vl_valor * 100 \ 1) / 100
'            Xvalor = FunTrataFloat(Xvalor)
'            If Mid(Right(Xvalor, 3), 1, 1) <> "." Then 'Não tem duas casas decimais
'                If Mid(Right(Xvalor, 2), 1, 1) = "." Then
'                    'tem 1 casa decimal
'                    Xvalor = Xvalor + "0"
'                'Else
'                '    'não tem nenhuma casa decimal
'                '    Xvalor = Xvalor + ".00"
'                End If
'            End If
'            Xvalor = Trim(Xvalor)
'
'            If XLO_EXPORTA!Tipo = "CONTA" Then
'                'If XLL_CODNOTA <> 0 And XLL_CODNOTA <> XLO_EXPORTA!lanc_cd_OrigemFin Then
'                '    'Inclui no arquivo a parte do Centro de Custo
'                '    Print #1, XLT_TEXTO_CC
'                'End If
'
'                XLL_CODNOTA = XLO_EXPORTA!lanc_cd_OrigemFin
'
'                XData = Format(XLO_EXPORTA!lanc_dt_Data, "DD/MM/YYYY")
'
'                xdescricao = XLO_EXPORTA!lanc_tx_historico
'                XLT_TEXTO = Chr(34) + Chr(34) + "," + xdebito + "," + xcredito + "," + Chr(34) + XData + Chr(34) + "," + Chr(34) + Xvalor + Chr(34) + "," + Chr(34) + Chr(34) + "," + Chr(34) + Chr(34) + "," + Chr(34) + xdescricao + Chr(34)
'
'            Else
'                ''Prepara texto da parte do Centro de Custo
'                If XLO_EXPORTA!CR_DEBITO <> "" Then
'                    XLT_TEXTO = xdebito + "," + Chr(34) + Trim(XLO_EXPORTA!CR_DEBITO) + Chr(34) + "," + Chr(34) + Xvalor + Chr(34) + "," + "D"
'                Else
'                    XLT_TEXTO = xcredito + "," + Chr(34) + Trim(XLO_EXPORTA!CR_CREDITO) + Chr(34) + "," + Chr(34) + Xvalor + Chr(34) + "," + "D"
'                End If
'            End If
'            Print #1, XLT_TEXTO
'
        ElseIf OptHercules.Value = True Or OptPC.Value = True Then
            XData = Format(XLO_EXPORTA!lanc_dt_Data, "DDMMYY")
            If Not IsNull(XLO_EXPORTA!plco_cd_Debito) Then
                xdebito = XLO_EXPORTA!plco_cd_CodReduzDebito
            Else
                xdebito = "0"
            End If
            If Not IsNull(XLO_EXPORTA!plco_cd_credito) Then
                xcredito = XLO_EXPORTA!plco_cd_CodReduzCredito
            Else
                xcredito = "0"
            End If
            If OptPC.Value = True Then
                xdescricao = Mid(XLO_EXPORTA!expc_tx_historico, 1, 70)
            Else
                xdescricao = XLO_EXPORTA!expc_tx_historico
            End If
            If Not IsNull(XLO_EXPORTA!lanc_vl_valor) Then
                Xvalor = FunTrataFloat(XLO_EXPORTA!lanc_vl_valor)
            Else
                Xvalor = FunTrataFloat(XLO_EXPORTA!expc_vl_valordebito)
            End If
            XLT_TEXTO = XData + "," + xdebito + "," + xcredito + "," + Xvalor + "," + "0" + "," + Chr(34) + xdescricao + Chr(34)
            Print #1, XLT_TEXTO
        ElseIf (OptXTDC.Value = True) Then  'XTDC
            XData = Format(XLO_EXPORTA!lanc_dt_Data, "DDMMYY")
            If Not IsNull(XLO_EXPORTA!plco_cd_Debito) Then
                xdebito = Right(XLO_EXPORTA!plco_cd_CodReduzDebito, 5)
            Else
                xdebito = "0"
            End If
            If Not IsNull(XLO_EXPORTA!plco_cd_credito) Then
                xcredito = Right(XLO_EXPORTA!plco_cd_CodReduzCredito, 5)
            Else
                xcredito = "0"
            End If
            xdescricao = XLO_EXPORTA!lanc_tx_historico
            Xvalor = Trim(FunTrataFloat(XLO_EXPORTA!lanc_vl_valor))
            XLT_TEXTO = XData + "," + xdebito + "," + xcredito + "," + Xvalor + "," + "0" + "," + Chr(34) + xdescricao + Chr(34)
            Print #1, XLT_TEXTO
        ElseIf (OptDominio.Value = True) Then  'Dominio
            Print #1, XLO_EXPORTA!Texto
        End If
        
        'If Not IsNull(XLO_EXPORTA!dupl_cd_Duplicata) Then
        '    XLT_SQL = "UPDATE Duplicatas " & _
                "SET dupl_tx_exportacontabilidade = 'S' " & _
                "WHERE dupl_cd_duplicata = " & XLO_EXPORTA!dupl_cd_Duplicata
        '    Conexao.Execute XLT_SQL
        'End If
        
        'If Not IsNull(XLO_EXPORTA!nofi_cd_notafiscal) Then
        '    XLT_SQL = "UPDATE NotasFiscais " & _
                "SET nofi_tx_contabil = 'S' " & _
                "WHERE nofi_cd_notafiscal = " & XLO_EXPORTA!nofi_cd_notafiscal
        '    Conexao.Execute XLT_SQL
        'End If
        
        XLO_EXPORTA.MoveNext
    Wend
    Close #1
    XLO_EXPORTA.Close
       
    If MsgBox("Exportação realizada com sucesso!" _
            + Chr(13) + "Deseja imprimir o Diário?", vbYesNo + vbQuestion, "ATENÇÃO") = vbYes Then
        'IMPRESSAO DO DIÁRIO
        Dim XLT_FiltroPeriodo As String

        Me.MousePointer = vbHourglass
          
        XGT_SELECAO = ""
        XGT_CONJUNCAO = ""
        
        'FILTRO DO PERÍODO
        If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
           XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
              "lanc_dt_data >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
              " AND lanc_dt_data <= " & FunNuloData(dtpFim.Value, NomeSgbd)
            XLT_FiltroPeriodo = "De " & dtpInicio.Value & " até " & dtpFim.Value
            XGT_CONJUNCAO = " AND "
        ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
              "lanc_dt_data >= " & FunNuloData(dtpInicio.Value, NomeSgbd)
            XLT_FiltroPeriodo = "A partir de " & dtpInicio.Value
            XGT_CONJUNCAO = " AND "
        ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
              " lanc_dt_data <= " & FunNuloData(dtpFim.Value, NomeSgbd)
            XLT_FiltroPeriodo = "Até " & dtpFim.Value
            XGT_CONJUNCAO = " AND "
        Else
            XLT_FiltroPeriodo = "Geral"
        End If
                 
        'SELEÇÃO DA EMPRESA
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa = " & PCodEmpresa
          
        'Abre o recordset
        Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsCONRelDiarioGeral WHERE " & XGT_SELECAO)
        Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & PCodEmpresa)
          
        'Verifica se o recordset possui registros
        If XGO_RSRELATORIO.EOF Then
            MsgBox "Não existem lançamentos cadastrados para o período escolhido", vbCritical
            Me.MousePointer = vbDefault
            Exit Sub
        End If
          
        'Carrega o relatório
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelDiarioGeral.rpt")
          
        'Passa o recordset para o relatório
        XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
        XGR_RELATORIO.Database.SetDataSource XGO_RSCABECALHO, 3, 2
         
        'Ativa os Relatórios
        With XGR_RELATORIO.FormulaFields
            .GetItemByName("CodEmpresa").Text = PCodEmpresa
            .GetItemByName("FiltroPeriodo").Text = Chr(34) & XLT_FiltroPeriodo & Chr(34)
        End With
        With FrmVisRelatorios
            .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
            .SubVerRelatorio XGR_RELATORIO, ""
        End With
        
        Me.MousePointer = vbDefault
    End If
    
    Exit Sub
End Sub

Private Sub Form_Load()
  subManutencaoJanelasAtivas "I", "FrmExpContabilidade"
  
  Set Formulario = FrmExpContabilidade

    txtEmpresa.Enabled = False
    txtEmpresa.BackColor = &H8000000F
    
    dtpInicio.Value = Date
    dtpFim.Value = Date
    
End Sub


Private Sub OptAlterdata_Click()
    txtEmpresa.Enabled = Not OptAlterdata.Value
    txtEmpresa.BackColor = &H8000000F
End Sub

Private Sub OptDominio_Click()
    txtEmpresa.Enabled = OptDominio.Value
    txtEmpresa.BackColor = &H80000005
    
    
    TxtFilial.Enabled = Not OptDominio.Value
    TxtFilial.BackColor = &H8000000F
End Sub

Private Sub OptHercules_Click()
    txtEmpresa.Enabled = Not OptHercules.Value
    txtEmpresa.BackColor = &H8000000F
    
    TxtFilial.Enabled = OptHercules.Value
    TxtFilial.BackColor = &H80000005
End Sub

Private Sub OptPC_Click()
    txtEmpresa.Enabled = Not OptPC.Value
    txtEmpresa.BackColor = &H8000000F
    
    TxtFilial.Enabled = OptPC.Value
    TxtFilial.BackColor = &H80000005
End Sub

Private Sub OptRMCont_Click()
    txtEmpresa.Enabled = Not OptRMCont.Value
    txtEmpresa.BackColor = &H8000000F
    
    TxtFilial.Enabled = OptRMCont.Value
    TxtFilial.BackColor = &H80000005
End Sub

Private Sub OptRMWin_Click()
    txtEmpresa.Enabled = Not OptRMWin.Value
    txtEmpresa.BackColor = &H8000000F
    
    TxtFilial.Enabled = OptRMWin.Value
    TxtFilial.BackColor = &H80000005
End Sub

Private Sub OptXTDC_Click()
    txtEmpresa.Enabled = Not OptXTDC.Value
    txtEmpresa.BackColor = &H8000000F
    
    TxtFilial.Enabled = OptXTDC.Value
    TxtFilial.BackColor = &H80000005
End Sub

Private Sub txtEmpresa_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= 48 And KeyAscii <= 57) Or (KeyAscii = 8) Then
        'do nothing
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub TxtFilial_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= 48 And KeyAscii <= 57) Or (KeyAscii = 8) Then
        'do nothing
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub TxtFilial_LostFocus()
    TxtFilial.Text = Format(TxtFilial.Text, "000")
End Sub

Private Sub txtEmpresa_LostFocus()
    txtEmpresa.Text = Format(txtEmpresa.Text, "000")
End Sub


