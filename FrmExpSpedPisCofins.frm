VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmExpSpedPisCofins 
   Caption         =   "EFD-PIS/COFINS - Escrituração Fiscal Digital de PIS e COFINS"
   ClientHeight    =   9075
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   9300
   LinkTopic       =   "EFD PIS/CONFINS"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9075
   ScaleWidth      =   9300
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   345
      Left            =   4440
      TabIndex        =   27
      Top             =   8640
      Width           =   1020
   End
   Begin VB.CommandButton CmdExportar 
      Caption         =   "Exportar"
      Height          =   345
      Left            =   3360
      TabIndex        =   26
      Top             =   8640
      Width           =   1020
   End
   Begin Threed.SSPanel SSPanel3 
      Height          =   8250
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   9060
      _Version        =   65536
      _ExtentX        =   15981
      _ExtentY        =   14552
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
      Begin Threed.SSPanel SSPanel1 
         Height          =   2655
         Left            =   120
         TabIndex        =   46
         Top             =   5400
         Width           =   8835
         _Version        =   65536
         _ExtentX        =   15584
         _ExtentY        =   4683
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
         BevelOuter      =   1
         Begin VB.ComboBox cboIndicadorRegime 
            Height          =   315
            ItemData        =   "FrmExpSpedPisCofins.frx":0000
            Left            =   120
            List            =   "FrmExpSpedPisCofins.frx":000D
            Style           =   2  'Dropdown List
            TabIndex        =   25
            Top             =   2160
            Width           =   8535
         End
         Begin VB.ComboBox cboTipoContribuicaoApuradaPeriodo 
            Height          =   315
            ItemData        =   "FrmExpSpedPisCofins.frx":0102
            Left            =   120
            List            =   "FrmExpSpedPisCofins.frx":010C
            Style           =   2  'Dropdown List
            TabIndex        =   24
            Top             =   1560
            Width           =   8535
         End
         Begin VB.ComboBox cboMetodoApropriacaoCreditos 
            Height          =   315
            ItemData        =   "FrmExpSpedPisCofins.frx":01BB
            Left            =   120
            List            =   "FrmExpSpedPisCofins.frx":01C8
            Style           =   2  'Dropdown List
            TabIndex        =   23
            Top             =   960
            Width           =   8535
         End
         Begin VB.ComboBox cboIncidenciaTributariaPeriodo 
            Height          =   315
            ItemData        =   "FrmExpSpedPisCofins.frx":0223
            Left            =   120
            List            =   "FrmExpSpedPisCofins.frx":0230
            Style           =   2  'Dropdown List
            TabIndex        =   22
            Top             =   360
            Width           =   8535
         End
         Begin VB.Label Label7 
            Caption         =   "Indicador de Regime:"
            Height          =   255
            Left            =   120
            TabIndex        =   55
            Top             =   1920
            Width           =   3015
         End
         Begin VB.Label Label6 
            Caption         =   "Tipo de Contribuição Apurada no Período:"
            Height          =   255
            Left            =   120
            TabIndex        =   49
            Top             =   1320
            Width           =   3015
         End
         Begin VB.Label Label5 
            Caption         =   "Método de Apropriação de Créditos:"
            Height          =   255
            Left            =   120
            TabIndex        =   48
            Top             =   720
            Width           =   2655
         End
         Begin VB.Label Label4 
            Caption         =   "Incidência Tributária no Período:"
            Height          =   255
            Left            =   120
            TabIndex        =   47
            Top             =   120
            Width           =   2415
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Natureza Específica do Empreendimento"
         Height          =   615
         Left            =   4560
         TabIndex        =   43
         Top             =   2160
         Width           =   4395
         Begin VB.ComboBox cboNaturezaEspecificaEmpreendimento 
            Height          =   315
            ItemData        =   "FrmExpSpedPisCofins.frx":0332
            Left            =   120
            List            =   "FrmExpSpedPisCofins.frx":0345
            Style           =   2  'Dropdown List
            TabIndex        =   7
            Top             =   240
            Width           =   4095
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Tipo de Atividade Preponderante"
         Height          =   615
         Left            =   120
         TabIndex        =   42
         Top             =   2160
         Width           =   4395
         Begin VB.ComboBox cboTipoAtividadePreponderante 
            Height          =   315
            ItemData        =   "FrmExpSpedPisCofins.frx":038F
            Left            =   120
            List            =   "FrmExpSpedPisCofins.frx":03A5
            Style           =   2  'Dropdown List
            TabIndex        =   6
            Top             =   240
            Width           =   4095
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Natureza da Pessoa Jurídica"
         Height          =   615
         Left            =   120
         TabIndex        =   41
         Top             =   1560
         Width           =   8835
         Begin VB.ComboBox cboNaturezaDeclarante 
            Height          =   315
            ItemData        =   "FrmExpSpedPisCofins.frx":044B
            Left            =   120
            List            =   "FrmExpSpedPisCofins.frx":0458
            Style           =   2  'Dropdown List
            TabIndex        =   5
            Top             =   240
            Width           =   8535
         End
      End
      Begin VB.Frame fraTipoEscrituracao 
         Caption         =   "Tipo Escrituração"
         Height          =   1335
         Left            =   3660
         TabIndex        =   39
         Top             =   120
         Width           =   5295
         Begin VB.TextBox txtReciboEscrituracaoRetificadora 
            Enabled         =   0   'False
            Height          =   285
            Left            =   120
            MaxLength       =   41
            TabIndex        =   4
            Top             =   960
            Width           =   4935
         End
         Begin VB.OptionButton rdbTipoDeclaracaoOriginal 
            Caption         =   "Original"
            Height          =   255
            Left            =   240
            TabIndex        =   2
            Top             =   300
            Value           =   -1  'True
            Width           =   975
         End
         Begin VB.OptionButton rdbTipoDeclaracaoRetificadora 
            Caption         =   "Retificadora"
            Height          =   255
            Left            =   1440
            TabIndex        =   3
            Top             =   300
            Width           =   1215
         End
         Begin VB.Label lblRecibo 
            Caption         =   "Número do Recibo da Escrituração Anterior:"
            Height          =   255
            Left            =   120
            TabIndex        =   40
            Top             =   720
            Width           =   3255
         End
      End
      Begin VB.Frame fraPeriodoBaseDeclaracao 
         Caption         =   "Período"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1335
         Left            =   120
         TabIndex        =   35
         Top             =   120
         Width           =   3490
         Begin MSComCtl2.DTPicker txtPeriodoBaseInicial 
            Height          =   315
            Left            =   840
            TabIndex        =   1
            Top             =   315
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   556
            _Version        =   393216
            CustomFormat    =   "dd/MM/yyyy"
            Format          =   188481539
            CurrentDate     =   40179
         End
         Begin VB.Label lblPeriodoBaseFinal 
            Caption         =   "Label2"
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
            Left            =   840
            TabIndex        =   38
            Top             =   750
            Width           =   1455
         End
         Begin VB.Label lblTituloPeriodoBaseFinal 
            Caption         =   "Término:"
            Height          =   285
            Left            =   105
            TabIndex        =   37
            Top             =   750
            Width           =   645
         End
         Begin VB.Label lblPeriodoBaseInicial 
            Caption         =   "Início:"
            Height          =   285
            Left            =   120
            TabIndex        =   36
            Top             =   360
            Width           =   645
         End
      End
      Begin VB.Frame FraDadosContador 
         Caption         =   "Dados do Contador"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2535
         Left            =   120
         TabIndex        =   28
         Top             =   2760
         Width           =   8835
         Begin VB.TextBox txtDDDFone 
            Height          =   330
            Left            =   7080
            TabIndex        =   12
            Top             =   720
            Width           =   375
         End
         Begin VB.TextBox txtCodigoMunicipioIBGE 
            Height          =   375
            Left            =   7320
            MaxLength       =   7
            TabIndex        =   21
            Top             =   2040
            Width           =   1335
         End
         Begin VB.TextBox txtCEP 
            Height          =   375
            Left            =   4320
            MaxLength       =   8
            TabIndex        =   20
            Top             =   2040
            Width           =   1215
         End
         Begin VB.TextBox txtBairro 
            Height          =   375
            Left            =   840
            MaxLength       =   60
            TabIndex        =   19
            Top             =   2040
            Width           =   2895
         End
         Begin VB.TextBox txtDDDFax 
            Height          =   330
            Left            =   7080
            MaxLength       =   2
            TabIndex        =   15
            Top             =   1080
            Width           =   375
         End
         Begin VB.TextBox txtCRC 
            Height          =   375
            Left            =   3600
            MaxLength       =   15
            TabIndex        =   9
            Top             =   240
            Width           =   1815
         End
         Begin VB.TextBox txtNumeroEndereco 
            Height          =   375
            Left            =   7800
            TabIndex        =   18
            Top             =   1560
            Width           =   855
         End
         Begin VB.TextBox txtEndereco 
            Height          =   375
            Left            =   840
            MaxLength       =   60
            TabIndex        =   17
            Top             =   1560
            Width           =   6600
         End
         Begin VB.TextBox txtNome 
            Height          =   330
            Left            =   855
            MaxLength       =   100
            TabIndex        =   11
            Top             =   675
            Width           =   5610
         End
         Begin VB.TextBox TxtTelefone 
            Height          =   330
            Left            =   7500
            MaxLength       =   8
            TabIndex        =   13
            Top             =   720
            Width           =   1155
         End
         Begin VB.TextBox TxtFax 
            Height          =   330
            Left            =   7500
            MaxLength       =   8
            TabIndex        =   16
            Top             =   1080
            Width           =   1155
         End
         Begin VB.TextBox TxtEmail 
            Height          =   330
            Left            =   855
            MaxLength       =   255
            TabIndex        =   14
            Top             =   1125
            Width           =   5610
         End
         Begin MSMask.MaskEdBox MskCnpj 
            Height          =   375
            Left            =   6240
            TabIndex        =   10
            Top             =   240
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   661
            _Version        =   393216
            PromptChar      =   " "
         End
         Begin MSMask.MaskEdBox MskCpf 
            Height          =   330
            Left            =   855
            TabIndex        =   8
            Top             =   270
            Width           =   2085
            _ExtentX        =   3678
            _ExtentY        =   582
            _Version        =   393216
            PromptChar      =   " "
         End
         Begin VB.Label Label12 
            Caption         =   "Cód. Município IBGE:"
            Height          =   255
            Left            =   5640
            TabIndex        =   54
            Top             =   2160
            Width           =   1575
         End
         Begin VB.Label Label11 
            Caption         =   "CEP:"
            Height          =   255
            Left            =   3840
            TabIndex        =   53
            Top             =   2160
            Width           =   375
         End
         Begin VB.Label Label10 
            Caption         =   "Bairro:"
            Height          =   255
            Left            =   135
            TabIndex        =   52
            Top             =   2160
            Width           =   615
         End
         Begin VB.Label Label9 
            Caption         =   "CNPJ:"
            Height          =   255
            Left            =   5640
            TabIndex        =   51
            Top             =   360
            Width           =   495
         End
         Begin VB.Label Label8 
            Caption         =   "CRC:"
            Height          =   255
            Left            =   3120
            TabIndex        =   50
            Top             =   360
            Width           =   495
         End
         Begin VB.Label Label3 
            Caption         =   "Nº"
            Height          =   255
            Left            =   7560
            TabIndex        =   45
            Top             =   1680
            Width           =   255
         End
         Begin VB.Label Label2 
            Caption         =   "End.:"
            Height          =   255
            Left            =   135
            TabIndex        =   44
            Top             =   1680
            Width           =   855
         End
         Begin VB.Label LblCPF 
            Caption         =   "CPF:"
            Height          =   285
            Left            =   135
            TabIndex        =   34
            Top             =   360
            Width           =   645
         End
         Begin VB.Label LblNome 
            Caption         =   "Nome:"
            Height          =   285
            Left            =   135
            TabIndex        =   33
            Top             =   750
            Width           =   555
         End
         Begin VB.Label LblTelefone 
            Caption         =   "Fone:"
            Height          =   285
            Index           =   0
            Left            =   6600
            TabIndex        =   32
            Top             =   780
            Width           =   420
         End
         Begin VB.Label LblFax 
            Caption         =   "Fax:"
            Height          =   285
            Left            =   6600
            TabIndex        =   31
            Top             =   1125
            Width           =   375
         End
         Begin VB.Label LblEmail 
            Caption         =   "Email:"
            Height          =   285
            Left            =   135
            TabIndex        =   30
            Top             =   1200
            Width           =   645
         End
         Begin VB.Label Label1 
            Height          =   285
            Left            =   120
            TabIndex        =   29
            Top             =   2040
            Width           =   645
         End
      End
   End
   Begin MSComDlg.CommonDialog DlgSalvar 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "FrmExpSpedPisCofins"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



Private Sub cboIncidenciaTributariaPeriodo_LostFocus()
      
    cboMetodoApropriacaoCreditos.ListIndex = 0
    If (cboIncidenciaTributariaPeriodo.ListIndex = 1) Then
        cboMetodoApropriacaoCreditos.Enabled = False
    Else
        cboMetodoApropriacaoCreditos.Enabled = True
    End If
    
End Sub


Private Sub cboTipoAtividadePreponderante_LostFocus()

    cboNaturezaEspecificaEmpreendimento.ListIndex = 0
    If (cboTipoAtividadePreponderante.ListIndex = 4) Then
        cboNaturezaEspecificaEmpreendimento.Enabled = True
    Else
        cboNaturezaEspecificaEmpreendimento.Enabled = False
    End If
End Sub

Private Sub Form_Load()
    On Error GoTo HandlerError
    Me.MousePointer = vbHourglass
    Dim XLD_PERIODOBASEFINAL As Date
    Dim XLO_EMPRESA As ADODB.Recordset
    Dim XLT_SQL As String
    
    txtPeriodoBaseInicial.Value = CDate("01/" & DateTime.Month(DateTime.Now) & "/" & DateTime.Year(DateTime.Now))
    
    'CALCULA PERIODO BASE FINAL
    XLD_PERIODOBASEFINAL = DateTime.DateAdd("m", 1, txtPeriodoBaseInicial.Value)
    XLD_PERIODOBASEFINAL = CDate("01/" & DateTime.Month(XLD_PERIODOBASEFINAL) & "/" & DateTime.Year(XLD_PERIODOBASEFINAL))
    lblPeriodoBaseFinal.Caption = Format(DateTime.DateAdd("d", -1, XLD_PERIODOBASEFINAL), "dd/MM/yyyy")
    
    txtReciboEscrituracaoRetificadora.Enabled = False
    txtReciboEscrituracaoRetificadora.BackColor = &H8000000A
    txtReciboEscrituracaoRetificadora.Text = ""
    
    Me.MousePointer = vbDefault
    Exit Sub
HandlerError:
    Me.MousePointer = vbDefault
    funTrataErros (ComMensagem)
End Sub


Private Sub txtPeriodoBaseInicial_LostFocus()
    On Error GoTo HandlerError
    Dim XLD_PERIODOBASEFINAL As Date
       
    'CALCULA PERIODO BASE FINAL
    XLD_PERIODOBASEFINAL = DateTime.DateAdd("m", 1, txtPeriodoBaseInicial.Value)
    XLD_PERIODOBASEFINAL = CDate("01/" & DateTime.Month(XLD_PERIODOBASEFINAL) & "/" & DateTime.Year(XLD_PERIODOBASEFINAL))
    lblPeriodoBaseFinal.Caption = Format(DateTime.DateAdd("d", -1, XLD_PERIODOBASEFINAL), "dd/MM/yyyy")
                    
    Exit Sub
HandlerError:
    funTrataErros (ComMensagem)
End Sub

Private Sub rdbTipoDeclaracaoOriginal_Click()
    On Error GoTo HandlerError
    
    txtReciboEscrituracaoRetificadora.Enabled = False
    txtReciboEscrituracaoRetificadora.BackColor = &H8000000A
    txtReciboEscrituracaoRetificadora.Text = ""
                
    Exit Sub
HandlerError:
    funTrataErros (ComMensagem)
End Sub

Private Sub rdbTipoDeclaracaoRetificadora_Click()
    On Error GoTo HandlerError
    
    txtReciboEscrituracaoRetificadora.Enabled = True
    txtReciboEscrituracaoRetificadora.BackColor = &H80000005
                
    Exit Sub
HandlerError:
    funTrataErros (ComMensagem)
End Sub

Private Sub CmdExportar_Click()
On Error GoTo HandlerError
        
    If (rdbTipoDeclaracaoRetificadora.Value = True) Then
        If (FunObrigatorioMSK(txtReciboEscrituracaoRetificadora, "Número do Recido da Escrituração Retificadora é um campo obrigatório")) Then
            Exit Sub
        End If
    End If
    If (FunObrigatorioCBOX(cboNaturezaDeclarante, "Natureza do Declarante é um campo obrigatório")) Then
        Exit Sub
    End If
    If (FunObrigatorioCBOX(cboNaturezaEspecificaEmpreendimento, "Natureza Específica do Empreendimento é um campo obrigatório")) Then
        Exit Sub
    End If
    If (FunObrigatorioCBOX(cboTipoAtividadePreponderante, "Tipo de Atividade Preponderante é um campo obrigatório")) Then
        Exit Sub
    End If
    If (FunObrigatorioCBOX(cboIncidenciaTributariaPeriodo, "Código da Incidencia Tributaria no Periodo é um campo obrigatório")) Then
        Exit Sub
    End If
    If (cboIncidenciaTributariaPeriodo.ListIndex <> 1) Then
        If (FunObrigatorioCBOX(cboMetodoApropriacaoCreditos, "Método de Apropriação dos créditos é obrigatório")) Then
            Exit Sub
        End If
    End If
    
    
    If (FunObrigatorioTXT(txtCRC, "CRC do Contabilista é um campo obrigatório")) Then
        Exit Sub
    End If
    If (FunObrigatorioTXT(txtNome, "Nome do Contabilista é um campo obrigatório")) Then
        Exit Sub
    End If
    MskCpf.PromptInclude = False
    If Not FunConfereCPF(MskCpf.Text) Then
       MsgBox "CPF Invalido!", vbCritical, "Atenção!"
       MskCpf.SetFocus
       MskCpf.PromptInclude = True
       Exit Sub
     End If
    MskCpf.PromptInclude = True

    If LTrim(RTrim(MskCnpj.Text)) <> "" Then
        MskCnpj.PromptInclude = False
        If Not FunConfereCGC(MskCnpj.Text) Then
           MsgBox "CNPJ Invalido!", vbCritical, "Atenção!"
           MskCnpj.SetFocus
           MskCnpj.PromptInclude = True
           Exit Sub
         End If
        MskCnpj.PromptInclude = True
    End If

    
    Me.MousePointer = vbHourglass
    Dim XLT_SQL As String
    Dim XLO_COMANDO As New ADODB.Command
    Dim XLO_EXPORTA As ADODB.Recordset
    

    With XLO_COMANDO
        .CommandTimeout = 0
        .CommandText = "pr_sel_SpedPisCofins"
        .CommandType = adCmdStoredProc
        Set XLO_COMANDO.ActiveConnection = Conexao
        'Cria automaticamente todos os parâmetros dentro do objeto Comando
        .Parameters.Refresh
    End With

    'Adiciona os parâmetros a procedure
    XLO_COMANDO.Parameters("@empresa").Value = PCodEmpresa
    XLO_COMANDO.Parameters("@inicio").Value = CDate(txtPeriodoBaseInicial.Value)
    XLO_COMANDO.Parameters("@fim").Value = CDate(lblPeriodoBaseFinal.Caption)
    XLO_COMANDO.Parameters("@NaturezaEspecifica").Value = cboNaturezaEspecificaEmpreendimento.ItemData(cboNaturezaEspecificaEmpreendimento.ListIndex)
   
    If rdbTipoDeclaracaoOriginal.Value = True Then
        XLO_COMANDO.Parameters("@tipoEscrituracao").Value = 0
    Else
        XLO_COMANDO.Parameters("@tipoEscrituracao").Value = 1
    End If
    
    If rdbTipoDeclaracaoRetificadora.Value = True Then
        XLO_COMANDO.Parameters("@numReciboAnterior").Value = CInt(txtReciboEscrituracaoRetificadora.Text)
    End If

    XLO_COMANDO.Parameters("@nomeContabilista").Value = LTrim(RTrim(txtNome.Text))
    XLO_COMANDO.Parameters("@numCpfContabilista").Value = LTrim(RTrim(MskCpf.Text))
    XLO_COMANDO.Parameters("@numCRC").Value = LTrim(RTrim(txtCRC.Text))
    If Len(RTrim(LTrim(MskCnpj.Text))) > 0 Then
        XLO_COMANDO.Parameters("@numCnpj").Value = LTrim(RTrim(MskCnpj.Text))
    End If
    If Len(RTrim(LTrim(txtCEP.Text))) > 0 Then
        XLO_COMANDO.Parameters("@cepContabilista").Value = LTrim(RTrim(txtCEP.Text))
    End If
    If Len(RTrim(LTrim(txtEndereco.Text))) > 0 Then
        XLO_COMANDO.Parameters("@enderecoContabilista").Value = LTrim(RTrim(txtEndereco.Text))
    End If
    If Len(RTrim(LTrim(txtBairro.Text))) > 0 Then
        XLO_COMANDO.Parameters("@bairroContabilista").Value = LTrim(RTrim(txtBairro.Text))
    End If
        If Len(RTrim(LTrim(TxtTelefone.Text))) > 0 Then
        XLO_COMANDO.Parameters("@foneContabilista").Value = LTrim(RTrim(txtDDDFone.Text)) & LTrim(RTrim(TxtTelefone.Text))
    End If
    If Len(RTrim(LTrim(TxtFax.Text))) > 0 Then
        XLO_COMANDO.Parameters("@faxContabilista").Value = LTrim(RTrim(txtDDDFax.Text)) & LTrim(RTrim(TxtFax.Text))
    End If
    If Len(RTrim(LTrim(txtCodigoMunicipioIBGE.Text))) > 0 Then
        XLO_COMANDO.Parameters("@municipioIbgeContabilista").Value = LTrim(RTrim(txtCodigoMunicipioIBGE.Text))
    End If
    If Len(RTrim(LTrim(TxtEmail.Text))) > 0 Then
        XLO_COMANDO.Parameters("@emailContabilista").Value = LTrim(RTrim(TxtEmail.Text))
    End If

    XLO_COMANDO.Parameters("@codIncidenciaTribPeriodo").Value = cboIncidenciaTributariaPeriodo.ItemData(cboIncidenciaTributariaPeriodo.ListIndex)
    
    If (cboMetodoApropriacaoCreditos.ListIndex > 0) Then
        XLO_COMANDO.Parameters("@codMetodoApropriacao").Value = cboMetodoApropriacaoCreditos.ItemData(cboMetodoApropriacaoCreditos.ListIndex)
    End If
    If (cboTipoContribuicaoApuradaPeriodo.ListIndex > -1) Then
        XLO_COMANDO.Parameters("@codTipoContribPeriodo").Value = cboTipoContribuicaoApuradaPeriodo.ItemData(cboTipoContribuicaoApuradaPeriodo.ListIndex)
    End If
    
    If cboIncidenciaTributariaPeriodo.ItemData(cboIncidenciaTributariaPeriodo.ListIndex) = 1 And cboIndicadorRegime.ItemData(cboIndicadorRegime.ListIndex) = 1 Then
        MsgBox "O campo Indicador de Regime não pode ser preenchido para escrituração de operações com incidência no regime não cumulativo, total ou parcial.", vbInformation, "Informação"
        Exit Sub
    End If
    
    If (cboIndicadorRegime.ListIndex > -1) Then
        XLO_COMANDO.Parameters("@codIndicadorRegime").Value = cboIndicadorRegime.ItemData(cboIndicadorRegime.ListIndex)
    End If
    
    If (cboTipoAtividadePreponderante.ListIndex > -1) Then
        XLO_COMANDO.Parameters("@codigoAtividadePreponderante").Value = cboTipoAtividadePreponderante.ItemData(cboTipoAtividadePreponderante.ListIndex)
    End If
    
    
    Set XLO_EXPORTA = XLO_COMANDO.Execute
            
    DlgSalvar.Filter = "Exportação SPED PIS/COFINS (*.txt)|*.txt"
    DlgSalvar.FileName = "SPED_PIS-COFINS_-_" & Format(DateTime.Month(txtPeriodoBaseInicial.Value), "0#") & DateTime.Year(txtPeriodoBaseInicial.Value) & ".txt"
    DlgSalvar.DialogTitle = "Arquivo de Exportação SPED PIS/COFINS"
    DlgSalvar.InitDir = "C:\"
    DlgSalvar.CancelError = True
    DlgSalvar.ShowSave
    
    If DlgSalvar.FileName = "" Then
        Exit Sub
    End If
    
    If DlgSalvar.FileName <> "" Then
        XGT_LOCALARQ = DlgSalvar.FileName
    End If
    
    Open XGT_LOCALARQ For Output As #1
        
    While Not XLO_EXPORTA.EOF
        Print #1, XLO_EXPORTA!Conteudo
        XLO_EXPORTA.MoveNext
    Wend
    Close #1
    XLO_EXPORTA.Close
       
    MsgBox "Exportação realizada com sucesso", vbInformation, "Informação"
    
    Me.MousePointer = vbDefault
    Exit Sub
HandlerError:
    Me.MousePointer = vbDefault
    If Err.Source <> "CommonDialog" Then
        funTrataErros (ComMensagem)
    End If
End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub
