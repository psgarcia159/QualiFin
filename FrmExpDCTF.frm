VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmExpDCTF 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Exportação da DCTF Mensal"
   ClientHeight    =   9765
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12030
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9765
   ScaleWidth      =   12030
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin MSComDlg.CommonDialog DlgSalvar 
      Left            =   10680
      Top             =   4200
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   345
      Left            =   10920
      TabIndex        =   97
      Top             =   9240
      Width           =   1020
   End
   Begin VB.CommandButton cmdExportar 
      Caption         =   "&Exportar"
      Height          =   345
      Left            =   9600
      TabIndex        =   96
      Top             =   9240
      Width           =   1020
   End
   Begin TabDlg.SSTab sstExportacaoDCTF 
      Height          =   8895
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   11775
      _ExtentX        =   20770
      _ExtentY        =   15690
      _Version        =   393216
      Style           =   1
      TabHeight       =   520
      TabCaption(0)   =   "Dados Iniciais"
      TabPicture(0)   =   "FrmExpDCTF.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "sspDadosIniciais"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Dados Cadastrais do Estabelecimento Matriz"
      TabPicture(1)   =   "FrmExpDCTF.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "sspDadosCadastraisEstabelecimento"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "Dados dos Responsáveis pela Pessoa Jurídica"
      TabPicture(2)   =   "FrmExpDCTF.frx":0038
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "sspDadosResponsaveis"
      Tab(2).ControlCount=   1
      Begin Threed.SSPanel sspDadosIniciais 
         Height          =   8235
         Left            =   120
         TabIndex        =   22
         Top             =   480
         Width           =   11460
         _Version        =   65536
         _ExtentX        =   20214
         _ExtentY        =   14526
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
         Begin VB.Frame Frame1 
            Height          =   2895
            Left            =   120
            TabIndex        =   102
            Top             =   5160
            Width           =   11175
            Begin VB.ComboBox cboRegimeApuracao 
               Height          =   315
               ItemData        =   "FrmExpDCTF.frx":0054
               Left            =   120
               List            =   "FrmExpDCTF.frx":0067
               TabIndex        =   108
               Top             =   2280
               Width           =   10935
            End
            Begin VB.ComboBox cboSituacaoLei12973 
               Height          =   315
               ItemData        =   "FrmExpDCTF.frx":00D8
               Left            =   120
               List            =   "FrmExpDCTF.frx":00EB
               TabIndex        =   106
               Top             =   1440
               Width           =   10935
            End
            Begin VB.ComboBox cboSituacaoPJMesDeclaracao 
               Height          =   315
               ItemData        =   "FrmExpDCTF.frx":01DA
               Left            =   120
               List            =   "FrmExpDCTF.frx":01EA
               TabIndex        =   104
               Top             =   600
               Width           =   10935
            End
            Begin VB.Label Label3 
               Caption         =   "Regime Apuração Conribuição PIS/Pasep e/ou Cofins"
               Height          =   495
               Left            =   120
               TabIndex        =   107
               Top             =   1920
               Width           =   10935
            End
            Begin VB.Label Label2 
               Caption         =   "Opções Referente a Lei n° 12.973/2014 Para o Ano-Calendário de 2014"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   120
               TabIndex        =   105
               Top             =   1080
               Width           =   9255
            End
            Begin VB.Label Label1 
               Caption         =   "Situação PJ no Mês da Declaração"
               Height          =   255
               Left            =   120
               TabIndex        =   103
               Top             =   240
               Width           =   2775
            End
         End
         Begin VB.Frame frmOutrasDadosIniciais 
            Height          =   2175
            Left            =   120
            TabIndex        =   40
            Top             =   2760
            Width           =   11175
            Begin VB.CheckBox chkBalanceteSuspensao 
               Caption         =   "PJ levantou balanço/balancete de suspensão no mês"
               Height          =   255
               Left            =   120
               TabIndex        =   45
               Top             =   240
               Width           =   6255
            End
            Begin VB.CheckBox chkDebitosScp 
               Caption         =   "PJ com débitos de SCP a serem declarados"
               Height          =   255
               Left            =   120
               TabIndex        =   44
               Top             =   600
               Width           =   5775
            End
            Begin VB.CheckBox chkPatrimonioAfetacao 
               Caption         =   $"FrmExpDCTF.frx":0319
               Height          =   255
               Left            =   120
               TabIndex        =   43
               Top             =   960
               Width           =   10575
            End
            Begin VB.CheckBox chkDCTFSemestral 
               Caption         =   "PJ esteve obrigada à apresentação da DCTF Semestral no ano anterior"
               Height          =   255
               Left            =   120
               TabIndex        =   42
               Top             =   1680
               Width           =   10575
            End
            Begin VB.CheckBox chkPJInativa 
               Caption         =   "PJ esteve inativa desde o início do ano-calendário/data da sua constituição até o mês anterior ao desta DCTF"
               Height          =   255
               Left            =   120
               TabIndex        =   41
               Top             =   1320
               Width           =   10575
            End
         End
         Begin VB.Frame fraQualificacaoPJ 
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1095
            Left            =   120
            TabIndex        =   35
            Top             =   1560
            Width           =   11115
            Begin VB.ComboBox cboTributacaoLucro 
               Height          =   315
               ItemData        =   "FrmExpDCTF.frx":03A9
               Left            =   7320
               List            =   "FrmExpDCTF.frx":03C5
               Style           =   2  'Dropdown List
               TabIndex        =   37
               Top             =   600
               Width           =   3615
            End
            Begin VB.ComboBox cboQualificacaoPJ 
               Height          =   315
               ItemData        =   "FrmExpDCTF.frx":046B
               Left            =   120
               List            =   "FrmExpDCTF.frx":0492
               Style           =   2  'Dropdown List
               TabIndex        =   36
               Top             =   600
               Width           =   7095
            End
            Begin VB.Label lblTributacaoLucro 
               Caption         =   "Forma de Tributação do Lucro:"
               Height          =   255
               Left            =   7320
               TabIndex        =   39
               Top             =   240
               Width           =   2415
            End
            Begin VB.Label lblQualificacaoPJ 
               Caption         =   "Qualificação da Pessoa Jurídica:"
               Height          =   285
               Left            =   120
               TabIndex        =   38
               Top             =   240
               Width           =   2445
            End
         End
         Begin VB.ComboBox cboSituacao 
            Height          =   315
            ItemData        =   "FrmExpDCTF.frx":0707
            Left            =   840
            List            =   "FrmExpDCTF.frx":0720
            Style           =   2  'Dropdown List
            TabIndex        =   33
            Top             =   1200
            Width           =   4095
         End
         Begin VB.Frame fraTipoDeclaracao 
            Caption         =   "Tipo de Declaração"
            Height          =   975
            Left            =   5040
            TabIndex        =   28
            Top             =   120
            Width           =   6255
            Begin VB.OptionButton rdbTipoDeclaracaoOriginal 
               Caption         =   "Original"
               Height          =   255
               Left            =   240
               TabIndex        =   30
               Top             =   240
               Value           =   -1  'True
               Width           =   975
            End
            Begin VB.OptionButton rdbTipoDeclaracaoRetificadora 
               Caption         =   "Retificadora"
               Height          =   255
               Left            =   1680
               TabIndex        =   29
               Top             =   240
               Width           =   1215
            End
            Begin MSMask.MaskEdBox txtDCTFRetificada 
               Height          =   330
               Left            =   3960
               TabIndex        =   31
               Top             =   525
               Width           =   1545
               _ExtentX        =   2725
               _ExtentY        =   582
               _Version        =   393216
               BackColor       =   -2147483638
               PromptInclude   =   0   'False
               Enabled         =   0   'False
               MaxLength       =   17
               Mask            =   "99.99.99.99.99-99"
               PromptChar      =   " "
            End
            Begin VB.Label lblNumeroReciboEntrega 
               Caption         =   "Nº do Recibo de Entrega da DCTF a ser Retificada:"
               Height          =   285
               Left            =   240
               TabIndex        =   32
               Top             =   600
               Width           =   3795
            End
         End
         Begin VB.Frame fraPeriodoBaseDeclaracao 
            Caption         =   "Período Base da Declaração"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   975
            Left            =   120
            TabIndex        =   23
            Top             =   120
            Width           =   4755
            Begin MSComCtl2.DTPicker txtPeriodoBaseInicial 
               Height          =   315
               Left            =   840
               TabIndex        =   24
               Top             =   320
               Width           =   1320
               _ExtentX        =   2328
               _ExtentY        =   556
               _Version        =   393216
               CustomFormat    =   "dd/MM/yyyy"
               Format          =   103874563
               CurrentDate     =   40179
            End
            Begin VB.Label lblPeriodoBaseInicial 
               Caption         =   "Início:"
               Height          =   285
               Left            =   120
               TabIndex        =   27
               Top             =   360
               Width           =   645
            End
            Begin VB.Label lblTituloPeriodoBaseFinal 
               Caption         =   "Término:"
               Height          =   285
               Left            =   2400
               TabIndex        =   26
               Top             =   360
               Width           =   645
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
               Left            =   3120
               TabIndex        =   25
               Top             =   360
               Width           =   1455
            End
         End
         Begin VB.Label lblSituacao 
            Caption         =   "Situação:"
            Height          =   285
            Left            =   120
            TabIndex        =   34
            Top             =   1245
            Width           =   765
         End
      End
      Begin Threed.SSPanel sspDadosCadastraisEstabelecimento 
         Height          =   7395
         Left            =   -74880
         TabIndex        =   46
         Top             =   480
         Width           =   11460
         _Version        =   65536
         _ExtentX        =   20214
         _ExtentY        =   13044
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
         Begin VB.TextBox txtCNPJMatriz 
            BackColor       =   &H8000000A&
            Enabled         =   0   'False
            Height          =   330
            Left            =   120
            TabIndex        =   101
            Top             =   480
            Width           =   3015
         End
         Begin ComctlLib.TreeView tvwNaturezaJuridica 
            Height          =   4815
            Left            =   960
            TabIndex        =   21
            Top             =   2280
            Visible         =   0   'False
            Width           =   10335
            _ExtentX        =   18230
            _ExtentY        =   8493
            _Version        =   327682
            Style           =   7
            Appearance      =   1
         End
         Begin VB.TextBox txtNaturezaJuridica 
            BackColor       =   &H8000000A&
            Enabled         =   0   'False
            Height          =   330
            Left            =   1680
            TabIndex        =   52
            Top             =   1920
            Width           =   9615
         End
         Begin VB.CommandButton cmbNaturezaJuridica 
            Caption         =   "..."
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
            TabIndex        =   51
            Top             =   1920
            Width           =   735
         End
         Begin VB.TextBox txtNomeEmpresarial 
            BackColor       =   &H8000000A&
            Height          =   330
            Left            =   120
            TabIndex        =   49
            Top             =   1080
            Width           =   11175
         End
         Begin VB.Frame fraEndereco 
            Caption         =   " Endereço"
            Height          =   4095
            Left            =   120
            TabIndex        =   47
            Top             =   3120
            Width           =   11175
            Begin VB.TextBox txtEmailMatriz 
               BackColor       =   &H8000000A&
               Enabled         =   0   'False
               Height          =   330
               Left            =   120
               TabIndex        =   76
               Top             =   3480
               Width           =   10815
            End
            Begin VB.TextBox txtUFMatriz 
               BackColor       =   &H8000000A&
               Enabled         =   0   'False
               Height          =   330
               Left            =   9360
               TabIndex        =   64
               Top             =   2040
               Width           =   495
            End
            Begin VB.TextBox txtMunicipioMatriz 
               BackColor       =   &H8000000A&
               Enabled         =   0   'False
               Height          =   330
               Left            =   120
               TabIndex        =   61
               Top             =   2040
               Width           =   9135
            End
            Begin VB.TextBox txtBairroMatriz 
               BackColor       =   &H8000000A&
               Enabled         =   0   'False
               Height          =   330
               Left            =   6480
               TabIndex        =   59
               Top             =   1320
               Width           =   4455
            End
            Begin VB.TextBox txtComplementoMatriz 
               BackColor       =   &H8000000A&
               Enabled         =   0   'False
               Height          =   330
               Left            =   1680
               TabIndex        =   57
               Top             =   1320
               Width           =   4695
            End
            Begin VB.TextBox txtNumeroLogradouroMatriz 
               BackColor       =   &H8000000A&
               Enabled         =   0   'False
               Height          =   330
               Left            =   120
               TabIndex        =   56
               Top             =   1320
               Width           =   1335
            End
            Begin VB.TextBox txtLogradouroMatriz 
               BackColor       =   &H8000000A&
               Enabled         =   0   'False
               Height          =   330
               Left            =   120
               TabIndex        =   53
               Top             =   600
               Width           =   10815
            End
            Begin MSMask.MaskEdBox txtCepMatriz 
               Height          =   330
               Left            =   9960
               TabIndex        =   65
               Top             =   2040
               Width           =   945
               _ExtentX        =   1667
               _ExtentY        =   582
               _Version        =   393216
               BackColor       =   -2147483638
               PromptInclude   =   0   'False
               Enabled         =   0   'False
               MaxLength       =   9
               Mask            =   "99999-999"
               PromptChar      =   " "
            End
            Begin MSMask.MaskEdBox txtDDDTelefoneMatriz 
               Height          =   330
               Left            =   120
               TabIndex        =   67
               Top             =   2760
               Width           =   585
               _ExtentX        =   1032
               _ExtentY        =   582
               _Version        =   393216
               BackColor       =   -2147483638
               PromptInclude   =   0   'False
               Enabled         =   0   'False
               MaxLength       =   4
               Mask            =   "9999"
               PromptChar      =   " "
            End
            Begin MSMask.MaskEdBox txtTelefoneMatriz 
               Height          =   330
               Left            =   840
               TabIndex        =   69
               Top             =   2760
               Width           =   1905
               _ExtentX        =   3360
               _ExtentY        =   582
               _Version        =   393216
               BackColor       =   -2147483638
               PromptInclude   =   0   'False
               Enabled         =   0   'False
               MaxLength       =   9
               Mask            =   "9999-9999"
               PromptChar      =   " "
            End
            Begin MSMask.MaskEdBox txtDDDFaxMatriz 
               Height          =   330
               Left            =   2880
               TabIndex        =   71
               Top             =   2760
               Width           =   585
               _ExtentX        =   1032
               _ExtentY        =   582
               _Version        =   393216
               BackColor       =   -2147483638
               PromptInclude   =   0   'False
               Enabled         =   0   'False
               MaxLength       =   4
               Mask            =   "9999"
               PromptChar      =   " "
            End
            Begin MSMask.MaskEdBox txtFaxMatriz 
               Height          =   330
               Left            =   3600
               TabIndex        =   73
               Top             =   2760
               Width           =   1905
               _ExtentX        =   3360
               _ExtentY        =   582
               _Version        =   393216
               BackColor       =   -2147483638
               PromptInclude   =   0   'False
               Enabled         =   0   'False
               MaxLength       =   9
               Mask            =   "9999-9999"
               PromptChar      =   " "
            End
            Begin VB.Label lblEmailMatriz 
               Caption         =   "E-mail:"
               Height          =   255
               Left            =   120
               TabIndex        =   75
               Top             =   3240
               Width           =   1095
            End
            Begin VB.Label lblFaxMatriz 
               Caption         =   "Fax"
               Height          =   255
               Left            =   3600
               TabIndex        =   74
               Top             =   2520
               Width           =   855
            End
            Begin VB.Label lblDDDFaxMatriz 
               Caption         =   "DDD"
               Height          =   255
               Left            =   2880
               TabIndex        =   72
               Top             =   2520
               Width           =   495
            End
            Begin VB.Label lblTelefoneMatriz 
               Caption         =   "Telefone"
               Height          =   255
               Left            =   840
               TabIndex        =   70
               Top             =   2520
               Width           =   855
            End
            Begin VB.Label lblDDDTelefoneMatriz 
               Caption         =   "DDD"
               Height          =   255
               Left            =   120
               TabIndex        =   68
               Top             =   2520
               Width           =   495
            End
            Begin VB.Label lblCEPMatriz 
               Caption         =   "CEP"
               Height          =   255
               Left            =   9960
               TabIndex        =   66
               Top             =   1800
               Width           =   855
            End
            Begin VB.Label lblUFMatriz 
               Caption         =   "UF"
               Height          =   255
               Left            =   9360
               TabIndex        =   63
               Top             =   1800
               Width           =   495
            End
            Begin VB.Label lblMunicipio 
               Caption         =   "Município"
               Height          =   255
               Left            =   120
               TabIndex        =   62
               Top             =   1800
               Width           =   1095
            End
            Begin VB.Label lblBairro 
               Caption         =   "Bairro"
               Height          =   255
               Left            =   6480
               TabIndex        =   60
               Top             =   1080
               Width           =   1095
            End
            Begin VB.Label lblComplemento 
               Caption         =   "Complemento"
               Height          =   255
               Left            =   1680
               TabIndex        =   58
               Top             =   1080
               Width           =   1095
            End
            Begin VB.Label lblNumeroLogradouro 
               Caption         =   "Número"
               Height          =   255
               Left            =   120
               TabIndex        =   55
               Top             =   1080
               Width           =   1095
            End
            Begin VB.Label lblLogradouro 
               Caption         =   "Logradouro"
               Height          =   255
               Left            =   120
               TabIndex        =   54
               Top             =   360
               Width           =   1095
            End
         End
         Begin MSMask.MaskEdBox txtCodigoNaturezaJuridica 
            Height          =   330
            Left            =   960
            TabIndex        =   20
            Top             =   1920
            Width           =   585
            _ExtentX        =   1032
            _ExtentY        =   582
            _Version        =   393216
            PromptInclude   =   0   'False
            MaxLength       =   5
            Mask            =   "999-9"
            PromptChar      =   " "
         End
         Begin VB.Label lblCNPJMatriz 
            Caption         =   "CNPJ:"
            Height          =   285
            Left            =   120
            TabIndex        =   100
            Top             =   240
            Width           =   1365
         End
         Begin VB.Label lblCodigoNaturezaJuridica 
            Caption         =   "Código da Natureza Jurídica:"
            Height          =   285
            Left            =   120
            TabIndex        =   50
            Top             =   1560
            Width           =   2325
         End
         Begin VB.Label lblNomeEmpresarial 
            Caption         =   "Nome Empresarial:"
            Height          =   285
            Left            =   120
            TabIndex        =   48
            Top             =   840
            Width           =   1365
         End
      End
      Begin Threed.SSPanel sspDadosResponsaveis 
         Height          =   7395
         Left            =   -74880
         TabIndex        =   77
         Top             =   480
         Width           =   11460
         _Version        =   65536
         _ExtentX        =   20214
         _ExtentY        =   13044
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
         Begin VB.Frame fraDadosResponsavel 
            Caption         =   "Dados do Responsável pelo Preenchimento"
            Height          =   3735
            Left            =   120
            TabIndex        =   87
            Top             =   3480
            Width           =   11235
            Begin VB.TextBox txtUFCRCResponsavel 
               Height          =   330
               Left            =   4440
               MaxLength       =   2
               TabIndex        =   13
               Top             =   1680
               Width           =   495
            End
            Begin VB.TextBox txtCRCResponsavel 
               Height          =   330
               Left            =   1800
               MaxLength       =   15
               TabIndex        =   12
               Top             =   1680
               Width           =   2490
            End
            Begin VB.CheckBox chkMesmosDadosRepresentante 
               Caption         =   "Mesmos dados do Representante"
               Height          =   255
               Left            =   120
               TabIndex        =   9
               Top             =   360
               Width           =   3015
            End
            Begin VB.TextBox txtNomeResponsavel 
               Height          =   330
               Left            =   120
               MaxLength       =   60
               TabIndex        =   10
               Top             =   960
               Width           =   10965
            End
            Begin VB.TextBox txtEmailResponsavel 
               Height          =   330
               Left            =   120
               MaxLength       =   40
               TabIndex        =   19
               Top             =   3120
               Width           =   11010
            End
            Begin MSMask.MaskEdBox txtCPFResponsavel 
               Height          =   330
               Left            =   120
               TabIndex        =   11
               Top             =   1680
               Width           =   1305
               _ExtentX        =   2302
               _ExtentY        =   582
               _Version        =   393216
               PromptInclude   =   0   'False
               MaxLength       =   14
               Mask            =   "999.999.999-99"
               PromptChar      =   " "
            End
            Begin MSMask.MaskEdBox txtDDDTelefoneResponsavel 
               Height          =   330
               Left            =   120
               TabIndex        =   14
               Top             =   2400
               Width           =   585
               _ExtentX        =   1032
               _ExtentY        =   582
               _Version        =   393216
               PromptInclude   =   0   'False
               MaxLength       =   4
               Mask            =   "9999"
               PromptChar      =   " "
            End
            Begin MSMask.MaskEdBox txtTelefoneResponsavel 
               Height          =   330
               Left            =   840
               TabIndex        =   15
               Top             =   2400
               Width           =   1905
               _ExtentX        =   3360
               _ExtentY        =   582
               _Version        =   393216
               PromptInclude   =   0   'False
               MaxLength       =   9
               Mask            =   "9999-9999"
               PromptChar      =   " "
            End
            Begin MSMask.MaskEdBox txtRamalResponsavel 
               Height          =   330
               Left            =   2880
               TabIndex        =   16
               Top             =   2400
               Width           =   1305
               _ExtentX        =   2302
               _ExtentY        =   582
               _Version        =   393216
               PromptInclude   =   0   'False
               MaxLength       =   5
               Mask            =   "99999"
               PromptChar      =   " "
            End
            Begin MSMask.MaskEdBox txtDDDFaxResponsavel 
               Height          =   330
               Left            =   4680
               TabIndex        =   17
               Top             =   2400
               Width           =   585
               _ExtentX        =   1032
               _ExtentY        =   582
               _Version        =   393216
               PromptInclude   =   0   'False
               MaxLength       =   4
               Mask            =   "9999"
               PromptChar      =   " "
            End
            Begin MSMask.MaskEdBox txtFaxResponsavel 
               Height          =   330
               Left            =   5400
               TabIndex        =   18
               Top             =   2400
               Width           =   1905
               _ExtentX        =   3360
               _ExtentY        =   582
               _Version        =   393216
               PromptInclude   =   0   'False
               MaxLength       =   9
               Mask            =   "9999-9999"
               PromptChar      =   " "
            End
            Begin VB.Label lblUFCRCResponsavel 
               Caption         =   "UF do CRC"
               Height          =   255
               Left            =   4440
               TabIndex        =   99
               Top             =   1440
               Width           =   1095
            End
            Begin VB.Label lblCRCResponsavel 
               Caption         =   "CRC"
               Height          =   285
               Left            =   1800
               TabIndex        =   98
               Top             =   1440
               Width           =   645
            End
            Begin VB.Label lblCPFResponsavel 
               Caption         =   "CPF"
               Height          =   285
               Left            =   120
               TabIndex        =   95
               Top             =   1440
               Width           =   645
            End
            Begin VB.Label lblNomeResponsavel 
               Caption         =   "Nome"
               Height          =   285
               Left            =   135
               TabIndex        =   94
               Top             =   720
               Width           =   555
            End
            Begin VB.Label lblTelefoneResponsavel 
               Caption         =   "Telefone"
               Height          =   285
               Left            =   840
               TabIndex        =   93
               Top             =   2160
               Width           =   780
            End
            Begin VB.Label lblEmailResponsavel 
               Caption         =   "Email"
               Height          =   285
               Left            =   120
               TabIndex        =   92
               Top             =   2880
               Width           =   645
            End
            Begin VB.Label lblDDDTelefoneResponsavel 
               Caption         =   "DDD"
               Height          =   285
               Left            =   120
               TabIndex        =   91
               Top             =   2160
               Width           =   540
            End
            Begin VB.Label lblRamalResponsavel 
               Caption         =   "Ramal"
               Height          =   285
               Left            =   2880
               TabIndex        =   90
               Top             =   2160
               Width           =   780
            End
            Begin VB.Label lblFaxResponsavel 
               Caption         =   "Fax"
               Height          =   285
               Left            =   5400
               TabIndex        =   89
               Top             =   2160
               Width           =   780
            End
            Begin VB.Label lblDDDFaxResponsavel 
               Caption         =   "DDD"
               Height          =   285
               Left            =   4680
               TabIndex        =   88
               Top             =   2160
               Width           =   540
            End
         End
         Begin VB.Frame fraDadosRepresentantePJ 
            Caption         =   "Dados do Representante da Pessoa Jurídica"
            Height          =   3255
            Left            =   120
            TabIndex        =   78
            Top             =   120
            Width           =   11235
            Begin VB.TextBox txtEmailRepresentante 
               Height          =   330
               Left            =   120
               MaxLength       =   40
               TabIndex        =   8
               Top             =   2760
               Width           =   11010
            End
            Begin VB.TextBox txtNomeRepresentante 
               Height          =   330
               Left            =   120
               MaxLength       =   60
               TabIndex        =   1
               Top             =   600
               Width           =   10965
            End
            Begin MSMask.MaskEdBox txtCPFRepresentante 
               Height          =   330
               Left            =   120
               TabIndex        =   2
               Top             =   1320
               Width           =   1305
               _ExtentX        =   2302
               _ExtentY        =   582
               _Version        =   393216
               PromptInclude   =   0   'False
               MaxLength       =   14
               Mask            =   "999.999.999-99"
               PromptChar      =   " "
            End
            Begin MSMask.MaskEdBox txtDDDTelefoneRepresentante 
               Height          =   330
               Left            =   120
               TabIndex        =   3
               Top             =   2040
               Width           =   585
               _ExtentX        =   1032
               _ExtentY        =   582
               _Version        =   393216
               PromptInclude   =   0   'False
               MaxLength       =   4
               Mask            =   "9999"
               PromptChar      =   " "
            End
            Begin MSMask.MaskEdBox txtTelefoneRepresentante 
               Height          =   330
               Left            =   840
               TabIndex        =   4
               Top             =   2040
               Width           =   1905
               _ExtentX        =   3360
               _ExtentY        =   582
               _Version        =   393216
               PromptInclude   =   0   'False
               MaxLength       =   9
               Mask            =   "9999-9999"
               PromptChar      =   " "
            End
            Begin MSMask.MaskEdBox txtRamalRepresentante 
               Height          =   330
               Left            =   2880
               TabIndex        =   5
               Top             =   2040
               Width           =   1305
               _ExtentX        =   2302
               _ExtentY        =   582
               _Version        =   393216
               PromptInclude   =   0   'False
               MaxLength       =   5
               Mask            =   "99999"
               PromptChar      =   " "
            End
            Begin MSMask.MaskEdBox txtDDDFaxRepresentante 
               Height          =   330
               Left            =   4680
               TabIndex        =   6
               Top             =   2040
               Width           =   585
               _ExtentX        =   1032
               _ExtentY        =   582
               _Version        =   393216
               PromptInclude   =   0   'False
               MaxLength       =   4
               Mask            =   "9999"
               PromptChar      =   " "
            End
            Begin MSMask.MaskEdBox txtFaxRepresentante 
               Height          =   330
               Left            =   5400
               TabIndex        =   7
               Top             =   2040
               Width           =   1905
               _ExtentX        =   3360
               _ExtentY        =   582
               _Version        =   393216
               PromptInclude   =   0   'False
               MaxLength       =   9
               Mask            =   "9999-9999"
               PromptChar      =   " "
            End
            Begin VB.Label lblDDDFaxRepresentante 
               Caption         =   "DDD"
               Height          =   285
               Left            =   4680
               TabIndex        =   86
               Top             =   1800
               Width           =   540
            End
            Begin VB.Label lblFaxRepresentante 
               Caption         =   "Fax"
               Height          =   285
               Left            =   5400
               TabIndex        =   85
               Top             =   1800
               Width           =   780
            End
            Begin VB.Label lblRamalRepresentante 
               Caption         =   "Ramal"
               Height          =   285
               Left            =   2880
               TabIndex        =   84
               Top             =   1800
               Width           =   780
            End
            Begin VB.Label lblDDDTelefoneRepresentante 
               Caption         =   "DDD"
               Height          =   285
               Left            =   120
               TabIndex        =   83
               Top             =   1800
               Width           =   540
            End
            Begin VB.Label lblEmailRepresentante 
               Caption         =   "Email"
               Height          =   285
               Left            =   120
               TabIndex        =   82
               Top             =   2520
               Width           =   645
            End
            Begin VB.Label lblTelefoneRepresentante 
               Caption         =   "Telefone"
               Height          =   285
               Left            =   840
               TabIndex        =   81
               Top             =   1800
               Width           =   780
            End
            Begin VB.Label lblNomeRepresentante 
               Caption         =   "Nome"
               Height          =   285
               Left            =   135
               TabIndex        =   80
               Top             =   360
               Width           =   555
            End
            Begin VB.Label lblCPFRepresentante 
               Caption         =   "CPF"
               Height          =   285
               Left            =   120
               TabIndex        =   79
               Top             =   1080
               Width           =   645
            End
         End
      End
   End
End
Attribute VB_Name = "FrmExpDCTF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Function StripChars(OldStr As String) As String
    Dim NewStr As String
    Dim l As Long
    For l = 1 To Len(OldStr)
       If (Asc(Mid(OldStr, l, 1)) >= 48 And Asc(Mid(OldStr, l, 1)) <= 57) Or (Asc(Mid(OldStr, l, 1)) >= 65 And Asc(Mid(OldStr, l, 1)) <= 90) Then
          NewStr = NewStr & Mid(OldStr, l, 1)
       End If
    Next
    StripChars = NewStr

End Function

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
    
    'CONSULTA DADOS CADASTRAIS DA EMPRESA
    XLT_SQL = _
        "SELECT " & _
        "   empr_tx_CGC CNPJMatriz, " & _
        "   empr_tx_RazaoSocial NomeEmpresarial, " & _
        "   empr_tx_Endereco LogradouroMatriz, " & _
        "   empr_nr_Porta NumeroLogradouroMatriz, " & _
        "   empr_tx_Bairro BairroMatriz, " & _
        "   empr_tx_Cidade MunicipioMatriz, " & _
        "   empr_tx_estado UFMatriz, " & _
        "   empr_tx_Cep CEPMatriz, " & _
        "   empr_tx_Telefone TelefoneMatriz, " & _
        "   empr_tx_Fax FaxMatriz, " & _
        "   empr_tx_Email EmailMatriz " & _
        "FROM " & _
        "    Empresas " & _
        "WHERE " & _
        "    empr_cd_Empresa = " & CStr(PCodEmpresa)
    SubQOpenRecordset XLO_EMPRESA, XLT_SQL, Estatico
    While Not XLO_EMPRESA.EOF
        txtCNPJMatriz.Text = FunNulo(XLO_EMPRESA!CNPJMatriz)
        txtNomeEmpresarial.Text = FunNulo(XLO_EMPRESA!NomeEmpresarial)
        txtLogradouroMatriz.Text = FunNulo(XLO_EMPRESA!LogradouroMatriz)
        txtNumeroLogradouroMatriz.Text = FunNulo(XLO_EMPRESA!NumeroLogradouroMatriz)
        txtBairroMatriz.Text = FunNulo(XLO_EMPRESA!BairroMatriz)
        txtMunicipioMatriz.Text = FunNulo(XLO_EMPRESA!MunicipioMatriz)
        txtUFMatriz.Text = FunNulo(XLO_EMPRESA!UFMatriz)
        txtCepMatriz.PromptInclude = True
        txtCepMatriz.Text = Format(StripChars(FunNulo(XLO_EMPRESA!CEPMatriz)), "#####-###")
        txtCepMatriz.PromptInclude = False
        If (Len(StripChars(FunNulo(XLO_EMPRESA!TelefoneMatriz))) = 11) Then
            txtDDDTelefoneMatriz.Text = Mid(StripChars(FunNulo(XLO_EMPRESA!TelefoneMatriz)), 1, 3)
            txtTelefoneMatriz.Text = Mid(StripChars(FunNulo(XLO_EMPRESA!TelefoneMatriz)), 4, 8)
        ElseIf (Len(StripChars(FunNulo(XLO_EMPRESA!TelefoneMatriz))) = 10) Then
            txtDDDTelefoneMatriz.Text = Mid(StripChars(FunNulo(XLO_EMPRESA!TelefoneMatriz)), 2, 2)
            txtTelefoneMatriz.Text = Mid(StripChars(FunNulo(XLO_EMPRESA!TelefoneMatriz)), 3, 8)
        Else
            txtTelefoneMatriz.Text = StripChars(FunNulo(XLO_EMPRESA!TelefoneMatriz))
        End If
        If (Len(StripChars(FunNulo(XLO_EMPRESA!FaxMatriz))) = 11) Then
            txtDDDFaxMatriz.Text = Mid(StripChars(FunNulo(XLO_EMPRESA!FaxMatriz)), 1, 3)
            txtFaxMatriz.Text = Mid(StripChars(FunNulo(XLO_EMPRESA!FaxMatriz)), 4, 8)
        ElseIf (Len(StripChars(FunNulo(XLO_EMPRESA!FaxMatriz))) = 10) Then
            txtDDDFaxMatriz.Text = Mid(StripChars(FunNulo(XLO_EMPRESA!FaxMatriz)), 2, 2)
            txtFaxMatriz.Text = Mid(StripChars(FunNulo(XLO_EMPRESA!FaxMatriz)), 3, 8)
        Else
            txtFaxMatriz.Text = StripChars(FunNulo(XLO_EMPRESA!FaxMatriz))
        End If
        
        txtEmailMatriz.Text = FunNulo(XLO_EMPRESA!EmailMatriz)
        XLO_EMPRESA.MoveNext
    Wend
   
    XLO_EMPRESA.Close
    
    
    'PREENCHENDO AS NATUREZAS JURIDICAS NO TREWVIEW
    Dim No As Node
    Set No = tvwNaturezaJuridica.Nodes.Add(, , "AdmPub", "Grupo 1. Administração Pública")
    No.Tag = "AdmPub"
    No.Expanded = False
    
    Set No = tvwNaturezaJuridica.Nodes.Add(, , "EntEmp", "Grupo 2. Entidades Empresariais")
    No.Tag = "EntEmp"
    No.Expanded = False
    
    Set No = tvwNaturezaJuridica.Nodes.Add(, , "EntSem", "Grupo 3. Entidades Sem Fins Lucrativos")
    No.Tag = "EntSem"
    No.Expanded = False

    Set No = tvwNaturezaJuridica.Nodes.Add(, , "PesFis", "Grupo 4. Pessoas Físicas")
    No.Tag = "PesFis"
    No.Expanded = False
    
    Set No = tvwNaturezaJuridica.Nodes.Add(, , "OrgInt", "Grupo 5. Organizações Internacionais e Outras Instituições Extraterritoriais")
    No.Tag = "OrgInt"
    No.Expanded = False
    
    Set No = tvwNaturezaJuridica.Nodes.Add("AdmPub", tvwChild, "101-5", "101-5 - Órgão Público do Poder Executivo Federal")
    No.Tag = "101-5"
    Set No = tvwNaturezaJuridica.Nodes.Add("AdmPub", tvwChild, "102-3", "102-3 - Órgão Público do Poder Executivo Estadual ou do Distrito Federal")
    No.Tag = "102-3"
    Set No = tvwNaturezaJuridica.Nodes.Add("AdmPub", tvwChild, "103-1", "103-1 - Órgão Público do Poder Executivo Municipal")
    No.Tag = "103-1"
    Set No = tvwNaturezaJuridica.Nodes.Add("AdmPub", tvwChild, "104-0", "104-0 - Órgão Público do Poder Legislativo Federal")
    No.Tag = "104-0"
    Set No = tvwNaturezaJuridica.Nodes.Add("AdmPub", tvwChild, "105-8", "105-8 - Órgão Público do Poder Legislativo Estadual ou do Distrito Federal")
    No.Tag = "105-8"
    Set No = tvwNaturezaJuridica.Nodes.Add("AdmPub", tvwChild, "106-6", "106-6 - Órgão Público do Poder Legislativo Municipal")
    No.Tag = "106-6"
    Set No = tvwNaturezaJuridica.Nodes.Add("AdmPub", tvwChild, "107-4", "107-4 - Órgão Público do Poder Judiciário Federal")
    No.Tag = "107-4"
    Set No = tvwNaturezaJuridica.Nodes.Add("AdmPub", tvwChild, "108-2", "108-2 - Órgão Público do Poder Judiciário Estadual")
    No.Tag = "108-2"
    Set No = tvwNaturezaJuridica.Nodes.Add("AdmPub", tvwChild, "110-4", "110-4 - Autarquia Federal")
    No.Tag = "110-4"
    Set No = tvwNaturezaJuridica.Nodes.Add("AdmPub", tvwChild, "111-2", "111-2 - Autarquia Estadual ou do Distrito Federal")
    No.Tag = "111-2"
    Set No = tvwNaturezaJuridica.Nodes.Add("AdmPub", tvwChild, "112-0", "112-0 - Autarquia Municipal")
    No.Tag = "112-0"
    Set No = tvwNaturezaJuridica.Nodes.Add("AdmPub", tvwChild, "113-9", "113-9 - Fundação Federal")
    No.Tag = "113-9"
    Set No = tvwNaturezaJuridica.Nodes.Add("AdmPub", tvwChild, "114-7", "114-7 - Fundação Estadual ou do Distrito Federal")
    No.Tag = "114-7"
    Set No = tvwNaturezaJuridica.Nodes.Add("AdmPub", tvwChild, "115-5", "115-5 - Fundação Municipal")
    No.Tag = "115-5"
    Set No = tvwNaturezaJuridica.Nodes.Add("AdmPub", tvwChild, "116-3", "116-3 - Órgão Público Autônomo da União")
    No.Tag = "116-3"
    Set No = tvwNaturezaJuridica.Nodes.Add("AdmPub", tvwChild, "117-1", "117-1 - Órgão Público Autônomo Estadual ou do Distrito Federal")
    No.Tag = "117-1"
    Set No = tvwNaturezaJuridica.Nodes.Add("AdmPub", tvwChild, "118-0", "118-0 - Órgão Público Autônomo Municipal")
    No.Tag = "118-0"

    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "201-1", "201-1 - Empresa Pública")
    No.Tag = "201-1"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "203-8", "203-8 - Sociedade de Economia Mista")
    No.Tag = "203-8"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "204-6", "204-6 - Sociedade Anônima Aberta")
    No.Tag = "204-6"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "205-4", "205-4 - Sociedade Anônima Fechada")
    No.Tag = "205-4"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "206-2", "206-2 - Sociedade Empresária Limitada")
    No.Tag = "206-2"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "207-6", "207-6 - Sociedade Empresária em Nome Coletivo")
    No.Tag = "207-6"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "208-9", "208-9 - Sociedade Empresária em Comandita Simples")
    No.Tag = "208-9"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "209-7", "209-7 - Sociedade Empresária em Comandita por Ações")
    No.Tag = "209-7"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "210-0", "210-0 - Sociedade Mercantil de Capital e Indústria (extinta pelo NCC/2002)")
    No.Tag = "210-0"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "212-7", "212-7 - Sociedade Empresária em Conta de Participação")
    No.Tag = "212-7"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "213-5", "213-5 - Empresário (Individual)")
    No.Tag = "213-5"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "214-3", "214-3 - Cooperativa")
    No.Tag = "214-3"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "215-1", "215-1 - Consórcio de Sociedades")
    No.Tag = "215-1"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "216-0", "216-0 - Grupo de Sociedades")
    No.Tag = "216-0"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "217-8", "217-8 - Estabelecimento, no Brasil, de Sociedade Estrangeira")
    No.Tag = "217-8"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "219-4", "219-4 - Estabelecimento, no Brasil, de Empresa Binacional Argentino-Brasileira")
    No.Tag = "219-4"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "220-8", "220-8 - Entidade Binacional Itaipu")
    No.Tag = "220-8"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "221-6", "221-6 - Empresa Domiciliada no Exterior")
    No.Tag = "221-6"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "222-4", "222-4 - Clube/Fundo de Investimento")
    No.Tag = "222-4"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "223-2", "223-2 - Sociedade Simples Pura")
    No.Tag = "223-2"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "224-0", "224-0 - Sociedade Simples Limitada")
    No.Tag = "224-0"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "225-9", "225-9 - Sociedade em Nome Coletivo")
    No.Tag = "225-9"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "226-7", "226-7 - Sociedade em Comandita Simples")
    No.Tag = "226-7"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntEmp", tvwChild, "227-5", "227-5 - Sociedade Simples em Conta de Participação")
      
    Set No = tvwNaturezaJuridica.Nodes.Add("EntSem", tvwChild, "303-4", "303-4 - Serviço Notarial e Registral (Cartório)")
    No.Tag = "303-4"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntSem", tvwChild, "304-2", "304-2 - Organização Social")
    No.Tag = "304-2"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntSem", tvwChild, "305-0", "305-0 - Organização da Sociedade Civil de Interesse Público (Oscip)")
    No.Tag = "305-0"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntSem", tvwChild, "306-9", "306-9 - Outras Formas de Fundações Mantidas com Recursos Privados")
    No.Tag = "306-9"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntSem", tvwChild, "307-7", "307-7 - Serviço Social Autônomo")
    No.Tag = "307-7"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntSem", tvwChild, "308-5", "308-5 - Condomínio Edilícios")
    No.Tag = "308-5"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntSem", tvwChild, "309-3", "309-3 - Unidade Executora (Programa Dinheiro Direto na Escola)")
    No.Tag = "309-3"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntSem", tvwChild, "310-7", "310-7 - Comissão de Conciliação Prévia")
    No.Tag = "310-7"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntSem", tvwChild, "311-5", "311-5 - Entidade de Mediação e Arbitragem")
    No.Tag = "311-5"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntSem", tvwChild, "312-3", "312-3 - Partido Político")
    No.Tag = "312-3"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntSem", tvwChild, "313-1", "313-1 - Entidade Sindical")
    No.Tag = "313-1"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntSem", tvwChild, "320-4", "320-4 - Estabelecimento, no Brasil, de Fundação ou Associação Estrangeiras")
    No.Tag = "320-4"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntSem", tvwChild, "321-2", "321-2 - Fundação ou Associação Domiciliada no Exterior")
    No.Tag = "321-2"
    Set No = tvwNaturezaJuridica.Nodes.Add("EntSem", tvwChild, "399-9", "399-9 - Outras Formas de Associação")
    No.Tag = "399-9"
    
    Set No = tvwNaturezaJuridica.Nodes.Add("PesFis", tvwChild, "401-4", "401-4 - Empresa Individual Imobiliária")
    No.Tag = "401-4"
    Set No = tvwNaturezaJuridica.Nodes.Add("PesFis", tvwChild, "402-2", "402-2 - Segurado Especial")
    No.Tag = "402-2"
    Set No = tvwNaturezaJuridica.Nodes.Add("PesFis", tvwChild, "408-1", "408-1 - Contribuinte individual")
    No.Tag = "408-1"

    Set No = tvwNaturezaJuridica.Nodes.Add("OrgInt", tvwChild, "500-2", "500-2 - Organização Internacional e Outras Instituições Extraterritoriais")
    No.Tag = "500-2"
    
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
    
    txtDCTFRetificada.Enabled = False
    txtDCTFRetificada.BackColor = &H8000000A
    txtDCTFRetificada.Text = ""
                
    Exit Sub
HandlerError:
    funTrataErros (ComMensagem)
End Sub

Private Sub rdbTipoDeclaracaoRetificadora_Click()
    On Error GoTo HandlerError
    
    txtDCTFRetificada.Enabled = True
    txtDCTFRetificada.BackColor = &H80000005
                
    Exit Sub
HandlerError:
    funTrataErros (ComMensagem)
End Sub

Private Sub cmbNaturezaJuridica_Click()
    On Error GoTo HandlerError
    
    tvwNaturezaJuridica.Visible = True
    tvwNaturezaJuridica.SetFocus
    
    
    Exit Sub
HandlerError:
    funTrataErros (ComMensagem)
End Sub


Private Sub tvwNaturezaJuridica_LostFocus()
    On Error GoTo HandlerError
    tvwNaturezaJuridica.Visible = False
    Exit Sub
HandlerError:
    funTrataErros (ComMensagem)
End Sub

Private Sub tvwNaturezaJuridica_NodeClick(ByVal Node As ComctlLib.Node)
    On Error GoTo HandlerError
     
    If (Node.Children = 0) Then
        txtCodigoNaturezaJuridica.PromptInclude = True
        txtCodigoNaturezaJuridica.Text = Node.Tag
        txtCodigoNaturezaJuridica.PromptInclude = False
        txtNaturezaJuridica.Text = Mid(Node.Text, 9)
    End If
    
    
    Exit Sub
HandlerError:
    funTrataErros (ComMensagem)
End Sub


Private Sub tvwNaturezaJuridica_DblClick()
    On Error GoTo HandlerError
    
    If (tvwNaturezaJuridica.SelectedItem.Children = 0) Then
        txtCodigoNaturezaJuridica.PromptInclude = True
        txtCodigoNaturezaJuridica.Text = tvwNaturezaJuridica.SelectedItem.Tag
        txtCodigoNaturezaJuridica.PromptInclude = False
        txtNaturezaJuridica.Text = Mid(tvwNaturezaJuridica.SelectedItem.Text, 9)
        
        tvwNaturezaJuridica.Visible = False
    End If
    
    
    Exit Sub
HandlerError:
    funTrataErros (ComMensagem)
End Sub

Private Sub txtCodigoNaturezaJuridica_LostFocus()
    On Error GoTo HandlerError
     
     If Len(RTrim(LTrim(txtCodigoNaturezaJuridica.Text))) > 0 Then
        Dim i As Integer
        For i = 6 To tvwNaturezaJuridica.Nodes.Count
           If (txtCodigoNaturezaJuridica.FormattedText = tvwNaturezaJuridica.Nodes(i).Tag And tvwNaturezaJuridica.Nodes(i).Children = 0) Then
                txtNaturezaJuridica.Text = Mid(tvwNaturezaJuridica.Nodes(i).Text, 9)
                i = tvwNaturezaJuridica.Nodes.Count + 2
           End If
        Next i
        
        If (i = tvwNaturezaJuridica.Nodes.Count + 1) Then
            MsgBox "Código de Natureza Jurídica não encontrado", vbExclamation, "Aviso"
            txtNaturezaJuridica.Text = ""
        End If
    Else
        txtNaturezaJuridica.Text = ""
    End If
     
    Exit Sub
HandlerError:
    funTrataErros (ComMensagem)
End Sub

Private Sub CmdExportar_Click()
On Error GoTo HandlerError
    
    
    If (rdbTipoDeclaracaoRetificadora.Value = True) Then
        If (FunObrigatorioMSK(txtDCTFRetificada, "Número do Recido de Entrega da DCTF a ser Retificada é um campo obrigatório")) Then
            sstExportacaoDCTF.Tab = 0
            Exit Sub
        End If
    End If
    If (FunObrigatorioCBOX(cboSituacao, "Situação é um campo obrigatório")) Then
        sstExportacaoDCTF.Tab = 0
        Exit Sub
    End If
    If (FunObrigatorioCBOX(cboQualificacaoPJ, "Qualificação da Pessoa Jurídica é um campo obrigatório")) Then
        sstExportacaoDCTF.Tab = 0
        Exit Sub
    End If
    
    If (FunObrigatorioTXT(txtNomeEmpresarial, "Nome Empresarial é um campo obrigatório")) Then
        sstExportacaoDCTF.Tab = 1
        Exit Sub
    End If
    If (FunObrigatorioMSK(txtCodigoNaturezaJuridica, "Código da Natureza Jurídica é um campo obrigatório")) Then
        sstExportacaoDCTF.Tab = 1
        Exit Sub
    End If
    If (FunObrigatorioTXT(txtLogradouroMatriz, "Logradouro é um campo obrigatório")) Then
        sstExportacaoDCTF.Tab = 1
        Exit Sub
    End If
    If (FunObrigatorioTXT(txtBairroMatriz, "Bairro é um campo obrigatório")) Then
        sstExportacaoDCTF.Tab = 1
        Exit Sub
    End If
    If (FunObrigatorioTXT(txtMunicipioMatriz, "Município é um campo obrigatório")) Then
        sstExportacaoDCTF.Tab = 1
        Exit Sub
    End If
    If (FunObrigatorioTXT(txtUFMatriz, "UF é um campo obrigatório")) Then
        sstExportacaoDCTF.Tab = 1
        Exit Sub
    End If
    If (FunObrigatorioMSK(txtCepMatriz, "CEP é um campo obrigatório")) Then
        sstExportacaoDCTF.Tab = 1
        Exit Sub
    End If
    
    If (FunObrigatorioTXT(txtNomeRepresentante, "Nome do Representante é um campo obrigatório")) Then
        sstExportacaoDCTF.Tab = 2
        Exit Sub
    End If
    If (FunObrigatorioMSK(txtCPFRepresentante, "CPF do Representante é um campo obrigatório")) Then
        sstExportacaoDCTF.Tab = 2
        Exit Sub
    End If
    If (FunObrigatorioTXT(txtNomeResponsavel, "Nome do Responsável é um campo obrigatório")) Then
        sstExportacaoDCTF.Tab = 2
        Exit Sub
    End If
    If (FunObrigatorioMSK(txtCPFResponsavel, "CPF do Responsável é um campo obrigatório")) Then
        sstExportacaoDCTF.Tab = 2
        Exit Sub
    End If
    If (FunObrigatorioTXT(txtCRCResponsavel, "CRC do Responsável é um campo obrigatório")) Then
        sstExportacaoDCTF.Tab = 2
        Exit Sub
    End If
    If (FunObrigatorioTXT(txtUFCRCResponsavel, "UF do CRC do Responsável é um campo obrigatório")) Then
        sstExportacaoDCTF.Tab = 2
        Exit Sub
    End If
    
    If (FunObrigatorioCBOX(cboSituacaoPJMesDeclaracao, "Situação PJ no Mês da declaração é um campo obrigatório")) Then
        sstExportacaoDCTF.Tab = 0
        Exit Sub
    End If
    
    If (FunObrigatorioCBOX(cboSituacaoLei12973, "Opções referente a lei n° 12.973/2014 para o ano-calendário de 2014 é um campo obrigatório")) Then
        sstExportacaoDCTF.Tab = 0
        Exit Sub
    End If
    
    If (FunObrigatorioCBOX(cboRegimeApuracao, "Regime Apuração Conribuição PIS/Pasep e/ou Cofins")) Then
        sstExportacaoDCTF.Tab = 0
        Exit Sub
    End If
    Me.MousePointer = vbHourglass
    Dim XLT_SQL As String
    Dim XLO_COMANDO As New ADODB.Command
    Dim XLO_EXPORTA As ADODB.Recordset
    

    With XLO_COMANDO
        .CommandTimeout = 0
        .CommandText = "pr_sel_dctfMensal"
        .CommandType = adCmdStoredProc
        Set XLO_COMANDO.ActiveConnection = Conexao
        'Cria automaticamente todos os parâmetros dentro do objeto Comando
        .Parameters.Refresh
    End With

    'Adiciona os parâmetros a procedure
    XLO_COMANDO.Parameters(1).Value = PCodEmpresa
    XLO_COMANDO.Parameters(2).Value = CInt(DateTime.Year(txtPeriodoBaseInicial.Value))
    XLO_COMANDO.Parameters(3).Value = CInt(DateTime.Month(txtPeriodoBaseInicial.Value))
    If rdbTipoDeclaracaoOriginal.Value = True Then
        XLO_COMANDO.Parameters(4).Value = 0
    Else
        XLO_COMANDO.Parameters(4).Value = 1
    End If
    XLO_COMANDO.Parameters(5).Value = Format(CStr(cboSituacao.ItemData(cboSituacao.ListIndex)), "0#")
    XLO_COMANDO.Parameters(6).Value = txtPeriodoBaseInicial.Value
    XLO_COMANDO.Parameters(7).Value = CDate(lblPeriodoBaseFinal.Caption)
    If rdbTipoDeclaracaoOriginal.Value = True Then
        XLO_COMANDO.Parameters(8).Value = 0
    Else
        XLO_COMANDO.Parameters(8).Value = CInt(txtDCTFRetificada.Text)
    End If
    XLO_COMANDO.Parameters(9).Value = cboTributacaoLucro.ItemData(cboTributacaoLucro.ListIndex)
    XLO_COMANDO.Parameters(10).Value = Format(CStr(cboQualificacaoPJ.ItemData(cboQualificacaoPJ.ListIndex)), "0#")
    XLO_COMANDO.Parameters(11).Value = CStr(CInt(chkBalanceteSuspensao.Value))
    XLO_COMANDO.Parameters(12).Value = CStr(CInt(chkDebitosScp.Value))
    XLO_COMANDO.Parameters(13).Value = CStr(CInt(chkPJInativa.Value))
    XLO_COMANDO.Parameters(14).Value = CStr(CInt(chkPatrimonioAfetacao.Value))
    XLO_COMANDO.Parameters(15).Value = CStr(CInt(chkDCTFSemestral.Value))
    XLO_COMANDO.Parameters(16).Value = txtCodigoNaturezaJuridica.Text
    XLO_COMANDO.Parameters(17).Value = LTrim(RTrim(txtNomeRepresentante.Text))
    XLO_COMANDO.Parameters(18).Value = LTrim(RTrim(txtCPFRepresentante.Text))
    
    If Len(RTrim(LTrim(txtDDDTelefoneRepresentante.Text))) > 0 Then
        XLO_COMANDO.Parameters(19).Value = LTrim(RTrim(txtDDDTelefoneRepresentante.Text))
    End If
    If Len(RTrim(LTrim(txtTelefoneRepresentante.Text))) > 0 Then
        XLO_COMANDO.Parameters(20).Value = LTrim(RTrim(txtTelefoneRepresentante.Text))
    End If
    If Len(RTrim(LTrim(txtRamalRepresentante.Text))) > 0 Then
        XLO_COMANDO.Parameters(21).Value = LTrim(RTrim(txtRamalRepresentante.Text))
    End If
    If Len(RTrim(LTrim(txtDDDFaxRepresentante.Text))) > 0 Then
        XLO_COMANDO.Parameters(22).Value = LTrim(RTrim(txtDDDFaxRepresentante.Text))
    End If
    If Len(RTrim(LTrim(txtFaxRepresentante.Text))) > 0 Then
        XLO_COMANDO.Parameters(23).Value = LTrim(RTrim(txtFaxRepresentante.Text))
    End If
    If Len(RTrim(LTrim(txtEmailRepresentante.Text))) > 0 Then
        XLO_COMANDO.Parameters(24).Value = LTrim(RTrim(txtEmailRepresentante.Text))
    End If
    
    XLO_COMANDO.Parameters(25).Value = LTrim(RTrim(txtNomeResponsavel.Text))
    XLO_COMANDO.Parameters(26).Value = LTrim(RTrim(txtCPFResponsavel.Text))
    XLO_COMANDO.Parameters(27).Value = LTrim(RTrim(txtCRCResponsavel.Text))
    XLO_COMANDO.Parameters(28).Value = LTrim(RTrim(txtUFCRCResponsavel.Text))
    If Len(RTrim(LTrim(txtDDDTelefoneResponsavel.Text))) > 0 Then
        XLO_COMANDO.Parameters(29).Value = LTrim(RTrim(txtDDDTelefoneResponsavel.Text))
    End If
    If Len(RTrim(LTrim(txtTelefoneResponsavel.Text))) > 0 Then
        XLO_COMANDO.Parameters(30).Value = LTrim(RTrim(txtTelefoneResponsavel.Text))
    End If
    If Len(RTrim(LTrim(txtRamalResponsavel.Text))) > 0 Then
        XLO_COMANDO.Parameters(31).Value = LTrim(RTrim(txtRamalResponsavel.Text))
    End If
    If Len(RTrim(LTrim(txtDDDFaxResponsavel.Text))) > 0 Then
        XLO_COMANDO.Parameters(32).Value = LTrim(RTrim(txtDDDFaxResponsavel.Text))
    End If
    If Len(RTrim(LTrim(txtFaxResponsavel.Text))) > 0 Then
        XLO_COMANDO.Parameters(33).Value = LTrim(RTrim(txtFaxResponsavel.Text))
    End If
    If Len(RTrim(LTrim(txtEmailResponsavel.Text))) > 0 Then
        XLO_COMANDO.Parameters(34).Value = LTrim(RTrim(txtEmailResponsavel.Text))
    End If
    
    XLO_COMANDO.Parameters(36).Value = Mid(cboSituacaoPJMesDeclaracao.Text, 1, 1)
    XLO_COMANDO.Parameters(37).Value = Mid(cboSituacaoLei12973.Text, 1, 1)
    XLO_COMANDO.Parameters(38).Value = Mid(cboRegimeApuracao.Text, 1, 1)
     
    Set XLO_EXPORTA = XLO_COMANDO.Execute
            
    DlgSalvar.Filter = "Declaração DCTF (*.dec)|*.dec"
    DlgSalvar.FileName = "DCTF" & Format(DateTime.Month(txtPeriodoBaseInicial.Value), "0#") & DateTime.Year(txtPeriodoBaseInicial.Value) & ".dec"
    DlgSalvar.DialogTitle = "Arquivo de Exportação DCTF Mensal"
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
        Print #1, XLO_EXPORTA!Registro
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

Private Sub chkMesmosDadosRepresentante_Click()
On Error GoTo HandlerError
    
    If chkMesmosDadosRepresentante.Value = 1 Then
    
        txtNomeResponsavel.Text = txtNomeRepresentante.Text
        txtCPFResponsavel.Text = txtCPFRepresentante.Text
        txtDDDTelefoneResponsavel.Text = txtDDDTelefoneRepresentante.Text
        txtTelefoneResponsavel.Text = txtTelefoneRepresentante.Text
        txtRamalResponsavel.Text = txtRamalRepresentante.Text
        txtDDDFaxResponsavel.Text = txtDDDFaxRepresentante.Text
        txtFaxResponsavel.Text = txtFaxRepresentante.Text
        txtEmailResponsavel.Text = txtEmailRepresentante.Text
    Else
    
        txtNomeResponsavel.Text = ""
        txtCPFResponsavel.Text = ""
        txtDDDTelefoneResponsavel.Text = ""
        txtTelefoneResponsavel.Text = ""
        txtRamalResponsavel.Text = ""
        txtDDDFaxResponsavel.Text = ""
        txtFaxResponsavel.Text = ""
        txtEmailResponsavel.Text = ""
    End If

    Exit Sub
HandlerError:
    Me.MousePointer = vbDefault
    funTrataErros (ComMensagem)
End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub



