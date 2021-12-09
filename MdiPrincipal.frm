VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{6FBA474E-43AC-11CE-9A0E-00AA0062BB4C}#1.0#0"; "SYSINFO.OCX"
Begin VB.MDIForm MdiPrincipal 
   BackColor       =   &H00C0C0C0&
   Caption         =   "Qualifin"
   ClientHeight    =   3930
   ClientLeft      =   930
   ClientTop       =   3135
   ClientWidth     =   9705
   Icon            =   "MdiPrincipal.frx":0000
   LinkTopic       =   "MDIForm1"
   NegotiateToolbars=   0   'False
   WindowState     =   2  'Maximized
   Begin ComctlLib.Toolbar BarraFerramentas 
      Align           =   1  'Align Top
      Height          =   420
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   9705
      _ExtentX        =   17119
      _ExtentY        =   741
      ButtonWidth     =   635
      ButtonHeight    =   582
      Appearance      =   1
      ImageList       =   "ListaImagens"
      _Version        =   327682
      BeginProperty Buttons {0713E452-850A-101B-AFC0-4210102A8DA7} 
         NumButtons      =   16
         BeginProperty Button1 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button2 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "ContaPagar"
            Object.ToolTipText     =   "Contas a Pagar"
            Object.Tag             =   ""
            ImageIndex      =   1
         EndProperty
         BeginProperty Button3 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "ContaReceber"
            Object.ToolTipText     =   "Contas a Receber"
            Object.Tag             =   ""
            ImageIndex      =   12
         EndProperty
         BeginProperty Button4 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Duplicatas"
            Object.ToolTipText     =   "Duplicatas"
            Object.Tag             =   ""
            ImageIndex      =   11
         EndProperty
         BeginProperty Button5 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button6 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "TransfBancaria"
            Object.ToolTipText     =   "Transferência Bancária"
            Object.Tag             =   ""
            ImageIndex      =   10
         EndProperty
         BeginProperty Button7 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "PrestContas"
            Object.ToolTipText     =   "Prestação de Contas"
            Object.Tag             =   ""
            ImageIndex      =   9
         EndProperty
         BeginProperty Button8 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button9 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Cheques"
            Object.ToolTipText     =   "Cheques"
            Object.Tag             =   ""
            ImageIndex      =   8
            Object.Width           =   1e-4
         EndProperty
         BeginProperty Button10 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "ConcBancaria"
            Object.ToolTipText     =   "Conciliação Bancária"
            Object.Tag             =   ""
            ImageIndex      =   4
         EndProperty
         BeginProperty Button11 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button12 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Impressora"
            Object.ToolTipText     =   "Impressoras"
            Object.Tag             =   ""
            ImageIndex      =   14
         EndProperty
         BeginProperty Button13 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Calculadora"
            Object.ToolTipText     =   "Calculadora"
            Object.Tag             =   ""
            ImageIndex      =   3
         EndProperty
         BeginProperty Button14 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button15 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Sobre"
            Object.ToolTipText     =   "Sobre"
            Object.Tag             =   ""
            ImageIndex      =   13
         EndProperty
         BeginProperty Button16 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Sair"
            Object.ToolTipText     =   "Encerrar QualiFin"
            Object.Tag             =   "Sair"
            ImageIndex      =   15
         EndProperty
      EndProperty
      Begin VB.PictureBox Picture1 
         BorderStyle     =   0  'None
         Height          =   375
         HelpContextID   =   10
         Left            =   6900
         Picture         =   "MdiPrincipal.frx":08D2
         ScaleHeight     =   375
         ScaleWidth      =   1815
         TabIndex        =   5
         Top             =   0
         Width           =   1815
      End
      Begin Threed.SSPanel Label1 
         Height          =   420
         Left            =   8640
         TabIndex        =   4
         Top             =   -15
         Width           =   750
         _Version        =   65536
         _ExtentX        =   1323
         _ExtentY        =   741
         _StockProps     =   15
         Caption         =   "R 3.44"
         BackColor       =   -2147483633
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
      End
      Begin VB.PictureBox p_hlp_indice 
         BorderStyle     =   0  'None
         Height          =   330
         Left            =   5775
         ScaleHeight     =   330
         ScaleWidth      =   390
         TabIndex        =   3
         Top             =   15
         Width           =   390
      End
   End
   Begin MSComDlg.CommonDialog dlgImportaContaReceber 
      Left            =   120
      Top             =   2280
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin ComctlLib.StatusBar BarraStatus 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   1
      Top             =   3600
      Width           =   9705
      _ExtentX        =   17119
      _ExtentY        =   529
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   8
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   10585
            MinWidth        =   10585
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Mensagens do Sistema"
         EndProperty
         BeginProperty Panel2 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   3069
            MinWidth        =   3069
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Empresa Atual"
         EndProperty
         BeginProperty Panel3 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Alignment       =   1
            Object.Width           =   2822
            MinWidth        =   2822
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Informações sobre o Banco de Dados"
         EndProperty
         BeginProperty Panel4 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   1
            Alignment       =   1
            Enabled         =   0   'False
            Object.Width           =   970
            MinWidth        =   970
            TextSave        =   "CAPS"
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Caps Lock"
         EndProperty
         BeginProperty Panel5 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   2
            Alignment       =   1
            Enabled         =   0   'False
            Object.Width           =   882
            MinWidth        =   882
            TextSave        =   "NUM"
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Num Lock"
         EndProperty
         BeginProperty Panel6 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   3
            Alignment       =   1
            Enabled         =   0   'False
            Object.Width           =   882
            MinWidth        =   882
            TextSave        =   "INS"
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Modo Insert"
         EndProperty
         BeginProperty Panel7 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   3528
            MinWidth        =   3528
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Usuário Atual"
         EndProperty
         BeginProperty Panel8 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Mês de trabalho"
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin ComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   30
      Left            =   0
      TabIndex        =   0
      Top             =   3900
      Width           =   9705
      _ExtentX        =   17119
      _ExtentY        =   53
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   1
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComDlg.CommonDialog CdbImpressora 
      Left            =   120
      Top             =   1800
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin SysInfoLib.SysInfo SysInfo1 
      Left            =   120
      Top             =   480
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
   End
   Begin MSComDlg.CommonDialog dlgImportaContaPagar 
      Left            =   600
      Top             =   2280
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSComDlg.CommonDialog dlgImportaContaPagarReceber 
      Left            =   600
      Top             =   1800
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin ComctlLib.ImageList ListaImagens 
      Left            =   165
      Top             =   1200
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   327682
      BeginProperty Images {0713E8C2-850A-101B-AFC0-4210102A8DA7} 
         NumListImages   =   15
         BeginProperty ListImage1 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":1129
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":1443
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":175D
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":1A77
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":1D91
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":20AB
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":23C5
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":26DF
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":29F9
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":2D13
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":2EED
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":3207
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":3521
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":3633
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":3745
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu MnuManut 
      Caption         =   "&Manutenção"
      Begin VB.Menu MnuFornecedores 
         Caption         =   "&Fornecedores"
         Begin VB.Menu MnuFornPessoaFisica 
            Caption         =   "Pessoa &Física"
         End
         Begin VB.Menu MnuFornPessoaJuridica 
            Caption         =   "Pessoa &Jurídica"
         End
      End
      Begin VB.Menu MnuClientes 
         Caption         =   "&Clientes"
         Begin VB.Menu MnuClientesPessoaFisica 
            Caption         =   "Pessoa &Física"
         End
         Begin VB.Menu MnuClientesPessoaJuridica 
            Caption         =   "Pessoa &Juridica"
         End
      End
      Begin VB.Menu MnuCR 
         Caption         =   "C&entros de Custos"
      End
      Begin VB.Menu MnuContas 
         Caption         =   "Plano de C&ontas"
      End
      Begin VB.Menu MnuManutTab 
         Caption         =   "&Tabelas"
         Begin VB.Menu MnuBancos 
            Caption         =   "&Bancos"
         End
         Begin VB.Menu MnuContasCorrente 
            Caption         =   "&Contas Correntes"
         End
         Begin VB.Menu MnuTipoDocumentos 
            Caption         =   "&Tipos de Documentos"
         End
         Begin VB.Menu MnuHistoricos 
            Caption         =   "&Históricos"
         End
         Begin VB.Menu MnuImpostos 
            Caption         =   "&Impostos sobre Faturas (Contas a Receber)"
         End
         Begin VB.Menu MnuDescontosFaturas 
            Caption         =   "&Descontos sobre Faturas (Contas a Pagar)"
         End
         Begin VB.Menu MnuDescontosAcrescimos 
            Caption         =   "Descontos / &Acréscimos sobre Duplicatas"
         End
         Begin VB.Menu MnuCRDistribuicao 
            Caption         =   "C&ritérios de Distribuição"
         End
         Begin VB.Menu MnuIndexadores 
            Caption         =   "I&ndexadores"
         End
         Begin VB.Menu MnuManIdentificadores 
            Caption         =   "Identi&ficadores"
         End
         Begin VB.Menu MnuManAssCrsCC 
            Caption         =   "Associação CRs x Contas Contábeis"
         End
         Begin VB.Menu MnuFiliais 
            Caption         =   "&Filiais"
         End
      End
   End
   Begin VB.Menu MnuMovimentacoes 
      Caption         =   "Mo&vimentações"
      Begin VB.Menu MnuMovimentos 
         Caption         =   "&Movimentos"
         Begin VB.Menu MnuMovimentoContasReceber 
            Caption         =   "Contas a &Receber"
         End
         Begin VB.Menu MnuMovimentoContasPagar 
            Caption         =   "Contas a &Pagar"
         End
         Begin VB.Menu MnuDuplicatas 
            Caption         =   "&Duplicatas"
         End
         Begin VB.Menu MnuMovimentTransferencia 
            Caption         =   "&Transferência Bancária"
         End
         Begin VB.Menu MnuMovimentTransfCusto 
            Caption         =   "Transferência de &Custo"
         End
         Begin VB.Menu MnuMovimentPrestacao 
            Caption         =   "Pre&stação de Contas"
         End
         Begin VB.Menu mniSep 
            Caption         =   "-"
         End
         Begin VB.Menu mnuLiquidoFolha 
            Caption         =   "Importação do Líquido da Folha"
         End
         Begin VB.Menu mnuSep2 
            Caption         =   "-"
         End
         Begin VB.Menu mniImportacaoRetencoesFolha 
            Caption         =   "Importação Retenções Folha"
         End
         Begin VB.Menu mniPagamentosFolha 
            Caption         =   "Pagamentos Folha"
         End
         Begin VB.Menu mniTransfBancTransCusto 
            Caption         =   "Provisão de Folha de Pagamento"
         End
         Begin VB.Menu mniSeparador1 
            Caption         =   "-"
         End
         Begin VB.Menu mniProvisaoImpostos 
            Caption         =   "Provisão de Impostos"
         End
      End
      Begin VB.Menu form1 
         Caption         =   "form1"
         Visible         =   0   'False
      End
      Begin VB.Menu MnuPagamentos 
         Caption         =   "&Pagamentos"
         Begin VB.Menu MnuPagamentosCheques 
            Caption         =   "&Cheques"
         End
         Begin VB.Menu MnuPagamentosBordero1 
            Caption         =   "Borderô - Modelo &1"
         End
         Begin VB.Menu MnuPagamentosBordero2 
            Caption         =   "Borderô - Modelo &2"
         End
         Begin VB.Menu MnuPagamentosBordero3 
            Caption         =   "Borderô - Modelo &3"
         End
         Begin VB.Menu MnuCreditoConta 
            Caption         =   "C&rédito em Conta"
         End
         Begin VB.Menu MnuDebitoConta 
            Caption         =   "&Débito em Conta"
         End
         Begin VB.Menu MnuPagamentosVersoCheque 
            Caption         =   "&Verso do Cheque"
         End
         Begin VB.Menu MnuEspaco 
            Caption         =   "-"
         End
         Begin VB.Menu MnuMovPagEletronico 
            Caption         =   "Eletrônico"
            Begin VB.Menu MnuMovPagBrasil 
               Caption         =   "&Brasil"
            End
            Begin VB.Menu MnuMovPagItau 
               Caption         =   "&Itaú"
            End
            Begin VB.Menu MnuMovPagReal 
               Caption         =   "&Real"
            End
            Begin VB.Menu MnuMovPagSantander 
               Caption         =   "&Santander"
            End
            Begin VB.Menu MnuMovPagUnibanco 
               Caption         =   "&Unibanco"
            End
            Begin VB.Menu MnuMovPagBradesco 
               Caption         =   "Bra&desco"
            End
         End
      End
      Begin VB.Menu MnuFaturas 
         Caption         =   "&Faturas"
      End
      Begin VB.Menu MnuConciliacao 
         Caption         =   "Conciliação &Bancária"
      End
      Begin VB.Menu MnuRecolhimento 
         Caption         =   "&Recolhimento"
         Begin VB.Menu MnuRecolhimentoIrrf 
            Caption         =   "&IRRF"
         End
         Begin VB.Menu MnuRecolhimentoIss 
            Caption         =   "I&SS"
         End
         Begin VB.Menu MnuRecolhimentoCSRF 
            Caption         =   "CSRF"
         End
         Begin VB.Menu MnuRecolhimentoInss 
            Caption         =   "I&NSS"
         End
         Begin VB.Menu MnuRecolhimentoPIS 
            Caption         =   "&PIS"
            Visible         =   0   'False
         End
         Begin VB.Menu MnuRecolhimentoCofins 
            Caption         =   "&COFINS"
            Visible         =   0   'False
         End
         Begin VB.Menu MnuRecolhimentoCSLL 
            Caption         =   "CS&LL"
            Visible         =   0   'False
         End
         Begin VB.Menu MnuRecolhimentoOutros 
            Caption         =   "&Outros"
         End
      End
      Begin VB.Menu MnuCotacoes 
         Caption         =   "Co&tações"
      End
      Begin VB.Menu MnuChequesCancelados 
         Caption         =   "C&heques Cancelados"
      End
   End
   Begin VB.Menu MnuRel 
      Caption         =   "Consultas/&Relatórios"
      Begin VB.Menu MnuRelFluxoCaixa 
         Caption         =   "&Fluxo de Caixa"
         Begin VB.Menu MnuRelFluxoCaixaGeral 
            Caption         =   "Por &Período"
         End
         Begin VB.Menu MnuRelConsFluxoCaixaBanco 
            Caption         =   "Por &C/C"
         End
         Begin VB.Menu MnuRelConsFluxoCaixaSintetico 
            Caption         =   "&Sintético"
         End
         Begin VB.Menu sep 
            Caption         =   "-"
         End
         Begin VB.Menu MnuRelConsFluxoCaixaAgrupado 
            Caption         =   "Agrupado (Mensal/Diário)"
         End
      End
      Begin VB.Menu MnuRelPagto 
         Caption         =   "&Pagamentos"
         Begin VB.Menu MnuRelPagtoAnalitico 
            Caption         =   "&Analítico"
         End
         Begin VB.Menu MnuRelPagtoBaseCompetencia 
            Caption         =   "&Base Competência"
         End
         Begin VB.Menu MnuRelPagtoSintético 
            Caption         =   "&Sintético"
         End
         Begin VB.Menu MnuRelTransfBancaria 
            Caption         =   "&Transf. Bancária"
         End
         Begin VB.Menu MnuRelPagtoAnaliticoCompet 
            Caption         =   "Posição &Financeira"
         End
         Begin VB.Menu MnuRelPagtoAutonomo 
            Caption         =   "Autônomo"
         End
      End
      Begin VB.Menu MnuRelRecebRealizar 
         Caption         =   "&Recebimentos"
         Begin VB.Menu MnuRelRecebAnalitico 
            Caption         =   "&Analítico"
         End
         Begin VB.Menu MnuRelRecebSintetico 
            Caption         =   "&Sintético"
         End
         Begin VB.Menu MnuRelRecebAnaliticoCompet 
            Caption         =   "Posição &Financeira"
         End
      End
      Begin VB.Menu mniSep991 
         Caption         =   "-"
      End
      Begin VB.Menu mniVerificacaoMensal 
         Caption         =   "Verificação Mensal"
      End
      Begin VB.Menu mniSep992 
         Caption         =   "-"
      End
      Begin VB.Menu mniCapitalGiro 
         Caption         =   "Capital de &Giro"
      End
      Begin VB.Menu MnuRelSaldoBanc 
         Caption         =   "Saldo &Bancário"
      End
      Begin VB.Menu MnuRelRazaoBanc 
         Caption         =   "Ra&zão Bancário"
      End
      Begin VB.Menu MnuRelResumoBanc 
         Caption         =   "Re&sumo Bancário"
      End
      Begin VB.Menu MnuCheques 
         Caption         =   "&Cheques "
         Begin VB.Menu MnuChemitidos 
            Caption         =   "&Emitidos"
         End
         Begin VB.Menu MnuChCancelados 
            Caption         =   "&Cancelados"
         End
      End
      Begin VB.Menu MnuNotasFiscais 
         Caption         =   "&Notas Fiscais s/ Fatura"
      End
      Begin VB.Menu MnuFaturamentoNF 
         Caption         =   "&Faturamento Nota Fiscal"
      End
      Begin VB.Menu MnuContaForn 
         Caption         =   "&Fornecedores"
         Begin VB.Menu MnuCCFornBComp 
            Caption         =   "C/C Fornecedor (Base Com&petência)"
         End
         Begin VB.Menu MnuCCFornBCaixa 
            Caption         =   "C/C Fornecedor (Base &Caixa)"
         End
         Begin VB.Menu MnuResumoCCForn 
            Caption         =   "&Resumo Conta Corrente"
         End
         Begin VB.Menu MnuDemonstSaldoForn 
            Caption         =   "&Demonstrativo Saldo"
         End
         Begin VB.Menu MnuCCAdiantForn 
            Caption         =   "C/C &Adiantamento"
         End
         Begin VB.Menu MnuSaldoAdiantamentoFornec 
            Caption         =   "&Saldo de Adiantamento"
         End
         Begin VB.Menu MnuQualificacoes 
            Caption         =   "&Qualificações"
         End
         Begin VB.Menu MnuDemContrato 
            Caption         =   "Demonstrativo de Contrato"
         End
         Begin VB.Menu mnuintervalo2 
            Caption         =   "-"
         End
         Begin VB.Menu MnuRelInformeRendimento 
            Caption         =   "Informe de Rendimento"
         End
      End
      Begin VB.Menu MnuContaCliente 
         Caption         =   "&Clientes (C/C Cliente)"
         Begin VB.Menu MnuRelInformeRendimentoCli 
            Caption         =   "Informe de Rendimento"
            Visible         =   0   'False
         End
         Begin VB.Menu MnuCCClienteBComp 
            Caption         =   "Clientes (C/C Cliente)"
         End
      End
      Begin VB.Menu MnuRecImposto 
         Caption         =   "&Impostos"
         Begin VB.Menu MnuEmissaoGuias 
            Caption         =   "&Emissão de Guias"
            Begin VB.Menu MnuemissaoDARF 
               Caption         =   "&IRRF"
            End
            Begin VB.Menu MnuemissaoDAM 
               Caption         =   "I&SS"
            End
            Begin VB.Menu MnuemissaoINSS 
               Caption         =   "&GPS (INSS)"
            End
            Begin VB.Menu mnuintervalo 
               Caption         =   "-"
            End
            Begin VB.Menu MnuRelImpAnexo 
               Caption         =   "&Anexo da Guia"
            End
         End
         Begin VB.Menu MnuRelRetencoes 
            Caption         =   "&Retenções"
         End
         Begin VB.Menu MnuRelImpRetReceberPagar 
            Caption         =   "&Retidos contas a receber/pagar"
         End
         Begin VB.Menu MnuRelImpRetFaturamento 
            Caption         =   "&Retidos sobre o Faturamento"
         End
      End
      Begin VB.Menu MnuRelDemCustos 
         Caption         =   "&Demonstrativo de Custos"
         Begin VB.Menu MnuRelDemCustosBruto 
            Caption         =   "&Bruto"
         End
         Begin VB.Menu MnuRelDemCustosLiquido 
            Caption         =   "&Líquido"
         End
      End
      Begin VB.Menu MnuRelTaxaAdm 
         Caption         =   "&Taxa de Administração"
         Begin VB.Menu MnuRelAcompBruto 
            Caption         =   "&Bruto"
         End
         Begin VB.Menu MnuRelAcompLiquido 
            Caption         =   "&Líquido"
         End
      End
      Begin VB.Menu MnuRelAcomp 
         Caption         =   "&Acompanhamento de Lucratividade"
      End
      Begin VB.Menu MnuRelCartaTransferencia 
         Caption         =   "Carta de Trans&ferência Bancária"
      End
      Begin VB.Menu MnuRelLancamentosDiarios 
         Caption         =   "Lançamentos Diários"
      End
      Begin VB.Menu MnuIndicadorContasPagRec 
         Caption         =   "Indicador de Contas a Pagar/Receber"
         Visible         =   0   'False
      End
      Begin VB.Menu MnuMapaFechamentoFinanceiro 
         Caption         =   "Mapa de Fechamento Financeiro"
      End
   End
   Begin VB.Menu MnuControle 
      Caption         =   "&Controle"
      Begin VB.Menu MnuGerarProvisao 
         Caption         =   "&Gerar Provisão"
      End
      Begin VB.Menu MnuExpContabilidade 
         Caption         =   "&Exportação para Contabilidade"
      End
      Begin VB.Menu MnuExpDIRF 
         Caption         =   "Exportação da &DIRF"
      End
      Begin VB.Menu MnuExpCDTF 
         Caption         =   "Exportação D&CTF"
      End
      Begin VB.Menu MnuExpSpedPisCofins 
         Caption         =   "Exportação SPED PIS/COFINS"
      End
      Begin VB.Menu MnuExpFinDominio 
         Caption         =   "Exportação para Domínio"
      End
      Begin VB.Menu Sepx 
         Caption         =   "-"
      End
      Begin VB.Menu mniMesTrabalho 
         Caption         =   "Mês de Trabalho"
      End
      Begin VB.Menu mniSep999 
         Caption         =   "-"
      End
      Begin VB.Menu MnuImpFolha 
         Caption         =   "Importação Folha de Pagto"
      End
      Begin VB.Menu MnuImpFolhaCR 
         Caption         =   "Importação Folha de Pagto por CR"
      End
      Begin VB.Menu MnuImpProvisaoCR 
         Caption         =   "Importar Provisão por CR"
      End
      Begin VB.Menu MnuCanFolha 
         Caption         =   "Cancelar Lote de Importação"
      End
      Begin VB.Menu sepcc 
         Caption         =   "-"
      End
      Begin VB.Menu MnuImpContaPagar 
         Caption         =   "Importar Contas a Pagar"
      End
      Begin VB.Menu MnuImpContaReceber 
         Caption         =   "Importar Contas a Receber"
      End
      Begin VB.Menu Sepy 
         Caption         =   "-"
      End
      Begin VB.Menu MnuPadEmpresa 
         Caption         =   "&Padrões da Empresa"
      End
      Begin VB.Menu MnuAtiva 
         Caption         =   "&Alterar Empresa Ativa"
      End
      Begin VB.Menu MnuControleSenhas 
         Caption         =   "&Senhas"
      End
      Begin VB.Menu MnuConLog 
         Caption         =   "&Log"
      End
      Begin VB.Menu Sepw 
         Caption         =   "-"
      End
      Begin VB.Menu MnuAtualizar 
         Caption         =   "A&tualizar Qualifin"
      End
      Begin VB.Menu sepz 
         Caption         =   "-"
      End
      Begin VB.Menu MnuExportacaoBancaria 
         Caption         =   "A&tualizar Exportação Bancária"
         Begin VB.Menu MnuAtualizarExpBrasil 
            Caption         =   "&ExpBrasil"
         End
         Begin VB.Menu MnuAtualizarExpItau 
            Caption         =   "&ExpItau"
         End
         Begin VB.Menu MnuAtualizarExpReal 
            Caption         =   "&ExpReal"
         End
         Begin VB.Menu MnuAtualizarExpSantander 
            Caption         =   "&ExpSantander"
         End
         Begin VB.Menu MnuAtualizarExpUnibanco 
            Caption         =   "&ExpUnibanco"
         End
         Begin VB.Menu MnuAtualizarExpBradesco 
            Caption         =   "ExpBrade&sco"
         End
      End
      Begin VB.Menu sepe 
         Caption         =   "-"
      End
      Begin VB.Menu MnuConBanco 
         Caption         =   "Configurar &Banco de Dados"
      End
      Begin VB.Menu MnuControleImpressora 
         Caption         =   "&Configurar Impressora"
      End
      Begin VB.Menu MnuConImpPContas 
         Caption         =   "Importação Plano Contas"
         Visible         =   0   'False
      End
      Begin VB.Menu MnuImporta 
         Caption         =   "Importa"
         Visible         =   0   'False
      End
   End
   Begin VB.Menu MnuJanelas 
      Caption         =   "&Janelas"
      WindowList      =   -1  'True
   End
   Begin VB.Menu MnuFinalizar 
      Caption         =   "&Finalizar"
   End
   Begin VB.Menu MnuAjuda 
      Caption         =   "&Ajuda"
      Visible         =   0   'False
   End
End
Attribute VB_Name = "MdiPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Declare Function Beep Lib "kernel32" (ByVal dwFreq As Long, ByVal dwDuration As Long) As Long

Option Explicit

'Public Protecao As New clsProtecao
Private Sub BarraFerramentas_ButtonClick(ByVal Button As ComctlLib.Button)
  BarraFerramentasPressionada = True
  Select Case Button.Key
  Case "ContaPagar"
    If Not FunVerifica_Permissao("TelaNotasFiscais", "2") Then Exit Sub
    EntSaida = "S"
    Chave = -1
    ChaveD = -1
    ChaveDp = -1
    NFatura = -1
    XInserir = "I"
    FrmNotasFiscais.Show 1
  Case "ContaReceber"
    If Not FunVerifica_Permissao("TelaNotasFiscais", "1") Then Exit Sub
    EntSaida = "E"
    Chave = -1
    ChaveD = -1
    ChaveDp = -1
    NFatura = -1
    XInserir = "I"
    FrmNotasFiscais.Show 1
  Case "Duplicatas"
    If Not FunVerifica_Permissao("TelaDuplicatas", "1") Then Exit Sub
    BarraFerramentasPressionada = False
    TelaDuplicatas.Show
  Case "TransfBancaria"
    If Not FunVerifica_Permissao("FrmTransfBancaria", "1") Then Exit Sub
    XFormulario = "FrmTransfBancaria"
    FrmTransfBancaria.Show 1
  Case "PrestContas"
    If Not FunVerifica_Permissao("FrmPrestacaoContas", "1") Then Exit Sub
    FrmPrestacaoContas.Show 1
  Case "Cheques"
    If Not FunVerifica_Permissao("TelaCheques", "1") Then Exit Sub
    TipoPagto = "Ch"
    TelaCheques.Show
  Case "ConcBancaria"
    If Not FunVerifica_Permissao("TelaConciliacao", "1") Then Exit Sub
    TelaConcBancaria.Show
  Case "Impressora"
    CdbImpressora.Action = 5
  Case "Calculadora"
    ShellExecute Me.hwnd, "open", "calc.exe", "", "", 1
  Case "Sobre"
    frmSobre.Show 1
  Case "Sair"
    Unload Me
  End Select
  
  BarraFerramentasPressionada = False
  MdiPrincipal.MousePointer = vbDefault
    
End Sub

Private Sub form1_Click()
    MdiPrincipal.MousePointer = vbHourglass
    XFormulario = "ConcBanco"
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub IndicadorPagamentos_Click()

End Sub

Private Sub MDIForm_Activate()
  ' Carrega formulario para entrada da senha do usuário
  If func_cd_operador = 0 Then
    func_cd_operador = 9999
    FrmSenha.Show 1
  End If
  
  If Not XGB_PQUALICONT Then
     MnuExpContabilidade.Visible = True
  End If
End Sub




Private Sub mniCapitalGiro_Click()
    If Not FunVerifica_Permissao("FrmRelBancario", "1") Then Exit Sub
    XFormulario = "FrmRelCapitalGiro"
    If FunLocalizaJanelasAtivas("FrmRelCapitalGiro") <> -1 Then Unload FrmRelCapitalGiro
    FrmRelCapitalGiro.Show
End Sub

Private Sub mniImportacaoRetencoesFolha_Click()
    xChave = 0
    FrmImportaRubi.Show
End Sub

Private Sub mniMesTrabalho_Click()





    XFormulario = "FrmMesTrabalho"
    If FunLocalizaJanelasAtivas("FrmMesTrabalho") <> -1 Then Unload frmMesTrabalho
    
    
    Dim sngChildTop As Single
    Dim sngChildLeft As Single
    
    sngChildTop = ((Me.ScaleHeight - frmMesTrabalho.Height) / 2)
    sngChildLeft = ((Me.ScaleWidth - frmMesTrabalho.Width) / 2)
    frmMesTrabalho.Move sngChildLeft, sngChildTop



    frmMesTrabalho.Show
End Sub

Private Sub mniPagamentosFolha_Click()
    xChave = 0
    frmPagamentosFolha.Show
End Sub

Private Sub mniProvisaoImpostos_Click()
    xChave = 0
    frmProvisaoImpostos.Show
End Sub

Private Sub mniTransfBancTransCusto_Click()
    'If Not FunVerifica_Permissao("frmTransferenciaComCusto", "1") Then
    '    Exit Sub
    'End If
    
    'MdiPrincipal.MousePointer = vbHourglass
    'XFormulario = "frmTransferenciaComCusto"
    'frmTransferenciaComCusto.Show 1
    'MdiPrincipal.MousePointer = vbDefault
   
    'If FunLocalizaJanelasAtivas("frmTransferenciaComCusto") <> -1 Then
    '    frmTransferenciaComCusto.SetFocus
    'End If
    xChave = 0
    FrmProvisaoFolhaPagamento.Show
End Sub

Private Sub mniVerificacaoMensal_Click()
    If Not FunVerifica_Permissao("FrmRelBancario", "1") Then Exit Sub
    XFormulario = "FrmRelVerificacaoMensal"
    If FunLocalizaJanelasAtivas("FrmRelVerificacaoMensal") <> -1 Then Unload FrmRelCapitalGiro
    
        Dim sngChildTop As Single
    Dim sngChildLeft As Single
    
    sngChildTop = ((Me.ScaleHeight - FrmRelVerificacaoMensal.Height) / 2)
    sngChildLeft = ((Me.ScaleWidth - FrmRelVerificacaoMensal.Width) / 2)
    FrmRelVerificacaoMensal.Move sngChildLeft, sngChildTop
    
    FrmRelVerificacaoMensal.Show
End Sub

Private Sub MnuAtiva_Click()
    FrmMultiEmpresa.Show 1
End Sub

Private Sub MDIForm_Load()
    Dim XGT_DirPadrao_ As String
    Dim XLO_RSEMPRESA As ADODB.Recordset ' Declaração em 20/10/08 - Patrícia
    Dim Diretorio As String 'Diretório onde os sistemas QualiPro estão instalados. Ex: C:\QualiAdmFin
    
    'Desabilitando essas funções pois as mesmas não funcionam
    Me.MnuemissaoDAM.Visible = False
  
    'Apresenta a versão do sistema ( Executavel )
    MdiPrincipal.Label1.Caption = "R " & Format(App.Major, "#0") & "." & _
    Format(App.Revision, "00")
     
    ReDim VetorJanelas(0) As Variant
    
    'TestaProtecao
    XGT_NomeAplic = "ADMFIN"
    XGT_IdAplic = "QUALIADMFIN-NIFMDAILAUQ"
  
    If UCase(PCliente) = "EBISA" Then
        pTipoCopia = "Multi"
        XGB_PQUALIFIN = True
        XGB_PCAPI = True
        XGB_PQUALICONT = True
    ElseIf UCase(PCliente) = "RJ" Then
        pTipoCopia = "Multi"
        XGB_PQUALIFIN = True
        XGB_PQUALIEST = True
        XGB_PCOMPRAS = True
        XGB_PCAPI = True
    ElseIf UCase(PCliente) = "OPEMACS" Then
        pTipoCopia = "Multi"
        XGB_PQUALIFIN = True
    ElseIf UCase(PCliente) = "W ENGENHARIA" Then
        pTipoCopia = "Multi"
        XGB_PQUALIFIN = True
    ElseIf UCase(PCliente) = "JHSF" Then
        pTipoCopia = "Multi"
        XGB_PQUALIFIN = True
        XGB_PQUALIEST = True
        XGB_PCOMPRAS = True
    ElseIf UCase(PCliente) = "PLENA" Then
        pTipoCopia = "Multi"
        XGB_PQUALIFIN = True
        XGB_PCAPI = True
    Else
        subTestaProtecao XGT_NomeAplic, XGT_IdAplic, XGT_DirPadrao
        If UCase(PCliente) = "COSTA ANDRADE" Then XGB_PQUALICONT = True
    End If
    
    If UCase(PCliente) = "QUALIDADOS" Then
        mniCapitalGiro.Visible = True
    Else
    mniCapitalGiro.Visible = False
    End If
  
    XGT_NomeAplic = "QUALIFIN"
    Diretorio = Mid(App.path, 1, (Len(App.path) - Len("\Qualifin")))
  
    ' Verifica se há atualizações para o QualiFin
    If FunVerificaVersao = False Then
        Dim res As VbMsgBoxResult
                
        res = MsgBox("Máquina desatualizada! Deseja atualizar o QualiFin nesta máquina?", VbMsgBoxStyle.vbYesNo + vbQuestion, "Aviso")
        
        'Encerra a conexão com o banco
        Conexao.Close
        ConexaoRelatorio.Close
        
        If (res = vbYes) Then
            Call Shell(Diretorio & "\Atualizador\Atualizador.exe Qualifin """, vbNormalFocus)
            End
        Else
            MsgBox "A aplicação não será executada até ser atualizada", VbMsgBoxStyle.vbInformation, "Aviso"
            End
        End If
    End If
        
    'Verifica se há atualização para o Atualizador Qualipro:
    If (Dir(App.path & "\Atualizador.ini") = "Atualizador.ini") Then
        If (Dir(Diretorio & "\Atualizador\Atualizador.ini") = "Atualizador.ini") Then
            Kill Diretorio & "\Atualizador\Atualizador.ini"
        End If
        
        'Copia o arquivo Atualizador.ini para a pasta do Atualizador
        Name App.path & "\Atualizador.ini" As Diretorio & "\Atualizador\Atualizador.ini"
        
        'Exclui a versão antiga do atualizador
        Kill Diretorio & "\Atualizador\Atualizador.exe"
        
        'Muda a extenção do arquivo Atualizador.ini para .exe
        Name Diretorio & "\Atualizador\Atualizador.ini" As Diretorio & "\Atualizador\Atualizador.exe"
    
    ElseIf (Dir(Diretorio & "\Atualizador\Atualizador.ini") = "Atualizador.ini") Then
        Kill Diretorio & "\Atualizador\Atualizador.exe"
        Name Diretorio & "\Atualizador\Atualizador.ini" As Diretorio & "\Atualizador\Atualizador.exe"
    End If
  
    MdiPrincipal.BarraStatus.Panels(2).Text = PFantasia
    
    MnuMovPagItau.Enabled = True
    MnuMovPagReal.Enabled = True
    MnuMovPagBrasil.Enabled = True
    MnuMovPagUnibanco.Enabled = True
    
    
    'Rotina que gera lançamentos de provisão p/ notas que estão sem provisão por erro do sistema
    'Deve ser habilitada apenas quando necessário
    MnuGerarProvisao.Visible = False
    MnuGerarProvisao.Enabled = False
        
        
    If pTipoCopia <> "Multi" Then
        MnuAtiva.Enabled = False
    End If
    
    Data_VinculoCRCC = "31/07/2008" 'Inserido em 31/07/08 - Larissa
    
    SubQOpenRecordset XLO_RSEMPRESA, "SELECT empr_tx_cliente FROM Empresas", "Estatico"
    
    If Not (XLO_RSEMPRESA.EOF) Then ' If inserido em 20/10/08 - Patrícia. Inclusão da tela Carta de Transferência solicitado pelo cliente Instituto Aliança
        If Trim(XLO_RSEMPRESA!empr_tx_cliente) = "ALIANCA" Then
            MnuRelCartaTransferencia.Visible = True
        ElseIf Trim(XLO_RSEMPRESA!empr_tx_cliente) = "QUALIDADOS" Then 'Inserido em 20/03/09 - Patrícia
            MnuIndicadorContasPagRec.Visible = True
        Else
        MnuRelCartaTransferencia.Visible = False
        End If
    End If
    
    XLO_RSEMPRESA.Close
End Sub

Private Sub MDIForm_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  Finaliza = False
  FrmFinalizar.Show 1
  Cancel = Finaliza
End Sub

Private Sub MnuAtualizar_Click()
    Conexao.Close
    ConexaoRelatorio.Close
        
    Call Shell(Mid(App.path, 1, (Len(App.path) - Len("\Qualifin"))) & "\Atualizador\Atualizador.exe Qualifin """, vbNormalFocus)
    End
End Sub

Private Sub MnuAtualizarExpBradesco_Click()
    Conexao.Close
    ConexaoRelatorio.Close
    
    Call Shell(Mid(App.path, 1, (Len(App.path) - Len("\Qualifin"))) & "\Atualizador\Atualizador.exe Qualifin ExpBradesco", vbNormalFocus)
    End
End Sub

Private Sub MnuAtualizarExpBrasil_Click()
    Conexao.Close
    ConexaoRelatorio.Close
    
    Call Shell(Mid(App.path, 1, (Len(App.path) - Len("\Qualifin"))) & "\Atualizador\Atualizador.exe Qualifin ExpBrasil", vbNormalFocus)
    End
End Sub

Private Sub MnuAtualizarExpItau_Click()
    Conexao.Close
    ConexaoRelatorio.Close
        
    Call Shell(Mid(App.path, 1, (Len(App.path) - Len("\Qualifin"))) & "\Atualizador\Atualizador.exe Qualifin ExpItau", vbNormalFocus)
    End
End Sub

Private Sub MnuAtualizarExpReal_Click()
    Conexao.Close
    ConexaoRelatorio.Close
    
    Call Shell(Mid(App.path, 1, (Len(App.path) - Len("\Qualifin"))) & "\Atualizador\Atualizador.exe Qualifin ExpReal", vbNormalFocus)
    End
End Sub

Private Sub MnuAtualizarExpSantander_Click()
    Conexao.Close
    ConexaoRelatorio.Close
    
    Call Shell(Mid(App.path, 1, (Len(App.path) - Len("\Qualifin"))) & "\Atualizador\Atualizador.exe Qualifin ExpSantander", vbNormalFocus)
    End
End Sub

Private Sub MnuAtualizarExpUnibanco_Click()
    Conexao.Close
    ConexaoRelatorio.Close
    
    Call Shell(Mid(App.path, 1, (Len(App.path) - Len("\Qualifin"))) & "\Atualizador\Atualizador.exe Qualifin ExpUnibanco", vbNormalFocus)
    End
End Sub

Private Sub MnuCanFolha_Click()
    FrmCancelaImpFolha.Show
    If FunLocalizaJanelasAtivas("FrmCancelaImpFolha") <> -1 Then
        FrmCancelaImpFolha.SetFocus
    End If
End Sub

Private Sub MnuCRDistribuicao_Click()
   
    MdiPrincipal.MousePointer = vbHourglass
    TelaCRDistribuicao.Show
    If FunLocalizaJanelasAtivas("TelaCRDistribuicao") <> -1 Then
        TelaCRDistribuicao.SetFocus
    End If
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub mnuDistribuicaoTarifas_Click()
    FrmDistribuicaoTarifas.Show
End Sub

Private Sub MnuExpFinDominio_Click()
    FrmExpDominio.Show
End Sub

Private Sub MnuExpSpedPisCofins_Click()
    FrmExpSpedPisCofins.Show
    If FunLocalizaJanelasAtivas("FrmExpSpedPisCofins") <> -1 Then
        FrmExpSpedPisCofins.SetFocus
    End If
End Sub

Private Sub MnuFaturamentoNF_Click()
    FrmRelFaturamentoNF.Show
End Sub

Private Sub MnuFiliais_Click()
    TelaFiliais.Show
End Sub


Private Sub mnuLiquidoFolha_Click()
    If Not FunVerifica_Permissao("FrmLiquidoFolhaPagamento", "1") Then
        Exit Sub
    End If
    
    FrmLiquidoFolhaPagamento.Show
End Sub

Private Sub MnuMapaFechamentoFinanceiro_Click()
    FrmRelMapaFechamentoFinanceiro.Show
End Sub

Private Sub MnuRelImpRetFaturamento_Click()
    FrmRelImpostosRetidosFaturamento.Show
End Sub

Private Sub MnuRelImpRetReceberPagar_Click()
  If Not FunVerifica_Permissao("FrmRelImpostosRetidos", "1") Then Exit Sub
  XFormulario = "FrmRelImpostosRetidos"
  If FunLocalizaJanelasAtivas("FrmRelImpostosRetidos") <> -1 Then Unload FrmRelImpostosRetidos
    FrmRelImpostosRetidos.Show
End Sub

Private Sub MnuRelInformeRendimentoCli_Click()
  If Not FunVerifica_Permissao("FrmRelCCFornec", "1") Then Exit Sub
  XFormulario = "RelInformeRendimentoCliente"
  If FunLocalizaJanelasAtivas("FrmRelInformeRendimentoCliente") <> -1 Then Unload FrmRelInformeRendimentoCliente
  FrmRelInformeRendimentoCliente.Show
End Sub


Private Sub MnuCCClienteBComp_Click()
  If Not FunVerifica_Permissao("FrmRelCCFornec", "1") Then Exit Sub
  XFormulario = "RelCCClienteBComp"
  If FunLocalizaJanelasAtivas("FrmRelCCClienteComp") <> -1 Then Unload FrmRelCCClienteComp
  FrmRelCCClienteComp.Show
End Sub

Private Sub MnuConBanco_Click()
  FrmConfBanco.Show 1
End Sub

Private Sub MnuConImpPContas_Click()
  FrmImportaPlanoContas.Show 1
End Sub

Private Sub MnuBancos_Click()
    If Not FunVerifica_Permissao("TelaBancos", "1") Then
        Exit Sub
    End If
    
    TelaBancos.Show
    If FunLocalizaJanelasAtivas("TelaBancos") <> -1 Then
        TelaBancos.SetFocus
    End If
End Sub

Private Sub MnuCCAdiantForn_Click()
  If Not FunVerifica_Permissao("FrmRelCCFornec", "1") Then Exit Sub
  XFormulario = "RelCCAdiant"
  If FunLocalizaJanelasAtivas("FrmRelCCFornec") <> -1 Then Unload FrmRelCCFornec
  FrmRelCCFornec.Show
End Sub

Private Sub MnuCCFornBCaixa_Click()
  If Not FunVerifica_Permissao("FrmRelCCFornec", "1") Then Exit Sub
  XFormulario = "RelCCFornBCaixa"
  If FunLocalizaJanelasAtivas("FrmRelCCFornec") <> -1 Then Unload FrmRelCCFornec
  FrmRelCCFornec.Show
End Sub

Private Sub MnuCCFornBComp_Click()
  If Not FunVerifica_Permissao("FrmRelCCFornec", "1") Then Exit Sub
  XFormulario = "RelCCFornBComp"
  If FunLocalizaJanelasAtivas("FrmRelCCFornecComp") <> -1 Then Unload FrmRelCCFornec
  FrmRelCCFornecComp.Show
End Sub

Private Sub MnuChCancelados_Click()
    If Not FunVerifica_Permissao("FrmRelChCancelados", "1") Then
        Exit Sub
    End If
    
    XFormulario = "RelChCancelados"
    FrmRelChCancelados.Show
    If FunLocalizaJanelasAtivas("FrmRelChCancelados") <> -1 Then
        FrmRelChCancelados.SetFocus
    End If
End Sub

Private Sub MnuChemitidos_Click()
  If Not FunVerifica_Permissao("FrmRelChEmitidos", "1") Then Exit Sub
  XFormulario = "RelChEmitidos"
  If FunLocalizaJanelasAtivas("FrmRelChEmitidos") <> -1 Then Unload FrmRelChEmitidos
  FrmRelChEmitidos.Show
End Sub

Private Sub MnuChequesCancelados_Click()
    TelaChequesCancelados.Show
    If FunLocalizaJanelasAtivas("TelaChequesCancelados") <> -1 Then
        TelaChequesCancelados.SetFocus
    End If
End Sub

Private Sub MnuClientesPessoaFisica_Click()
    If Not FunVerifica_Permissao("TelaFornecedores", "2") Then
        Exit Sub
    End If
    
    FornClie = "C"
    Pessoa = "F"
    TelaFornecedores.Show
    If FunLocalizaJanelasAtivas("TelaFornecedores") <> -1 Then
        TelaFornecedores.SetFocus
    End If
End Sub

Private Sub MnuClientesPessoaJuridica_Click()
    If Not FunVerifica_Permissao("TelaFornecedores", "2") Then
        Exit Sub
    End If
    
    FornClie = "C"
    Pessoa = "J"
    TelaFornecedores.Show
    If FunLocalizaJanelasAtivas("TelaFornecedores") <> -1 Then
        TelaFornecedores.SetFocus
    End If
End Sub

Private Sub MnuConciliacao_Click()
  If Not FunVerifica_Permissao("TelaConciliacao", "1") Then Exit Sub
  TelaConcBancaria.Show
  If FunLocalizaJanelasAtivas("TelaConcBancaria") <> -1 Then
      TelaConcBancaria.SetFocus
  End If
End Sub

Private Sub MnuConLog_Click()
  MdiPrincipal.MousePointer = vbHourglass
  FrmRelLog.Show
  MdiPrincipal.MousePointer = vbDefault
End Sub

'Private Sub MnuContaCliente_Click()
           
'  If Not FunVerifica_Permissao("FrmRelCCFornec", "1") Then Exit Sub
'  XFormulario = "RelCCClienteBComp"]

'  If FunLocalizaJanelasAtivas("FrmRelCCClienteComp") <> -1 Then Unload FrmRelCCClienteComp
'  FrmRelCCClienteComp.Show
'End Sub

Private Sub MnuContas_Click()
    If Not FunVerifica_Permissao("TelaPlanoContas", "1") Then
        Exit Sub
    End If
    
    MdiPrincipal.MousePointer = vbHourglass
    TelaPlanoContas.Show
    If FunLocalizaJanelasAtivas("TelaPlanoContas") <> -1 Then
        TelaPlanoContas.SetFocus
    End If
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuContasCorrente_Click()


   If Not FunVerifica_Permissao("TelaContaCorrente", "1") Then
        Exit Sub
    End If
   
    TelaContaCorrente.Show
    If FunLocalizaJanelasAtivas("TelaContaCorrente") <> -1 Then
        TelaContaCorrente.SetFocus
    End If
End Sub

Private Sub MnuControleImpressora_Click()
    ' Inicia caixa de diálogo de configuração de Impressora
    CdbImpressora.Action = 5
End Sub

Private Sub MnuControleSenhas_Click()
    
    If Not FunVerifica_Permissao("TelaOperador", "4") Then
        Exit Sub
    End If
    
    MdiPrincipal.MousePointer = vbHourglass
    TelaOperador.Show 1
    MdiPrincipal.MousePointer = vbDefault

End Sub

Private Sub MnuCotacoes_Click()
    If Not FunVerifica_Permissao("TelaCotacoes", "1") Then
        Exit Sub
    End If
    
    MdiPrincipal.MousePointer = vbHourglass
    XFormulario = "MdiPrincipal"
    TelaCotacoes.Show 1
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuCr_Click()
    If Not FunVerifica_Permissao("TelaPcr", "1") Then
        Exit Sub
    End If
    
    MdiPrincipal.MousePointer = vbHourglass
    TelaPCR.Show
    If FunLocalizaJanelasAtivas("TelaPCR") <> -1 Then
        TelaPCR.SetFocus
    End If
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuCreditoConta_Click()
    If Not FunVerifica_Permissao("TelaCheques", "1") Then
        Exit Sub
    End If
    TipoPagto = "CC"
    TelaCheques.Show
    If FunLocalizaJanelasAtivas("TelaCheques") <> -1 Then
        TelaCheques.SetFocus
    End If
End Sub

Private Sub MnuDebitoConta_Click()
    If Not FunVerifica_Permissao("TelaCheques", "1") Then
        Exit Sub
    End If
    TipoPagto = "DC"
    TelaCheques.Show
    If FunLocalizaJanelasAtivas("TelaCheques") <> -1 Then
        TelaCheques.SetFocus
    End If
End Sub

Private Sub MnuDemCCustoCompAnalitico_Click()
End Sub

Private Sub MnuDemCCustoCompAnaliticoPA_Click()
End Sub

Private Sub MnuDemCCustoCompSintetico_Click()
End Sub

Private Sub MnuDemCCustoCompSinteticoPA_Click()
End Sub

Private Sub MnuDemContaCompAnalitico_Click()
End Sub

Private Sub MnuDemContaCompAnaliticoPA_Click()
End Sub

Private Sub MnuDemContaCompSintetico_Click()
End Sub

Private Sub MnuDemContaCompSinteticoPA_Click()
End Sub

Private Sub MnuDemContrato_Click()
  FrmRelContratos.Show
End Sub

Private Sub MnuDemonstSaldoForn_Click()
  If Not FunVerifica_Permissao("FrmRelCCFornec", "1") Then Exit Sub
  XFormulario = "RelDemSaldo"
  If FunLocalizaJanelasAtivas("FrmRelCCFornec") <> -1 Then Unload FrmRelCCFornec
  FrmRelCCFornec.Show
End Sub

Private Sub MnuDescontosAcrescimos_Click()
    If Not FunVerifica_Permissao("TelaDescontosAcrescimos", "1") Then
        Exit Sub
    End If
    
    TelaDescontosAcrescimos.Show
    If FunLocalizaJanelasAtivas("TelaDescontosAcrescimos") <> -1 Then
        TelaDescontosAcrescimos.SetFocus
    End If
End Sub

Private Sub MnuDescontosFaturas_Click()
    TelaDescontos.Show
    If FunLocalizaJanelasAtivas("TelaDescontos") <> -1 Then
        TelaDescontos.SetFocus
    End If
End Sub

Private Sub MnuDuplicatas_Click()
  If Not FunVerifica_Permissao("TelaDuplicatas", "1") Then Exit Sub
  TelaDuplicatas.Show
  If FunLocalizaJanelasAtivas("TelaDuplicatas") <> -1 Then
    TelaDuplicatas.SetFocus
  End If
End Sub

Private Sub MnuemissaoDAM_Click()
  If Not FunVerifica_Permissao("FrmRelImpostos", "1") Then Exit Sub
  TipoRecolhi = "DAM"
  XFormulario = "RelDAM"
  FrmRelImpostos.Show
  If FunLocalizaJanelasAtivas("FrmRelImpostos") <> -1 Then FrmRelImpostos.SetFocus
End Sub

Private Sub MnuemissaoDARF_Click()
  If Not FunVerifica_Permissao("FrmRelImpostos", "1") Then Exit Sub
  TipoRecolhi = "DARF"
  XFormulario = "RelDARF"
  FrmRelImpostos.Show
  If FunLocalizaJanelasAtivas("FrmRelImpostos") <> -1 Then FrmRelImpostos.SetFocus
End Sub

Private Sub MnuemissaoINSS_Click()
  If Not FunVerifica_Permissao("FrmRelImpostos", "1") Then Exit Sub
  TipoRecolhi = "INSS"
  XFormulario = "RelINSS"
  FrmRelImpostos.Show
  If FunLocalizaJanelasAtivas("FrmRelImpostos") <> -1 Then FrmRelImpostos.SetFocus
End Sub

Private Sub MnuExpCDTF_Click()
    FrmExpDCTF.Show
    If FunLocalizaJanelasAtivas("FrmExpDCTF") <> -1 Then
        FrmExpDCTF.SetFocus
    End If
End Sub

Private Sub MnuExpContabilidade_Click()
    FrmExpContabilidade.Show
    If FunLocalizaJanelasAtivas("FrmExpContabilidade") <> -1 Then
        FrmExpContabilidade.SetFocus
    End If
End Sub

Private Sub MnuExpDIRF_Click()
  
    FrmExpDIRF.Show
    If FunLocalizaJanelasAtivas("FrmExpDIRF") <> -1 Then
        FrmExpDIRF.SetFocus
    End If
End Sub

Private Sub MnuFaturas_Click()
    If Not FunVerifica_Permissao("TelaFatura", "1") Then
        Exit Sub
    End If
    
    TelaFatura.Show
    If FunLocalizaJanelasAtivas("Telafatura") <> -1 Then
        TelaFatura.SetFocus
    End If
    
End Sub

Private Sub MnuFinalizar_Click()
    Unload Me
End Sub

Private Sub MnuFornPessoaFisica_Click()
    If Not FunVerifica_Permissao("TelaFornecedores", "1") Then
        Exit Sub
    End If
    
    FornClie = "F"
    Pessoa = "F"
    TelaFornecedores.Show
    If FunLocalizaJanelasAtivas("TelaFornecedores") <> -1 Then
        TelaFornecedores.SetFocus
    End If
End Sub

Private Sub MnuFornPessoaJuridica_Click()
    If Not FunVerifica_Permissao("TelaFornecedores", "1") Then
        Exit Sub
    End If
    
    FornClie = "F"
    Pessoa = "J"
    TelaFornecedores.Show
    If FunLocalizaJanelasAtivas("TelaFornecedores") <> -1 Then
        TelaFornecedores.SetFocus
    End If
    
End Sub

Private Sub MnuGerarProvisao_Click()
    FrmGerarProvisao.Show
End Sub

Private Sub MnuHistoricos_Click()
    If Not FunVerifica_Permissao("TelaHistoricos", "1") Then
        Exit Sub
    End If
    
    MdiPrincipal.MousePointer = vbHourglass
    TelaHistoricos.Show
    If FunLocalizaJanelasAtivas("TelaHistoricos") <> -1 Then
        TelaHistoricos.SetFocus
    End If
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub mnuimportacao_Click()
    MdiPrincipal.MousePointer = vbHourglass
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuImpContaPagar_Click()

    If Not FunVerifica_Permissao("TelaNotasFiscais", "1") Then
        Exit Sub
    End If
    
    Dim ImportaArquivo As Boolean
    Dim iArq As Integer
    
    Set Formulario = Me

    dlgImportaContaPagar.CancelError = False
    dlgImportaContaPagar.FileName = dlgImportaContaPagar.Filter
    'dlgImportaContaPagar.Filter = "Arquivo de Excel (*.xls)|*.xls|Arquivo de Excel (*.xlsx)|*.xlsx"
    dlgImportaContaPagar.ShowOpen

    If dlgImportaContaPagar.FileName = "" Then
        Exit Sub
    Else
        XGT_LOCALARQ = dlgImportaContaPagar.FileName
        XGT_ARQUIVO = dlgImportaContaPagar.FileTitle
    End If
    
    FrmMostrarImpContasPagar.Show

End Sub


Private Sub MnuImpContaReceber_Click()
  
    If Not FunVerifica_Permissao("TelaNotasFiscais", "1") Then
        Exit Sub
    End If
    
    Dim ImportaArquivo As Boolean
    Dim iArq As Integer
    
    Set Formulario = Me

    dlgImportaContaReceber.CancelError = False
    dlgImportaContaReceber.FileName = dlgImportaContaReceber.Filter
    dlgImportaContaReceber.ShowOpen

    If dlgImportaContaReceber.FileName = "" Then
        Exit Sub
    Else
        XGT_LOCALARQ = dlgImportaContaReceber.FileName
        XGT_ARQUIVO = dlgImportaContaReceber.FileTitle
    End If
    
    FrmMostrarImpContasReceber.Show

End Sub

Private Sub MnuImpFolha_Click()
    FrmImportaFolha.Show
    XGT_TIPOEXPFOLHA = "Geral"
    If FunLocalizaJanelasAtivas("FrmImportaFolha") <> -1 Then
        FrmImportaFolha.SetFocus
    End If
End Sub

Private Sub MnuImpFolhaCR_Click()
    FrmImportaFolha.Show
    XGT_TIPOEXPFOLHA = "CR"
    If FunLocalizaJanelasAtivas("FrmImportaFolha") <> -1 Then
        FrmImportaFolha.SetFocus
    End If
End Sub

Private Sub MnuImporta_Click()
    FrmImporta.Show
End Sub

Private Sub MnuImpostos_Click()
    If Not FunVerifica_Permissao("TelaImpostos", "1") Then
        Exit Sub
    End If
    
    TelaImpostos.Show
    If FunLocalizaJanelasAtivas("TelaImpostos") <> -1 Then
        TelaImpostos.SetFocus
    End If
End Sub

Private Sub MnuImpProvisaoCR_Click()
    FrmImportaFolha.Show
    XGT_TIPOEXPFOLHA = "PROVISAO"
    If FunLocalizaJanelasAtivas("FrmImportaFolha") <> -1 Then
        FrmImportaFolha.SetFocus
    End If
End Sub

Private Sub MnuIndexadores_Click()
    If Not FunVerifica_Permissao("TelaMoedas", "1") Then
        Exit Sub
    End If
    
    TelaMoedas.Show
    If FunLocalizaJanelasAtivas("TelaMoedas") <> -1 Then
        TelaMoedas.SetFocus
    End If
End Sub

Private Sub MnuIndicadorContasPagRec_Click()
    ' Henrique Lima -- 20/03/2008
    MdiPrincipal.MousePointer = vbHourglass
    
    If Not FunVerifica_Permissao("FrmRelIndicadorContasAtraso", "1") Then Exit Sub
   
    XFormulario = "FrmRelIndicadorContasAtraso"
    
    FrmRelIndicadorContasAtraso.Show

    If FunLocalizaJanelasAtivas("FrmRelIndicadorContasAtraso") <> -1 Then
        FrmRelIndicadorContasAtraso.SetFocus
    End If
   
    MdiPrincipal.MousePointer = vbDefault
    ' Henrique Lima -- 20/03/2008
End Sub

Private Sub MnuManAssCrsCC_Click()
    If Not FunVerifica_Permissao("FrmAssociaCRxCC", "1") Then
        Exit Sub
    End If
    
    FrmAssociaCRxCC.Show
    If FunLocalizaJanelasAtivas("FrmAssociaCRxCC") <> -1 Then
        FrmAssociaCRxCC.SetFocus
    End If

End Sub

Private Sub MnuManIdentificadores_Click()
    MdiPrincipal.MousePointer = vbHourglass
    TelaIdentificadores.Show
    
    If FunLocalizaJanelasAtivas("TelaIdentificadores") <> -1 Then
        TelaIdentificadores.SetFocus
    End If
    
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuMovimentoContasPagar_Click()
    If Not FunVerifica_Permissao("TelaNotasFiscais", "2") Then
        Exit Sub
    End If
    
    EntSaida = "S"
    TelaNotasFiscais.Show
    If FunLocalizaJanelasAtivas("TelaNotasFiscais") <> -1 Then
        TelaNotasFiscais.SetFocus
    End If
End Sub

Private Sub MnuMovimentoContasReceber_Click()
    If Not FunVerifica_Permissao("TelaNotasFiscais", "1") Then
        Exit Sub
    End If
    
    EntSaida = "E"
    TelaNotasFiscais.Show
    If FunLocalizaJanelasAtivas("TelaNotasFiscais") <> -1 Then
        TelaNotasFiscais.SetFocus
    End If
End Sub

Private Sub MnuMovimentPrestacao_Click()
  If Not FunVerifica_Permissao("FrmPrestacaoContas", "1") Then Exit Sub
  MdiPrincipal.MousePointer = vbHourglass
  FrmPrestacaoContas.Show 1
  MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuMovimentTransfCusto_Click()
    MdiPrincipal.MousePointer = vbHourglass
    XFormulario = "FrmTransfCusto"
    FrmTransfCusto.Show 1
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuMovimentTransferencia_Click()
    If Not FunVerifica_Permissao("FrmTransfBancaria", "1") Then
        Exit Sub
    End If
    
    MdiPrincipal.MousePointer = vbHourglass
    XFormulario = "FrmTransfBancaria"
    FrmTransfBancaria.Show 1
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuMovPagBradesco_Click()
Shell App.path + "\ExpBradesco\ExpBradesco.exe" + Str(PCodEmpresa) + "," + Trim(Str(func_cd_operador)), vbNormalFocus
End Sub

Private Sub MnuMovPagBrasil_Click()
    Shell App.path + "\ExpBrasil\ExpBrasil.exe" + Str(PCodEmpresa) + "," + Trim(Str(func_cd_operador)), vbNormalFocus
End Sub

Private Sub MnuMovPagItau_Click()
    Shell App.path + "\ExpItau\ExpItau.exe" + Str(PCodEmpresa) + "," + Trim(Str(func_cd_operador)), vbNormalFocus
End Sub

Private Sub MnuMovPagReal_Click()
  Shell App.path + "\ExpReal\ExpReal.exe" + Str(PCodEmpresa) + "," + Trim(Str(func_cd_operador)), vbNormalFocus
End Sub

Private Sub MnuMovPagSantander_Click()
  If Not FunVerifica_Permissao("ExportacaoSantander", "2") Then
       Exit Sub
  End If
  
  Shell App.path + "\ExpSantander\ExpSantander.exe" + Str(PCodEmpresa) + "," + Trim(Str(func_cd_operador)), vbNormalFocus
End Sub

Private Sub MnuMovPagUnibanco_Click()
    Shell App.path + "\ExpUnibanco\ExpUnibanco.exe" + Str(PCodEmpresa) + "," + Trim(Str(func_cd_operador)), vbNormalFocus
End Sub

Private Sub MnuNotasFiscais_Click()
  If Not FunVerifica_Permissao("FrmRelFatura", "1") Then Exit Sub
  XFormulario = "RelFatura"
  If FunLocalizaJanelasAtivas("FrmRelFatura") <> -1 Then Unload FrmRelFatura
  FrmRelFatura.Show
End Sub

Private Sub MnuPadEmpresa_Click()
    MdiPrincipal.MousePointer = vbHourglass
    If pTipoCopia = "Mono" Then
        XInserir = "A"
        FrmPadraoEmpresa.Show
    Else
        TelaEmpresas.Show
    End If
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuPagamento_Click()

End Sub

Private Sub MnuPagamentosBordero1_Click()
    If Not FunVerifica_Permissao("TelaCheques", "1") Then
        Exit Sub
    End If
    
    TipoPagto = "B1"
    TelaCheques.Show
    If FunLocalizaJanelasAtivas("TelaCheques") <> -1 Then
        TelaCheques.SetFocus
    End If
End Sub

Private Sub MnuPagamentosBordero2_Click()
    If Not FunVerifica_Permissao("TelaCheques", "1") Then
        Exit Sub
    End If
    TipoPagto = "B2"
    TelaCheques.Show
    If FunLocalizaJanelasAtivas("TelaCheques") <> -1 Then
        TelaCheques.SetFocus
    End If
End Sub

Private Sub MnuPagamentosBordero3_Click()
    If Not FunVerifica_Permissao("TelaCheques", "1") Then
        Exit Sub
    End If
    TipoPagto = "B3"
    TelaCheques.Show
    If FunLocalizaJanelasAtivas("TelaCheques") <> -1 Then
        TelaCheques.SetFocus
    End If
End Sub

Private Sub MnuPagamentosCheques_Click()
  If Not FunVerifica_Permissao("TelaCheques", "1") Then Exit Sub
  TipoPagto = "Ch"
  TelaCheques.Show
End Sub

Private Sub MnuPagamentosVersoCheque_Click()
    If Not FunVerifica_Permissao("TelaCheques", "1") Then
        Exit Sub
    End If
    MdiPrincipal.MousePointer = vbHourglass
    TelaVersoCheque.Show 1
    MdiPrincipal.MousePointer = vbDefault
End Sub


Private Sub MnuQualificacoes_Click()
FrmRelQualificacoes.Show
End Sub

Private Sub MnuRecolhimentoInss_Click()
    If Not FunVerifica_Permissao("TelaRecolhimentos", "3") Then
        Exit Sub
    End If
       
    TipoRecolhi = "3"
    TelaRecolhimentos.Show
    If FunLocalizaJanelasAtivas("TelaRecolhimentos") <> -1 Then
        TelaRecolhimentos.SetFocus
    End If
End Sub

Private Sub MnuRecolhimentoIrrf_Click()
    If Not FunVerifica_Permissao("TelaRecolhimentos", "1") Then
        Exit Sub
    End If
    
    TipoRecolhi = "2"
    TelaRecolhimentos.Show
    If FunLocalizaJanelasAtivas("TelaRecolhimentos") <> -1 Then
        TelaRecolhimentos.SetFocus
    End If
End Sub

Private Sub MnuRecolhimentoIss_Click()
    If Not FunVerifica_Permissao("TelaRecolhimentos", "2") Then
        Exit Sub
    End If
    TipoRecolhi = "1"
    TelaRecolhimentos.Show
    If FunLocalizaJanelasAtivas("TelaRecolhimentos") <> -1 Then
        TelaRecolhimentos.SetFocus
    End If
End Sub

Private Sub MnuRecolhimentoOutros_Click()
    If Not FunVerifica_Permissao("TelaRecolhimentos", "1") Then
        Exit Sub
    End If
    
    TipoRecolhi = "4"
    TelaRecolhimentos.Show
    If FunLocalizaJanelasAtivas("TelaRecolhimentos") <> -1 Then
        TelaRecolhimentos.SetFocus
    End If
End Sub

Private Sub MnuRecolhimentoCSRF_Click()
    If Not FunVerifica_Permissao("TelaRecolhimentos", "1") Then
        Exit Sub
    End If
    
    TipoRecolhi = "8"
    TelaRecolhimentos.Show
    If FunLocalizaJanelasAtivas("TelaRecolhimentos") <> -1 Then
        TelaRecolhimentos.SetFocus
    End If
End Sub

Private Sub MnuRelAcomp_Click()
  FrmRelAcomp.Show
End Sub

Private Sub MnuRelAcompBruto_Click()
    If FunLocalizaJanelasAtivas("FrmRelTaxaAdministrativaBruto") <> -1 Then Unload FrmRelBancario
        FrmRelTaxaAdministrativaBruto.Show
End Sub

Private Sub MnuRelAcompLiquido_Click()
 If FunLocalizaJanelasAtivas("FrmRelTaxaAdministrativa") <> -1 Then Unload FrmRelBancario
    FrmRelTaxaAdministrativa.Show
End Sub

Private Sub MnuRelCartaTransferencia_Click()
    FrmRelCartaTransferencia.Show
End Sub

Private Sub MnuRelConsFluxoCaixaAgrupado_Click()
    If Not FunVerifica_Permissao("FrmRelFluxoCaixa", "1") Then Exit Sub
    XFormulario = "RelFluxoCaixaAgrupado"
    If FunLocalizaJanelasAtivas("FrmRelFluxoCaixaAgrupado") <> -1 Then Unload FrmRelFluxoCaixaAgrupado
    FrmRelFluxoCaixaAgrupado.Show
End Sub

Private Sub MnuRelConsFluxoCaixaBanco_Click()
    If Not FunVerifica_Permissao("FrmRelFluxoCaixa", "2") Then
        Exit Sub
    End If
    
    XFormulario = "RelFluxoCaixaBanco"
    FrmRelFluxoCaixa.Show
    If FunLocalizaJanelasAtivas("FrmRelFluxoCaixa") <> -1 Then
        FrmRelFluxoCaixa.SetFocus
    End If
End Sub

Private Sub MnuRelConsFluxoCaixaSintetico_Click()
    If Not FunVerifica_Permissao("FrmRelFluxoCaixa", "3") Then
        Exit Sub
    End If
    
    XFormulario = "RelFluxoCaixaSintetico"
    FrmRelFluxoCaixa.Show
    If FunLocalizaJanelasAtivas("FrmRelFluxoCaixa") <> -1 Then
        FrmRelFluxoCaixa.SetFocus
    End If
End Sub

Private Sub MnuRelDemCustosBruto_Click()
    FrmRelDemCustosBruto.Show
End Sub

Private Sub MnuRelDemCustosLiquido_Click()
     FrmRelDemCustos.Show
End Sub

Private Sub MnuRelFluxoCaixaGeral_Click()
  If Not FunVerifica_Permissao("FrmRelFluxoCaixa", "1") Then Exit Sub
  XFormulario = "RelFluxoCaixaGeral"
  If FunLocalizaJanelasAtivas("FrmRelFluxoCaixa") <> -1 Then Unload FrmRelFluxoCaixa
  FrmRelFluxoCaixa.Show
End Sub

Private Sub MnuRelImpAnexo_Click()
  FrmRelAnexoGuia.Show
  If FunLocalizaJanelasAtivas("FrmRelAnexoGuia") <> -1 Then FrmRelAnexoGuia.SetFocus
End Sub

Private Sub MnuRelInformeRendimento_Click()
  XFormulario = "RelInformeRendimento"
  If FunLocalizaJanelasAtivas("FrmRelInformeRendimento") <> -1 Then Unload FrmRelInformeRendimento
  FrmRelInformeRendimento.Show
  
End Sub

Private Sub MnuRelLancamentosDiarios_Click()
    XFormulario = "FrmRelLancDiarios"
    If FunLocalizaJanelasAtivas("FrmRelLancDiarios") <> -1 Then Unload FrmRelPosicaoFinanceira
    FrmRelLancDiarios.Show
End Sub

Private Sub MnuRelPagtoAnalitico_Click()
    If Not FunVerifica_Permissao("FrmRelPagtoRealizar", "1") Then Exit Sub
    XFormulario = "RelPagtoAnalitico"
    If FunLocalizaJanelasAtivas("FrmRelPagtoRealizar") <> -1 Then Unload FrmRelPagtoRealizar
    FrmRelPagtoRealizar.Show
End Sub

Private Sub MnuRelPagtoAnaliticoCompet_Click()
    If Not FunVerifica_Permissao("FrmRelPagtoRealizar", "1") Then Exit Sub
    XFormulario = "FrmRelPosicaoFinanceira"
    If FunLocalizaJanelasAtivas("FrmRelPosicaoFinanceira") <> -1 Then Unload FrmRelPosicaoFinanceira
    FrmRelPosicaoFinanceira.Show
End Sub

Private Sub MnuRelPagtoAutonomo_Click()
    If Not FunVerifica_Permissao("FrmRelPagtoAutonomo", "1") Then Exit Sub
        XFormulario = "FrmRelPagtoAutonomo"

    If FunLocalizaJanelasAtivas("FrmRelPagtoAutonomo") <> -1 Then Unload FrmRelPagtoAutonomo
        FrmRelPagtoAutonomo.Show
End Sub

Private Sub MnuRelPagtoBaseCompetencia_Click()
    If Not FunVerifica_Permissao("FrmRelPagtoBaseCompetencia", "1") Then Exit Sub
        XFormulario = "FrmRelPagtoBaseCompetencia"
    If FunLocalizaJanelasAtivas("FrmRelPagtoBaseCompetencia") <> -1 Then Unload FrmRelPagtoBaseCompetencia
        FrmRelPagtoBaseCompetencia.Show
End Sub

Private Sub MnuRelPagtoSintético_Click()
    If Not FunVerifica_Permissao("FrmRelPagtoRealizar", "1") Then Exit Sub
    XFormulario = "RelPagtoSintetico"
    If FunLocalizaJanelasAtivas("FrmRelPagtoRealizar") <> -1 Then Unload FrmRelPagtoRealizar
    FrmRelPagtoRealizar.Show
End Sub

Private Sub MnuRelRazaoBanc_Click()
  If Not FunVerifica_Permissao("FrmRelBancario", "2") Then Exit Sub
  XFormulario = "RelRazaoBancario"
  If FunLocalizaJanelasAtivas("FrmRelBancario") <> -1 Then Unload FrmRelBancario
  FrmRelBancario.Show
End Sub

Private Sub MnuRelRecebAnalitico_Click()
  If Not FunVerifica_Permissao("FrmRelPagtoRealizar", "3") Then Exit Sub
  XFormulario = "RelRecebAnalitico"
  If FunLocalizaJanelasAtivas("FrmRelPagtoRealizar") <> -1 Then Unload FrmRelPagtoRealizar
  FrmRelPagtoRealizar.Show
End Sub

Private Sub MnuRelRecebAnaliticoCompet_Click()
If Not FunVerifica_Permissao("FrmRelPagtoRealizar", "3") Then Exit Sub
  XFormulario = "FrmRelPosicaoFinanceiraRec"
  If FunLocalizaJanelasAtivas("FrmRelPosicaoFinanceira") <> -1 Then Unload FrmRelPosicaoFinanceira
  FrmRelPosicaoFinanceira.Show
End Sub

Private Sub MnuRelRecebSintetico_Click()
  If Not FunVerifica_Permissao("FrmRelPagtoRealizar", "3") Then Exit Sub
  XFormulario = "RelRecebSintetico"
  If FunLocalizaJanelasAtivas("FrmRelPagtoRealizar") <> -1 Then Unload FrmRelPagtoRealizar
  FrmRelPagtoRealizar.Show
End Sub

Private Sub MnuRelResumoBanc_Click()
  If Not FunVerifica_Permissao("FrmRelBancario", "2") Then Exit Sub
  XFormulario = "RelResumoBancario"
  If FunLocalizaJanelasAtivas("FrmRelBancario") <> -1 Then Unload FrmRelBancario
  FrmRelBancario.Show
End Sub

Private Sub MnuRelRetencoes_Click()
    XFormulario = "FrmRelRetencoes"
    FrmRelRetencoes.Show
    If FunLocalizaJanelasAtivas("FrmRelRetencoes") <> -1 Then
        FrmRelRetencoes.SetFocus
    End If
End Sub

Private Sub MnuRelSaldoBanc_Click()
    If Not FunVerifica_Permissao("FrmRelBancario", "1") Then Exit Sub
    XFormulario = "RelSaldoBancario"
    If FunLocalizaJanelasAtivas("FrmRelBancario") <> -1 Then Unload FrmRelBancario
    FrmRelBancario.Show
End Sub

Private Sub MnuRelTransfBancaria_Click()
    If Not FunVerifica_Permissao("FrmRelPagtoRealizar", "1") Then Exit Sub
    XFormulario = "RelTransfBancaria"
    If FunLocalizaJanelasAtivas("FrmRelTransfBancaria") <> -1 Then Unload FrmRelTransfBancaria
    FrmRelTransfBancaria.Show
End Sub

Private Sub MnuResumoCCForn_Click()
  If Not FunVerifica_Permissao("FrmRelCCFornec", "1") Then Exit Sub
  XFormulario = "RelResumoCCForn"
  If FunLocalizaJanelasAtivas("FrmRelCCFornec") <> -1 Then Unload FrmRelCCFornec
  FrmRelCCFornec.Show
End Sub

Private Sub MnuSaldoAdiantamentoFornec_Click()
    If Not FunVerifica_Permissao("FrmRelCCFornecSaldo", "1") Then Exit Sub
    FrmRelCCFornecSaldo.Show
End Sub

Private Sub MnuTipoDocumentos_Click()
    If Not FunVerifica_Permissao("TelaTipoDocumento", "1") Then
        Exit Sub
    End If
    
    TelaTipoDocumento.Show
    If FunLocalizaJanelasAtivas("TelaTipoDocumento") <> -1 Then
        TelaTipoDocumento.SetFocus
    End If
End Sub

Private Sub MnuVinculacaoCrsPlanoContas_Click()

End Sub
