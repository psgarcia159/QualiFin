VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmExpDIRF 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Exportação da DIRF"
   ClientHeight    =   7455
   ClientLeft      =   2550
   ClientTop       =   3450
   ClientWidth     =   6615
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmExpDIRF.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7455
   ScaleWidth      =   6615
   StartUpPosition =   2  'CenterScreen
   Begin Threed.SSPanel SSPanel3 
      Height          =   6915
      Left            =   120
      TabIndex        =   10
      Top             =   120
      Width           =   6300
      _Version        =   65536
      _ExtentX        =   11112
      _ExtentY        =   12197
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
      Begin VB.CheckBox chbDeclaranteDepositario 
         Caption         =   "Declarante é depositário de crédito decorrente de decisão judicial?"
         Height          =   255
         Left            =   240
         TabIndex        =   36
         Top             =   5040
         Width           =   5775
      End
      Begin VB.CheckBox chbSituacaoEspecial 
         Caption         =   "Declaração de situação especial?"
         Height          =   375
         Left            =   240
         TabIndex        =   35
         Top             =   4560
         Width           =   2655
      End
      Begin VB.Frame fraIndicadorPlanoPrivado 
         Caption         =   "Indicador de plano privado de assistência à saúde - coletivo empresarial"
         Height          =   1095
         Left            =   240
         TabIndex        =   31
         Top             =   5640
         Width           =   5835
         Begin VB.OptionButton optNaoExistePagamento 
            Caption         =   "Não existe pagamento de valor pelo titular/dependente do plano de saúde"
            Height          =   255
            Left            =   120
            TabIndex        =   33
            Top             =   720
            Value           =   -1  'True
            Width           =   5655
         End
         Begin VB.OptionButton optExistePagamento 
            Caption         =   "Existe pagamento de valor pelo titular/dependente do plano de saúde."
            Height          =   195
            Left            =   120
            TabIndex        =   32
            Top             =   360
            Width           =   5535
         End
      End
      Begin VB.ComboBox cboNaturezaDeclarante 
         Height          =   315
         ItemData        =   "FrmExpDIRF.frx":2AFA
         Left            =   1200
         List            =   "FrmExpDIRF.frx":2B10
         Style           =   2  'Dropdown List
         TabIndex        =   30
         Top             =   4080
         Width           =   4695
      End
      Begin Threed.SSPanel SSPanel2 
         Height          =   975
         Left            =   3000
         TabIndex        =   20
         Top             =   120
         Width           =   3105
         _Version        =   65536
         _ExtentX        =   5477
         _ExtentY        =   1720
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
         Begin VB.TextBox txtRecibo 
            Enabled         =   0   'False
            Height          =   285
            Left            =   960
            MaxLength       =   12
            TabIndex        =   28
            Top             =   480
            Width           =   1815
         End
         Begin VB.OptionButton OptRetificadora 
            Caption         =   "Retificadora"
            Height          =   255
            Left            =   1440
            TabIndex        =   22
            Top             =   120
            Width           =   1215
         End
         Begin VB.OptionButton OptOriginal 
            Caption         =   "Original"
            Height          =   255
            Left            =   120
            TabIndex        =   21
            Top             =   120
            Value           =   -1  'True
            Width           =   975
         End
         Begin VB.Label lblRecibo 
            Caption         =   "Recibo:"
            Height          =   255
            Left            =   160
            TabIndex        =   27
            Top             =   540
            Width           =   615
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
         Height          =   2655
         Left            =   240
         TabIndex        =   13
         Top             =   1200
         Width           =   5835
         Begin VB.Frame Frame1 
            Height          =   615
            Left            =   120
            TabIndex        =   24
            Top             =   1920
            Width           =   5535
            Begin VB.OptionButton OptNaoOstensivo 
               Caption         =   "Sócio  Não Ostensivo"
               Height          =   375
               Left            =   3000
               TabIndex        =   26
               Top             =   120
               Value           =   -1  'True
               Width           =   1935
            End
            Begin VB.OptionButton OptOstensivo 
               Caption         =   "Sócio Ostensivo"
               Height          =   375
               Left            =   360
               TabIndex        =   25
               Top             =   120
               Width           =   1935
            End
         End
         Begin VB.TextBox TxtEmail 
            Height          =   330
            Left            =   855
            MaxLength       =   50
            TabIndex        =   7
            Top             =   1485
            Width           =   4890
         End
         Begin VB.TextBox TxtRamal 
            Height          =   330
            Left            =   3210
            MaxLength       =   6
            TabIndex        =   5
            Top             =   1080
            Width           =   690
         End
         Begin VB.TextBox TxtFax 
            Height          =   330
            Left            =   4425
            MaxLength       =   9
            TabIndex        =   6
            Top             =   1080
            Width           =   1275
         End
         Begin VB.TextBox TxtTelefone 
            Height          =   330
            Left            =   1350
            MaxLength       =   9
            TabIndex        =   4
            Top             =   1080
            Width           =   1155
         End
         Begin VB.TextBox TxtDDD 
            Height          =   330
            Left            =   855
            MaxLength       =   2
            TabIndex        =   3
            Text            =   "71"
            Top             =   1080
            Width           =   345
         End
         Begin VB.TextBox TxtNome 
            Height          =   330
            Left            =   855
            MaxLength       =   60
            TabIndex        =   2
            Top             =   675
            Width           =   4845
         End
         Begin VB.TextBox TxtCPF 
            Height          =   330
            Left            =   855
            MaxLength       =   11
            TabIndex        =   1
            Top             =   270
            Width           =   2085
         End
         Begin VB.Label Label1 
            Height          =   285
            Left            =   120
            TabIndex        =   23
            Top             =   2040
            Width           =   645
         End
         Begin VB.Label LblEmail 
            Caption         =   "Email:"
            Height          =   285
            Left            =   135
            TabIndex        =   19
            Top             =   1530
            Width           =   645
         End
         Begin VB.Label LblRamal 
            Caption         =   "Ramal:"
            Height          =   285
            Left            =   2670
            TabIndex        =   18
            Top             =   1125
            Width           =   645
         End
         Begin VB.Label LblFax 
            Caption         =   "Fax:"
            Height          =   285
            Left            =   4065
            TabIndex        =   17
            Top             =   1125
            Width           =   375
         End
         Begin VB.Label LblTelefone 
            Caption         =   "Telefone:"
            Height          =   285
            Left            =   135
            TabIndex        =   16
            Top             =   1140
            Width           =   780
         End
         Begin VB.Label LblNome 
            Caption         =   "Nome:"
            Height          =   285
            Left            =   135
            TabIndex        =   15
            Top             =   705
            Width           =   555
         End
         Begin VB.Label LblCPF 
            Caption         =   "CPF:"
            Height          =   285
            Left            =   135
            TabIndex        =   14
            Top             =   315
            Width           =   645
         End
      End
      Begin Threed.SSPanel SSPanel1 
         Height          =   495
         Left            =   240
         TabIndex        =   11
         Top             =   120
         Width           =   2700
         _Version        =   65536
         _ExtentX        =   4762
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
         BevelOuter      =   1
         Begin MSComCtl2.DTPicker dtpInicio 
            Height          =   315
            Left            =   1620
            TabIndex        =   0
            Top             =   90
            Width           =   840
            _ExtentX        =   1482
            _ExtentY        =   556
            _Version        =   393216
            CustomFormat    =   "yyyy"
            Format          =   85065731
            CurrentDate     =   38393.4142476852
         End
         Begin VB.Label LblAno 
            Alignment       =   2  'Center
            Caption         =   "Ano-Calendário:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000080&
            Height          =   255
            Left            =   135
            TabIndex        =   12
            Top             =   135
            Width           =   1500
         End
      End
      Begin MSComCtl2.DTPicker dtpSituacaoEspecial 
         Height          =   315
         Left            =   3000
         TabIndex        =   34
         Top             =   4560
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         _Version        =   393216
         Enabled         =   0   'False
         DateIsNull      =   -1  'True
         Format          =   85065729
         CurrentDate     =   37460
      End
      Begin VB.Label lblNaturezaDeclarante 
         Caption         =   "Natureza Declarante:"
         Height          =   495
         Left            =   240
         TabIndex        =   29
         Top             =   3960
         Width           =   855
      End
   End
   Begin VB.CommandButton CmdExportar 
      Caption         =   "&Exportar"
      Height          =   345
      Left            =   4200
      TabIndex        =   8
      Top             =   7080
      Width           =   1020
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   345
      Left            =   5400
      TabIndex        =   9
      Top             =   7080
      Width           =   1020
   End
   Begin MSComDlg.CommonDialog DlgSalvar 
      Left            =   600
      Top             =   4560
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "FrmExpDIRF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim XBanco As String
Dim XAgencia As String, XConta As String


Private Sub ChkSocio_Click()
    OptOstensivo.Enabled = True
    OptNaoOstensivo.Enabled = True
End Sub


Private Sub chbSituacaoEspecial_Click()
    If chbSituacaoEspecial.Value = 1 Then
        dtpSituacaoEspecial.Enabled = True
    Else
        dtpSituacaoEspecial.Enabled = False
    End If
End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub


Private Sub CmdExportar_Click()
    Dim XLO_RSDIRF As ADODB.Recordset
    Dim XLT_ARQUIVO As String
    Dim XLT_TEXTO As String
    Dim XLT_SQL As String
    Dim XLT_CGCCPF As String
    Dim XLT_CODATIVIDADE As String
    Dim XLT_CPFRESPONSAVEL As String
    Dim XLB_CGCCPFVALIDO As Boolean
    Dim XLT_TIPOSOCIO As String
    Dim XLT_TIPODECLARACAO As String ' O - Original R - Retificadora
    Dim XLT_RAZAOSOCIAL As String 'Razão Social do Beneficiário 20/01/10
    
    
    If TxtCPF.Text = "" Or Len(TxtCPF.Text) < 11 Then
        MsgBox "O CPF é obrigatório e deve possuir 11 dígitos!", vbCritical, "ATENçÃO"
        Exit Sub
    End If
    
    If ((TxtDDD.Text = "" Or Len(TxtDDD.Text) < 2) Or (TxtTelefone.Text = "" Or Len(TxtTelefone.Text) < 8)) Then
        MsgBox "O DDD e o Telefone são obrigatórios!", vbCritical, "ATENçÃO"
        Exit Sub
    End If
    
    If cboNaturezaDeclarante.Text = "" Then
        MsgBox "A Natureza do Declarante é obrigatória!", vbCritical, "ATENçÃO"
        Exit Sub
    End If
  
    'Obter o CPF do responsável pela empresa
    On Error Resume Next '09/02/10
    SubQOpenRecordset XLO_RSDIRF, "SELECT empr_tx_CpfResponsavel FROM Empresas WHERE empr_cd_empresa = " & PCodEmpresa & "", Estatico
    XLT_CPFRESPONSAVEL = Trim(Replace(Replace(XLO_RSDIRF!empr_tx_CpfResponsavel, ".", ""), "-", ""))
    
    XLO_RSDIRF.Close
  
    If XLT_CPFRESPONSAVEL = "" Then '09/02/10
        XLT_CPFRESPONSAVEL = Space(11)
    End If
    
    DlgSalvar.FileName = "DIRF" & Format(DateTime.Month(dtpInicio.Value), "0#") & DateTime.Year(dtpInicio.Value) & ".txt"
    DlgSalvar.DialogTitle = "Arquivo de Exportação da DIRF"
    DlgSalvar.DefaultExt = "txt"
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
     
    '****EXECUTANDO A STORED PROCEDURE******
    Dim XLO_COMANDO As New ADODB.Command        'Comando para stored procedure
  
    With XLO_COMANDO
      .CommandTimeout = 0
      .CommandText = "sp_FINDirf"
      .CommandType = adCmdStoredProc
      Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
      'Cria automaticamente todos os parâmetros dentro do objeto Comando
      .Parameters.Refresh
    End With
  
    'Filtro da data
    XLO_COMANDO.Parameters(1).Value = "01/01/" & Str(Year(dtpInicio.Value))
    XLO_COMANDO.Parameters(2).Value = "12/31/" & Str(Year(dtpInicio.Value))
      
    'Codigo da empresa
    XLO_COMANDO.Parameters(3).Value = PCodEmpresa
 
    'Abre o recordset
    Set XLO_RSDIRF = XLO_COMANDO.Execute
    If XLO_RSDIRF.EOF Then
        MsgBox "Não existem lançamentos para o período escolhido", vbInformation, _
        "Relatório sem dados"
        Close #1 ' linha de código inserida em 09/01/09 - Patrícia
        
        Exit Sub
    End If
    '***************************************
    
    '3.1  Registro de identificação da declaração (identificador Dirf) (2024)
    '24.1 Registro de informação da declaração (identificador Dirf) - INICIO
    Dim XLT_RECIBOORIGINAL As String
    If OptOriginal.Value = True Then
        XLT_TIPODECLARACAO = "N"    ' Declaração Original
        XLT_RECIBOORIGINAL = ""
    Else
        XLT_TIPODECLARACAO = "S"    'Declaração Retificadora
        XLT_RECIBOORIGINAL = Format(txtRecibo.Text, "000000000000")
    End If
    
    '"Q84FV63" & "|" Layout 2018
    '"T17BS45" & "|" Layout 2019
    '"AT65HD8" & "|" Layout 2020
    '"B3VH8RQ" & "|" Layout 2024
    '"R6GP3ZA" & "|" Layout 2025
    
    XLT_TEXTO = _
        "Dirf" & "|" & _
        Trim(Year(dtpInicio) + 1) & "|" & _
        Trim(Year(dtpInicio.Value)) & "|" & _
        XLT_TIPODECLARACAO & "|" & _
        XLT_RECIBOORIGINAL & "|" & _
        "R6GP3ZA" & "|"
        
    Print #1, funTiraAcentoDirf(XLT_TEXTO, True)
    '24.1 Registro de informação da declaração (identificador Dirf) - FIM
    
    '3.2  Registro do Responsável pelo preenchimento da declaração (identificador RESPO) (2024)
    '24.2 Registro do Responsável pelo preenchimento (identificador RESPO) - INICIO
    'Format(Left(TxtTelefone.Text, 9), "000000000") & "|"
    XLT_TEXTO = _
        "RESPO" & "|" & _
        Format(Left(TxtCPF.Text, 11), "00000000000") & "|" & _
        Left(TxtNome.Text, 60) & "|" & _
        Format(Left(TxtDDD.Text, 2), "00") & "|" & _
        TxtTelefone.Text & "|" & _
        TxtRamal.Text & "|" & _
        Format(Left(TxtFax.Text, 9), "000000000") & "|" & _
        Left(TxtEmail.Text, 50) & "|"

    Print #1, funTiraAcentoDirf(XLT_TEXTO, True)
    '24.2 Registro do Responsável pelo preenchimento (identificador RESPO) - FIM
    
    '3.4  Registro de identificação do declarante pessoa jurídica (identificador DECPJ) (2024)
    '24.4 Registro de informação do declarante pessoa jurídica (identificador DECPJ) - INICIO
    If OptOstensivo.Value Then XLT_TIPOSOCIO = "S" Else XLT_TIPOSOCIO = "N"
    
    Dim XLT_DECLARANTEDEPOSITARIO As String
    Dim XLT_INDICADORPLANOPRIVADO As String
    Dim XLT_SITUACAOESPECIAL As String
    Dim XLT_DATASITUACAOESPECIAL As String
    
    If chbDeclaranteDepositario.Value = 1 Then XLT_DECLARANTEDEPOSITARIO = "S" Else XLT_DECLARANTEDEPOSITARIO = "N"
    If optExistePagamento.Value = 1 Then XLT_INDICADORPLANOPRIVADO = "S" Else XLT_INDICADORPLANOPRIVADO = "N"
    If chbSituacaoEspecial.Value = 1 Then
        XLT_SITUACAOESPECIAL = "S"
        XLT_DATASITUACAOESPECIAL = DateTime.Year(dtpSituacaoEspecial.Value) & DateTime.Month(dtpSituacaoEspecial.Value) & DateTime.Day(dtpSituacaoEspecial.Value)
    Else
        XLT_SITUACAOESPECIAL = "N"
        XLT_DATASITUACAOESPECIAL = ""
    End If

    XLT_TEXTO = _
        "DECPJ" & "|" & _
        Replace(Replace(Replace(XLO_RSDIRF!CGCEmpresa, ".", ""), "/", ""), "-", "") & "|" & _
        Left(XLO_RSDIRF!razaosocialEmpresa, 150) & "|" & _
        CStr(Mid(cboNaturezaDeclarante.Text, 1, 1)) & "|" & _
        XLT_CPFRESPONSAVEL & "|" & _
        XLT_TIPOSOCIO & "|" & _
        XLT_DECLARANTEDEPOSITARIO & "|" & _
        "N" & "|" & _
        "N" & "|" & _
        XLT_INDICADORPLANOPRIVADO & "|" & _
        "N" & "|" & _
        "N" & "|" & _
        XLT_SITUACAOESPECIAL & "|" & _
        XLT_DATASITUACAOESPECIAL & "|"
        
    Print #1, funTiraAcentoDirf(XLT_TEXTO, True)
    '24.4 Registro de informação do declarante pessoa jurídica (identificador DECPJ) - FIM
    
    
    Dim j As Integer
    Dim i As Integer
    Dim XLT_RTRT As String
    Dim XLT_RTPO As String
    Dim XLT_RTIRF As String
    
    'Cássio Medeiros
    '30/01/2017
    'Variável de controle para não permitir a impressão da linha RTPO caso não exista retenção durante o ano para o fornecedor
    Dim XLD_RTPO As Double
    
    XLO_RSDIRF.MoveFirst
    While Not XLO_RSDIRF.EOF
        
        If (XLO_RSDIRF!TipoForn = "F" And FunConfereCPF(Trim(Replace(Replace(Replace(XLO_RSDIRF!CGCCPF, ".", ""), "-", ""), "/", "")))) Or (XLO_RSDIRF!TipoForn = "J" And FunConfereCGC(Trim(Replace(Replace(Replace(XLO_RSDIRF!CGCCPF, ".", ""), "-", ""), "/", "")))) Then
        
          '3.5  Registro de identificação do código de receita (identificador IDREC) (2024)
          '24.5 Registro de identificação de código de receita (identificador IDREC) - FIM
            If (XLT_CODATIVIDADE <> XLO_RSDIRF!CodAtividade) Then
                If (XLT_RTRT <> "") Then
                
                    Print #1, funTiraAcentoDirf("RTRT" & "|" & XLT_RTRT, True)
                    
                    If XLT_CODATIVIDADE <> "1708" And XLT_CODATIVIDADE <> "3280" And XLT_CODATIVIDADE <> "5960" And XLT_CODATIVIDADE <> "5979" And XLT_CODATIVIDADE <> "5987" Then
                        If XLD_RTPO > 0 Then
                            Print #1, funTiraAcentoDirf("RTPO" & "|" & XLT_RTPO, True)
                        End If
                    End If
                    
                    Print #1, funTiraAcentoDirf("RTIRF" & "|" & XLT_RTIRF, True)
                    
                    XLT_RTRT = ""
                    XLT_RTPO = ""
                    XLT_RTIRF = ""
                    
                End If
                
                Print #1, "IDREC" & "|" & XLO_RSDIRF!CodAtividade & "|"
                
            End If
            
            XLT_CODATIVIDADE = XLO_RSDIRF!CodAtividade
            '24.5 Registro de identificação de código de receita (identificador IDREC) - FIM
        
            If (XLT_CGCCPF <> Trim(Replace(Replace(Replace(XLO_RSDIRF!CGCCPF, ".", ""), "-", ""), "/", ""))) Then
                If (XLT_RTRT <> "") Then
                    Print #1, funTiraAcentoDirf("RTRT" & "|" & XLT_RTRT, True)
                    If XLT_CODATIVIDADE <> "1708" And XLT_CODATIVIDADE <> "3280" And XLT_CODATIVIDADE <> "5952" And XLT_CODATIVIDADE <> "5960" And XLT_CODATIVIDADE <> "5979" And XLT_CODATIVIDADE <> "5987" Then
                          If XLD_RTPO > 0 Then
                            Print #1, funTiraAcentoDirf("RTPO" & "|" & XLT_RTPO, True)
                         End If
                    End If
                    Print #1, funTiraAcentoDirf("RTIRF" & "|" & XLT_RTIRF, True)
                  
                    XLT_RTRT = ""
                    XLT_RTPO = ""
                    XLT_RTIRF = ""
                End If
              
                If XLO_RSDIRF!TipoForn = "F" Then
                
                    '3.6  Registro de beneficiário pessoa física do declarante (identificador BPFDEC) (2024)
                    '24.6 Registro de informação de beneficiário pessoa física do declarante (identificador BPFDEC) - INICIO
                    XLT_CGCCPF = Trim(Replace(Replace(Replace(XLO_RSDIRF!CGCCPF, ".", ""), "-", ""), "/", ""))
                  
                    XLT_TEXTO = "BPFDEC" & "|" & _
                              XLT_CGCCPF & "|" & _
                              Trim(Left(Replace(XLO_RSDIRF!RazaoSocial, ".", " "), 60)) & "|" & _
                              "|N|N|"
                              
                    Print #1, funTiraAcentoDirf(XLT_TEXTO, True)
                    '24.6 Registro de informação de beneficiário pessoa física do declarante (identificador BPFDEC) - FIM
                Else
                    '3.7  Registro de beneficiário pessoa jurídica do declarante (identificador BPJDEC) (2024)
                    '24.7 Registro de informação de beneficiário pessoa jurídica do declarante (identificador BPJDEC) - INICIO
                    XLT_CGCCPF = Trim(Replace(Replace(Replace(XLO_RSDIRF!CGCCPF, ".", ""), "-", ""), "/", ""))
                  
                    XLT_TEXTO = "BPJDEC" & "|" & _
                              XLT_CGCCPF & "|" & _
                              Trim(Left(Replace(XLO_RSDIRF!RazaoSocial, ".", " "), 150)) & "|"
                              
                    Print #1, funTiraAcentoDirf(XLT_TEXTO, True)
                    '24.7 Registro de informação de beneficiário pessoa jurídica do declarante (identificador BPJDEC) - FIM
                End If
            End If
            XLT_CGCCPF = Trim(Replace(Replace(Replace(XLO_RSDIRF!CGCCPF, ".", ""), "-", ""), "/", ""))
            XLD_RTPO = 0
          
            '3.19 Registro de valores mensais (identificadores RTRT, RTPO, RTPP, RTFA, RTS     P, RTEP, RTDP, RTPA, RTDS, RTIRF, CJAA, CJAC, ESRT, ESPO, ESPP, ESFA, ESSP,
            '     ESEP, ESDP, ESPA, ESDS, ESIR, ESDJ, RIP65, RIDAC, RIIRP, RIAP, RIMOG, RIRPC, RIBMR, RICAP, RIJMRE, RISCP, RIMUN, RISEN e DAJUD) (2024)
            '24.14 Registro de valores mensais RTRT, RTPO, RTPP, RTDP, RTPA, RTIRF, CJAA, CJAC , ESRT, ESPO, ESPP, ESDP, ESPA, ESIR, ESDJ, RIP65, RIDAC, RIIRP, RIAP e RIMOG - INICIO
            'MANDAMOS APENAS RTRT, RTPO e RTIRF - INICIO
            For i = 1 To 13 Step 1
                If i = XLO_RSDIRF!Mes And XLT_CODATIVIDADE = XLO_RSDIRF!CodAtividade And XLT_CGCCPF = Trim(Replace(Replace(Replace(XLO_RSDIRF!CGCCPF, ".", ""), "-", ""), "/", "")) Then
                    XLT_RTRT = XLT_RTRT & Format(XLO_RSDIRF!ValorNF, "Standard") * 100 & "|"
                    If XLT_CODATIVIDADE <> "1708" And XLT_CODATIVIDADE <> "3280" And XLT_CODATIVIDADE <> "5952" And XLT_CODATIVIDADE <> "5960" And XLT_CODATIVIDADE <> "5979" And XLT_CODATIVIDADE <> "5987" Then
                        XLT_RTPO = XLT_RTPO & Format(XLO_RSDIRF!INSS, "Standard") * 100 & "|"
                        XLD_RTPO = XLD_RTPO + XLO_RSDIRF!INSS
                    End If
                    
                    XLT_RTIRF = XLT_RTIRF & Format(XLO_RSDIRF!ValorDesconto, "Standard") * 100 & "|"
                    
                    XLO_RSDIRF.MoveNext
                ElseIf XLT_CODATIVIDADE <> XLO_RSDIRF!CodAtividade Or XLT_CGCCPF <> Trim(Replace(Replace(Replace(XLO_RSDIRF!CGCCPF, ".", ""), "-", ""), "/", "")) Then
                    For j = i To 13 Step 1
                        XLT_RTRT = XLT_RTRT & "|"
                        XLT_RTPO = XLT_RTPO & "|"
                        XLT_RTIRF = XLT_RTIRF & "|"
                    Next j
                    i = 15
                Else
                    XLT_RTRT = XLT_RTRT & "|"
                    XLT_RTPO = XLT_RTPO & "|"
                    XLT_RTIRF = XLT_RTIRF & "|"
                End If
              
            Next i
            '24.14 Registro de valores mensais RTRT, RTPO, RTPP, RTDP, RTPA, RTIRF, CJAA, CJAC , ESRT, ESPO, ESPP, ESDP, ESPA, ESIR, ESDJ, RIP65, RIDAC, RIIRP, RIAP e RIMOG - FIM
            'MANDAMOS APENAS RTRT, RTPO e RTIRF - FIM
        Else
            XLO_RSDIRF.MoveNext
        End If
    Wend
    
    Print #1, "FIMDirf|"
    Close #1
  
    XLO_RSDIRF.Close
    Set XLO_RSDIRF = Nothing
  
    MsgBox "Exportação realizada com sucesso! " & Chr(13) & "Os lançamentos com CPF ou CNPJ inválidos não foram exportados.", vbInformation
    'Unload Me
End Sub


Private Sub Form_Load()
    'subManutencaoJanelasAtivas "I", "FrmExpContabilidade"
    subManutencaoJanelasAtivas "I", "FrmExpDIRF"
  
    dtpInicio.Value = Day(Now) & "/" & Month(Now) & "/" & Year(Now) - 1
    
    'APAE
    'TxtCPF.Text = "24818976504"
    'TxtNome.Text = "Carlos Alberto Teixeira dos Santos"
    'TxtTelefone.Text = "2708333"
    'TxtFax.Text = "2708333"
    'TxtEmail.Text = "tesouraria@apaesalvador.org.br"
    
    'ALEX
    'TxtCPF.Text = "23109017504"
    'TxtNome.Text = "ALEX DE ALMEIDA OLIVA"
    'TxtTelefone.Text = "22239800"
    'TxtFax.Text = "22239800"
    'TxtEmail.Text = "alexoliva1@aol.com"
    
    'Set Formulario = FrmExpContabilidade
    Set Formulario = FrmExpDIRF
    
End Sub


Private Sub OptNaoOstensivo_Click()
    If OptOstensivo.Value = True Then
        OptOstensivo.Value = False
        OptNaoOstensivo.Value = True
    End If
End Sub



Private Sub OptOstensivo_Click()
    If OptOstensivo.Value = True Then
        OptNaoOstensivo.Value = False
        OptOstensivo.Value = True
    
    End If

End Sub

Private Sub OptOriginal_Click()
    txtRecibo.Enabled = OptRetificadora.Value
End Sub

Private Sub OptRetificadora_Click()
    txtRecibo.Enabled = OptRetificadora.Value
End Sub

Private Sub TxtCPF_KeyPress(KeyAscii As Integer)
  If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 8 Then
      KeyAscii = 0
  End If
End Sub


Private Sub TxtDDD_KeyPress(KeyAscii As Integer)
  If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 8 Then
      KeyAscii = 0
  End If
End Sub


Private Sub TxtFax_KeyPress(KeyAscii As Integer)
  If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 8 Then
      KeyAscii = 0
  End If
End Sub


Private Sub TxtRamal_KeyPress(KeyAscii As Integer)
  If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 8 Then
      KeyAscii = 0
  End If
End Sub


Private Sub TxtTelefone_KeyPress(KeyAscii As Integer)
  If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 8 Then
      KeyAscii = 0
  End If
End Sub


Function funTiraAcentoDirf(XLT_TEXTO As String, XLT_UPCASE As Boolean) As String
  
  Dim Cont As Long
  Dim XLT_Result As String
  Dim XLT_LETRA As String
  Dim XLL_ASCIILETRA As Long
  
  Cont = 1
  While (Cont <= Len(XLT_TEXTO))
    XLT_LETRA = (Mid(XLT_TEXTO, Cont, 1))
    XLL_ASCIILETRA = Asc(XLT_LETRA)
    
    If XLL_ASCIILETRA = 124 Then
        XLT_Result = XLT_Result & "|"
    Else

        If ((XLL_ASCIILETRA >= 224) And (XLL_ASCIILETRA <= 229)) _
        Or ((XLL_ASCIILETRA >= 192) And (XLL_ASCIILETRA <= 197)) Then
          XLT_Result = XLT_Result + "A"
        Else
          If ((XLL_ASCIILETRA >= 200) And (XLL_ASCIILETRA <= 203)) _
          Or ((XLL_ASCIILETRA >= 232) And (XLL_ASCIILETRA <= 235)) Then
            XLT_Result = XLT_Result + "E"
          Else
            If ((XLL_ASCIILETRA >= 204) And (XLL_ASCIILETRA <= 207)) _
            Or ((XLL_ASCIILETRA >= 236) And (XLL_ASCIILETRA <= 239)) Then
              XLT_Result = XLT_Result + "I"
            Else
              If ((XLL_ASCIILETRA >= 210) And (XLL_ASCIILETRA <= 214)) _
              Or ((XLL_ASCIILETRA >= 242) And (XLL_ASCIILETRA <= 246)) Then
                XLT_Result = XLT_Result + "O"
              Else
                If ((XLL_ASCIILETRA >= 217) And (XLL_ASCIILETRA <= 220)) _
                Or ((XLL_ASCIILETRA >= 249) And (XLL_ASCIILETRA <= 252)) Then
                  XLT_Result = XLT_Result + "U"
                Else
                  If ((XLL_ASCIILETRA = 199) Or (XLL_ASCIILETRA = 231)) Then
                    XLT_Result = XLT_Result + "C"
                  Else
                    If ((XLL_ASCIILETRA >= 33) And (XLL_ASCIILETRA <= 47) And (XLL_ASCIILETRA <> 46)) _
                    Or ((XLL_ASCIILETRA >= 58) And (XLL_ASCIILETRA <= 63)) _
                    Or ((XLL_ASCIILETRA >= 91) And (XLL_ASCIILETRA <= 96)) _
                    Or ((XLL_ASCIILETRA >= 123) And (XLL_ASCIILETRA <= 126)) _
                    Or ((XLL_ASCIILETRA >= 161) And (XLL_ASCIILETRA <= 191)) _
                    Or ((XLL_ASCIILETRA >= 215) And (XLL_ASCIILETRA <= 216)) _
                    Or ((XLL_ASCIILETRA >= 222) And (XLL_ASCIILETRA <= 223)) _
                    Or ((XLL_ASCIILETRA >= 217) And (XLL_ASCIILETRA <= 220)) _
                    Or ((XLL_ASCIILETRA >= 247) And (XLL_ASCIILETRA <= 248)) _
                    Or ((XLL_ASCIILETRA >= 217) And (XLL_ASCIILETRA <= 220)) _
                    Or (XLL_ASCIILETRA = 198) Or (XLL_ASCIILETRA = 208) Or (XLL_ASCIILETRA = 230) Or (XLL_ASCIILETRA = 241) Then
                      XLT_Result = XLT_Result + " " 'caracteres especiais
                    Else
                      If XLT_UPCASE = True Then
                        XLT_Result = XLT_Result & UCase(XLT_LETRA)
                      Else
                        XLT_Result = XLT_Result & UCase(XLT_LETRA)
                      End If
                    End If
                  End If
                End If
              End If
            End If
          End If
        End If
    End If
    Cont = Cont + 1
  Wend
  funTiraAcentoDirf = XLT_Result
End Function


