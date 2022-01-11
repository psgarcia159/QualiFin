VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmImporta 
   Caption         =   "Importação de dados do MFIN para o QUALIFIN"
   ClientHeight    =   3030
   ClientLeft      =   2205
   ClientTop       =   3000
   ClientWidth     =   7860
   LinkTopic       =   "Form1"
   ScaleHeight     =   3030
   ScaleWidth      =   7860
   Begin VB.CommandButton Command7 
      Caption         =   "Relacionamento PContas"
      Height          =   405
      Left            =   6000
      TabIndex        =   30
      Top             =   2085
      Visible         =   0   'False
      Width           =   1680
   End
   Begin VB.ComboBox Combo2 
      Height          =   315
      ItemData        =   "FrmImporta.frx":0000
      Left            =   6000
      List            =   "FrmImporta.frx":0010
      TabIndex        =   29
      Text            =   "Selecione"
      Top             =   1080
      Width           =   1695
   End
   Begin VB.ComboBox Combo1 
      Height          =   315
      ItemData        =   "FrmImporta.frx":0020
      Left            =   6000
      List            =   "FrmImporta.frx":002A
      TabIndex        =   28
      Text            =   "Selecione"
      Top             =   600
      Width           =   1695
   End
   Begin VB.CommandButton Command6 
      Caption         =   "Corrigir"
      Height          =   495
      Left            =   6000
      TabIndex        =   27
      Top             =   1560
      Width           =   1695
   End
   Begin VB.CommandButton Command5 
      Caption         =   "Ajuste Tabela Distribu DOS"
      Height          =   255
      Left            =   1350
      TabIndex        =   26
      Top             =   2355
      Visible         =   0   'False
      Width           =   2070
   End
   Begin VB.CommandButton Command4 
      Caption         =   "Ajuste Tabela BancoForn"
      Height          =   255
      Left            =   2145
      TabIndex        =   25
      Top             =   2355
      Visible         =   0   'False
      Width           =   2070
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Ajuste Tabela Distribu DOS"
      Height          =   255
      Left            =   4440
      TabIndex        =   24
      Top             =   2355
      Visible         =   0   'False
      Width           =   2070
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Ajuste ALs"
      Height          =   255
      Left            =   45
      TabIndex        =   23
      Top             =   2355
      Visible         =   0   'False
      Width           =   1170
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Ajuste Títulos Imperiale"
      Height          =   405
      Left            =   4560
      TabIndex        =   22
      Top             =   30
      Width           =   1950
   End
   Begin VB.CommandButton CmdAjusteDistrib 
      Caption         =   "Ajuste Distribuição"
      Height          =   405
      Left            =   2370
      TabIndex        =   21
      Top             =   30
      Visible         =   0   'False
      Width           =   1950
   End
   Begin VB.CommandButton CmdAjuste 
      Caption         =   "Ajustar"
      Height          =   405
      Left            =   90
      TabIndex        =   20
      Top             =   30
      Visible         =   0   'False
      Width           =   1950
   End
   Begin VB.CommandButton CmdPula 
      Caption         =   "&Pular Início"
      Height          =   345
      Left            =   2580
      TabIndex        =   15
      Top             =   2625
      Width           =   1335
   End
   Begin Threed.SSPanel PanEmpresas 
      Height          =   1740
      Left            =   495
      TabIndex        =   3
      Top             =   600
      Visible         =   0   'False
      Width           =   5385
      _Version        =   65536
      _ExtentX        =   9499
      _ExtentY        =   3069
      _StockProps     =   15
      BackColor       =   12640511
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
         BackColor       =   &H00C0E0FF&
         Caption         =   "Possui Qualicapi"
         Height          =   420
         Left            =   1320
         TabIndex        =   17
         Top             =   1260
         Width           =   1770
         Begin VB.OptionButton OptSim 
            BackColor       =   &H00C0E0FF&
            Caption         =   "Sim"
            Height          =   195
            Left            =   180
            TabIndex        =   19
            Top             =   195
            Value           =   -1  'True
            Width           =   720
         End
         Begin VB.OptionButton OptNao 
            BackColor       =   &H00C0E0FF&
            Caption         =   "Não"
            Height          =   195
            Left            =   1005
            TabIndex        =   18
            Top             =   195
            Width           =   720
         End
      End
      Begin VB.CommandButton CmdProcuraBD 
         Caption         =   "&Procura"
         Height          =   270
         Left            =   3240
         TabIndex        =   9
         Top             =   1365
         Width           =   1005
      End
      Begin VB.CommandButton CmdContinua 
         Caption         =   "Continuar"
         Enabled         =   0   'False
         Height          =   270
         Left            =   4290
         TabIndex        =   6
         Top             =   1365
         Width           =   1005
      End
      Begin MSDataListLib.DataCombo CboEmpresas 
         Bindings        =   "FrmImporta.frx":0034
         Height          =   315
         Left            =   1350
         TabIndex        =   4
         Top             =   390
         Width           =   3960
         _ExtentX        =   6985
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "empr_tx_fantasia"
         BoundColumn     =   "empr_cd_empresa"
         Text            =   "CboEmpresas"
      End
      Begin MSAdodcLib.Adodc DatEmpresas 
         Height          =   330
         Left            =   -420
         Top             =   1350
         Visible         =   0   'False
         Width           =   1515
         _ExtentX        =   2672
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
         Caption         =   "DatEmpresas"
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
      Begin Threed.SSPanel TxtArquivoBD 
         DataField       =   "RaizBanco"
         DataSource      =   "DataPadroes"
         Height          =   375
         Left            =   1350
         TabIndex        =   7
         Top             =   870
         Width           =   3945
         _Version        =   65536
         _ExtentX        =   6959
         _ExtentY        =   661
         _StockProps     =   15
         BackColor       =   12640511
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BorderWidth     =   1
         BevelOuter      =   1
         BevelInner      =   1
         Alignment       =   1
      End
      Begin MSComDlg.CommonDialog DlgAbrirFigura 
         Left            =   0
         Top             =   0
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin MSMask.MaskEdBox MskPlanoC 
         Height          =   285
         Left            =   3495
         TabIndex        =   10
         Top             =   45
         Visible         =   0   'False
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   503
         _Version        =   393216
         MaxLength       =   8
         Mask            =   "99.99.99"
         PromptChar      =   " "
      End
      Begin MSMask.MaskEdBox MskPcr 
         Height          =   285
         Left            =   0
         TabIndex        =   11
         Top             =   0
         Visible         =   0   'False
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   503
         _Version        =   393216
         MaxLength       =   8
         Mask            =   "99.99.99"
         PromptChar      =   " "
      End
      Begin MSMask.MaskEdBox MskCep 
         Height          =   315
         Left            =   0
         TabIndex        =   12
         Top             =   0
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Mask            =   "##.###-###"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MskTelefone 
         Height          =   315
         Left            =   0
         TabIndex        =   13
         Top             =   0
         Width           =   1740
         _ExtentX        =   3069
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   15
         Mask            =   "(####)####-####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox TxtCgc 
         Height          =   315
         Left            =   0
         TabIndex        =   14
         Top             =   0
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   19
         PromptChar      =   "_"
      End
      Begin VB.Label Label19 
         BackColor       =   &H00C0E0FF&
         Caption         =   "Nome Arquivo:"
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
         Left            =   60
         TabIndex        =   8
         Top             =   915
         Width           =   1290
      End
      Begin VB.Label LblEmpresas 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         Caption         =   "Empresas:"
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
         Left            =   390
         TabIndex        =   5
         Top             =   435
         Width           =   915
      End
   End
   Begin Threed.SSPanel PanMensagem 
      Height          =   705
      Left            =   1335
      TabIndex        =   2
      Top             =   1050
      Width           =   3585
      _Version        =   65536
      _ExtentX        =   6324
      _ExtentY        =   1244
      _StockProps     =   15
      Caption         =   "Importando Banco de Dados"
      ForeColor       =   12582912
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   6
      Begin Threed.SSPanel LblNReg 
         Height          =   330
         Left            =   990
         TabIndex        =   16
         Top             =   300
         Width           =   1650
         _Version        =   65536
         _ExtentX        =   2910
         _ExtentY        =   582
         _StockProps     =   15
         BackColor       =   13160660
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
   End
   Begin VB.CommandButton CmdConfirmar 
      Caption         =   "Confirmar"
      Height          =   345
      Left            =   360
      TabIndex        =   1
      Top             =   2625
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton CmdDesistir 
      Caption         =   "Desistir"
      Height          =   345
      Left            =   4800
      TabIndex        =   0
      Top             =   2625
      Width           =   1335
   End
End
Attribute VB_Name = "FrmImporta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim RsetFonte As Object       'Recordset temporário com a tabela a ser exportada
Dim BancoSADE As Object
Dim xCodigo1 As Long           'Código para relacionar documentos
Dim xCodigo2 As Long           'Código para relacionar documentos

Dim campos As New XArrayDB
Dim Campos2 As New XArrayDB
Dim CamposForn As New XArrayDB
Dim CamposCliente As New XArrayDB
Dim CamposBanco As New XArrayDB
Dim CamposDesc As New XArrayDB
Dim CamposImp As New XArrayDB
Dim CamposDescAcresc As New XArrayDB
Dim CamposTipoDoc As New XArrayDB
Dim CamposDistrib As New XArrayDB
Dim CamposDupl As New XArrayDB
Dim CamposNF As New XArrayDB
Dim CamposNFE As New XArrayDB

Dim XCodEmpresa As Integer
Dim XLT_EMPRESAS As String 'Concatena o código das empresas que já foram importadas

Sub subGravaVetorQualifin(Tabela As String, CamposTabela As String, Tipos As Variant, QtdCampos As Byte, Colunas As Variant, Complemento As String, Vetor As XArrayDB)
    Dim Valores As String
    Dim x As Integer, y As Integer
    'Tabela - nome da tabela onde serão inseridos os registros do grid
    'CamposTabela - string simples com os campos na respectiva ordem do grid
    
    'Tipos - vetor simples com os respectivos tipos de dados das colunas do grid
    'N: Número; D: Data; T: Texto
    
    'QtdCampos - quantidade de colunas do grid que serão gravadas
    'Colunas - vetor simples com o índice das respectivas colunas que serão gravadas
    'Complemento - Valores de campos fixos que deseje gravar e não existe no grid para evitar
    'repetição Ex.: Todos os campos possuem o mesmo código de serviço
    
    'Vetor - vetor que será preenchido
    'Grid - grid que será preenchido
    If Vetor(0, 0) <> Empty Then
        If Complemento <> "" Then
            Complemento = ", " & Complemento
        End If
        
        For x = 0 To Vetor.UpperBound(1)
            Valores = ""
            For y = 0 To QtdCampos - 1
                If Valores <> "" Then
                    If Tipos(y) = "N" Then
                        Valores = Valores & ", " & Str(Vetor(x, Colunas(y)))
                    ElseIf Tipos(y) = "T" Then
                        Valores = Valores & ", '" & Vetor(x, Colunas(y)) & "'"
                    ElseIf Tipos(y) = "D" Then
                        Valores = Valores & "," & FunNuloData(Vetor(x, Colunas(y)), NomeSgbd) & ""
                    End If
                Else
                    If Tipos(y) = "N" Then
                        Valores = Str(Vetor(x, Colunas(y)))
                    ElseIf Tipos(y) = "T" Then
                        Valores = "'" & Vetor(x, Colunas(y)) & "'"
                    ElseIf Tipos(y) = "D" Then
                        Valores = "" & FunNuloData(Vetor(x, Colunas(y)), NomeSgbd) & ""
                    End If
                End If
            Next
    
            Conexao.Execute "INSERT INTO " & Tabela & " (" & CamposTabela & ") VALUES (" & Valores & Complemento & ")"
        Next
    End If
End Sub


Private Sub CmdAjusteDistrib_Click()
    Dim XLT_SQL As String
    Dim XLO_CONTA As Object
    Dim XLO_CONTACORRETA As Object
    Dim XLO_CORRIGE As Object
    Dim Empresa As Integer
    
    'CORRIGE LANCAMENTOS
    XLT_SQL = " SELECT dbo.NotasFiscais.empr_cd_empresa AS EmpNota, dbo.CentroResultados.empr_cd_Empresa AS EmpCR, dbo.CentroResultados.cere_cd_Estruturado, " & _
                " dbo.PlanoContas.empr_cd_Empresa AS EmpConta, dbo.PlanoContas.plco_cd_CodReduzido, " & _
                " Distribuicao.cere_cd_pcr as DistribCR, Distribuicao.plco_cd_conta as DistribConta  " & _
                " FROM dbo.PlanoContas RIGHT OUTER JOIN " & _
                " dbo.Distribuicao ON dbo.PlanoContas.plco_cd_Conta = dbo.Distribuicao.plco_cd_Conta LEFT OUTER JOIN " & _
                " dbo.CentroResultados ON dbo.Distribuicao.cere_cd_Pcr = dbo.CentroResultados.cere_cd_Pcr RIGHT OUTER JOIN " & _
                " dbo.NotasFiscais ON dbo.Distribuicao.nofi_cd_notafiscal = dbo.NotasFiscais.nofi_cd_notafiscal " & _
            " Where dbo.NotasFiscais.empr_cd_Empresa <> dbo.CentroResultados.empr_cd_Empresa " & _
            " or dbo.NotasFiscais.empr_cd_empresa <> dbo.PlanoContas.empr_cd_Empresa"
            
    SubQOpenRecordset XLO_CONTA, XLT_SQL, Dinamico
    
    While Not XLO_CONTA.EOF
        'Conta Contábil
        If XLO_CONTA!EmpNota <> XLO_CONTA!EmpConta Then
            XLT_SQL = "SELECT plco_cd_Conta FROM dbo.PlanoContas" & _
                        " WHERE (dbo.PlanoContas.empr_cd_Empresa = " & XLO_CONTA!EmpNota & ") " & _
                        " AND PlanoContas.plco_cd_CodReduzido = '" & XLO_CONTA!plco_cd_CodReduzido & "'"
                        
            SubQOpenRecordset XLO_CONTACORRETA, XLT_SQL, Estatico
            
            If Not XLO_CONTACORRETA.EOF Then
                XLO_CONTA!distribConta = XLO_CONTACORRETA!plco_cd_conta
            End If
        End If
        
        'Centro Resultados
        If XLO_CONTA!EmpNota <> XLO_CONTA!EmpCR Then
            XLT_SQL = "SELECT cere_cd_pcr FROM dbo.CentroResultados" & _
                        " WHERE (dbo.CentroResultados.empr_cd_empresa = " & XLO_CONTA!EmpNota & ") " & _
                        " AND CentroResultados.cere_cd_estruturado = '" & XLO_CONTA!cere_cd_estruturado & "'"
                    
            SubQOpenRecordset XLO_CONTACORRETA, XLT_SQL, Estatico
        
            If Not XLO_CONTACORRETA.EOF Then
                XLO_CONTA!distribCR = XLO_CONTACORRETA!cere_cd_Pcr
            Else
                Select Case XLO_CONTA!EmpNota
                    Case 25  'YORK
                        XLT_SQL = "SELECT cere_cd_pcr FROM dbo.CentroResultados" & _
                                " WHERE (dbo.CentroResultados.empr_cd_empresa = " & XLO_CONTA!EmpNota & ") " & _
                                " AND CentroResultados.cere_cd_estruturado = '000539'"
                    Case 26
                        XLT_SQL = "SELECT cere_cd_pcr FROM dbo.CentroResultados" & _
                                " WHERE (dbo.CentroResultados.empr_cd_empresa = " & XLO_CONTA!EmpNota & ") " & _
                                " AND CentroResultados.cere_cd_estruturado = '000528'"
                    Case 27
                        XLT_SQL = "SELECT cere_cd_pcr FROM dbo.CentroResultados" & _
                                " WHERE (dbo.CentroResultados.empr_cd_empresa = " & XLO_CONTA!EmpNota & ") " & _
                                " AND CentroResultados.cere_cd_estruturado = '000527'"
                    Case 28
                        XLT_SQL = "SELECT cere_cd_pcr FROM dbo.CentroResultados" & _
                                " WHERE (dbo.CentroResultados.empr_cd_empresa = " & XLO_CONTA!EmpNota & ") " & _
                                " AND CentroResultados.cere_cd_estruturado = '000005'"
                    Case 3
                        XLT_SQL = "SELECT cere_cd_pcr FROM dbo.CentroResultados" & _
                                " WHERE (dbo.CentroResultados.empr_cd_empresa = " & XLO_CONTA!EmpNota & ") " & _
                                " AND CentroResultados.cere_cd_estruturado = '000001'"
                    Case 9
                        XLT_SQL = "SELECT cere_cd_pcr FROM dbo.CentroResultados" & _
                                " WHERE (dbo.CentroResultados.empr_cd_empresa = " & XLO_CONTA!EmpNota & ") " & _
                                " AND CentroResultados.cere_cd_estruturado = '000540'"
                    Case 12
                        XLT_SQL = "SELECT cere_cd_pcr FROM dbo.CentroResultados" & _
                                " WHERE (dbo.CentroResultados.empr_cd_empresa = " & XLO_CONTA!EmpNota & ") " & _
                                " AND CentroResultados.cere_cd_estruturado = '000004'"
                    Case 11
                        XLT_SQL = "SELECT cere_cd_pcr FROM dbo.CentroResultados" & _
                                " WHERE (dbo.CentroResultados.empr_cd_empresa = " & XLO_CONTA!EmpNota & ") " & _
                                " AND CentroResultados.cere_cd_estruturado = '000001'"
                End Select
            
                SubQOpenRecordset XLO_CONTACORRETA, XLT_SQL, Estatico
                If Not XLO_CONTACORRETA.EOF Then
                    XLO_CONTA!distribCR = XLO_CONTACORRETA!cere_cd_Pcr
                End If
            End If
        End If
        
        XLO_CONTA.Update
        XLO_CONTA.MoveNext
    Wend
    XLO_CONTA.Close
End Sub


Private Sub CmdAjuste_Click()
    Dim XLT_SQL As String
    Dim XLO_CONTA As Object
    Dim XLO_CONTACORRETA As Object
    Dim XLO_CORRIGE As Object
    Dim Empresa As Integer
    
    XLT_SQL = "SELECT DISTINCT EMPRESA.Empresa, EMPRESA.COD_REDUZ, EMPRESA.Cod_anteri, dbo.PlanoContas.plco_cd_Conta" & _
                " FROM dbo.NotasFiscais INNER JOIN " & _
                      " dbo.Distribuicao ON dbo.NotasFiscais.nofi_cd_notafiscal = dbo.Distribuicao.nofi_cd_notafiscal LEFT OUTER JOIN " & _
                      " dbo.PlanoContas ON dbo.Distribuicao.plco_cd_Conta = dbo.PlanoContas.plco_cd_Conta LEFT OUTER JOIN " & _
                      " dbo.EMPRESA ON dbo.PlanoContas.plco_cd_CodReduzido = EMPRESA.COD_ANTERI " & _
                " Where (dbo.NotasFiscais.empr_cd_empresa = Empresa.Empresa ) "
                
    SubQOpenRecordset XLO_CONTA, XLT_SQL, Estatico
    
    While Not XLO_CONTA.EOF
        XLT_SQL = "SELECT plco_cd_Conta FROM dbo.PlanoContas" & _
                    " Where (dbo.PlanoContas.empr_cd_Empresa = " & XLO_CONTA!Empresa & ") and PlanoContas.plco_cd_CodReduzido = '" & XLO_CONTA!cod_Reduz & "'"
                    
        SubQOpenRecordset XLO_CONTACORRETA, XLT_SQL, Estatico
        
        XLT_SQL = "SELECT distribuicao.plco_cd_conta " & _
                    " FROM dbo.NotasFiscais INNER JOIN " & _
                      " dbo.Distribuicao ON dbo.NotasFiscais.nofi_cd_notafiscal = dbo.Distribuicao.nofi_cd_notafiscal LEFT OUTER JOIN " & _
                      " dbo.PlanoContas ON dbo.Distribuicao.plco_cd_Conta = dbo.PlanoContas.plco_cd_Conta " & _
                        " WHERE     (dbo.NotasFiscais.empr_cd_empresa = " & XLO_CONTA!Empresa & ") AND (plco_cd_codreduzido = '" & XLO_CONTA!Cod_anteri & "')"

        SubQOpenRecordset XLO_CORRIGE, XLT_SQL, Estatico
        While Not XLO_CORRIGE.EOF
            XLO_CORRIGE!plco_cd_conta = XLO_CONTACORRETA!plco_cd_conta
            
            XLO_CORRIGE.Update
            XLO_CORRIGE.MoveNext
        Wend
        
        XLO_CONTA.MoveNext
    Wend
End Sub

Private Sub CmdConfirmar_Click()
    Dim ResFonte As Object
    Dim ResPadrao As Object
    Dim y As Integer
    Dim x As Integer
    Dim NumReg As Long
       
    ConexaoMfin.Provider = "Microsoft.Jet.OLEDB.4.0"
    ConexaoMfin.Open App.path & "\mfinCandrade.mdb", "admin", ""
         
    'Se tem QualiCapi não precisa importar moedas. Elas serão importaadas na importação deste.
      If OptNao.Value Then
          'Abre tabela de TipMoeda do Mfin
          PanMensagem.Caption = "Importando Indexadores"
          subQOpenRecordset2 ResFonte, "SELECT * FROM TipMoeda", Estatico
    
          'Insere tabela de Moedas do Qualifin
          SubQOpenRecordset ResPadrao, "SELECT * FROM Moedas WHERE moed_cd_codmoeda= -1", Dinamico
          ResFonte.MoveFirst
          NumReg = 0
          Do While Not ResFonte.EOF
              NumReg = NumReg + 1
              LblNReg.Caption = NumReg
              ResPadrao.AddNew
    
              ResPadrao!moed_tx_descricao = ResFonte!Nome
              ResPadrao!moed_tx_simbolo = ResFonte!simbolo
              ResPadrao!moed_tx_indexacao = ResFonte!Tipo
              
              ResPadrao!CodVelho = CStr(ResFonte!codigo)
                       
              ResPadrao.Update
              ResFonte.MoveNext
          Loop
          ResPadrao.Close
          ResFonte.Close
    
          'Abre tabela de TipMoeda do Mfin
          PanMensagem.Caption = "Importando Cotações"
          SubQOpenRecordset ResFonte, "SELECT * FROM Moedas", Estatico
          ResFonte.MoveFirst
          NumReg = 0
          Do While Not ResFonte.EOF
              NumReg = NumReg + 1
              LblNReg.Caption = NumReg
              subQOpenRecordset2 ResPadrao, "SELECT * FROM Moeda where codigo = '" & ResFonte!CodVelho & "'", Estatico
              While Not ResPadrao.EOF
                  'Gravar tabela Cotacoes do Qualifin
                  If Not IsNull(ResPadrao!Data) And Not IsNull(ResPadrao!Taxa) Then
                      Sql = "INSERT INTO CotacoesMoedas(moed_cd_CodMoeda,cota_dt_DataCotacao,cota_vl_Valor)" & _
                            " VALUES (" & ResFonte!moed_cd_CodMoeda & "," & FunNuloData(ResPadrao!Data, NomeSgbd) & "," & FunTrataFloat(ResPadrao!Taxa) & ")"
                      Conexao.Execute Sql
                  End If
                  
                  ResPadrao.MoveNext
              Wend
              ResPadrao.Close
              ResFonte.MoveNext
          Loop
          ResFonte.Close
      End If
             
      'Gravação do Históricos
      PanMensagem.Caption = "Importando Históricos"
      subQOpenRecordset2 ResPadrao, "SELECT * FROM Historic", Estatico
      NumReg = 0
   
      While Not ResPadrao.EOF
          NumReg = NumReg + 1
          LblNReg.Caption = NumReg
          Sql = "INSERT INTO Historicos(hist_tx_descricao)" & _
                  " VALUES ('" & ResPadrao!descricao & "')"
          Conexao.Execute Sql
          ResPadrao.MoveNext
      Wend
      ResPadrao.Close
      
      'Abre Tabela de Tipo_doc do Mfin
      PanMensagem.Caption = "Importando Tipo de Documentos"
'      subQOpenRecordset2 ResPadrao, "SELECT * FROM Tipo_Doc", Estatico
'      CamposTipoDoc.ReDim 0, 0, 0, 5
'      'Tipo Documento - Jogar os dados no vetor, pois serão utilizados por outras tabelas
'      While Not ResPadrao.EOF
'          subInsereRegistroCampos Array(ResPadrao!Codigo, ResPadrao!Tipo, ResPadrao!Descricao, ResPadrao!DUPLICATA), CamposTipoDoc, 3
'          ResPadrao.MoveNext
'      Wend
'      ResPadrao.Close
      
      Dim Sigla As String
      
      subQOpenRecordset2 ResFonte, "SELECT * FROM Tipo_Doc", Estatico
      ResFonte.MoveFirst
      NumReg = 0
      Do While Not ResFonte.EOF
          NumReg = NumReg + 1
          LblNReg.Caption = NumReg
          'Grava o Tipo Documento no Qualifin
          Sigla = ""
          Select Case ResFonte!codigo
              Case "01"
                  Sigla = "NF" 'Nota Fiscal
              Case "02"
                  Sigla = "NFF" 'Nota Fiscal Fatura
              Case "03"
                  Sigla = "NFS" 'Nota Fiscal Serviço
              Case "04"
                  Sigla = "NFFS" 'Nota Fiscal Fatura Serviço
              Case "06"
                  Sigla = "RA" 'Recibo de Adiantamento
              Case "08"
                  Sigla = "NFCF" 'Nota Fiscal Conhecimento Frete
              Case "10"
                  Sigla = "TB" 'Transferência Bancária
              Case "12"
                  'Sigla = "NFDO" 'Nota Fiscal de Doação
                  Sigla = "NF" 'Nota Fiscal - Prever os casos da costa andrade que tem valor lançado como doação indevidamente
              'Case "13"
              '    Sigla = "NFDE" 'Nota Fiscal Devolução (No DOS não funciona da mesma forma que no Windows)
              Case "14"
                  Sigla = "DAM" 'Dam
              Case "15"
                  Sigla = "DARF" 'Darf
              Case "17"
                  Sigla = "PC" 'Prestação de Contas
              Case "18"
                  Sigla = "DEV" 'Devolução
              Case "19"
                  Sigla = "REST" 'Restituição
              Case "23"
                  Sigla = "NP" 'Nota Promissória
              Case "25"
                  Sigla = "TRCC" ' Transferência entre centro custos
              Case "27"
                  Sigla = "INSS" 'INSS
          End Select

          If Sigla = "" Then
              SubQOpenRecordset ResPadrao, "SELECT * FROM TipoDocumentos WHERE tido_cd_tipodoc= -1", Dinamico
              ResPadrao.AddNew
          
              'ResPadrao!tido_tx_sigla = CamposTipoDoc(x, 1)
              If ResFonte!codigo = "13" Then 'NFDE
                ResPadrao!tido_tx_descricao = ResFonte!descricao + "C. Andrade"
              Else
                ResPadrao!tido_tx_descricao = ResFonte!descricao
              End If
              If ResFonte!DUPLICATA = "X" Then
                ResPadrao!tido_tx_duplicata = "1"
              End If
              ResPadrao!tido_tx_recibo = "1"
              ResPadrao!tido_tx_Bancario = "1"
              ResPadrao!tido_tx_custo = "1"
              ResPadrao!tido_tx_Financeiro = "1"
              ResPadrao!CodVelho = CStr(ResFonte!codigo)
                          
              ResPadrao.Update
          Else
                'Rever se for NFDoacao -> está atualizando o cod velho da NF com o cod velho de NFD
              SubQOpenRecordset ResPadrao, "SELECT * FROM TipoDocumentos WHERE tido_tx_sigla='" & Sigla & "'", Dinamico
              ResPadrao!CodVelho = CStr(ResFonte!codigo)
              ResPadrao.Update
          End If
          
          ResPadrao.Close
          ResFonte.MoveNext
      Loop
      ResFonte.Close

      ConexaoMfin.Close
      
      'Abre um painel para a escolha da empresa
      PanEmpresas.Visible = True
      subConectarControleDadosNV DatEmpresas, "SELECT * FROM Empresas", Estatico
  
End Sub

Sub subInsereRegistroCampos(VetorCampos As Variant, Vetor As XArrayDB, Tamanho As Integer)  'Carrega o vetores
    Dim Cont As Integer
    Dim x As Integer
    
    'Insere um regitro no vetor
    
    'VetorCampos - vetor simples com os valores a inserir na respectiva ordem do grid
    'Vetor - vetor que será preenchido
    'Grid - grid que será preenchido
    
    If Vetor.UpperBound(1) <> 0 Or Vetor(0, 0) <> Empty Then
        Vetor.Insert 1, Vetor.UpperBound(1) + 1
    End If
    Cont = Vetor.UpperBound(1)
    For x = 0 To Tamanho
        subSetaVal Vetor, Cont, x, FunNulo(VetorCampos(x))
    Next
'    With Grid
'        .ReBind
'    End With
End Sub
    
Private Sub CmdContinua_Click()
    Dim ResFonte As Object
    Dim ResPadrao As Object
    Dim ResChecar As Object
    Dim XLO_QUALIFIN As Object
    Dim x As Integer, xNumFat As Long, y As Integer, j As Integer
    Dim XCodNovo As String, XCCorrente As String, XBForn As String
    Dim XcodEstrut As String, XConta As String, XConcilia As String
    Dim Pcr As String, ContaRecDesp As String, Xnatureza As String
    Dim ContaCusto As String, ContaProvAdiant As String
    Dim CodIss As Integer, CodIrrf As Integer, XDesc As Integer
    Dim TipoDoc As Integer, codforn As Long
    Dim Distribuir As String, TipoFatura As String
    Dim achei As Boolean
    Dim XLI_TAMNIVEL As Integer     'Tamanho do nível do cód. estruturado
    Dim XLT_NATUREZACONT As String  'Natureza Contábil
    Dim XLI_NIVELPCR As Integer     'Nivel do Pcr
    Dim XLI_X As Integer            'Auxiliar da definição do Nivel do Pcr
    Dim XLB_IMPORTOU As Boolean     'Indica se já importou alguma empresa
    Dim XLT_SQL As String           'Prepara select
    Dim XLI_DESCACRESC As Integer
    Dim XLL_CODDUPL As Long         'Código da duplicata para gravar no desc acresc
    Dim XLI_EMPRESATEMP As Integer
    Dim XLT_TIPOPESSOA As String
    Dim XLT_CGCCPF As String
    Dim XLL_CODNOTA As Long           'ARMAZENAR O CODIGO DA NOTA
    Dim XLL_FATURA As Long            'Tratar as Fatura cadastradas no DOS
    Dim XLT_FATURAPROX As String      'Tratar as Fatura cadastradas no DOS
    Dim XLT_FATURAANT As String       'Tratar as Fatura cadastradas no DOS
    Dim XLT_NUMDOC As String          'Gerar nº do documento para tratar duplicatas sem nota fiscal
    Dim TipoDocPrimeiroReg As Integer 'Código do tipo de documento do 1º registro que compõe uma fatura com várias notas
    Dim XLT_SIGLA As String           'Sigla do tipo do documento
    Dim XLT_DESCACRESC As String
    Dim XLT_TAXAADM As String         'Indica se existe Taxa de Administração
    
    PanEmpresas.Visible = False
    
    XCodEmpresa = CboEmpresas.BoundText
    
    '***************************
    'GRAVAÇÃO DO PLANO DE CONTAS
    '***************************
    PanMensagem.Caption = "Importando Plano de Contas"
    subQOpenRecordset2 ResPadrao, "SELECT * FROM Conta", Estatico
    NumReg = 0

    While Not ResPadrao.EOF
        NumReg = NumReg + 1
        LblNReg.Caption = NumReg
        'xUltCR = Trim(Str(funPegaUltimo("ulti_cd_planoccr")))
        If XCodNovo = "" Then
            XCodNovo = Trim(Str(FunPegaUltimo("ulti_cd_planoccr")))
        Else
            XCodNovo = XCodNovo + 1
        End If

        If Not IsNull(ResPadrao!rec_des) Then
            Xnatureza = ResPadrao!rec_des
        Else
            Xnatureza = "N"
        End If
        'XcodEstrut = Format$(ResPadrao!cod_estrut, pPlanoCmascara)
        MskPlanoC.PromptInclude = False
        MskPlanoC.Text = ResPadrao!cod_estrut
        MskPlanoC.PromptInclude = True

        XLI_TAMNIVEL = FunTamanhoNivel(MskPlanoC.Text, ResPadrao!grau)
        Select Case Mid(MskPlanoC.Text, 1, 1)
            Case "1"
                XLT_NATUREZACONT = 1
            Case "2"
                XLT_NATUREZACONT = 2
        End Select

        Select Case Xnatureza
            Case "R"
                XLT_NATUREZACONT = 3
            Case "D"
                XLT_NATUREZACONT = 4
        End Select
        
        'Taxa de Administração
        If ResPadrao!admin = "X" Then
            XLT_TAXAADM = "S"
        Else
            XLT_TAXAADM = ""
        End If

        Sql = "INSERT INTO PlanoContas(plco_cd_conta,plco_cd_codreduzido,plco_cd_estruturado," & _
                "plco_tx_tipo,plco_cd_ultnivel,plco_tx_recdesp,plco_tx_desccontabil," & _
                "empr_cd_empresa,plco_nr_TamNivel,natu_cd_Natureza,plco_cd_EstrutSM, plco_tx_TaxaAdm)" & _
                " VALUES ('" & XCodNovo & "','" & ResPadrao!cod_Reduz & "','" & MskPlanoC.Text & "'," & _
                "'" & ResPadrao!Tipo & "','" & ResPadrao!grau & "','" & Xnatureza & "','" & FunTrataString(ResPadrao!descricao) & "'," & _
                "" & XCodEmpresa & "," & XLI_TAMNIVEL & "," & XLT_NATUREZACONT & ",'" & ResPadrao!cod_estrut & "', '" & FunNulo(XLT_TAXAADM) & "')"
        Conexao.Execute Sql

        ResPadrao.MoveNext
    Wend
    Call subGuardaUltimo("ulti_cd_planoccr", CLng(XCodNovo))
    ResPadrao.Close

    '******************************
    'GRAVAÇÃO DOS CENTROS DE CUSTOS
    '******************************
    PanMensagem.Caption = "Importando Centro de Custos"
    subQOpenRecordset2 ResPadrao, "SELECT * FROM PCR", Estatico
    XCodNovo = ""
    NumReg = 0

    While Not ResPadrao.EOF
        NumReg = NumReg + 1
        LblNReg.Caption = NumReg
        If XCodNovo = "" Then
            XCodNovo = Trim(Str(FunPegaUltimo("ulti_cd_pcr")))
        Else
            XCodNovo = XCodNovo + 1
        End If

        MskPcr.PromptInclude = False
        MskPcr.Text = ResPadrao!cod_pcr
        MskPcr.PromptInclude = True

        XLI_X = 1
        XLI_NIVELPCR = 1 'Se não existir ao menos um ponto, o nível será 1
        While XLI_X <= (Len(MskPcr.Text) + 1)
            If Mid(MskPcr.Text, XLI_X, 1) = "." Then
                XLI_NIVELPCR = XLI_NIVELPCR + 1
            End If
            XLI_X = XLI_X + 1
        Wend

        XLI_TAMNIVEL = FunTamanhoNivel(MskPcr.Text, XLI_NIVELPCR)

        Sql = "INSERT INTO CentroResultados(cere_cd_pcr,cere_cd_estruturado,cere_tx_descricao," & _
                "cere_tx_responsavel,cere_tx_endereco,cere_cd_ultnivel,cere_tx_tipo,cere_cd_ControleImp," & _
                "empr_cd_empresa,cere_bl_AlmoxCentral,cere_bl_ContrAlmoxarifado,cere_nr_TamNivel,cere_cd_EstrutSM)" & _
                " VALUES (" & CStr(XCodNovo) & ",'" & MskPcr.Text & "','" & FunTrataString(FunNulo(ResPadrao!descricao)) & "'," & _
                "'" & FunNulo(ResPadrao!responsav) & "','" & FunNulo(ResPadrao!endereco) & "'," & XLI_NIVELPCR & ",'A','" & ResPadrao!cod_pcr & "'," & _
                "" & XCodEmpresa & ",'N','N'," & XLI_TAMNIVEL & ",'" & ResPadrao!cod_pcr & "')"
        Conexao.Execute Sql

        ResPadrao.MoveNext
    Wend
    Call subGuardaUltimo("ulti_cd_pcr", CLng(XCodNovo))
    ResPadrao.Close
    
    '**********************************************
    'GravaBancos e preenche vetor de Conta Corrente
    '**********************************************
    PanMensagem.Caption = "Importando Bancos"
    subQOpenRecordset2 ResPadrao, "SELECT * FROM Banco", Estatico
    CamposBanco.ReDim 0, 0, 0, 7
    NumReg = 0

    While Not ResPadrao.EOF
        NumReg = NumReg + 1
        LblNReg.Caption = NumReg
        '**Sql = "INSERT INTO Bancos(banc_cd_codigo,banc_tx_descricao,banc_vl_linvalor,banc_vl_colvalor,banc_vl_linext,banc_vl_colext,banc_vl_linnom,banc_vl_colnom,banc_vl_lindata,banc_vl_coldata)" & _
                " VALUES (" & CInt(ResPadrao!codban) & ",'" & ResPadrao!Banco & "'," & ResPadrao!lval & "," & ResPadrao!colval & "," & ResPadrao!lext & "," & ResPadrao!colext & "," & ResPadrao!lnomi & "," & ResPadrao!colnomi & "," & ResPadrao!ldata & "," & ResPadrao!coldata & ")"
        '**Conexao.Execute Sql
        'No banco do Mfin pode existir contas diferente para o mesmo banco na mesma tabela
        SubQOpenRecordset XLO_QUALIFIN, "SELECT * FROM Bancos WHERE banc_cd_codigo= " & CInt(ResPadrao!CodBan) & "", Dinamico
        If XLO_QUALIFIN.EOF Then
            XLO_QUALIFIN.AddNew

            XLO_QUALIFIN!banc_cd_codigo = CInt(ResPadrao!CodBan)
            XLO_QUALIFIN!banc_tx_descricao = ResPadrao!Banco
            XLO_QUALIFIN!banc_vl_linvalor = 0.9
            XLO_QUALIFIN!banc_vl_colvalor = 13
            XLO_QUALIFIN!banc_vl_linext = 1.7
            XLO_QUALIFIN!banc_vl_colext = 2.5
            XLO_QUALIFIN!banc_vl_LinNom = 2.9
            XLO_QUALIFIN!banc_vl_colnom = 0.5
            XLO_QUALIFIN!banc_vl_lindata = 3.5
            XLO_QUALIFIN!banc_vl_coldata = 7.8

            XLO_QUALIFIN.Update
        End If
        XLO_QUALIFIN.Close

        'Cria um vetor com os dados das Contas Corretes
        'subInsereRegistroCampos Array(ResPadrao!codbanc, ResPadrao!Banco, ResPadrao!lval, ResPadrao!colval, ResPadrao!lext, ResPadrao!colext, ResPadrao!lnomi, ResPadrao!colnomi, ResPadrao!ldata, ResPadrao!coldata, ResPadrao!numage, ResPadrao!agencia, ResPadrao!conta_ban, ResPadrao!conta), Campos, 13
        subInsereRegistroCampos Array(ResPadrao!CodBan, ResPadrao!numage, ResPadrao!Agencia, ResPadrao!conta_ban, ResPadrao!Conta, ResPadrao!NUMBAN, ResPadrao!Banco), CamposBanco, 6

        ResPadrao.MoveNext
    Wend
    ResPadrao.Close

    '******************************************
    'Grava tabela de ContasCorrente do Qualifin
    '******************************************
    PanMensagem.Caption = "Importando Contas Corrente"
    NumReg = 0
    Sql = "UPDATE ContasCorrente SET CodVelho = Null"
    Conexao.Execute Sql
    For x = 0 To CamposBanco.UpperBound(1)
        NumReg = NumReg + 1
        LblNReg.Caption = NumReg
        'Pega a conta contabil da conta corrente
        SubQOpenRecordset ResPadrao, "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido='" & CamposBanco(x, 4) & "'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
        If Not ResPadrao.EOF Then
            XConta = ResPadrao!plco_cd_conta
        Else
            ResPadrao.Close
            SubQOpenRecordset ResPadrao, "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido='999996'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
            XConta = ResPadrao!plco_cd_conta
        End If
        ResPadrao.Close

        SubQOpenRecordset ResPadrao, "SELECT * FROM ContasCorrente WHERE coco_cd_codigo= -1", Dinamico
        ResPadrao.AddNew

        ResPadrao!banc_cd_codigo = CamposBanco(x, 0)
        ResPadrao!coco_tx_descricao = CamposBanco(x, 6)
        ResPadrao!coco_cd_agencia = CamposBanco(x, 1)
        ResPadrao!coco_nm_agencia = CamposBanco(x, 2)
        ResPadrao!coco_tx_conta = CamposBanco(x, 3)
        ResPadrao!plco_cd_conta = XConta
        ResPadrao!empr_cd_empresa = XCodEmpresa
        ResPadrao!CodVelho = CamposBanco(x, 5)

        ResPadrao.Update
        subSetaVal CamposBanco, x, 7, ResPadrao!coco_cd_codigo
        ResPadrao.MoveNext
    Next
    ResPadrao.Close

    '****************************************************
    'Grava os dados de ChequesCancelados e Versos Cheques
    '****************************************************
    PanMensagem.Caption = "Importando Cheques Cancelados"
    NumReg = 0
    For x = 0 To CamposBanco.UpperBound(1)
        NumReg = NumReg + 1
        LblNReg.Caption = NumReg
        subQOpenRecordset2 ResPadrao, "SELECT * FROM CheqCanc where numban = '" & CamposBanco(x, 5) & "'", Estatico
        While Not ResPadrao.EOF
            Sql = "INSERT INTO ChequesCancelados(coco_cd_codigo,chca_tx_numcheque,chca_dt_emissao,chca_vl_valor)" & _
                  " VALUES (" & CamposBanco(x, 7) & ",'" & ResPadrao!num_cheque & "'," & FunNuloData(ResPadrao!Dt_Emissao, NomeSgbd) & "," & FunTrataFloat(ResPadrao!VALOR) & ")"
            Conexao.Execute Sql

            ResPadrao.MoveNext
        Wend
        ResPadrao.Close

        subQOpenRecordset2 ResPadrao, "SELECT * FROM VersoChq where numban = '" & CamposBanco(x, 5) & "'", Estatico
        While Not ResPadrao.EOF
            'No Mfin é possível encontrar registros duplicados nessa tabela
            SubQOpenRecordset XLO_QUALIFIN, "SELECT * FROM VersoCheques WHERE coco_cd_codigo=" & CamposBanco(x, 7) & " AND vech_tx_numcheque='" & ResPadrao!num_cheque & "'", Dinamico
            If XLO_QUALIFIN.EOF Then
                XLO_QUALIFIN.AddNew

                XLO_QUALIFIN!coco_cd_codigo = CamposBanco(x, 7)
                XLO_QUALIFIN!vech_tx_numcheque = ResPadrao!num_cheque
                XLO_QUALIFIN!vech_tx_descricaonominal = FunNulo(ResPadrao!Nominal)
                XLO_QUALIFIN!vech_tx_descricaoverso = FunNulo(ResPadrao!Verso)

                XLO_QUALIFIN.Update
            End If
            XLO_QUALIFIN.Close

            ResPadrao.MoveNext
        Wend
        ResPadrao.Close
    Next

    'Abre Tabela de Desconto do Mfin
    PanMensagem.Caption = "Importando Descontos"
    subQOpenRecordset2 ResPadrao, "SELECT * FROM Desconto", Estatico
    CamposDesc.ReDim 0, 0, 0, 5
    'Descontos - Jogar os dados no vetor, pois serão utilizados por outras tabelas
    NumReg = 0
    While Not ResPadrao.EOF
        NumReg = NumReg + 1
        LblNReg.Caption = NumReg
        subInsereRegistroCampos Array(ResPadrao!codigo, ResPadrao!descricao, ResPadrao!Tipo, ResPadrao!conta_imp, ResPadrao!Cod_ativ), CamposDesc, 4

        ResPadrao.MoveNext
    Wend
    ResPadrao.Close
    
    subQOpenRecordset2 ResFonte, "SELECT * FROM Desconto", Estatico
    ResFonte.MoveFirst
    NumReg = 0
    Sql = "UPDATE DescontosImpostos SET CodVelho = Null"
    Conexao.Execute Sql
    Do While Not ResFonte.EOF
        NumReg = NumReg + 1
        LblNReg.Caption = NumReg
        'Pega a conta contabil do Desconto
        ContaRecDesp = ""
        SubQOpenRecordset ResPadrao, "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido='" & ResFonte!conta_imp & "'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
        If Not ResPadrao.EOF Then
            ContaRecDesp = FunNulo(ResPadrao!plco_cd_conta)
        End If
        ResPadrao.Close

        '****************************
        'Grava o Desconto no Qualifin
        '****************************
        'Verificar se o registro já existe no QualiAdmFin
'        XLT_SQL = "SELECT (SELECT desc_cd_desconto FROM DescontosImpostos WHERE " & _
'                "desc_tx_descricao = '" & ResFonte!Descricao & "' AND desc_tx_classe = 'D') as CODIGO "
        XLT_SQL = "SELECT desc_cd_desconto,CodVelho FROM DescontosImpostos WHERE " & _
                "desc_tx_descricao = '" & ResFonte!descricao & "' AND desc_tx_classe = 'D'"

        SubQOpenRecordset ResPadrao, XLT_SQL, Dinamico
'        If IsNull(ResPadrao!Codigo) Then
        If ResPadrao.EOF Then
            ResPadrao.Close
            SubQOpenRecordset ResPadrao, "SELECT * FROM DescontosImpostos WHERE desc_cd_desconto= -1", Dinamico
            ResPadrao.AddNew

            ResPadrao!desc_tx_descricao = ResFonte!descricao
            ResPadrao!desc_tx_tipo = ResFonte!Tipo
            ResPadrao!desc_tx_classe = "D"
            ResPadrao!desc_nr_atividade = ResFonte!Cod_ativ
            If ResFonte!Tipo = "ISS" Then
                ResPadrao!desc_tx_DiaRecolhimento = 5
                ResPadrao!desc_tx_tipobase = "1"
            ElseIf ResFonte!Tipo = "IRRF" Then
                ResPadrao!desc_tx_tipobase = "2"
            End If
            ResPadrao!CodVelho = ResFonte!codigo

            ResPadrao.Update
            'subSetaVal CamposDesc, x, 5, ResPadrao!desc_cd_desconto
        Else
            'ResPadrao.Edit
            ResPadrao!CodVelho = ResFonte!codigo
            'subSetaVal CamposDesc, x, 5, ResPadrao!Codigo
            ResPadrao.Update
        End If

        If ResFonte!Tipo = "ISS" Then
            CodIss = ResPadrao!desc_cd_desconto
        ElseIf ResFonte!Tipo = "IRRF" Then
            CodIrrf = ResPadrao!desc_cd_desconto
        End If

        '*********************************
        'Grava Tabela PlcDescontosImpostos
        '*********************************
        Sql = "INSERT INTO PlcDescontosImpostos (desc_cd_desconto,empr_cd_empresa,plco_cd_Conta) " & _
              "VALUES (" & CStr(ResPadrao!desc_cd_desconto) & "," & XCodEmpresa & ",'" & FunNulo(ContaRecDesp) & "')"

        ResPadrao.Close
        Conexao.Execute Sql
        ResFonte.MoveNext
    Loop

    'Abre Tabela de Imposto do Mfin
    PanMensagem.Caption = "Importando Impostos"
'    subQOpenRecordset2 ResPadrao, "SELECT * FROM Imposto", Estatico
'    Cont = ResPadrao.RecordCount
'    CamposImp.ReDim 0, 0, 0, 6
'    'Impostos - Jogar os dados no vetor, pois serão utilizados por outras tabelas
'    While Not ResPadrao.EOF
'        subInsereRegistroCampos Array(ResPadrao!Codigo, ResPadrao!Descricao, ResPadrao!Taxa, ResPadrao!CONTA, ResPadrao!Dia, ResPadrao!Fonte), CamposImp, 5
'
'        ResPadrao.MoveNext
'    Wend
'    ResPadrao.Close

    subQOpenRecordset2 ResFonte, "SELECT * FROM Imposto", Estatico
    If Not ResFonte.EOF Then ResFonte.MoveFirst
    NumReg = 0
    Do While Not ResFonte.EOF
        NumReg = NumReg + 1
        LblNReg.Caption = NumReg
        'Pega a conta contabil do Desconto
        ContaRecDesp = ""
        SubQOpenRecordset ResPadrao, "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido='" & ResFonte!Conta & "'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
        If Not ResPadrao.EOF Then
            ContaRecDesp = FunNulo(ResPadrao!plco_cd_conta)
        End If
        ResPadrao.Close

        '***************************
        'Grava o Imposto no Qualifin
        '***************************
        'Verificar se o registro já existe no QualiAdmFin
'        XLT_SQL = "SELECT (SELECT desc_cd_desconto FROM DescontosImpostos WHERE " & _
'                "desc_tx_descricao = '" & CamposImp(x, 1) & "' AND desc_tx_classe = 'I') as CODIGO "
        XLT_SQL = "SELECT * FROM DescontosImpostos WHERE " & _
                "desc_tx_descricao = '" & ResFonte!descricao & "' AND desc_tx_classe = 'I'"

        SubQOpenRecordset ResPadrao, XLT_SQL, Dinamico
        If ResPadrao.EOF Then
            'ResPadrao.Close
            'SubQOpenRecordset ResPadrao, "SELECT * FROM DescontosImpostos WHERE desc_cd_desconto= -1", Dinamico
            ResPadrao.AddNew

'        subInsereRegistroCampos Array(ResPadrao!Codigo, ResPadrao!Descricao, ResPadrao!Taxa, ResPadrao!CONTA, ResPadrao!Dia, ResPadrao!Fonte), CamposImp, 5
            ResPadrao!desc_tx_descricao = ResFonte!descricao
            ResPadrao!desc_vl_taxa = ResFonte!Taxa
            ResPadrao!desc_tx_classe = "I"
            ResPadrao!desc_tx_DiaRecolhimento = ResFonte!Dia
            If ResFonte!Fonte = "X" Then
                ResPadrao!desc_tx_fonte = "S"
            End If
            ResPadrao!CodVelho = ResFonte!codigo

            ResPadrao.Update
            'subSetaVal CamposDesc, x, 5, ResPadrao!desc_cd_desconto
        Else
            'ResPadrao.Edit
            ResPadrao!CodVelho = ResFonte!codigo
            'subSetaVal CamposDesc, x, 5, ResPadrao!Codigo
            ResPadrao.Update
        End If

        '*********************************
        'Grava Tabela PlcDescontosImpostos
        '*********************************
        Sql = "INSERT INTO PlcDescontosImpostos (desc_cd_desconto,empr_cd_empresa,plco_cd_Conta) " & _
              "VALUES (" & CStr(ResPadrao!desc_cd_desconto) & "," & XCodEmpresa & ",'" & FunNulo(ContaRecDesp) & "')"

        Conexao.Execute Sql
        ResPadrao.Close
        ResFonte.MoveNext
    Loop

    'Abre Tabela de DescontosAcrescimos do Mfin
    PanMensagem.Caption = "Importando Descontos/Acréscimos"
'    subQOpenRecordset2 ResPadrao, "SELECT * FROM DescAcre", Estatico
'    Cont = ResPadrao.RecordCount
'    CamposDescAcresc.ReDim 0, 0, 0, 5
'    'DescontosAcrescimos - Jogar os dados no vetor, pois serão utilizados por outras tabelas
'    While Not ResPadrao.EOF
'        subInsereRegistroCampos Array(ResPadrao!Codigo, ResPadrao!Descricao, ResPadrao!Taxa, ResPadrao!CONTA, ResPadrao!Tipo), CamposDescAcresc, 4
'
'        ResPadrao.MoveNext
'    Wend
'    ResPadrao.Close

    subQOpenRecordset2 ResFonte, "SELECT * FROM DescAcre", Estatico
    ResFonte.MoveFirst
    NumReg = 0
    Sql = "UPDATE DescontosAcrescimos SET CodVelho = Null"
    Conexao.Execute Sql
    Do While Not ResFonte.EOF
        NumReg = NumReg + 1
        LblNReg.Caption = NumReg
        'Pega a conta contabil do Desconto
        ContaRecDesp = ""
        SubQOpenRecordset ResPadrao, "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido='" & ResFonte!Conta & "'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
        If Not ResPadrao.EOF Then
            ContaRecDesp = FunNulo(ResPadrao!plco_cd_conta)
        End If
        ResPadrao.Close

        '****************************
        'Grava o Desconto no Qualifin
        '****************************
        'Verificar se o registro já existe no QualiAdmFin
'        XLT_SQL = "SELECT (SELECT deac_cd_descacresc FROM DescontosAcrescimos WHERE " & _
'                "deac_tx_descricao = '" & CamposDescAcresc(x, 1) & "' AND deac_tx_tipo = '" & CamposDescAcresc(x, 4) & "') as CODIGO "
        XLT_SQL = "SELECT * FROM DescontosAcrescimos WHERE " & _
                "deac_tx_descricao = '" & ResFonte!descricao & "' AND deac_tx_tipo = '" & ResFonte!Tipo & "'"

        SubQOpenRecordset ResPadrao, XLT_SQL, Estatico
        If ResPadrao.EOF Then
            'ResPadrao.Close

            'SubQOpenRecordset ResPadrao, "SELECT * FROM DescontosAcrescimos WHERE deac_cd_descacresc= -1", Dinamico
            ResPadrao.AddNew

'        subInsereRegistroCampos Array(ResPadrao!Codigo, ResPadrao!Descricao, ResPadrao!Taxa, ResPadrao!CONTA, ResPadrao!Tipo), CamposDescAcresc, 4
            ResPadrao!deac_tx_descricao = ResFonte!descricao
            If ResFonte!Taxa <> "" And Not IsNull(ResFonte!Taxa) Then
                ResPadrao!deac_vl_taxa = FunTrataFloat(ResFonte!Taxa)
            Else
                ResPadrao!deac_vl_taxa = 0
            End If
            ResPadrao!deac_tx_tipo = ResFonte!Tipo

            ResPadrao!CodVelho = ResFonte!codigo

            ResPadrao.Update
            'subSetaVal CamposDesc, x, 5, ResPadrao!desc_cd_desconto
        Else
            'ResPadrao.Edit
            ResPadrao!CodVelho = ResFonte!codigo
            'subSetaVal CamposDesc, x, 5, ResPadrao!Codigo
            ResPadrao.Update
        End If

        '***********************************
        'Grava Tabela PlcDescontosAcrescimos
        '***********************************
        Sql = "INSERT INTO PlcDescontosAcrescimos (deac_cd_descacresc,empr_cd_empresa,plco_cd_Conta) " & _
              "VALUES (" & CStr(ResPadrao!deac_cd_descacresc) & "," & XCodEmpresa & ",'" & FunNulo(ContaRecDesp) & "')"

        Conexao.Execute Sql
        ResPadrao.Close
        ResFonte.MoveNext
    Loop

    'Fornecedor - Jogar os dados no vetor, pois serão utilizados por outras tabelas
    PanMensagem.Caption = "Importando Fornecedores"
'    subQOpenRecordset2 ResPadrao, "SELECT * FROM Forneced", Estatico
'    CamposForn.ReDim 0, 0, 0, 28
'
'    While Not ResPadrao.EOF
'        subInsereRegistroCampos Array(
'0 -Resfonte!Codigo,
'1 -Resfonte!FANTASIA,
'2 -Resfonte!razao,
'3 -Resfonte!endereco,
'4 -Resfonte!Cidade,
'5 -Resfonte!estado,
'6 -Resfonte!cep,
'7 -Resfonte!fone, _
'8 -Resfonte!fax,
'9 -Resfonte!CGC,
'10-Resfonte!inscricao,
'11-Resfonte!contatoc,
'12-Resfonte!contatof,
'13-Resfonte!tipo_pag,
'14-Resfonte!Tipo,
'15-Resfonte!iss,
'16-Resfonte!irrf, _
'17-Resfonte!numban,
'18-Resfonte!Banco,
'19-Resfonte!numage,
'20-Resfonte!agencia,
'21-Resfonte!conta_ban,
'22-Resfonte!Credito,
'23-Resfonte!conta_cus,
'24-Resfonte!conta_adia,
'25-Resfonte!CR,
'26-Resfonte!Celular,
'27-Resfonte!icm), CamposForn, 27
'
'        ResPadrao.MoveNext
'    Wend
'    ResPadrao.Close

    subQOpenRecordset2 ResFonte, "SELECT * FROM Forneced", Estatico
    ResFonte.MoveFirst
    NumReg = 0
    Sql = "UPDATE FornClientes SET CodVelho1 = Null,CodVelho2 = Null"
    Conexao.Execute Sql
    '****************************************
    'Grava tabela de FornClientes do Qualifin
    '****************************************
    Do While Not ResFonte.EOF
        NumReg = NumReg + 1
        LblNReg.Caption = NumReg
        'Pega a conta contabil do Fornecedor
        ContaRecDesp = ""
        ContaCusto = ""
        ContaProvAdiant = ""
        Pcr = ""
        SubQOpenRecordset ResPadrao, "SELECT plco_cd_conta,plco_cd_codreduzido FROM PlanoContas WHERE (plco_cd_codreduzido='" & ResFonte!Credito & "' or plco_cd_codreduzido='" & ResFonte!conta_cus & "' or plco_cd_codreduzido='" & ResFonte!conta_adia & "')  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
        While Not ResPadrao.EOF
            If ResPadrao!plco_cd_CodReduzido = ResFonte!Credito Then
               ContaRecDesp = FunNulo(ResPadrao!plco_cd_conta)
            ElseIf ResPadrao!plco_cd_CodReduzido = ResFonte!conta_cus Then
               ContaCusto = FunNulo(ResPadrao!plco_cd_conta)
            ElseIf ResPadrao!plco_cd_CodReduzido = ResFonte!conta_adia Then
               ContaProvAdiant = FunNulo(ResPadrao!plco_cd_conta)
            End If
            ResPadrao.MoveNext
        Wend
        ResPadrao.Close

        'Pega CR do Fornecedor
        SubQOpenRecordset ResPadrao, "SELECT cere_cd_pcr FROM CentroResultados WHERE cere_cd_controleImp='" & ResFonte!Cr & "'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
        If Not ResPadrao.EOF Then
            Pcr = FunNulo(ResPadrao!cere_cd_Pcr)
        End If
        ResPadrao.Close

        If ResFonte!Tipo = "2" Or Len(ResFonte!CGC) = 11 Then
            'Len(ResFonte!CGC) = 11 solicitado por Newton por existirem muitas p. fisicas cadastrado como juridica
            XLT_TIPOPESSOA = "F"
            'If ResFonte!CGC <> "0" Then
            If FunConfereCPF(ResFonte!CGC) Then 'Válido
                XLT_CGCCPF = Mid(ResFonte!CGC, 1, 3) + "." + Mid(ResFonte!CGC, 4, 3) + "." + Mid(ResFonte!CGC, 7, 3) + "-" + Right(ResFonte!CGC, 2)
            Else
                XLT_CGCCPF = ""
            End If
        ElseIf ResFonte!Tipo = "1" Or ResFonte!Tipo = "" Then
            XLT_TIPOPESSOA = "J"
            'If ResFonte!CGC <> "0" Then
            If FunConfereCGC(ResFonte!CGC) Then 'Válido
                XLT_CGCCPF = Mid(ResFonte!CGC, 1, 2) + "." + Mid(ResFonte!CGC, 3, 3) + "." + Mid(ResFonte!CGC, 6, 3) + "/" + Mid(ResFonte!CGC, 9, 4) + "-" + Right(ResFonte!CGC, 2)
            Else
                XLT_CGCCPF = ""
            End If
        Else
            XLT_TIPOPESSOA = "3"
            'If ResFonte!CGC <> "0" Then
            If FunConfereCGC(ResFonte!CGC) Then 'Válido
                XLT_CGCCPF = Mid(ResFonte!CGC, 1, 2) + "." + Mid(ResFonte!CGC, 3, 3) + "." + Mid(ResFonte!CGC, 6, 3) + "/" + Mid(ResFonte!CGC, 9, 4) + "-" + Right(ResFonte!CGC, 2)
            Else
                XLT_CGCCPF = ""
            End If
        End If
        
        '******************************
        'Grava o Fornecedor no Qualifin
        '******************************
        'Verificar se o registro já existe no QualiAdmFin
        'XLT_SQL = "SELECT (SELECT focl_cd_forncli FROM fornclientes WHERE focl_tx_cgccpf = '" & XLT_CGCCPF & "' and focl_tx_classe = 'F') as CGC," & _
                    "(SELECT focl_cd_forncli FROM fornclientes WHERE focl_tx_RazaoSocial = '" & FunTrataString(FunNulo(ResFonte!Razao)) & "' and focl_tx_classe = 'F') as RAZAOSOCIAL," & _
                    "(SELECT focl_cd_forncli FROM fornclientes WHERE focl_tx_Fantasia = '" & FunTrataString((Mid(ResFonte!Fantasia, 1, 20))) & "' and focl_tx_classe = 'F') as FANTASIA"
        XLT_SQL = "SELECT (SELECT focl_cd_forncli FROM fornclientes WHERE focl_tx_cgccpf = '" & XLT_CGCCPF & "' and focl_tx_classe = 'F') as CGC"
        SubQOpenRecordset ResPadrao, XLT_SQL, Estatico
        If IsNull(ResPadrao!CGC) Then 'And IsNull(ResPadrao!RAZAOSOCIAL) Then 'And IsNull(ResPadrao!Fantasia) Then
            ResPadrao.Close
            SubQOpenRecordset ResPadrao, "SELECT * FROM FornClientes WHERE focl_cd_forncli= -1", Dinamico
            ResPadrao.AddNew

            ResPadrao!focl_tx_Classe = "F"
            ResPadrao!focl_tx_fantasia = (Mid(ResFonte!Fantasia, 1, 20))
            ResPadrao!focl_tx_RazaoSocial = ResFonte!Razao
            ResPadrao!focl_tx_endereco = ResFonte!endereco
            ResPadrao!focl_tx_cidade = ResFonte!Cidade
            ResPadrao!focl_tx_estado = ResFonte!estado
            ResPadrao!focl_tx_cep = ResFonte!cep
            ResPadrao!focl_tx_fone = ResFonte!fone
            ResPadrao!focl_tx_fax = ResFonte!Fax
            ResPadrao!focl_tx_iestadual = ResFonte!inscricao
            ResPadrao!focl_tx_contatoCom = ResFonte!contatoc
            ResPadrao!focl_tx_ContatoFin = ResFonte!contatof
            If ResFonte!tipo_pag <> "" And Not IsNull(ResFonte!tipo_pag) Then
                ResPadrao!focl_tx_TipoPag = (ResFonte!tipo_pag - 1)
            Else
                ResPadrao!focl_tx_TipoPag = "0"
            End If
            ResPadrao!focl_tx_tipo = XLT_TIPOPESSOA
            ResPadrao!focl_tx_CgcCpf = XLT_CGCCPF
            ResPadrao!focl_tx_Celular = ResFonte!Celular
            ResPadrao!focl_vl_Icms = ResFonte!icm

            ResPadrao!CodVelho1 = ResFonte!codigo

            ResPadrao.Update
            Dim XCodForn As String

            XCodForn = CStr(ResPadrao!focl_cd_forncli)
            'subSetaVal CamposForn, x, 26, ResPadrao!focl_cd_forncli

            '***************************
            'Grava ISS Tabela DesImpForn
            '***************************
            If ResFonte!iss <> "" And ResFonte!iss > 0 And CodIss > 0 Then
                Sql = "INSERT INTO DesImpForn (focl_cd_forncli, desc_cd_desconto,desi_vl_percentual) " & _
                      "VALUES (" & XCodForn & "," & CodIss & "," & ResFonte!iss & ")"

                Conexao.Execute Sql
            End If

            '****************************
            'Grava IRRF Tabela DesImpForn
            '****************************
            If ResFonte!irrf <> "" And ResFonte!irrf > 0 And CodIrrf > 0 Then
                Sql = "INSERT INTO DesImpForn (focl_cd_forncli, desc_cd_desconto,desi_vl_percentual) " & _
                      "VALUES (" & XCodForn & "," & CodIrrf & "," & FunTrataFloat(ResFonte!irrf) & ")"

                Conexao.Execute Sql
            End If
'        ElseIf Not IsNull(ResPadrao!CGC) Then
'            subSetaVal CamposForn, x, 26, ResPadrao!CGC
'        ElseIf Not IsNull(ResPadrao!RAZAOSOCIAL) Then
'            subSetaVal CamposForn, x, 26, ResPadrao!RAZAOSOCIAL
'        ElseIf Not IsNull(ResPadrao!FANTASIA) Then
'            subSetaVal CamposForn, x, 26, ResPadrao!FANTASIA
            
            ResPadrao.Close
            If XLT_CGCCPF = "" Then
                XLT_CGCCPF = Left((Mid(XCodForn, 1, 3) & "   "), 3) + "." + Left((Mid(XCodForn, 4, 3) & "   "), 3) + "." + Left((Mid(XCodForn, 7, 3) & "   "), 3) + "-" + Left((Mid(XCodForn, 10, 2) & "  "), 2)
                Sql = "UPDATE FornClientes SET focl_tx_cgccpf = '" & XLT_CGCCPF & "' WHERE focl_cd_forncli = " & CStr(XCodForn)
                Conexao.Execute Sql
            End If
        Else
            'If Not IsNull(ResPadrao!CGC) Then
                XCodForn = CStr(ResPadrao!CGC)
            'Else
            '    XCodForn = CStr(ResPadrao!RAZAOSOCIAL)
            'End If
            ResPadrao.Close
        End If

        '*****************************
        'Grava Tabela PlcCustosFornCli
        '*****************************
        'Sql = "INSERT INTO PlccustoForncli (focl_cd_forncli, empr_cd_empresa,plco_cd_ContaRecDesp,plco_cd_ContaCusto,plco_cd_contaprovadiant,cere_cd_pcr) " & _
              "VALUES (" & CamposForn(x, 26) & "," & XCodEmpresa & ",'" & FunNulo(ContaRecDesp) & "','" & FunNulo(ContaCusto) & "','" & FunNulo(ContaProvAdiant) & "','" & FunNulo(Pcr) & "')"
        'Conexao.Execute Sql
        'Verificar se já foi cadastrado
        XLT_SQL = "SELECT * FROM PlccustoForncli WHERE focl_cd_forncli=" & XCodForn & " AND empr_cd_empresa =" & XCodEmpresa & ""
        SubQOpenRecordset ResPadrao, XLT_SQL, Estatico
        If ResPadrao.EOF Then
            ResPadrao.AddNew
            ResPadrao!focl_cd_forncli = CLng(XCodForn)
            ResPadrao!empr_cd_empresa = XCodEmpresa
            ResPadrao!plco_cd_ContaRecDesp = FunNulo(ContaRecDesp)
            ResPadrao!plco_cd_ContaCusto = FunNulo(ContaCusto)
            ResPadrao!plco_cd_contaprovadiant = FunNulo(ContaProvAdiant)
            ResPadrao!cere_cd_Pcr = FunNulo(Pcr)
        End If
        ResPadrao.Update
        ResPadrao.Close

        '*************************************
        'Grava os dados do Banco do Fornecedor
        '*************************************
'REVER!!!!
'NÃO PRECISA ABRIR A TABELA DE BANCO DO DOS.
        
        'subQOpenRecordset2 ResPadrao, "SELECT * FROM Banco where codban = '" & CamposBanco(x, 0) & "'", Estatico
        subQOpenRecordset2 ResPadrao, "SELECT * FROM Banco where codban = '" & ResFonte!NUMBAN & "'", Estatico
'        If CamposForn(x, 17) <> Empty Then
        Dim XCodBan As String
        If Not ResPadrao.EOF Then
            XCodBan = ResPadrao!CodBan
            'subQOpenRecordset2 ResPadrao, "SELECT * FROM Banco where numban = '" & CamposForn(x, 17) & "'", Estatico
            SubQOpenRecordset ResPadrao, "SELECT * FROM Bancos where banc_cd_codigo = " & XCodBan, Estatico
            If ResPadrao.EOF Then
                'Gravar os dados em Bancos
                Sql = "INSERT INTO Bancos(banc_cd_codigo,banc_tx_descricao)" & _
                      " VALUES (" & XCodBan & ",'" & ResFonte!Banco & "')"
                Conexao.Execute Sql
            End If
            'Gravar os dados em Banco Fornecedor
            Sql = "INSERT INTO BancoFornecedor(focl_cd_forncli,banc_cd_codigo,bafo_cd_agencia,bafo_nm_agencia,bafo_nr_conta,bafo_tx_padrao,bafo_nr_Dac)" & _
                  " VALUES (" & XCodForn & "," & XCodBan & ",'" & FunNulo(ResFonte!numage) & "','" & ResFonte!Agencia & "','" & ResFonte!conta_ban & "','S', '" & ResFonte!Dac & "')"
            Conexao.Execute Sql

            ResPadrao.Close
        End If
        ResFonte.MoveNext
    Loop


    subQOpenRecordset2 ResFonte, "SELECT * FROM Cliente", Estatico
    ResFonte.MoveFirst
    'Clientes
    PanMensagem.Caption = "Importando Clientes"
    NumReg = 0
    Dim CGCCPF As String
    Dim xRazao As String
    Dim xFantasia As String
    Dim XEndereco As String
    Dim XCidade As String
    Dim xEstado  As String
    Dim xCep  As String
    Dim xFone  As String
    Dim xFax  As String
    Dim xIestadual  As String
    Dim xCodigo As String
    Do While Not ResFonte.EOF
        NumReg = NumReg + 1
        LblNReg.Caption = NumReg
        'Pega a conta contabil do Cliente
        If OptNao.Value = True Then 'Não possui o CAPI
            ContaRecDesp = ResFonte!Conta
            ContaCusto = ResFonte!conta_cus
            Pcr = ResFonte!Cr
            CGCCPF = ResFonte!CGC
            xRazao = ResFonte!Razao
            xFantasia = Mid(ResFonte!Fantasia, 1, 20)
            XEndereco = ResFonte!endereco
            XCidade = ResFonte!Cidade
            xEstado = ResFonte!estado
            xCep = ResFonte!cep
            xFone = ResFonte!fone
            xFax = ResFonte!Fax
            xIestadual = ResFonte!inscricao
            xCodigo = ResFonte!codigo
        Else
            ContaRecDesp = ""
            ContaCusto = ""
            Pcr = ""
            CGCCPF = FunNulo(ResFonte!CPCL_APTO)
            xRazao = ResFonte!CLIE_APTO
            xFantasia = Mid(ResFonte!CLIE_APTO, 1, 20)
            XEndereco = FunNulo(ResFonte!ENCO_APTO)
            XCidade = FunNulo(ResFonte!MUCO_APTO)
            xEstado = FunNulo(ResFonte!ESCO_APTO)
            xCep = FunNulo(ResFonte!CECO_APTO)
            xFone = FunNulo(ResFonte!FOCO_APTO)
            xFax = FunNulo(ResFonte!FORE_APTO)
            xIestadual = ""
            xCodigo = ResFonte!CODI_CLIE
        End If
        SubQOpenRecordset ResPadrao, "SELECT plco_cd_conta, plco_cd_codreduzido FROM PlanoContas WHERE (plco_cd_codreduzido='" & ContaRecDesp & "' or plco_cd_codreduzido='" & ContaCusto & "')  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
        While Not ResPadrao.EOF
            If ResPadrao!plco_cd_CodReduzido = ContaRecDesp Then
               ContaRecDesp = FunNulo(ResPadrao!plco_cd_conta)
            ElseIf ResPadrao!plco_cd_CodReduzido = ContaCusto Then
               ContaCusto = FunNulo(ResPadrao!plco_cd_conta)
            End If
            ResPadrao.MoveNext
        Wend
        ResPadrao.Close

        'Pega CR do Cliente
        SubQOpenRecordset ResPadrao, "SELECT cere_cd_pcr FROM CentroResultados WHERE cere_cd_controleImp='" & Pcr & "'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
        If Not ResPadrao.EOF Then
            Pcr = FunNulo(ResPadrao!cere_cd_Pcr)
        End If
        ResPadrao.Close

        If ResFonte!Tipo = "2" Or Len(CGCCPF) = 11 Then
            'Len(CamposCliente(x, 9)) = 11 solicitado por Newton por existirem muitas p. fisicas cadastrado como juridica
            XLT_TIPOPESSOA = "F"
            'If CGCCPF <> "0" Then
            If FunConfereCPF(CGCCPF) Then ' Válido
                XLT_CGCCPF = Mid(CGCCPF, 1, 3) + "." + Mid(CGCCPF, 4, 3) + "." + Mid(CGCCPF, 7, 3) + "-" + Right(CGCCPF, 2)
            Else
                XLT_CGCCPF = ""
            End If
        ElseIf ResFonte!Tipo = "1" Or ResFonte!Tipo = "" Then
            XLT_TIPOPESSOA = "J"
            'If CGCCPF <> "0" Then
            If FunConfereCGC(CGCCPF) Then 'Válido
                XLT_CGCCPF = Mid(CGCCPF, 1, 2) + "." + Mid(CGCCPF, 3, 3) + "." + Mid(CGCCPF, 6, 3) + "/" + Mid(CGCCPF, 9, 4) + "-" + Right(CGCCPF, 2)
            Else
                XLT_CGCCPF = ""
            End If
        End If

        '***************************
        'Grava o Cliente no Qualifin
        '***************************
        'Verificar se o registro já existe no QualiAdmFin
        'XLT_SQL = "SELECT (SELECT focl_cd_forncli FROM fornclientes WHERE focl_tx_cgccpf = '" & XLT_CGCCPF & "' and focl_tx_classe = 'C') as CGC," & _
                    "(SELECT focl_cd_forncli FROM fornclientes WHERE focl_tx_RazaoSocial = '" & FunTrataString(xRazao) & "' and focl_tx_classe = 'C') as RAZAOSOCIAL," & _
                    "(SELECT focl_cd_forncli FROM fornclientes WHERE focl_tx_Fantasia = '" & FunTrataString(xFantasia) & "' and focl_tx_classe = 'C') as FANTASIA"
        XLT_SQL = "SELECT (SELECT focl_cd_forncli FROM fornclientes WHERE focl_tx_cgccpf = '" & XLT_CGCCPF & "' and focl_tx_classe = 'C') as CGC"
        SubQOpenRecordset ResPadrao, XLT_SQL, Estatico
        If IsNull(ResPadrao!CGC) Then 'And IsNull(ResPadrao!RAZAOSOCIAL) Then 'And IsNull(ResPadrao!Fantasia) Then
            ResPadrao.Close
            SubQOpenRecordset ResPadrao, "SELECT * FROM FornClientes WHERE focl_cd_forncli= -1", Dinamico
            ResPadrao.AddNew

            ResPadrao!focl_tx_Classe = "C"
            ResPadrao!focl_tx_fantasia = xFantasia
            ResPadrao!focl_tx_RazaoSocial = xRazao
            ResPadrao!focl_tx_endereco = XEndereco
            ResPadrao!focl_tx_cidade = XCidade
            ResPadrao!focl_tx_estado = xEstado
            ResPadrao!focl_tx_cep = xCep
            ResPadrao!focl_tx_fone = xFone
            'ResPadrao!focl_tx_fax = xFax
            ResPadrao!focl_tx_fone1 = xFax
            ResPadrao!focl_tx_iestadual = xIestadual
            ResPadrao!focl_tx_tipo = XLT_TIPOPESSOA
            ResPadrao!focl_tx_CgcCpf = XLT_CGCCPF

            ResPadrao!CodVelho2 = xCodigo

            ResPadrao.Update
            XCodForn = CStr(ResPadrao!focl_cd_forncli)
            
            ResPadrao.Close
            If XLT_CGCCPF = "" Then
                XLT_CGCCPF = Left((Mid(XCodForn, 1, 3) & "   "), 3) + "." + Left((Mid(XCodForn, 4, 3) & "   "), 3) + "." + Left((Mid(XCodForn, 7, 3) & "   "), 3) + "-" + Left((Mid(XCodForn, 10, 2) & "  "), 2)
                Sql = "UPDATE FornClientes SET focl_tx_cgccpf = '" & XLT_CGCCPF & "' WHERE focl_cd_forncli = " & CStr(XCodForn)
                Conexao.Execute Sql
            End If
        Else
            'If Not IsNull(ResPadrao!CGC) Then
                XCodForn = CStr(ResPadrao!CGC)
            'Else
            '    XCodForn = CStr(ResPadrao!RAZAOSOCIAL)
            'End If
            ResPadrao.Close
        End If

        '*****************************
        'Grava Tabela PlcCustosFornCli
        '*****************************
        'Sql = "INSERT INTO PlccustoForncli (focl_cd_forncli, empr_cd_empresa,plco_cd_ContaRecDesp,plco_cd_ContaCusto,cere_cd_pcr) " & _
              "VALUES (" & CamposCliente(x, 15) & "," & XCodEmpresa & ",'" & FunNulo(ContaRecDesp) & "','" & FunNulo(ContaCusto) & "','" & FunNulo(Pcr) & "')"
        'Conexao.Execute Sql
        'Verificar se já foi cadastrado
        XLT_SQL = "SELECT * FROM PlccustoForncli WHERE focl_cd_forncli=" & XCodForn & " AND empr_cd_empresa =" & XCodEmpresa & ""
        SubQOpenRecordset ResPadrao, XLT_SQL, Estatico
        If ResPadrao.EOF Then
            ResPadrao.AddNew
            ResPadrao!focl_cd_forncli = CLng(XCodForn)
            ResPadrao!empr_cd_empresa = XCodEmpresa
            ResPadrao!plco_cd_ContaRecDesp = FunNulo(ContaRecDesp)
            ResPadrao!plco_cd_ContaCusto = FunNulo(ContaCusto)
            ResPadrao!plco_cd_contaprovadiant = FunNulo(ContaProvAdiant)
            ResPadrao!cere_cd_Pcr = FunNulo(Pcr)
        End If
        ResPadrao.Update
        ResPadrao.Close
        ResFonte.MoveNext
    Loop


    '*************************************************************************************
    '*******************************MOVIMENTAÇÃO******************************************
    '*************************************************************************************

    PanMensagem.Caption = "Importando Movimentação"
    '************************CONTAS A RECEBER***********************

    'subQOpenRecordset2 ResFonte, "SELECT * FROM Docsai order by Fatura", Estatico 'Prever fatura no sistema DOS
    If OptNao.Value = True Then
        subQOpenRecordset2 ResFonte, "SELECT distinct Cliente.CGC, Docsai.* FROM DocSai LEFT JOIN Cliente " & _
                    " ON DocSai.COD_FORN = Cliente.CODIGO ORDER BY DocSai.FATURA", Estatico 'Prever fatura no sistema DOS"
        CGCCPF = FunNulo(ResFonte!CGC)
    Else
        subQOpenRecordset2 ResFonte, "SELECT distinct Cliente.CPCL_APTO, Docsai.* FROM DocSai LEFT JOIN Cliente " & _
                    " ON DocSai.COD_FORN = Cliente.CODI_CLIE ORDER BY DocSai.FATURA", Estatico 'Prever fatura no sistema DOS"
        CGCCPF = FunNulo(ResFonte!CPCL_APTO)
    End If
    
    If Len(CGCCPF) = 11 Then
        If FunConfereCPF(CGCCPF) Then ' Válido
            XLT_CGCCPF = Mid(CGCCPF, 1, 3) + "." + Mid(CGCCPF, 4, 3) + "." + Mid(CGCCPF, 7, 3) + "-" + Right(CGCCPF, 2)
        Else
            XLT_CGCCPF = ""
        End If
    Else
        If FunConfereCGC(CGCCPF) Then 'Válido
            XLT_CGCCPF = Mid(CGCCPF, 1, 2) + "." + Mid(CGCCPF, 3, 3) + "." + Mid(CGCCPF, 6, 3) + "/" + Mid(CGCCPF, 9, 4) + "-" + Right(CGCCPF, 2)
        Else
            XLT_CGCCPF = ""
        End If
    End If
    
    ResFonte.MoveFirst
    PanMensagem.Caption = "Importando Contas a Receber"
    NumReg = 0
    Do While Not ResFonte.EOF
        NumReg = NumReg + 1
        LblNReg.Caption = NumReg
        
    '****************************************
    'Grava tabela de NotasFiscais do Qualifin
    '****************************************
        If ResFonte!Tipo_Doc <> "10" Then
            'Pegando o código do FORNECEDOR
            If IsNull(ResFonte!COD_FORN) Then
                SubQOpenRecordset ResChecar, "SELECT * FROM FornClientes WHERE focl_tx_RazaoSocial='" & ResFonte!Fornecedor & "' and focl_tx_Classe = 'C'", Estatico
            Else
                SubQOpenRecordset ResChecar, "SELECT * FROM FornClientes WHERE CodVelho2='" & CStr(ResFonte!COD_FORN) & "'", Estatico
                If ResChecar.EOF Then
                    ResChecar.Close
                    SubQOpenRecordset ResChecar, "SELECT * FROM FornClientes WHERE focl_tx_CGCCPF='" & XLT_CGCCPF & "' and focl_tx_Classe = 'C'", Estatico
                End If
            End If
            If ResChecar.EOF Then
                SubQOpenRecordset ResPadrao, "SELECT * FROM FornClientes WHERE focl_cd_forncli= -1", Dinamico
                ResPadrao.AddNew
    
                ResPadrao!focl_tx_Classe = "C"
                ResPadrao!focl_tx_fantasia = (Mid(ResFonte!Fornecedor, 1, 20))
                ResPadrao!focl_tx_RazaoSocial = ResFonte!Fornecedor
                ResPadrao!focl_tx_endereco = ""
                ResPadrao!focl_tx_cidade = ""
                ResPadrao!focl_tx_estado = ""
                ResPadrao!focl_tx_cep = ""
                ResPadrao!focl_tx_fone = ""
                ResPadrao!focl_tx_fax = ""
                ResPadrao!focl_tx_iestadual = ""
                ResPadrao!focl_tx_contatoCom = ""
                ResPadrao!focl_tx_ContatoFin = ""
                ResPadrao!focl_tx_TipoPag = "0"
                ResPadrao!focl_tx_tipo = "J"
                ResPadrao!focl_tx_CgcCpf = ""
                ResPadrao!focl_tx_Celular = ""
                'ResPadrao!focl_vl_Icms = ""
    
                ResPadrao!CodVelho2 = ""
    
                ResPadrao.Update
    
                XCodForn = CStr(ResPadrao!focl_cd_forncli)
                ResPadrao.Close
    
                XLT_CGCCPF = Left((Mid(XCodForn, 1, 3) & "   "), 3) + "." + Left((Mid(XCodForn, 4, 3) & "   "), 3) + "." + Left((Mid(XCodForn, 7, 3) & "   "), 3) + "-" + Left((Mid(XCodForn, 10, 2) & "  "), 2)
                Sql = "UPDATE FornClientes SET focl_tx_cgccpf = '" & XLT_CGCCPF & "' WHERE focl_cd_forncli = " & CStr(XCodForn)
                Conexao.Execute Sql
            Else
                XCodForn = CStr(ResChecar!focl_cd_forncli)
            End If
            ResChecar.Close
        Else
            XCodForn = ""
        End If
        '******* TIPO DO DOCUMENTO ********
        If ResFonte!Tipo_Doc = "12" Then
            SubQOpenRecordset ResChecar, "SELECT * FROM TipoDocumentos WHERE CodVelho = '01'", Estatico
        Else
            SubQOpenRecordset ResChecar, "SELECT * FROM TipoDocumentos WHERE CodVelho = '" & ResFonte!Tipo_Doc & "'", Estatico
        End If
        TipoDoc = ResChecar!tido_cd_TipoDoc
        ResChecar.Close

        '******* DISTIBUIÇÃO ********
        Distribuir = "N"
        If FunNulo(ResFonte!Fatura) <> "" Then
            subQOpenRecordset2 ResPadrao, "SELECT count(*) as TOTAL FROM Distribu where fatura = '" & ResFonte!Fatura & "' and D_C = 'C'", Estatico

            If ResPadrao!total > 1 Then
                Distribuir = "S"
            Else
                Distribuir = "N"
            End If
            ResPadrao.Close
        End If

        '******* TIPO DE FATURA ********
        XLT_FATURAPROX = ""
        XLT_FATURAANT = ""
        ResFonte.MoveNext
        If Not ResFonte.EOF And Not IsNull(ResFonte!Fatura) Then
            If Not IsNull(ResFonte!Fatura) Then
                XLT_FATURAPROX = ResFonte!Fatura
            End If
        End If
        ResFonte.MovePrevious

        ResFonte.MovePrevious
        If Not ResFonte.BOF Then
            If Not IsNull(ResFonte!Fatura) Then
                XLT_FATURAANT = ResFonte!Fatura
            End If
        End If
        ResFonte.MoveNext
        
        subQOpenRecordset2 ResPadrao, "SELECT * FROM Duplicat where mid(duplicata,1,6) = '" & ResFonte!Fatura & "' and D_C = 'C'", Estatico
        If ResPadrao.EOF Then 'Não possui Duplicatas
            TipoFatura = 4
            xNumFat = 0
        ElseIf XLT_FATURAPROX = ResFonte!Fatura Or XLT_FATURAANT = ResFonte!Fatura Then
            TipoFatura = 3
            
            '******* TIPO DO DOCUMENTO ********
            'No DOS era permitido tipos de documentos diferentes compondo uma única fatura. Isso não é permitido
            'na versão Windows. Autorizado por Newton, pegar o tipo do doc gravado na duplicata e replicar para os outros
            SubQOpenRecordset ResChecar, "SELECT * FROM TipoDocumentos WHERE CodVelho = '" & ResPadrao!Tipo_Doc & "'", Estatico
            TipoDocPrimeiroReg = ResChecar!tido_cd_TipoDoc
            ResChecar.Close
        ElseIf ResPadrao.RecordCount = 1 Then
            TipoFatura = 1
        ElseIf ResPadrao.RecordCount > 1 Then
            TipoFatura = 2
        End If
        
        If XLT_FATURAANT <> ResFonte!Fatura Then 'Se for igual já cadastrou as parcelas anteriormente
            If TipoFatura <> 4 Then
                xNumFat = FunPegaGuardaUltimo("F")
            Else
                xNumFat = 0
            End If
        End If
        
        ResPadrao.Close

        SubQOpenRecordset ResPadrao, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
        ResPadrao.AddNew

        If TipoFatura = "3" Then 'O tipo de documento deve ser o mesmo
            ResPadrao!tido_cd_TipoDoc = TipoDocPrimeiroReg
        Else
            ResPadrao!tido_cd_TipoDoc = TipoDoc
        End If
        If ResFonte!Status = "0" Then
            ResPadrao!nofi_tx_status = "P"
        ElseIf ResFonte!Status = "1" Then
            ResPadrao!nofi_tx_status = "C"
        ElseIf ResFonte!Status = "2" Then
            ResPadrao!nofi_tx_status = "R"
        End If
        ResPadrao!focl_cd_forncli = funNull(XCodForn)
        ResPadrao!nofi_nr_documento = Trim(Mid(ResFonte!NUM_DOC, 1, 14))
        ResPadrao!nofi_tx_serie = ResFonte!SERIE
        ResPadrao!nofi_dt_entrada = ResFonte!DT_ENTRADA
        If ResFonte!Dt_Emissao <> "" Then ResPadrao!nofi_dt_emissao = ResFonte!Dt_Emissao
        ResPadrao!nofi_tx_historico = ResFonte!Historico
        ResPadrao!nofi_vl_valor = ResFonte!VAL_DOC
        If ResFonte!CONTABIL = "#" Then ResPadrao!nofi_tx_contabil = "S"
        If ResFonte!ESTORNO = "#" Then ResPadrao!nofi_tx_estorno = "S"
        ResPadrao!nofi_tx_controle = Trim(Mid(ResFonte!recibo, 1, 14))
        ResPadrao!nofi_tx_tipomov = "E"
        ResPadrao!nofi_tx_distribuir = Distribuir
        ResPadrao!nofi_tx_tipofatura = TipoFatura
        ResPadrao!nofi_nr_fatura = xNumFat
        ResPadrao!empr_cd_empresa = XCodEmpresa

        ResPadrao.Update
        XLL_CODNOTA = ResPadrao!nofi_cd_notafiscal
'        subSetaVal CamposNF, x, 15, ResPadrao!nofi_cd_notafiscal
'        subSetaVal CamposNF, x, 16, ResPadrao!nofi_nr_fatura
        ResPadrao.Close

        '*************************
        'Grava Tabela Distribuição
        '*************************
        subQOpenRecordset2 ResPadrao, "SELECT * FROM Distribu where fatura = '" & ResFonte!Fatura & "' and D_C = 'C'", Estatico

        Dim xContaRD As String
        Dim xPCR_RD As String
        If ResPadrao.EOF Then 'Implementado
            'Se não foi contabilizado jogar na conta e no cr de auxílio
            If (ResFonte!Cr = "" Or IsNull(ResFonte!Cr)) And ResFonte!Conta <> "" Then
                xContaRD = ResFonte!Conta
                xPCR_RD = "999999"
'                subInsereRegistroCampos Array(CamposNF(x, 0), CamposNF(x, 4), "999999", CamposNF(x, 14), CamposNF(x, 9)), CamposDistrib, 4
            ElseIf (ResFonte!Conta = "" Or IsNull(ResFonte!Conta)) And ResFonte!Cr <> "" Then
                xContaRD = "999996"
                xPCR_RD = ResFonte!Cr
'                subInsereRegistroCampos Array(CamposNF(x, 0), CamposNF(x, 4), CamposNF(x, 13), "999996", CamposNF(x, 9)), CamposDistrib, 4
            ElseIf (ResFonte!Conta = "" Or IsNull(ResFonte!Conta)) And (ResFonte!Cr = "" Or IsNull(ResFonte!Cr)) Then
                xContaRD = "999996"
                xPCR_RD = "999999"
'                subInsereRegistroCampos Array(CamposNF(x, 0), CamposNF(x, 4), "999999", "999996", CamposNF(x, 9)), CamposDistrib, 4
            Else
                xContaRD = ResFonte!Conta
                xPCR_RD = ResFonte!Cr
'                subInsereRegistroCampos Array(CamposNF(x, 0), CamposNF(x, 4), CamposNF(x, 13), CamposNF(x, 14), CamposNF(x, 9)), CamposDistrib, 4
            End If
            'Pegando código da tabela de Plano de Contas
            SubQOpenRecordset ResChecar, "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido='" & xContaRD & "'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
            If ResChecar.EOF Then
                SubQOpenRecordset ResChecar, "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido='999996'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
            End If
            xContaRD = FunNulo(ResChecar!plco_cd_conta)
            ResChecar.Close
            'Pegando código da tabela de Centro de Resultados
            SubQOpenRecordset ResChecar, "SELECT cere_cd_pcr FROM CentroResultados WHERE cere_cd_controleImp='" & xPCR_RD & "'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
            If ResChecar.EOF Then
                SubQOpenRecordset ResChecar, "SELECT cere_cd_pcr FROM CentroResultados WHERE cere_cd_controleImp='999999'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
            End If
            xPCR_RD = FunNulo(ResChecar!cere_cd_Pcr)
            ResChecar.Close

            Sql = "INSERT INTO Distribuicao(cere_cd_pcr,plco_cd_conta,dist_vl_valor,nofi_cd_notafiscal)" & _
                    " VALUES ('" & xPCR_RD & "','" & xContaRD & "'," & FunTrataFloat(ResFonte!VAL_DOC) & "," & CStr(XLL_CODNOTA) & ")"
            Conexao.Execute Sql
        Else
            While Not ResPadrao.EOF
                xContaRD = ResPadrao!Conta
                xPCR_RD = ResPadrao!Cr
                'Pegando código da tabela de Plano de Contas
                SubQOpenRecordset ResChecar, "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido='" & xContaRD & "'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
                If ResChecar.EOF Then
                    SubQOpenRecordset ResChecar, "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido='999996'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
                End If
                xContaRD = FunNulo(ResChecar!plco_cd_conta)
                ResChecar.Close
                'Pegando código da tabela de Centro de Resultados
                SubQOpenRecordset ResChecar, "SELECT cere_cd_pcr FROM CentroResultados WHERE cere_cd_controleImp='" & xPCR_RD & "'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
                If ResChecar.EOF Then
                    SubQOpenRecordset ResChecar, "SELECT cere_cd_pcr FROM CentroResultados WHERE cere_cd_controleImp='999999'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
                End If
                xPCR_RD = FunNulo(ResChecar!cere_cd_Pcr)
                ResChecar.Close

                Sql = "INSERT INTO Distribuicao(cere_cd_pcr,plco_cd_conta,dist_vl_valor,nofi_cd_notafiscal)" & _
                        " VALUES ('" & xPCR_RD & "','" & xContaRD & "'," & FunTrataFloat(ResPadrao!VALOR) & "," & CStr(XLL_CODNOTA) & ")"
                Conexao.Execute Sql

                ResPadrao.MoveNext
            Wend
        End If
        ResPadrao.Close

        '************************
        'Grava Tabela DescontosNF
        '************************
        subQOpenRecordset2 ResPadrao, "SELECT * FROM DescFat where fatura = '" & ResFonte!Fatura & "' and D_C = 'C'", Estatico

        While Not ResPadrao.EOF
            SubQOpenRecordset ResChecar, "SELECT * FROM DescontosImpostos WHERE CodVelho='" & CStr(ResPadrao!codigo) & "'", Estatico
            XDesc = CStr(ResChecar!desc_cd_desconto)
            ResChecar.Close

            Sql = "INSERT INTO DescontosNF(desc_cd desconto,deen_dt prevrecolhimento,deen_dt_recolhimento,deen_nr_darfdam,deen_vl_valor,deen_nr_fatura)" & _
                    " VALUES (" & XDesc & "," & FunNuloData(ResPadrao!dt_prevrec, NomeSgbd) & "," & FunNuloData(ResPadrao!dt_recolhe, NomeSgbd) & ",'" & ResPadrao!darf_dam & "'," & FunTrataFloat(ResPadrao!VALOR) & "," & CStr(xNumFat) & ")"
            Conexao.Execute Sql
            ResPadrao.MoveNext
        Wend
        ResPadrao.Close

        '**************************
        'Grava Tabela de Duplicatas
        '**************************
        If TipoFatura <> "4" Then
            subQOpenRecordset2 ResPadrao, "SELECT * FROM Duplicat where mid(duplicata,1,6) = '" & ResFonte!Fatura & "' and D_C = 'C'  ORDER BY duplicata, descacre", Estatico
            While Not ResPadrao.EOF
                SubQOpenRecordset ResChecar, "SELECT * FROM ContasCorrente WHERE CodVelho='" & FunNulo(ResPadrao!banpag) & "'", Estatico
                If Not ResChecar.EOF Then
                    XCCorrente = CStr(ResChecar!coco_cd_codigo)
                Else
                    XCCorrente = ""
                End If
                ResChecar.Close
    
                If ResPadrao!concilia = "#" Then
                    XConcilia = ResPadrao!dt_pagto
                Else
                    XConcilia = ""
                End If
                'Pegar o código do Banco do Fornecedor
                XBForn = ""
    '            If ResPadrao!tipo_pag = "3" Or ResPadrao!tipo_pag = "4" Or ResPadrao!tipo_pag = "5" Then
    '                If Not IsNull(ResPadrao!cod_forn) Then
    '                    SubQOpenRecordset ResChecar, "SELECT bafo_cd_codigo FROM FornClientes LEFT JOIN BancoFornecedor ON Fornclientes.focl_cd_FornCli = BancoFornecedor.focl_cd_FornCli WHERE FornClientes.CodVelho='" & CStr(ResPadrao!cod_forn) & "'", Estatico
    '                    XBForn = CStr(ResChecar!bafo_cd_codigo)
    '                    ResChecar.Close
    '                End If
    '            End If
                If XLT_FATURAANT <> ResFonte!Fatura Then 'Se for igual já cadastrou as parcelas anteriormente
                    If ResPadrao!DESCACRE = "" Or IsNull(ResPadrao!DESCACRE) Then 'Se preenchido é um descacresc
                        SubQOpenRecordset XLO_QUALIFIN, "SELECT * FROM Duplicatas WHERE dupl_cd_duplicata= -1", Dinamico
                        XLO_QUALIFIN.AddNew
    
                        XLO_QUALIFIN!dupl_nr_duplicata = Mid(ResPadrao!DUPLICATA, 7, 1)
                        XLO_QUALIFIN!dupl_tx_debcred = ResPadrao!D_C
                        If ResPadrao!Status = "0" Then
                            XLO_QUALIFIN!dupl_tx_status = "P"
                        ElseIf ResPadrao!Status = "1" Then
                            XLO_QUALIFIN!dupl_tx_status = "C"
                        ElseIf ResPadrao!Status = "2" Then
                            XLO_QUALIFIN!dupl_tx_status = "R"
                            XLO_QUALIFIN!dupl_dt_pagrec = ResPadrao!dt_pagto
                            If ResPadrao!doc_pag <> "" And ResPadrao!doc_pag <> "C/C" Then
                                XLO_QUALIFIN!dupl_tx_docpagrec = ResPadrao!doc_pag
                            Else
                                XLO_QUALIFIN!dupl_tx_docpagrec = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
                            End If
                        End If
                        XLO_QUALIFIN!dupl_dt_vencimento = ResPadrao!dt_vencto
                        If ResPadrao!dt_PP <> "" Then
                            XLO_QUALIFIN!dupl_dt_ProcPagamento = ResPadrao!dt_PP
                        End If
                        If ResPadrao!ESTORNO = "#" Or ResPadrao!ESTORNO = "X" Then 'Estorno
                            XLO_QUALIFIN!dupl_tx_Estorno = "S"
                        End If
                        XLO_QUALIFIN!dupl_vl_valor = ResPadrao!VALOR
                        If XCCorrente <> "" Then
                            XLO_QUALIFIN!coco_cd_codigo = XCCorrente
                        End If
                        If ResPadrao!Tipo_Doc = "17" Or ResPadrao!Tipo_Doc = "17" Then
                            'Não deve existir contacorrente (Prestação de conta e trasnf. de custo)
                            XLO_QUALIFIN!coco_cd_codigo = Null
                        End If
                        XLO_QUALIFIN!dupl_tx_tipopagrec = ResPadrao!tipo_pag
                        If ResPadrao!CONTABIL = "#" Then XLO_QUALIFIN!dupl_tx_exportacontabilidade = "S"
                        If XConcilia = "1" Then
                            XLO_QUALIFIN!dupl_dt_concilia = ResPadrao!dt_pagto
                        End If
                        If XBForn <> "" Then
                            XLO_QUALIFIN!bafo_cd_codigo = XBForn
                        End If
                        XLO_QUALIFIN!dupl_nr_fatura = xNumFat
    
                        XLO_QUALIFIN.Update
                        
                        XLL_CODDUPL = XLO_QUALIFIN!dupl_cd_Duplicata
                        
    '                    '****CONTABILIDADE****
    '                    If XLO_QUALIFIN!dupl_tx_status = "R" Then
    '                        XLI_EMPRESATEMP = PCodEmpresa
    '                        DatEmpresas.Recordset.Bookmark = CboEmpresas.SelectedItem
    '                        PCodEmpresa = DatEmpresas.Recordset.Fields!empr_cd_empresa
    '                        SubContabilizarParcela XLO_QUALIFIN!dupl_cd_Duplicata, XLO_QUALIFIN!dupl_dt_pagrec, False
    '                        PCodEmpresa = XLI_EMPRESATEMP
    '                    End If
    '                    '*********************
                        XLO_QUALIFIN.Close
                    Else
                        '******************************
                        'Gravar a Tabela DuplDescAcresc
                        '******************************
                        SubQOpenRecordset ResChecar, "SELECT * FROM DescontosAcrescimos WHERE CodVelho='" & CStr(ResPadrao!DESCACRE) & "'", Estatico
                        XLI_DESCACRESC = CStr(ResChecar!deac_cd_descacresc)
                        ResChecar.Close
                          
                        If ResPadrao!VALOR < 0 Then
                            Sql = "INSERT INTO DuplDescAcresc(dupl_cd_Duplicata,deac_cd_DescAcresc,dude_vl_DescAcresc)" & _
                                    " VALUES (" & XLL_CODDUPL & "," & XLI_DESCACRESC & "," & FunTrataFloat(ResPadrao!VALOR * -1) & ")"
                        Else
                            Sql = "INSERT INTO DuplDescAcresc(dupl_cd_Duplicata,deac_cd_DescAcresc,dude_vl_DescAcresc)" & _
                                    " VALUES (" & XLL_CODDUPL & "," & XLI_DESCACRESC & "," & FunTrataFloat(ResPadrao!VALOR) & ")"
                        End If
                        
                        Conexao.Execute Sql
                    End If
                End If
                ResPadrao.MoveNext
            Wend
            ResPadrao.Close
        End If
        ResFonte.MoveNext
    Loop
    
    '**************************CONTAS A PAGAR************************
    'subQOpenRecordset2 ResFonte, "SELECT * FROM DocEnt order by fatura", Estatico 'Prever fatura no sistema DOS
    subQOpenRecordset2 ResFonte, "SELECT distinct FORNECED.CGC, DocEnt.* FROM DocEnt LEFT JOIN FORNECED " & _
                " ON DocEnt.COD_FORN = FORNECED.CODIGO ORDER BY DocEnt.FATURA", Estatico 'Prever fatura no sistema DOS
    
    ResFonte.MoveFirst
    PanMensagem.Caption = "Importando Contas a Pagar"
    NumReg = 0
    Do While Not ResFonte.EOF
        NumReg = NumReg + 1
        LblNReg.Caption = NumReg
        
    '****************************************
    'Grava tabela de NotasFiscais do Qualifin
    '****************************************
        'Dam, Darf e Inss, TB, TC não tem fornecedor
        If ResFonte!Tipo_Doc <> "25" And ResFonte!Tipo_Doc <> "27" And ResFonte!Tipo_Doc <> "14" And ResFonte!Tipo_Doc <> "15" And ResFonte!Tipo_Doc <> "10" Then
            'Pegando o código do FORNECEDOR
            If Not IsNull(ResFonte!CGC) Then
                If Len(ResFonte!CGC) = 11 Then
                    If FunConfereCPF(ResFonte!CGC) Then 'Válido
                        XLT_CGCCPF = Mid(ResFonte!CGC, 1, 3) + "." + Mid(ResFonte!CGC, 4, 3) + "." + Mid(ResFonte!CGC, 7, 3) + "-" + Right(ResFonte!CGC, 2)
                    Else
                        XLT_CGCCPF = ""
                    End If
                Else
                    If FunConfereCGC(ResFonte!CGC) Then 'Válido
                        XLT_CGCCPF = Mid(ResFonte!CGC, 1, 2) + "." + Mid(ResFonte!CGC, 3, 3) + "." + Mid(ResFonte!CGC, 6, 3) + "/" + Mid(ResFonte!CGC, 9, 4) + "-" + Right(ResFonte!CGC, 2)
                    Else
                        XLT_CGCCPF = ""
                    End If
                End If
            Else
                XLT_CGCCPF = ""
            End If
            
            If IsNull(ResFonte!COD_FORN) Then
                SubQOpenRecordset ResChecar, "SELECT * FROM FornClientes WHERE focl_tx_RazaoSocial='" & ResFonte!Fornecedor & "' and focl_tx_Classe = 'F'", Estatico
            Else
                SubQOpenRecordset ResChecar, "SELECT * FROM FornClientes WHERE CodVelho1='" & CStr(ResFonte!COD_FORN) & "'", Estatico
                If ResChecar.EOF Then
                    ResChecar.Close
                    SubQOpenRecordset ResChecar, "SELECT * FROM FornClientes WHERE focl_tx_CGCCPF='" & XLT_CGCCPF & "' and focl_tx_Classe = 'F'", Estatico
                End If
            End If
            If ResChecar.EOF Then
                SubQOpenRecordset ResPadrao, "SELECT * FROM FornClientes WHERE focl_cd_forncli= -1", Dinamico
                ResPadrao.AddNew
        
                ResPadrao!focl_tx_Classe = "F"
                ResPadrao!focl_tx_fantasia = (Mid(ResFonte!Fornecedor, 1, 20))
                ResPadrao!focl_tx_RazaoSocial = ResFonte!Fornecedor
                ResPadrao!focl_tx_endereco = ""
                ResPadrao!focl_tx_cidade = ""
                ResPadrao!focl_tx_estado = ""
                ResPadrao!focl_tx_cep = ""
                ResPadrao!focl_tx_fone = ""
                ResPadrao!focl_tx_fax = ""
                ResPadrao!focl_tx_iestadual = ""
                ResPadrao!focl_tx_contatoCom = ""
                ResPadrao!focl_tx_ContatoFin = ""
                ResPadrao!focl_tx_TipoPag = "0"
                ResPadrao!focl_tx_tipo = "J"
                ResPadrao!focl_tx_CgcCpf = ""
                ResPadrao!focl_tx_Celular = ""
                'ResPadrao!focl_vl_Icms = ""
            
                ResPadrao!CodVelho1 = ""
            
                ResPadrao.Update
                
                XCodForn = CStr(ResPadrao!focl_cd_forncli)
                ResPadrao.Close
                
                XLT_CGCCPF = Left((Mid(XCodForn, 1, 3) & "   "), 3) + "." + Left((Mid(XCodForn, 4, 3) & "   "), 3) + "." + Left((Mid(XCodForn, 7, 3) & "   "), 3) + "-" + Left((Mid(XCodForn, 10, 2) & "  "), 2)
                Sql = "UPDATE FornClientes SET focl_tx_cgccpf = '" & XLT_CGCCPF & "' WHERE focl_cd_forncli = " & CStr(XCodForn)
                Conexao.Execute Sql
            Else
                XCodForn = CStr(ResChecar!focl_cd_forncli)
            End If
            ResChecar.Close
        Else
            XCodForn = ""
        End If
        '******* TIPO DO DOCUMENTO ********
        SubQOpenRecordset ResChecar, "SELECT * FROM TipoDocumentos WHERE CodVelho = '" & ResFonte!Tipo_Doc & "'", Estatico
        TipoDoc = ResChecar!tido_cd_TipoDoc
        ResChecar.Close
            
        '******* DISTIBUIÇÃO ********
        Distribuir = "N"
        If FunNulo(ResFonte!Fatura) <> "" Then
            subQOpenRecordset2 ResPadrao, "SELECT count(*) as TOTAL FROM Distribu where fatura = '" & ResFonte!Fatura & "' and D_C = 'D'", Estatico
    
            If ResPadrao!total > 1 Then
                Distribuir = "S"
            Else
                Distribuir = "N"
            End If
            ResPadrao.Close
        End If
        
        '******* TIPO DE FATURA ********
        XLT_FATURAPROX = ""
        XLT_FATURAANT = ""
        ResFonte.MoveNext
        If Not ResFonte.EOF And Not IsNull(ResFonte!Fatura) Then
            If Not IsNull(ResFonte!Fatura) Then
                XLT_FATURAPROX = ResFonte!Fatura
            End If
        End If
        ResFonte.MovePrevious

        ResFonte.MovePrevious
        If Not ResFonte.BOF Then
            If Not IsNull(ResFonte!Fatura) Then
                XLT_FATURAANT = ResFonte!Fatura
            End If
        End If
        ResFonte.MoveNext
        
        subQOpenRecordset2 ResPadrao, "SELECT * FROM Duplicat where mid(duplicata,1,6) = '" & ResFonte!Fatura & "' and D_C = 'D'", Estatico
        If ResPadrao.EOF Then 'Não possui Duplicatas
            TipoFatura = 4
            xNumFat = 0
        ElseIf XLT_FATURAPROX = ResFonte!Fatura Or XLT_FATURAANT = ResFonte!Fatura Then
            TipoFatura = 3
            
            '******* TIPO DO DOCUMENTO ********
            'No DOS era permitido tipos de documentos diferentes compondo uma única fatura. Isso não é permitido
            'na versão Windows. Autorizado por Newton, pegar o tipo do doc gravado na duplicata e replicar para os outros
            SubQOpenRecordset ResChecar, "SELECT * FROM TipoDocumentos WHERE CodVelho = '" & ResPadrao!Tipo_Doc & "'", Estatico
            TipoDocPrimeiroReg = ResChecar!tido_cd_TipoDoc
            ResChecar.Close
        ElseIf ResPadrao.RecordCount = 1 Then
            TipoFatura = 1
        ElseIf ResPadrao.RecordCount > 1 Then
            TipoFatura = 2
        End If
        ResPadrao.Close

        If XLT_FATURAANT <> ResFonte!Fatura Then 'Se for igual já cadastrou as parcelas anteriormente
            If TipoFatura <> "4" Then
                xNumFat = FunPegaGuardaUltimo("F")
            Else
                xNumFat = 0
            End If
        End If

        SubQOpenRecordset ResPadrao, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
        ResPadrao.AddNew
        
        If TipoFatura = "3" Then  'O tipo de documento deve ser o mesmo
            ResPadrao!tido_cd_TipoDoc = TipoDocPrimeiroReg
        Else
            ResPadrao!tido_cd_TipoDoc = TipoDoc
        End If

        If ResFonte!Status = "0" Then
            ResPadrao!nofi_tx_status = "P"
        ElseIf ResFonte!Status = "1" Then
            ResPadrao!nofi_tx_status = "C"
        ElseIf ResFonte!Status = "2" Then
            ResPadrao!nofi_tx_status = "R"
        End If
        ResPadrao!focl_cd_forncli = funNull(XCodForn)
        ResPadrao!nofi_nr_documento = Trim(Mid(ResFonte!NUM_DOC, 1, 14))
        ResPadrao!nofi_tx_serie = ResFonte!SERIE
        ResPadrao!nofi_dt_entrada = ResFonte!DT_ENTRADA
        If ResFonte!Dt_Emissao <> "" Then ResPadrao!nofi_dt_emissao = ResFonte!Dt_Emissao
        ResPadrao!nofi_tx_historico = ResFonte!Historico
        If ResFonte!CONTABIL = "#" Then ResPadrao!nofi_tx_contabil = "S"
        If ResFonte!ESTORNO = "#" Then ResPadrao!nofi_tx_estorno = "S"
        ResPadrao!nofi_tx_controle = Trim(Mid(ResFonte!recibo, 1, 14))
        If ResFonte!Tipo_Doc = "25" Then 'Aviso de lançamento (DOS) Transf. Custo (Windows)
            If ResFonte!VAL_DOC < 0 Then
                ResPadrao!nofi_vl_valor = (ResFonte!VAL_DOC * -1)
                ResPadrao!nofi_tx_tipomov = "S"
            Else
                ResPadrao!nofi_tx_tipomov = "E"
            End If
        Else
            ResPadrao!nofi_tx_tipomov = "S"
            ResPadrao!nofi_vl_valor = ResFonte!VAL_DOC
        End If
        ResPadrao!nofi_tx_distribuir = Distribuir
        ResPadrao!nofi_tx_tipofatura = TipoFatura
        ResPadrao!nofi_nr_fatura = xNumFat
        ResPadrao!empr_cd_empresa = XCodEmpresa
        
        ResPadrao.Update
        XLL_CODNOTA = ResPadrao!nofi_cd_notafiscal
        ResPadrao.Close
        '*************************
        'Grava Tabela Distribuição
        '*************************
        subQOpenRecordset2 ResPadrao, "SELECT * FROM Distribu where fatura = '" & ResFonte!Fatura & "' and D_C = 'D'", Estatico

        If ResPadrao.EOF Then 'Implementado
            'Se não foi contabilizado jogar na conta e no cr de auxílio
            If (ResFonte!Cr = "" Or IsNull(ResFonte!Cr)) And ResFonte!Conta <> "" Then
                xContaRD = ResFonte!Conta
                xPCR_RD = "999999"
'                subInsereRegistroCampos Array(CamposNF(x, 0), CamposNF(x, 4), "999999", CamposNF(x, 14), CamposNF(x, 9)), CamposDistrib, 4
            ElseIf (ResFonte!Conta = "" Or IsNull(ResFonte!Conta)) And ResFonte!Cr <> "" Then
                xContaRD = "999996"
                xPCR_RD = ResFonte!Cr
'                subInsereRegistroCampos Array(CamposNF(x, 0), CamposNF(x, 4), CamposNF(x, 13), "999996", CamposNF(x, 9)), CamposDistrib, 4
            ElseIf (ResFonte!Conta = "" Or IsNull(ResFonte!Conta)) And (ResFonte!Cr = "" Or IsNull(ResFonte!Cr)) Then
                xContaRD = "999996"
                xPCR_RD = "999999"
'                subInsereRegistroCampos Array(CamposNF(x, 0), CamposNF(x, 4), "999999", "999996", CamposNF(x, 9)), CamposDistrib, 4
            Else
                xContaRD = ResFonte!Conta
                xPCR_RD = ResFonte!Cr
'                subInsereRegistroCampos Array(CamposNF(x, 0), CamposNF(x, 4), CamposNF(x, 13), CamposNF(x, 14), CamposNF(x, 9)), CamposDistrib, 4
            End If
            'Pegando código da tabela de Plano de Contas
            SubQOpenRecordset ResChecar, "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido='" & xContaRD & "'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
            If ResChecar.EOF Then
                SubQOpenRecordset ResChecar, "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido='999996'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
            End If
            xContaRD = FunNulo(ResChecar!plco_cd_conta)
            ResChecar.Close
            'Pegando código da tabela de Centro de Resultados
            SubQOpenRecordset ResChecar, "SELECT cere_cd_pcr FROM CentroResultados WHERE cere_cd_controleImp='" & xPCR_RD & "'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
            If ResChecar.EOF Then
                SubQOpenRecordset ResChecar, "SELECT cere_cd_pcr FROM CentroResultados WHERE cere_cd_controleImp='999999'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
            End If
            xPCR_RD = FunNulo(ResChecar!cere_cd_Pcr)
            ResChecar.Close
            
            Sql = "INSERT INTO Distribuicao(cere_cd_pcr,plco_cd_conta,dist_vl_valor,nofi_cd_notafiscal)" & _
                    " VALUES ('" & xPCR_RD & "','" & xContaRD & "'," & FunTrataFloat(ResFonte!VAL_DOC) & "," & CStr(XLL_CODNOTA) & ")"
            Conexao.Execute Sql
        Else
            While Not ResPadrao.EOF
                xContaRD = FunNulo(ResPadrao!Conta)
                xPCR_RD = FunNulo(ResPadrao!Cr)
                'Pegando código da tabela de Plano de Contas
                SubQOpenRecordset ResChecar, "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido='" & xContaRD & "'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
                If ResChecar.EOF Then
                    SubQOpenRecordset ResChecar, "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido='999996' AND empr_cd_empresa = " & XCodEmpresa & " ", Estatico
                End If
                xContaRD = FunNulo(ResChecar!plco_cd_conta)
                ResChecar.Close
                'Pegando código da tabela de Centro de Resultados
                SubQOpenRecordset ResChecar, "SELECT cere_cd_pcr FROM CentroResultados WHERE cere_cd_controleImp='" & xPCR_RD & "'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
                If ResChecar.EOF Then
                    SubQOpenRecordset ResChecar, "SELECT cere_cd_pcr FROM CentroResultados WHERE cere_cd_controleImp='999999' AND empr_cd_empresa = " & XCodEmpresa & "", Estatico
                End If
                xPCR_RD = FunNulo(ResChecar!cere_cd_Pcr)
                ResChecar.Close
                
                Sql = "INSERT INTO Distribuicao(cere_cd_pcr,plco_cd_conta,dist_vl_valor,nofi_cd_notafiscal)" & _
                        " VALUES ('" & xPCR_RD & "','" & xContaRD & "'," & FunTrataFloat(ResPadrao!VALOR) & "," & CStr(XLL_CODNOTA) & ")"
                Conexao.Execute Sql
                
                ResPadrao.MoveNext
            Wend
        End If
        ResPadrao.Close
        
        '************************
        'Grava Tabela DescontosNF
        '************************
        subQOpenRecordset2 ResPadrao, "SELECT * FROM DescFat where fatura = '" & ResFonte!Fatura & "' and D_C = 'D'", Estatico

        While Not ResPadrao.EOF
            SubQOpenRecordset ResChecar, "SELECT * FROM DescontosImpostos WHERE CodVelho='" & CStr(ResPadrao!codigo) & "'", Estatico
            XDesc = CStr(ResChecar!desc_cd_desconto)
            ResChecar.Close
            
            Sql = "INSERT INTO DescontosNF(desc_cd_desconto,deen_dt_prevrecolhimento,deen_dt_recolhimento,deen_nr_darfdam,deen_vl_valor,deen_nr_fatura)" & _
                    " VALUES (" & XDesc & "," & FunNuloData(ResPadrao!dt_prevrec, NomeSgbd) & "," & FunNuloData(ResPadrao!dt_recolhe, NomeSgbd) & ",'" & ResPadrao!darf_dam & "'," & FunTrataFloat(ResPadrao!VALOR) & "," & CStr(xNumFat) & ")"
            Conexao.Execute Sql
            ResPadrao.MoveNext
        Wend
        ResPadrao.Close
            
        '**************************
        'Grava Tabela de Duplicatas
        '**************************
        
        If TipoFatura <> "4" Then
            subQOpenRecordset2 ResPadrao, "SELECT * FROM Duplicat where mid(duplicata,1,6) = '" & ResFonte!Fatura & "' and D_C = 'D'  ORDER BY duplicata, descacre", Estatico
            While Not ResPadrao.EOF
                SubQOpenRecordset ResChecar, "SELECT * FROM ContasCorrente WHERE CodVelho='" & FunNulo(ResPadrao!banpag) & "'", Estatico
                If Not ResChecar.EOF Then
                    XCCorrente = CStr(ResChecar!coco_cd_codigo)
                Else
                    XCCorrente = ""
                End If
                ResChecar.Close
    
                If ResPadrao!concilia = "#" Then
                    XConcilia = ResPadrao!dt_pagto
                Else
                    XConcilia = ""
                End If
                'Pegar o código do Banco do Fornecedor
                If ResPadrao!tipo_pag = "3" Or ResPadrao!tipo_pag = "4" Or ResPadrao!tipo_pag = "5" Then
                    If Not IsNull(ResPadrao!COD_FORN) Then
                        SubQOpenRecordset ResChecar, "SELECT bafo_cd_codigo FROM FornClientes LEFT JOIN BancoFornecedor ON Fornclientes.focl_cd_FornCli = BancoFornecedor.focl_cd_FornCli WHERE FornClientes.CodVelho1='" & CStr(ResPadrao!COD_FORN) & "'", Estatico
                        If Not ResChecar.EOF Then
                            XBForn = FunNulo(ResChecar!bafo_cd_codigo)
                        End If
                        ResChecar.Close
                    End If
                Else
                    XBForn = ""
                End If
                If XLT_FATURAANT <> ResFonte!Fatura Then 'Se for igual já cadastrou as parcelas anteriormente
                    If (ResPadrao!DESCACRE = "") Or IsNull(ResPadrao!DESCACRE) Then 'Se preenchido é um descacresc
                        SubQOpenRecordset XLO_QUALIFIN, "SELECT * FROM Duplicatas WHERE dupl_cd_duplicata= -1", Dinamico
                        XLO_QUALIFIN.AddNew
                            
                        XLO_QUALIFIN!dupl_nr_duplicata = Mid(ResPadrao!DUPLICATA, 7, 1)
                        XLO_QUALIFIN!dupl_tx_debcred = ResPadrao!D_C
                        If ResPadrao!Status = "0" Then
                            XLO_QUALIFIN!dupl_tx_status = "P"
                        ElseIf ResPadrao!Status = "1" Then
                            XLO_QUALIFIN!dupl_tx_status = "C"
                        ElseIf ResPadrao!Status = "2" Then
                            XLO_QUALIFIN!dupl_tx_status = "R"
                            XLO_QUALIFIN!dupl_dt_pagrec = ResPadrao!dt_pagto
                            If ResPadrao!doc_pag <> "" And ResPadrao!doc_pag <> "D/C" Then
                                XLO_QUALIFIN!dupl_tx_docpagrec = ResPadrao!doc_pag
                            Else
                                XLO_QUALIFIN!dupl_tx_docpagrec = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
                            End If
                        End If
                        XLO_QUALIFIN!dupl_dt_vencimento = ResPadrao!dt_vencto
                        If ResPadrao!dt_PP <> "" Then
                            XLO_QUALIFIN!dupl_dt_ProcPagamento = ResPadrao!dt_PP
                        End If
                        If ResPadrao!ESTORNO = "#" Or ResPadrao!ESTORNO = "X" Then 'Estorno
                            XLO_QUALIFIN!dupl_vl_valor = ResPadrao!VALOR
                            XLO_QUALIFIN!dupl_tx_Estorno = "S"
                        Else
                            If ResPadrao!Tipo_Doc = "25" Then 'Aviso de lançamento (DOS) Transf. Custo (Windows)
                                If ResPadrao!VALOR < 0 Then
                                    XLO_QUALIFIN!dupl_vl_valor = (ResPadrao!VALOR * -1)
                                Else
                                    XLO_QUALIFIN!dupl_tx_debcred = "C"
                                End If
                            Else
                                XLO_QUALIFIN!dupl_vl_valor = (ResPadrao!VALOR * -1) 'Nos dados do DOS a duplicata a pagar era negativo
                            End If
                        End If
                        
                        If XCCorrente <> "" Then
                            XLO_QUALIFIN!coco_cd_codigo = XCCorrente
                        End If
                        If ResPadrao!Tipo_Doc = "17" Or ResPadrao!Tipo_Doc = "25" Then
                            'Não deve existir contacorrente (Prestação de conta e trasnf. de custo)
                            XLO_QUALIFIN!coco_cd_codigo = Null
                        End If
                        XLO_QUALIFIN!dupl_tx_tipopagrec = ResPadrao!tipo_pag
                        If ResPadrao!CONTABIL = "#" Then XLO_QUALIFIN!dupl_tx_exportacontabilidade = "S"
                        If XConcilia = "1" Then
                            XLO_QUALIFIN!dupl_dt_concilia = ResPadrao!dt_pagto
                        End If
                        If XBForn <> "" Then
                            XLO_QUALIFIN!bafo_cd_codigo = XBForn
                        End If
                        XLO_QUALIFIN!dupl_nr_fatura = xNumFat
                        
                        XLO_QUALIFIN.Update
                        
                        XLL_CODDUPL = XLO_QUALIFIN!dupl_cd_Duplicata
                        
    '                    '****CONTABILIDADE****
    '                    If XLO_QUALIFIN!dupl_tx_status = "R" Then
    '                        XLI_EMPRESATEMP = PCodEmpresa
    '                        DatEmpresas.Recordset.Bookmark = CboEmpresas.SelectedItem
    '                        PCodEmpresa = DatEmpresas.Recordset.Fields!empr_cd_empresa
    '                        SubContabilizarParcela XLO_QUALIFIN!dupl_cd_Duplicata, XLO_QUALIFIN!dupl_dt_pagrec, False
    '                        PCodEmpresa = XLI_EMPRESATEMP
    '                    End If
    '                    '*********************
                        XLO_QUALIFIN.Close
                    Else
                        '******************************
                        'Gravar a Tabela DuplDescAcresc
                        '******************************
                        SubQOpenRecordset ResChecar, "SELECT * FROM DescontosAcrescimos WHERE CodVelho='" & CStr(ResPadrao!DESCACRE) & "'", Estatico
                        XLI_DESCACRESC = CStr(ResChecar!deac_cd_descacresc)
                        XLT_DESCACRESC = ResChecar!deac_tx_tipo
                        ResChecar.Close
                        
                        If ResPadrao!VALOR < 0 Then
                            Sql = "INSERT INTO DuplDescAcresc(dupl_cd_Duplicata,deac_cd_DescAcresc,dude_vl_DescAcresc)" & _
                                    " VALUES (" & XLL_CODDUPL & "," & XLI_DESCACRESC & "," & FunTrataFloat(ResPadrao!VALOR * -1) & ")"
                        Else
                            Sql = "INSERT INTO DuplDescAcresc(dupl_cd_Duplicata,deac_cd_DescAcresc,dude_vl_DescAcresc)" & _
                                    " VALUES (" & XLL_CODDUPL & "," & XLI_DESCACRESC & "," & FunTrataFloat(ResPadrao!VALOR) & ")"
                        End If
                        Conexao.Execute Sql
                    End If
                End If
                ResPadrao.MoveNext
            Wend
            ResPadrao.Close
        End If
        ResFonte.MoveNext
    Loop
            
    '***********************************************
    'VERIFICAR OS CASOS DE DUPLICATAS SEM NOTAFISCAL
    '***********************************************
    'subQOpenRecordset2 ResPadrao, "SELECT * FROM DUPLICAT LEFT JOIN DOCSAI ON DOCSAI.FATURA = MID(DUPLICAT.DUPLICATA,1,6) " & _
                                    " WHERE FATURA IS NULL ORDER BY duplicata", Estatico
    subQOpenRecordset2 ResPadrao, "SELECT DUPLICAT.* FROM DUPLICAT LEFT JOIN DOCENT ON MID(DUPLICAT.DUPLICATA,1,6)= DOCENT.FATURA " & _
                                    " WHERE (Fatura Is Null AND D_C = 'D') ORDER BY duplicata, descacre" & _
                                    " UNION " & _
                                    " SELECT DUPLICAT.* FROM DUPLICAT LEFT JOIN DOCSAI ON MID(DUPLICAT.DUPLICATA,1,6)= DOCSAI.FATURA " & _
                                    " WHERE (FATURA IS NULL AND D_C = 'C') ORDER BY duplicata, descacre", Estatico
                                    
    PanMensagem.Caption = "Importando Duplicatas sem NF"
    NumReg = 0
    While Not ResPadrao.EOF
        NumReg = NumReg + 1
        LblNReg.Caption = NumReg
        '//////////////NOTA FISCAL/////////////////
        If ResPadrao!DESCACRE = "" Then  'Se preenchido é um descacresc e não deve gerar uma nota
            xNumFat = FunPegaGuardaUltimo("F")
            XLT_NUMDOC = Format(FunPegaGuardaUltimo("D"), "A000000000")
        
            '******* TIPO DO DOCUMENTO ********
            SubQOpenRecordset ResChecar, "SELECT * FROM TipoDocumentos WHERE CodVelho = '" & ResPadrao!Tipo_Doc & "'", Estatico
            TipoDoc = ResChecar!tido_cd_TipoDoc
            ResChecar.Close
            
            'Pegando o código do FORNECEDOR
            If IsNull(ResPadrao!COD_FORN) Then
                SubQOpenRecordset ResChecar, "SELECT * FROM FornClientes WHERE focl_tx_RazaoSocial='" & CStr(ResPadrao!Fornecedor) & "'", Estatico
            Else
                If ResPadrao!D_C = "D" Then
                    SubQOpenRecordset ResChecar, "SELECT * FROM FornClientes WHERE CodVelho1='" & CStr(ResPadrao!COD_FORN) & "'", Estatico
                Else
                    SubQOpenRecordset ResChecar, "SELECT * FROM FornClientes WHERE CodVelho2='" & CStr(ResPadrao!COD_FORN) & "'", Estatico
                End If
            End If
            If ResChecar.EOF Then
                SubQOpenRecordset XLO_QUALIFIN, "SELECT * FROM FornClientes WHERE focl_cd_forncli= -1", Dinamico
                XLO_QUALIFIN.AddNew
        
                If ResPadrao!D_C = "D" Then
                    XLO_QUALIFIN!focl_tx_Classe = "F"
                    XLO_QUALIFIN!CodVelho1 = ""
                Else
                    XLO_QUALIFIN!focl_tx_Classe = "C"
                    XLO_QUALIFIN!CodVelho2 = ""
                End If
                XLO_QUALIFIN!focl_tx_fantasia = (Mid(ResFonte!Fornecedor, 1, 20))
                XLO_QUALIFIN!focl_tx_RazaoSocial = ResFonte!Fornecedor
                XLO_QUALIFIN!focl_tx_endereco = ""
                XLO_QUALIFIN!focl_tx_cidade = ""
                XLO_QUALIFIN!focl_tx_estado = ""
                XLO_QUALIFIN!focl_tx_cep = ""
                XLO_QUALIFIN!focl_tx_fone = ""
                XLO_QUALIFIN!focl_tx_fax = ""
                XLO_QUALIFIN!focl_tx_iestadual = ""
                XLO_QUALIFIN!focl_tx_contatoCom = ""
                XLO_QUALIFIN!focl_tx_ContatoFin = ""
                XLO_QUALIFIN!focl_tx_TipoPag = "0"
                XLO_QUALIFIN!focl_tx_tipo = "J"
                XLO_QUALIFIN!focl_tx_CgcCpf = ""
                XLO_QUALIFIN!focl_tx_Celular = ""
                XLO_QUALIFIN!focl_vl_Icms = ""
            
                XLO_QUALIFIN.Update
                
                XCodForn = CStr(XLO_QUALIFIN!focl_cd_forncli)
                XLT_CGCCPF = Mid(XLO_QUALIFIN!focl_cd_forncli, 1, 3) + "." + Mid(XLO_QUALIFIN!focl_cd_forncli, 4, 3) + "." + Mid(XLO_QUALIFIN!focl_cd_forncli, 7, 3) + "-" + Mid(XLO_QUALIFIN!focl_cd_forncli, 10, 2)
                Sql = "UPDATE FornClientes SET focl_tx_cgccpf = '" & XLT_CGCCPF & "' WHERE focl_cd_forncli = " & CStr(XCodForn)
                Conexao.Execute Sql
            Else
                XCodForn = CStr(XLO_QUALIFIN!focl_cd_forncli)
            End If
            ResChecar.Close
            XLO_QUALIFIN.Close
        
            
            SubQOpenRecordset XLO_QUALIFIN, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
            XLO_QUALIFIN.AddNew
            
            If ResPadrao!Status = "0" Then
                XLO_QUALIFIN!nofi_tx_status = "P"
            ElseIf ResPadrao!Status = "1" Then
                XLO_QUALIFIN!nofi_tx_status = "C"
            ElseIf ResPadrao!Status = "2" Then
                XLO_QUALIFIN!nofi_tx_status = "R"
            End If
            XLO_QUALIFIN!tido_cd_TipoDoc = TipoDoc
            XLO_QUALIFIN!focl_cd_forncli = XCodForn
            XLO_QUALIFIN!nofi_nr_documento = XLT_NUMDOC
            XLO_QUALIFIN!nofi_tx_serie = "U"
            XLO_QUALIFIN!nofi_dt_entrada = ResPadrao!DT_ENTRADA
            XLO_QUALIFIN!nofi_dt_emissao = ResPadrao!DT_ENTRADA
            XLO_QUALIFIN!nofi_tx_historico = "PARCELA IMPORTADA DO MFIN SEM NOTA FISCAL"
            XLO_QUALIFIN!nofi_vl_valor = ResPadrao!VALOR
            If ResPadrao!CONTABIL = "#" Then XLO_QUALIFIN!nofi_tx_contabil = "S"
            If ResPadrao!ESTORNO = "#" Then XLO_QUALIFIN!nofi_tx_estorno = "S"
            If REPADRAO!D_C = "C" Then
                XLO_QUALIFIN!nofi_tx_tipomov = "E"
            Else
                XLO_QUALIFIN!nofi_tx_tipomov = "S"
            End If
            XLO_QUALIFIN!nofi_tx_distribuir = "N"
            XLO_QUALIFIN!nofi_tx_tipofatura = 1
            XLO_QUALIFIN!nofi_nr_fatura = xNumFat
            XLO_QUALIFIN!empr_cd_empresa = XCodEmpresa
            
            XLO_QUALIFIN.Update
            XLL_CODNOTA = ResPadrao!nofi_cd_notafiscal
            XLO_QUALIFIN.Close
            '//////////////////////////////////////////
            
            '////////////////DISTRIBUICAO//////////////
            
            SubQOpenRecordset ResPadrao, "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido='" & ResPadrao!Conta & "'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
            If Not ResPadrao.EOF Then
                SubQOpenRecordset ResPadrao, "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido='999996'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
            End If
            ContaRecDesp = ResPadrao!plco_cd_conta
            ResPadrao.Close
                
            SubQOpenRecordset ResPadrao, "SELECT cere_cd_pcr FROM CentroResultados WHERE cere_cd_controleImp='" & ResPadrao!Cr & "'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
            If ResPadrao.EOF Then
                SubQOpenRecordset ResPadrao, "SELECT cere_cd_pcr FROM CentroResultados WHERE cere_cd_controleImp='999999'  and empr_cd_empresa= " & XCodEmpresa & "", Estatico
            End If
            Pcr = ResPadrao!cere_cd_Pcr
            ResPadrao.Close
            
            Sql = "INSERT INTO Distribuicao(cere_cd_pcr,plco_cd_conta,dist_vl_valor,nofi_cd_notafiscal)" & _
                    " VALUES ('" & Pcr & "','" & ContaRecDesp & "'," & FunTrataFloat(VALOR) & "," & XLL_CODNOTA & ")"
            Conexao.Execute Sql
            '////////////////////////////////////////////
        End If
        
        '////////////////DUPLICATA//////////////////
        SubQOpenRecordset ResChecar, "SELECT * FROM ContasCorrente WHERE CodVelho='" & FunNulo(ResPadrao!banpag) & "'", Estatico
        If Not ResChecar.EOF Then
            XCCorrente = CStr(ResChecar!coco_cd_codigo)
        Else
            XCCorrente = ""
        End If
        ResChecar.Close
            
        If ResPadrao!concilia = "#" Then
            XConcilia = ResPadrao!dt_pagto
        Else
            XConcilia = ""
        End If
        
        'Pegar o código do Banco do Fornecedor
        XBForn = ""
        If ResPadrao!D_C = "D" Then 'DÉBITO
            If ResPadrao!tipo_pag = "3" Or ResPadrao!tipo_pag = "4" Or ResPadrao!tipo_pag = "5" Then
                If Not IsNull(ResPadrao!COD_FORN) Then
                    SubQOpenRecordset ResChecar, "SELECT bafo_cd_codigo FROM FornClientes LEFT JOIN BancoFornecedor ON Fornclientes.focl_cd_FornCli = BancoFornecedor.focl_cd_FornCli WHERE FornClientes.CodVelho1='" & CStr(ResPadrao!COD_FORN) & "'", Estatico
                    If Not ResChecar.EOF Then
                        XBForn = FunNulo(ResChecar!bafo_cd_codigo)
                    End If
                    ResChecar.Close
                End If
            End If
        End If
        
        'Grava Tabela de Duplicatas
        If ResPadrao!DESCACRE = "" Or IsNull(ResPadrao!DESCACRE) Then  'Se preenchido é um descacresc
            SubQOpenRecordset XLO_QUALIFIN, "SELECT * FROM Duplicatas WHERE dupl_cd_duplicata= -1", Dinamico
            XLO_QUALIFIN.AddNew
                
            XLO_QUALIFIN!dupl_nr_duplicata = Mid(ResPadrao!DUPLICATA, 7, 1)
            XLO_QUALIFIN!dupl_tx_debcred = ResPadrao!D_C 'DESCACRE
            If ResPadrao!Status = "0" Then
                XLO_QUALIFIN!dupl_tx_status = "P"
            ElseIf ResPadrao!Status = "1" Then
                XLO_QUALIFIN!dupl_tx_status = "C"
            ElseIf ResPadrao!Status = "2" Then
                XLO_QUALIFIN!dupl_tx_status = "R"
            End If
            XLO_QUALIFIN!dupl_dt_vencimento = ResPadrao!dt_vencto
            If ResPadrao!dt_PP <> "" Then
                XLO_QUALIFIN!dupl_dt_ProcPagamento = ResPadrao!dt_PP
            End If
            If ResPadrao!ESTORNO = "#" Or ResPadrao!ESTORNO = "X" Then 'Estorno
                XLO_QUALIFIN!dupl_vl_valor = ResPadrao!VALOR
                XLO_QUALIFIN!dupl_tx_Estorno = "S"
            Else
                XLO_QUALIFIN!dupl_vl_valor = ResPadrao!VALOR * -1
            End If
            If XCCorrente <> "" Then
                XLO_QUALIFIN!coco_cd_codigo = XCCorrente
            End If
            If ResPadrao!Tipo_Doc = "17" Or ResPadrao!Tipo_Doc = "17" Then
                'Não deve existir contacorrente (Prestação de conta e trasnf. de custo)
                XLO_QUALIFIN!coco_cd_codigo = Null
            End If
            XLO_QUALIFIN!dupl_tx_tipopagrec = ResPadrao!tipo_pag
            If ResPadrao!dt_pagto <> "" Then
                XLO_QUALIFIN!dupl_dt_pagrec = ResPadrao!dt_pagto
            End If
            If ResPadrao!doc_pag <> "" And ResPadrao!doc_pag <> "C/C" And ResPadrao!doc_pag <> "D/C" Then
                XLO_QUALIFIN!dupl_tx_docpagrec = ResPadrao!doc_pag
            Else
                XLO_QUALIFIN!dupl_tx_docpagrec = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
            End If
            If ResPadrao!CONTABIL = "#" Then
                XLO_QUALIFIN!dupl_tx_exportacontabilidade = "S"
            End If
            If XConcilia = "1" Then
                XLO_QUALIFIN!dupl_dt_concilia = ResPadrao!dt_pagto
            End If
            If XBForn <> "" Then
                XLO_QUALIFIN!bafo_cd_codigo = XBForn
            End If
            XLO_QUALIFIN!dupl_nr_fatura = xNumFat
            
            XLO_QUALIFIN.Update
            XLL_CODDUPL = XLO_QUALIFIN!dupl_cd_Duplicata
            
'            '****CONTABILIDADE****
'            If ResPadrao!dupl_tx_status = "R" Then
'                XLI_EMPRESATEMP = PCodEmpresa
'                DatEmpresas.Recordset.Bookmark = CboEmpresas.SelectedItem
'                PCodEmpresa = DatEmpresas.Recordset.Fields!empr_cd_empresa
'                SubContabilizarParcela XLO_QUALIFIN!dupl_cd_Duplicata, XLO_QUALIFIN!dupl_dt_pagrec, False
'                PCodEmpresa = XLI_EMPRESATEMP
'            End If
'            '*********************
            XLO_QUALIFIN.Close
        Else
            '******************************
            'Gravar a Tabela DuplDescAcresc
            '******************************
            SubQOpenRecordset ResChecar, "SELECT * FROM DescontosAcrescimos WHERE CodVelho='" & CStr(ResPadrao!DESCACRE) & "'", Estatico
            XLI_DESCACRESC = CStr(ResChecar!deac_cd_descacresc)
            XLT_DESCACRESC = ResChecar!deac_tx_tipo
            ResChecar.Close
            
            If ResPadrao!VALOR < 0 Then
                Sql = "INSERT INTO DuplDescAcresc(dupl_cd_Duplicata,deac_cd_DescAcresc,dude_vl_DescAcresc)" & _
                        " VALUES (" & XLL_CODDUPL & "," & XLI_DESCACRESC & "," & FunTrataFloat(ResPadrao!VALOR * -1) & ")"
            Else
                Sql = "INSERT INTO DuplDescAcresc(dupl_cd_Duplicata,deac_cd_DescAcresc,dude_vl_DescAcresc)" & _
                        " VALUES (" & XLL_CODDUPL & "," & XLI_DESCACRESC & "," & FunTrataFloat(ResPadrao!VALOR) & ")"
            End If
            Conexao.Execute Sql
        End If
        '//////////////////////////////////////////////
        ResPadrao.MoveNext
    Wend
    
    PanMensagem.Caption = "Importação Realizada com Sucesso!"
    
    'Recarrega combo de empresas excluindo a que já foi importada
    If XLT_EMPRESAS = "" Then
        XLT_EMPRESAS = "empr_cd_empresa <> " & DatEmpresas.Recordset.Fields!empr_cd_empresa
    Else
        XLT_EMPRESAS = XLT_EMPRESAS & " or empr_cd_empresa <> " & DatEmpresas.Recordset.Fields!empr_cd_empresa
    End If
    subConectarControleDadosNV DatEmpresas, "SELECT * FROM Empresas WHERE " & XLT_EMPRESAS, Estatico
    PanEmpresas.Visible = True
    'XLB_IMPORTOU
    
'    CamposForn.Clear
'    CamposCliente.Clear
'    CamposBanco.Clear
'    CamposDesc.Clear
'    CamposImp.Clear
'    CamposDescAcresc.Clear
'    CamposDistrib.Clear
'    CamposDupl.Clear
'    CamposNF.Clear
'    CamposNFE.Clear
    
    CmdDesistir.Caption = "&Sair"
End Sub





Private Sub CmdDesistir_Click()
    Unload Me
End Sub



Private Sub CmdProcuraBD_Click()
    Dim GuardaCaminho As String
    DlgAbrirFigura.Action = 1
    GuardaCaminho = TxtArquivoBD.Caption
    If DlgAbrirFigura.FileName <> "" Then
        GuardaCaminho = DlgAbrirFigura.FileName
    End If
        
    'If UCase$(Mid(GuardaCaminho, (Len(GuardaCaminho) - 11), 12)) = "QUALIFIN.MDB" Then
        TxtArquivoBD.Caption = GuardaCaminho
    'End If
ConexaoMfin.Close

    ConexaoMfin.Provider = "Microsoft.Jet.OLEDB.4.0"
    'ConexaoMfin.Open App.Path & "\mfin.mdb", "admin", ""
    ConexaoMfin.Open GuardaCaminho, "admin", ""

    CmdContinua.Enabled = True
End Sub





Private Sub CmdPula_Click()
      'Abre um painel para a escolha da empresa
      PanEmpresas.Visible = True
      subConectarControleDadosNV DatEmpresas, "SELECT * FROM Empresas", Estatico

End Sub

Private Sub Command1_Click()
    Dim XLT_SQL As String
    Dim XLO_NOTA As Object
    Dim XLO_FORN As Object
    
    
'    XLT_SQL = "SELECT * FROM NotasFiscais WHERE tido_cd_tipodoc = 10 and empr_cd_empresa = 20"
'    SubQOpenRecordset XLO_NOTA, XLT_SQL, Dinamico
'
'    While Not XLO_NOTA.EOF
'        XLT_SQL = "SELECT FornClientes.focl_cd_forncli " & _
'                    " FROM dbo.NotasFiscais as N2 RIGHT OUTER JOIN " & _
'                        " DOCSAI ON N2.nofi_nr_documento = DOCSAI.NUM_DOC LEFT OUTER JOIN " & _
'                        " FornClientes INNER JOIN CLIENTE " & _
'                        " ON FornClientes.focl_tx_RazaoSocial = CLIENTE.CLIE_APTO " & _
'                        " ON DOCSAI.COD_FORN = CLIENTE.CODI_CLIE " & _
'                    " WHERE (FornClientes.focl_tx_Classe = 'C') " & _
'                        " AND (N2.nofi_nr_documento = DOCSAI.NUM_DOC) " & _
'                        " AND (N2.tido_cd_tipodoc = 10) " & _
'                        " AND N2.nofi_cd_NotaFiscal = " & XLO_NOTA!nofi_cd_notafiscal & " "
'        SubQOpenRecordset XLO_FORN, XLT_SQL, Estatico
'
'        If Not XLO_FORN.EOF Then
'            If XLO_NOTA!focl_cd_forncli <> XLO_FORN!focl_cd_forncli Then
'                XLO_NOTA!focl_cd_forncli = XLO_FORN!focl_cd_forncli
'                XLO_NOTA.Update
'            End If
'        End If
'
'        XLO_FORN.Close
'
'        XLO_NOTA.MoveNext
'    Wend
'    XLO_NOTA.Close

    XLT_SQL = "SELECT * FROM NotasFiscais WHERE nofi_tx_TipoMov = 'E' and empr_cd_empresa = 3"
    SubQOpenRecordset XLO_NOTA, XLT_SQL, Dinamico
    
    While Not XLO_NOTA.EOF
        XLT_SQL = "SELECT FornClientes.focl_cd_forncli " & _
                    " FROM dbo.NotasFiscais as N2 RIGHT OUTER JOIN " & _
                        " DOCSAI ON N2.nofi_nr_documento = DOCSAI.NUM_DOC LEFT OUTER JOIN " & _
                        " FornClientes INNER JOIN CLIENTE " & _
                        " ON FornClientes.focl_tx_RazaoSocial = CLIENTE.CLIE_APTO " & _
                        " ON DOCSAI.COD_FORN = CLIENTE.CODI_CLIE " & _
                    " WHERE (FornClientes.focl_tx_Classe = 'C') " & _
                        " AND (N2.nofi_nr_documento = DOCSAI.NUM_DOC) " & _
                        " AND N2.nofi_cd_NotaFiscal = " & XLO_NOTA!nofi_cd_notafiscal & " "
        SubQOpenRecordset XLO_FORN, XLT_SQL, Estatico
        
        If Not XLO_FORN.EOF Then
            If XLO_NOTA!focl_cd_forncli <> XLO_FORN!focl_cd_forncli Then
                'XLO_NOTA!focl_cd_forncli = XLO_FORN!focl_cd_forncli
                
                XLT_SQLUPDATE = XLT_SQLUPDATE + " UPDATE notasfiscais SET focl_cd_forncli = " & XLO_FORN!focl_cd_forncli & "" & " WHERE nofi_cd_notafiscal = " & XLO_NOTA!nofi_cd_notafiscal & ""
                
                'XLO_NOTA.Update
            End If
        End If
        
        XLO_FORN.Close
        
        XLO_NOTA.MoveNext
    Wend
    XLO_NOTA.Close

End Sub

Private Sub Command2_Click()
    Dim XLT_SQL As String
    Dim XLO_NOTA As Object
    Dim XLO_FORN As Object
    
    XLT_SQL = "SELECT nofi_nr_fatura, NotasFiscais.nofi_cd_notafiscal, nofi_vl_valor, dupl_vl_valor, dist_vl_valor, empr_cd_empresa " & _
                " FROM NotasFiscais LEFT OUTER JOIN " & _
                " Distribuicao ON NotasFiscais.nofi_cd_notafiscal = Distribuicao.nofi_cd_notafiscal LEFT OUTER JOIN " & _
                " Duplicatas ON Duplicatas.dupl_nr_fatura = NotasFiscais.nofi_nr_fatura " & _
                " Where (NotasFiscais.tido_cd_TipoDoc = 9) And dupl_vl_valor Is Null and empr_cd_empresa = 20"
    SubQOpenRecordset XLO_NOTA, XLT_SQL, Estatico
        
    While Not XLO_NOTA.EOF
        Conexao.Execute "UPDATE Distribuicao Set dist_vl_valor = " & FunTrataFloat(XLO_NOTA!dist_vl_valor * -1) & " where nofi_cd_notafiscal = " & XLO_NOTA!nofi_cd_notafiscal & ""
        Conexao.Execute "UPDATE Duplicatas Set dupl_vl_valor = " & FunTrataFloat(XLO_NOTA!dist_vl_valor * -1) & " where dupl_nr_fatura = " & XLO_NOTA!nofi_nr_fatura & ""
                
        XLO_NOTA.MoveNext
    Wend
    XLO_NOTA.Close
    
    XLT_SQL = "SELECT NotasFiscais.nofi_cd_notafiscal, dupl_vl_valor, dist_vl_valor, empr_cd_empresa " & _
                " FROM NotasFiscais LEFT OUTER JOIN " & _
                " Distribuicao ON NotasFiscais.nofi_cd_notafiscal = Distribuicao.nofi_cd_notafiscal LEFT OUTER JOIN " & _
                " Duplicatas ON Duplicatas.dupl_nr_fatura = NotasFiscais.nofi_nr_fatura " & _
                " WHERE (NotasFiscais.tido_cd_TipoDoc = 9) And nofi_vl_valor Is Null and empr_cd_empresa = 20"
    SubQOpenRecordset XLO_NOTA, XLT_SQL, Estatico
        
    While Not XLO_NOTA.EOF
        Conexao.Execute "UPDATE NotasFiscais Set nofi_vl_valor = " & FunTrataFloat(XLO_NOTA!dupl_vl_valor) & " where nofi_cd_notafiscal = " & XLO_NOTA!nofi_cd_notafiscal & ""
                
        XLO_NOTA.MoveNext
    Wend
    XLO_NOTA.Close
    
End Sub

Private Sub Command3_Click()
    Dim XLT_SQL As String
    Dim XLO_NOTA As Object
    Dim XLO_DOS As Object
    
    XLT_SQL = "SELECT DOCSAI.CONTA, DISTRIBU.CONTA, DISTRIBU.VALOR, DOCSAI.VAL_DOC, DOCSAI.NUM_DOC" & _
                " FROM DOCSAI LEFT JOIN DISTRIBU ON DOCSAI.FATURA = DISTRIBU.FATURA " & _
                " WHERE (((DOCSAI.CONTA)<>distribu.conta) AND (Not (DISTRIBU.CONTA) Is Null)) OR ((Not (DISTRIBU.CONTA) Is Null) AND ((DISTRIBU.VALOR)<>DOCSAI.VAL_DOC))"

    SubQOpenRecordset XLO_DOS, XLT_SQL, Estatico
    
    XLT_SQL = "SELECT nofi_cd_notafiscal " & _
                " FROM NotasFiscais " & _
                " WHERE nofi_nr_documento = '" & XLO_DOS!NUM_DOC & "' and empr_cd_empresa = 14"
    SubQOpenRecordset XLO_NOTA, XLT_SQL, Estatico
        
    While Not XLO_NOTA.EOF
        Conexao.Execute "UPDATE Distribuicao Set dist_vl_valor = " & FunTrataFloat(XLO_NOTA!dist_vl_valor * -1) & " where nofi_cd_notafiscal = " & XLO_NOTA!nofi_cd_notafiscal & ""
        Conexao.Execute "UPDATE Duplicatas Set dupl_vl_valor = " & FunTrataFloat(XLO_NOTA!dist_vl_valor * -1) & " where dupl_nr_fatura = " & XLO_NOTA!nofi_nr_fatura & ""
                
        XLO_NOTA.MoveNext
    Wend
    XLO_NOTA.Close
    
    XLT_SQL = "SELECT NotasFiscais.nofi_cd_notafiscal, dupl_vl_valor, dist_vl_valor, empr_cd_empresa " & _
                " FROM NotasFiscais LEFT OUTER JOIN " & _
                " Distribuicao ON NotasFiscais.nofi_cd_notafiscal = Distribuicao.nofi_cd_notafiscal LEFT OUTER JOIN " & _
                " Duplicatas ON Duplicatas.dupl_nr_fatura = NotasFiscais.nofi_nr_fatura " & _
                " WHERE (NotasFiscais.tido_cd_TipoDoc = 9) And nofi_vl_valor Is Null and empr_cd_empresa = 16"
    SubQOpenRecordset XLO_NOTA, XLT_SQL, Estatico
        
    While Not XLO_NOTA.EOF
        Conexao.Execute "UPDATE NotasFiscais Set nofi_vl_valor = " & FunTrataFloat(XLO_NOTA!dupl_vl_valor) & " where nofi_cd_notafiscal = " & XLO_NOTA!nofi_cd_notafiscal & ""
                
        XLO_NOTA.MoveNext
    Wend
    XLO_NOTA.Close
End Sub

Private Sub Command4_Click()
    Dim XLT_CGCCPF As String
    Dim ResFonte As Object
    Dim ResPadrao As Object
    Dim XCodForn As Long
    Dim XLT_SQL As String

    SubQOpenRecordset ResFonte, "SELECT * FROM FORNECED WHERE NOT NUMBAN IS NULL  and NUMBAN <> '' ", Estatico
        
    If ResFonte!Tipo = "2" Or Len(ResFonte!CGC) = 11 Then
        If FunConfereCPF(ResFonte!CGC) Then 'Válido
            XLT_CGCCPF = Mid(ResFonte!CGC, 1, 3) + "." + Mid(ResFonte!CGC, 4, 3) + "." + Mid(ResFonte!CGC, 7, 3) + "-" + Right(ResFonte!CGC, 2)
        Else
            XLT_CGCCPF = ""
        End If
    ElseIf ResFonte!Tipo = "1" Or ResFonte!Tipo = "" Then
        If FunConfereCGC(ResFonte!CGC) Then 'Válido
            XLT_CGCCPF = Mid(ResFonte!CGC, 1, 2) + "." + Mid(ResFonte!CGC, 3, 3) + "." + Mid(ResFonte!CGC, 6, 3) + "/" + Mid(ResFonte!CGC, 9, 4) + "-" + Right(ResFonte!CGC, 2)
        Else
            XLT_CGCCPF = ""
        End If
    Else
        If FunConfereCGC(ResFonte!CGC) Then 'Válido
            XLT_CGCCPF = Mid(ResFonte!CGC, 1, 2) + "." + Mid(ResFonte!CGC, 3, 3) + "." + Mid(ResFonte!CGC, 6, 3) + "/" + Mid(ResFonte!CGC, 9, 4) + "-" + Right(ResFonte!CGC, 2)
        Else
            XLT_CGCCPF = ""
        End If
    End If
        
    XLT_SQL = "SELECT (SELECT focl_cd_forncli FROM fornclientes WHERE focl_tx_cgccpf = '" & XLT_CGCCPF & "' and focl_tx_classe = 'F') as CGC"
    SubQOpenRecordset ResPadrao, XLT_SQL, Estatico
    XCodForn = CStr(ResPadrao!CGC)
    ResPadrao.Close
            
    SubQOpenRecordset ResPadrao, "SELECT * FROM Bancos where banc_cd_codigo = " & Refonte!NUMBAN, Estatico
    If ResPadrao.EOF Then
        'Gravar os dados em Bancos
        Sql = "INSERT INTO Bancos(banc_cd_codigo,banc_tx_descricao)" & _
                " VALUES (" & XCodBan & ",'" & ResFonte!Banco & "')"
        Conexao.Execute Sql
    End If
        'Gravar os dados em Banco Fornecedor
    Sql = "INSERT INTO BancoFornecedor(focl_cd_forncli,banc_cd_codigo,bafo_cd_agencia,bafo_nm_agencia,bafo_nr_conta,bafo_tx_padrao,bafo_nr_Dac)" & _
        " VALUES (" & XCodForn & "," & ResFonte!NUMBAN & ",'" & FunNulo(ResFonte!numage) & "','" & ResFonte!Agencia & "','" & ResFonte!conta_ban & "','S', '" & ResFonte!Dac & "')"
        Conexao.Execute Sql

    ResPadrao.Close
    
    ResFonte.MoveNext
End Sub

Private Sub Command5_Click()
    Dim XLT_SQL As String
    Dim XLO_NOTA As Object
    Dim XLO_DOS As Object
    Dim XLI_EMPRESA As Integer
    Dim XLT_SQLFIM As String
    Dim XLT_OR As String
    Dim XLT_CONTA As String
    Dim XLO_CONTA As Object
    
    XLI_EMPRESA = 20
    XLT_OR = ""
    XLT_SQLFIM = ""
    XLT_CONTA = ""
    
    XLT_SQL = "SELECT DISTRIBU.*, DOCENT.CONTA, DOCENT.NUM_DOC, DOCENT.VAL_DOC" & _
                " FROM DOCENT INNER JOIN DISTRIBU ON DOCENT.FATURA = DISTRIBU.FATURA " & _
                " WHERE (((DOCENT.CONTA)<>[DISTRIBU].[conta])) AND (Not (DISTRIBU.CONTA) Is Null) AND d_c = 'D' " & _
                " ORDER BY DOCENT.CONTA"

    SubQOpenRecordset XLO_DOS, XLT_SQL, Estatico
    While Not XLO_DOS.EOF
        SubQOpenRecordset XLO_CONTA, "SELECT plco_cd_conta FROM planocontas WHERE empr_cd_empresa = 19 and plco_cd_codreduzido = '" & XLO_DOS!Conta & "'", Estatico
    
        XLT_SQL = "SELECT nofi_cd_notafiscal FROM NotasFiscais WHERE empr_cd_empresa = " & XLI_EMPRESA & "" & _
                    " AND nofi_tx_tipomov = 'S' AND nofi_nr_documento = '" & XLO_DOS!NUM_DOC & "'" & _
                    " AND nofi_vl_valor = " & FunTrataFloat(XLO_DOS!VAL_DOC) & ""
        SubQOpenRecordset XLO_NOTA, XLT_SQL, Estatico
            
        XLT_SQLFIM = XLT_SQLFIM + XLT_OR + "nofi_cd_notafiscal = " + CStr(XLO_NOTA!nofi_cd_notafiscal)
        XLT_OR = " OR "
        
        XLT_CONTA = XLO_DOS!Conta
        XLO_DOS.MoveNext
        If Not XLO_DOS.EOF Then
            If XLO_DOS!Conta <> XLT_CONTA Then
                XLT_SQL = "UPDATE Distribuicao SET plco_cd_conta = " + XLO_CONTA!plco_cd_conta + _
                            " WHERE " + XLT_SQLFIM
                XLT_SQLFIM = ""
            End If
        Else
            XLT_SQL = "UPDATE Distribuicao SET plco_cd_conta = " + XLO_CONTA!plco_cd_conta + _
                           " WHERE " + XLT_SQLFIM
            XLT_SQLFIM = ""
        End If
        XLO_DOS.MovePrevious
        
        XLO_DOS.MoveNext
    Wend
    XLO_NOTA.Close
 
    XLT_OR = ""
    XLT_SQLFIM = ""
    
    XLT_SQL = "SELECT DOCSAI.CONTA, DISTRIBU.VALOR, DOCSAI.VAL_DOC, DOCSAI.NUM_DOC" & _
                " FROM DOCSAI LEFT JOIN DISTRIBU ON DOCSAI.FATURA = DISTRIBU.FATURA " & _
                " WHERE ((DOCSAI.CONTA)<>distribu.conta) AND (Not (DISTRIBU.CONTA) Is Null) AND d_c = 'C' ORDER BY DOCSAI.CONTA"

    SubQOpenRecordset XLO_DOS, XLT_SQL, Estatico
    While Not XLO_DOS.EOF
        SubQOpenRecordset XLO_CONTA, "SELECT plco_cd_conta FROM planocontas WHERE empr_cd_empresa = 19 and plco_cd_codreduzido = '" & XLO_DOS!Conta & "'", Estatico

        XLT_SQL = "SELECT nofi_cd_notafiscal FROM NotasFiscais WHERE empr_cd_empresa = " & XLI_EMPRESA & "" & _
                    " AND nofi_tx_tipomov = 'E' AND nofi_nr_documento = '" & XLO_DOS!NUM_DOC & "'" & _
                    " AND nofi_vl_valor = " & FunTrataFloat(XLO_DOS!VAL_DOC) & ""
        SubQOpenRecordset XLO_NOTA, XLT_SQL, Estatico
        
        XLT_SQLFIM = XLT_SQLFIM + XLT_OR + "nofi_cd_notafiscal = " + CStr(XLO_NOTA!nofi_cd_notafiscal)
        XLT_OR = " OR "
        
        XLT_CONTA = XLO_DOS!Conta
        XLO_DOS.MoveNext
        If Not XLO_DOS.EOF Then
            If XLO_DOS!Conta <> XLT_CONTA Then
                XLT_SQL = "UPDATE Distribuicao SET plco_cd_conta = " + XLO_CONTA!plco_cd_conta + _
                            " WHERE " + XLT_SQLFIM
                XLT_SQLFIM = ""
            End If
        Else
            XLT_SQL = "UPDATE Distribuicao SET plco_cd_conta = " + XLO_CONTA!plco_cd_conta + _
                           " WHERE " + XLT_SQLFIM
            XLT_SQLFIM = ""
        End If
        XLO_DOS.MovePrevious
    
        XLO_DOS.MoveNext
    Wend
    XLO_DOS.Close
End Sub

Private Sub Command6_Click()
    
    Dim XLT_SQL As String
    Dim XLO_NOTA As New ADODB.Recordset
    Dim XLO_FORN As New ADODB.Recordset
    Dim XLO_VETOR As New XArrayDB
    
    Dim i As Integer
    Dim intCount, intCountNulls As Integer
    Dim intCodigo As Integer, intCodigo2 As Integer, intCamposNull As Integer
    Dim strRazaoAtual As String
    
    Dim intRazoesComNulls As Integer 'Variavel para controlar leituras de campos nulos
    Dim intCodigoComNullAtual As Integer, intCountNullsAtual As Integer 'Variaveis para guardar o Codigo que tiver o maior numero de nulos e o numero de nulos
    
    Dim XLT_CONJUNCAO As String
    Dim VLT_TABELAS(0 To 6) As String
    Dim XLI_CONT As Integer
    
    Me.MousePointer = vbHourglass
        
    'Tabelas que sofrerão o UPDATE
    VLT_TABELAS(0) = "NotasFiscais"
    VLT_TABELAS(1) = "Compradores"
    VLT_TABELAS(2) = "BancoFornecedor"
    VLT_TABELAS(3) = "Contratos"
    VLT_TABELAS(4) = "DesImpForn"
    
    'Tabelas que sofrerão o DELETE
    VLT_TABELAS(5) = "FornClientes"
    VLT_TABELAS(6) = "Clientes"
    
    intCodigo = 0
    intCodigo2 = 0
    XLO_VETOR.ReDim 0, 0, 0, 0
    intCount = 0
    XLT_CONJUNCAO = ""
             
    intRazoesComNulls = 1
    If Len(Combo1.Text) = 1 And Len(Combo2.Text) = 1 Then
    
    XLT_SQL = " SELECT     TOP 100 PERCENT dbo.FornClientes.focl_cd_FornCli, dbo.FornClientes.focl_tx_Classe, dbo.FornClientes.focl_tx_Tipo, " & _
                     "dbo.FornClientes.focl_tx_Fantasia, dbo.FornClientes.focl_tx_RazaoSocial, dbo.FornClientes.focl_tx_Endereco, dbo.FornClientes.focl_tx_Bairro, " & _
                     "dbo.FornClientes.focl_tx_Cidade, dbo.FornClientes.focl_tx_Cep, dbo.FornClientes.focl_tx_Fone, dbo.FornClientes.focl_tx_CgcCpf, " & _
                     "dbo.FornClientes.focl_tx_IEstadual, dbo.FornClientes.focl_tx_ContatoCom, dbo.FornClientes.focl_tx_ContatoFin, dbo.FornClientes.focl_tx_Fone1, " & _
                     "dbo.FornClientes.focl_tx_Celular, dbo.FornClientes.focl_nr_Porta, dbo.FornClientes.focl_tx_Estado, dbo.Clientes.prof_cd_ProfTitular, " & _
                     "dbo.Clientes.clie_dt_Nascimento, dbo.Clientes.clie_nr_Identidade, dbo.Clientes.clie_tx_OrgEmissor, dbo.Clientes.clie_tx_EndResidencial, " & _
                     "dbo.Clientes.clie_tx_BairroResidencial , dbo.Clientes.clie_tx_Conjuge " & _
              " FROM         dbo.FornClientes LEFT OUTER JOIN " & _
                     "dbo.Clientes ON dbo.FornClientes.focl_cd_FornCli = dbo.Clientes.focl_cd_FornCli " & _
              " WHERE focl_tx_classe = '" & Combo1.Text & "' AND focl_tx_tipo = '" & Combo2.Text & "' " & _
              " AND focl_tx_RazaoSocial IS NOT NULL " & _
              " ORDER BY dbo.FornClientes.focl_tx_RazaoSocial "
              
              'and focl_tx_RazaoSocial like 'sode%'
 
    SubQOpenRecordset XLO_NOTA, XLT_SQL, Estatico
    
    Else
     MsgBox ("ERRO - Selecione corretamente os valores do Combo.")
     Exit Sub
    End If
    
    While Not XLO_NOTA.EOF
        
        'Na primeira leitura , guarda o codigo da Razao Social no vetor
        'e o nome na variavel strRazaoAtual
        If intCount = 0 Then
          strRazaoAtual = Trim(XLO_NOTA!focl_tx_RazaoSocial)
          XLO_VETOR(0, 0) = XLO_NOTA("focl_cd_FornCli").Value
                      
             If XLO_NOTA("focl_tx_Tipo").Value = "F" Then
               'Se o CPF do registro corrente for valido, guarda o codigo
               If FunConfereCPF(Mid(XLO_NOTA!focl_tx_CgcCpf, 1, 3) + Mid(XLO_NOTA!focl_tx_CgcCpf, 5, 3) + Mid(XLO_NOTA!focl_tx_CgcCpf, 9, 3) + Mid(XLO_NOTA!focl_tx_CgcCpf, 13, 2)) = True Then
                 intCodigo = XLO_NOTA!focl_cd_forncli
               End If
             ElseIf XLO_NOTA("focl_tx_Tipo").Value = "J" Or XLO_NOTA("focl_tx_Tipo").Value = "3" Or XLO_NOTA("focl_tx_Tipo").Value = "4" Then
               'Se o CNPJ do registro corrente for valido, guarda o codigo
               If FunConfereCGC(Mid(XLO_NOTA!focl_tx_CgcCpf, 1, 2) + Mid(XLO_NOTA!focl_tx_CgcCpf, 4, 3) + Mid(XLO_NOTA!focl_tx_CgcCpf, 8, 3) + Mid(XLO_NOTA!focl_tx_CgcCpf, 12, 4) + Mid(XLO_NOTA!focl_tx_CgcCpf, 17, 2)) = True Then
                 intCodigo = XLO_NOTA!focl_cd_forncli
               End If
             End If
            
            If ((FunConfereCGC(Mid(XLO_NOTA!focl_tx_CgcCpf, 1, 2) + Mid(XLO_NOTA!focl_tx_CgcCpf, 4, 3) + Mid(XLO_NOTA!focl_tx_CgcCpf, 8, 3) + Mid(XLO_NOTA!focl_tx_CgcCpf, 12, 4) + Mid(XLO_NOTA!focl_tx_CgcCpf, 17, 2)) = False) And _
                (XLO_NOTA("focl_tx_Tipo").Value = "J" Or XLO_NOTA("focl_tx_Tipo").Value = "3" Or XLO_NOTA("focl_tx_Tipo").Value = "4")) Or _
               ((FunConfereCPF(Mid(XLO_NOTA!focl_tx_CgcCpf, 1, 3) + Mid(XLO_NOTA!focl_tx_CgcCpf, 5, 3) + Mid(XLO_NOTA!focl_tx_CgcCpf, 9, 3) + Mid(XLO_NOTA!focl_tx_CgcCpf, 13, 2)) = False) And _
               (XLO_NOTA("focl_tx_Tipo").Value = "F")) Then
               intCountNulls = 0
               If IsNull(XLO_NOTA!focl_tx_endereco) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!focl_tx_Bairro) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!focl_tx_cidade) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!focl_tx_cep) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!focl_tx_fone) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!focl_tx_iestadual) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!focl_tx_contatoCom) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!focl_tx_ContatoFin) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!focl_tx_fone1) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!focl_tx_Celular) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!focl_nr_porta) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!focl_tx_estado) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!prof_cd_ProfTitular) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!clie_dt_Nascimento) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!clie_nr_Identidade) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!clie_tx_OrgEmissor) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!clie_tx_EndResidencial) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!clie_tx_BairroResidencial) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!clie_tx_Conjuge) Then
                 intCountNulls = intCountNulls + 1
               End If
                          
               'Na primeira leitura guarda o codigo atual e o numero de nulos
               If intRazoesComNulls = 1 Then
                 intCodigoComNullAtual = XLO_NOTA!focl_cd_forncli
                 intCountNullsAtual = intCountNulls
                 intRazoesComNulls = intRazoesComNulls + 1
               Else
                 'Na segunda leitura em diante, compara e guarda o codigo
                 'com o numero de nulos menor
                 If intCountNulls < intCountNullsAtual Then
                   intCodigoComNullAtual = XLO_NOTA!focl_cd_forncli
                   intCountNullsAtual = intCountNulls
                   intRazoesComNulls = intRazoesComNulls + 1
                 End If
               End If
            
            End If
            
            intCount = intCount + 1
            strRazaoAtual = Trim(XLO_NOTA!focl_tx_RazaoSocial)
            
        Else
          
          XLO_VETOR.ReDim 0, intCount, 0, 0
          
          'A posição criada com o Redim é iniciada com 0
          XLO_VETOR(intCount, 0) = 0
          
          'Se o proximo nome da Razao Social lido for igual ao que ja esta no vetor
          'adiciona ele ao vetor
          If strRazaoAtual = Trim(XLO_NOTA!focl_tx_RazaoSocial) Then
             
            'Se ainda não tiver CNPJ / CPF valido
            If intCodigo = 0 Then
                If XLO_NOTA("focl_tx_Tipo").Value = "F" Then
                  'Se o CPF do registro corrente for valido, guarda o codigo
                  If FunConfereCPF(Mid(XLO_NOTA!focl_tx_CgcCpf, 1, 3) + Mid(XLO_NOTA!focl_tx_CgcCpf, 5, 3) + Mid(XLO_NOTA!focl_tx_CgcCpf, 9, 3) + Mid(XLO_NOTA!focl_tx_CgcCpf, 13, 2)) = True Then
                      intCodigo = XLO_NOTA!focl_cd_forncli
                  End If
                ElseIf XLO_NOTA("focl_tx_Tipo").Value = "J" Or XLO_NOTA("focl_tx_Tipo").Value = "3" Or XLO_NOTA("focl_tx_Tipo").Value = "4" Then
                  'Se o CNPJ do registro corrente for valido, guarda o codigo
                  If FunConfereCGC(Mid(XLO_NOTA!focl_tx_CgcCpf, 1, 2) + Mid(XLO_NOTA!focl_tx_CgcCpf, 4, 3) + Mid(XLO_NOTA!focl_tx_CgcCpf, 8, 3) + Mid(XLO_NOTA!focl_tx_CgcCpf, 12, 4) + Mid(XLO_NOTA!focl_tx_CgcCpf, 17, 2)) = True Then
                    intCodigo = XLO_NOTA!focl_cd_forncli
                  End If
                End If
              
              XLO_VETOR(intCount, 0) = XLO_NOTA("focl_cd_FornCli").Value
            End If
            
            If ((FunConfereCGC(Mid(XLO_NOTA!focl_tx_CgcCpf, 1, 2) + Mid(XLO_NOTA!focl_tx_CgcCpf, 4, 3) + Mid(XLO_NOTA!focl_tx_CgcCpf, 8, 3) + Mid(XLO_NOTA!focl_tx_CgcCpf, 12, 4) + Mid(XLO_NOTA!focl_tx_CgcCpf, 17, 2)) = False) And _
                (XLO_NOTA("focl_tx_Tipo").Value = "J" Or XLO_NOTA("focl_tx_Tipo").Value = "3" Or XLO_NOTA("focl_tx_Tipo").Value = "4")) Or _
               ((FunConfereCPF(Mid(XLO_NOTA!focl_tx_CgcCpf, 1, 3) + Mid(XLO_NOTA!focl_tx_CgcCpf, 5, 3) + Mid(XLO_NOTA!focl_tx_CgcCpf, 9, 3) + Mid(XLO_NOTA!focl_tx_CgcCpf, 13, 2)) = False) And _
               (XLO_NOTA("focl_tx_Tipo").Value = "F")) Then
               
               'Se o 1o tiver CNPJ / CPF
               If intCodigo <> 0 Then
                XLO_VETOR(intCount, 0) = XLO_NOTA("focl_cd_FornCli").Value
              End If
               
               intCountNulls = 0
               If IsNull(XLO_NOTA!focl_tx_endereco) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!focl_tx_Bairro) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!focl_tx_cidade) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!focl_tx_cep) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!focl_tx_fone) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!focl_tx_iestadual) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!focl_tx_contatoCom) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!focl_tx_ContatoFin) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!focl_tx_fone1) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!focl_tx_Celular) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!focl_nr_porta) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!focl_tx_estado) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!prof_cd_ProfTitular) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!clie_dt_Nascimento) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!clie_nr_Identidade) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!clie_tx_OrgEmissor) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!clie_tx_EndResidencial) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!clie_tx_BairroResidencial) Then
                 intCountNulls = intCountNulls + 1
               End If
               If IsNull(XLO_NOTA!clie_tx_Conjuge) Then
                 intCountNulls = intCountNulls + 1
               End If
                          
               'Na primeira leitura guarda o codigo atual e o numero de nulos
               If intRazoesComNulls = 1 Then
                 intCodigoComNullAtual = XLO_NOTA!focl_cd_forncli
                 intCountNullsAtual = intCountNulls
                 intRazoesComNulls = intRazoesComNulls + 1
               Else
                 'Na segunda leitura em diante, compara e guarda o codigo
                 'com o numero de nulos maior
                 If intCountNulls < intCountNullsAtual Then
                   intCodigoComNullAtual = XLO_NOTA!focl_cd_forncli
                   intCountNullsAtual = intCountNulls
                   intRazoesComNulls = intRazoesComNulls + 1
                 End If
               End If
            
            End If
            
            intCount = intCount + 1
                    
          End If
                  
        End If
                    
        XLO_NOTA.MoveNext
        If Not XLO_NOTA.EOF Then
          If strRazaoAtual <> Trim(XLO_NOTA!focl_tx_RazaoSocial) Then
            
            'Tratar o vetor quando a RazaoSocial for diferente
            'e o contador de lacos for maior que 1 para garantir que repetiu o registro
            If intCount > 1 Then
            
              'Se não tive nehum CNPJ / CPF válido pega o código do eleito por menos NULL
              If intCodigo = 0 Then
                intCodigo = intCodigoComNullAtual
              End If
              
              If intCodigo <> 0 Then 'Verifica se vai precisar deletar algum
              
                For XLI_CONT = 0 To 4 'Atualizar as tabelas
                  XLT_CONJUNCAO = ""
                  XLT_SQL = "UPDATE " & VLT_TABELAS(XLI_CONT) & " SET focl_cd_forncli = " & intCodigo & " WHERE "
                  
                  For i = 1 To intCount 'Montar o SQL sem o Codigo com CNPJ/CPF valido na clausula WHERE.
                    If XLO_VETOR(i - 1, 0) <> intCodigo Then
                       XLT_SQL = XLT_SQL & XLT_CONJUNCAO & " focl_cd_forncli = " & XLO_VETOR(i - 1, 0)
                       XLT_CONJUNCAO = " OR "
                    End If
                  Next i
                  Conexao.Execute (XLT_SQL)
                Next
                
                For XLI_CONT = 5 To 6 'Atualizar as tabelas
                  XLT_CONJUNCAO = ""
                  XLT_SQL = "DELETE FROM " & VLT_TABELAS(XLI_CONT) & " WHERE "
                   
                  For i = 1 To intCount 'Montar o SQL sem o Codigo com CNPJ/CPF valido na clausula WHERE.
                    If XLO_VETOR(i - 1, 0) <> intCodigo Then
                       XLT_SQL = XLT_SQL & XLT_CONJUNCAO & " focl_cd_forncli = " & XLO_VETOR(i - 1, 0)
                       XLT_CONJUNCAO = " OR "
                    End If
                  Next i
                  Conexao.Execute (XLT_SQL)
                Next
              End If
            End If
            
            'Zera o contador de registros repetidos
             intCount = 0
             'Limpa o vetor quando a RazaoSocial e diferente
             XLO_VETOR.Clear
             XLO_VETOR.ReDim 0, 0, 0, 0
             intRazoesComNulls = 1
             intCodigo = 0
             intCodigoComNullAtual = 0
            
          End If
        Else
         MsgBox ("Sucesso na correcao do Banco de Dados!")
        End If
        
    Wend
    XLO_NOTA.Close
    Set XLO_NOTA = Nothing
    
    Me.MousePointer = vbDefault

End Sub

Private Sub Command7_Click()
    Dim ResFormulario As Object
    Dim resformulario2 As Object
    Dim resformulario3 As Object
    Dim Sql As String
    
    Sql = "SELECT desc_cd_desconto FROM DescontosImpostos"
    SubQOpenRecordset ResFormulario, Sql, Dinamico
    
    SubQOpenRecordset resformulario3, "SELECT empr_cd_empresa FROM Empresas", Dinamico
    While Not ResFormulario.EOF
        resformulario3.MoveFirst
        While Not resformulario3.EOF
            Sql = "SELECT desc_cd_desconto, empr_cd_Empresa" & _
                " FROM  dbo.PlCDescontosImpostos " & _
                " Where (empr_cd_Empresa = " & resformulario3!empr_cd_empresa & ") " & _
                " AND desc_cd_desconto = " & ResFormulario!desc_cd_desconto & ""
        
            SubQOpenRecordset resformulario2, Sql, Dinamico
            
            If resformulario2.EOF Then
                resformulario2.AddNew
                resformulario2!empr_cd_empresa = resformulario3!empr_cd_empresa
                resformulario2!desc_cd_desconto = ResFormulario!desc_cd_desconto
        
                resformulario2.Update
                resformulario2.Close
            End If
            resformulario3.MoveNext
        Wend
        
        ResFormulario.MoveNext
    Wend
    
    MsgBox "Operação Realizada com Sucesso!", vbCritical + vbOKOnly, "ATENÇÃO"
End Sub



Private Sub Form_Load()
    MskPlanoC.Mask = ""
    MskPlanoC.Text = ""
    MskPlanoC.Mask = pPlanoCmascara
    
    MskPcr.Mask = ""
    MskPcr.Text = ""
    MskPcr.Mask = pPCRmascara

End Sub
