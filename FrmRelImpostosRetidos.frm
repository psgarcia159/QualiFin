VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form FrmRelImpostosRetidos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Impostos Retidos"
   ClientHeight    =   5145
   ClientLeft      =   3240
   ClientTop       =   2250
   ClientWidth     =   6510
   Icon            =   "FrmRelImpostosRetidos.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5145
   ScaleWidth      =   6510
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin Threed.SSFrame FraStatus 
      Height          =   780
      Left            =   120
      TabIndex        =   22
      Top             =   900
      Width           =   6240
      _Version        =   65536
      _ExtentX        =   11007
      _ExtentY        =   1376
      _StockProps     =   14
      Caption         =   "Status"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.CheckBox ChkRealizado 
         Caption         =   "Realizado"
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
         Left            =   3400
         TabIndex        =   26
         Top             =   360
         Value           =   1  'Checked
         Width           =   990
      End
      Begin VB.CheckBox ChkCompromissado 
         Caption         =   "Compromissado"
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
         Left            =   1600
         TabIndex        =   25
         Top             =   360
         Value           =   1  'Checked
         Width           =   1425
      End
      Begin VB.CheckBox ChkPrevisto 
         Caption         =   "Previsto"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   300
         TabIndex        =   24
         Top             =   360
         Width           =   885
      End
      Begin VB.CheckBox ChkCancelado 
         Caption         =   "Cancelado"
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   4900
         TabIndex        =   23
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Emissão"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   780
      Left            =   120
      TabIndex        =   16
      Top             =   1750
      Width           =   6240
      Begin MSComCtl2.DTPicker dtpInicioEmissao 
         Height          =   315
         Left            =   960
         TabIndex        =   17
         Top             =   300
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yy"
         DateIsNull      =   -1  'True
         Format          =   62652419
         CurrentDate     =   37687.732337963
      End
      Begin MSComCtl2.DTPicker dtpFimEmissao 
         Height          =   315
         Left            =   4500
         TabIndex        =   20
         Top             =   300
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yy"
         DateIsNull      =   -1  'True
         Format          =   62652419
         CurrentDate     =   37687.7326273148
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         Caption         =   "Fim:"
         Height          =   255
         Left            =   3960
         TabIndex        =   19
         Top             =   360
         Width           =   375
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Início:"
         Height          =   255
         Left            =   300
         TabIndex        =   18
         Top             =   360
         Width           =   480
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Pagamento/Recebimneto"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   780
      Left            =   120
      TabIndex        =   11
      Top             =   2640
      Width           =   6240
      Begin MSComCtl2.DTPicker dtpInicioPagamento 
         Height          =   315
         Left            =   960
         TabIndex        =   14
         Top             =   300
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yy"
         DateIsNull      =   -1  'True
         Format          =   62652419
         CurrentDate     =   37687.7326273148
      End
      Begin MSComCtl2.DTPicker dtpFimPagamento 
         Height          =   315
         Left            =   4500
         TabIndex        =   15
         Top             =   300
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yy"
         DateIsNull      =   -1  'True
         Format          =   62652419
         CurrentDate     =   37687.7326273148
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         Caption         =   "Fim:"
         Height          =   255
         Left            =   3960
         TabIndex        =   13
         Top             =   360
         Width           =   375
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Início:"
         Height          =   255
         Left            =   300
         TabIndex        =   12
         Top             =   360
         Width           =   480
      End
   End
   Begin VB.Frame Frame2 
      Height          =   75
      Left            =   30
      TabIndex        =   10
      Top             =   4440
      Width           =   6315
   End
   Begin VB.Frame FraTipoMovimentacao 
      Caption         =   "Tipo:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   780
      Left            =   120
      TabIndex        =   0
      Top             =   50
      Width           =   6240
      Begin VB.OptionButton OptTodas 
         Caption         =   "Todas"
         Height          =   200
         Left            =   4900
         TabIndex        =   21
         Top             =   360
         Value           =   -1  'True
         Width           =   870
      End
      Begin VB.OptionButton OptEntrada 
         Caption         =   "Contas a receber"
         Height          =   200
         Left            =   300
         TabIndex        =   1
         Top             =   360
         Width           =   1920
      End
      Begin VB.OptionButton OptSaida 
         Caption         =   "Contas a pagar"
         Height          =   200
         Left            =   2700
         TabIndex        =   2
         Top             =   360
         Width           =   1710
      End
   End
   Begin Threed.SSCommand CmdImprimir 
      Height          =   360
      Left            =   3840
      TabIndex        =   8
      Top             =   4680
      Width           =   1200
      _Version        =   65536
      _ExtentX        =   2117
      _ExtentY        =   635
      _StockProps     =   78
      Caption         =   "&Imprimir"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      RoundedCorners  =   0   'False
   End
   Begin Threed.SSCommand CmdCancelar 
      Height          =   360
      Left            =   5160
      TabIndex        =   9
      Top             =   4680
      Width           =   1200
      _Version        =   65536
      _ExtentX        =   2117
      _ExtentY        =   635
      _StockProps     =   78
      Caption         =   "&Cancelar"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      RoundedCorners  =   0   'False
   End
   Begin MSAdodcLib.Adodc DatFornecedor 
      Height          =   330
      Left            =   0
      Top             =   4920
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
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
      Caption         =   "DatFornecedor"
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
   Begin MSDataListLib.DataCombo CboFornecedor 
      Bindings        =   "FrmRelImpostosRetidos.frx":0442
      Height          =   315
      Left            =   1200
      TabIndex        =   6
      Top             =   3540
      Width           =   4695
      _ExtentX        =   8281
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "focl_tx_fantasia"
      BoundColumn     =   "focl_cd_forncli"
      Text            =   "CboFornecedor"
   End
   Begin MSAdodcLib.Adodc DatRetencao 
      Height          =   330
      Left            =   1800
      Top             =   4920
      Visible         =   0   'False
      Width           =   1305
      _ExtentX        =   2302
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
      Caption         =   "DatRetencao"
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
   Begin Threed.SSCommand CmdLimparForn 
      Height          =   315
      Left            =   6000
      TabIndex        =   7
      Top             =   3540
      Width           =   375
      _Version        =   65536
      _ExtentX        =   661
      _ExtentY        =   556
      _StockProps     =   78
      Enabled         =   0   'False
      MouseIcon       =   "FrmRelImpostosRetidos.frx":045E
      Picture         =   "FrmRelImpostosRetidos.frx":08B0
   End
   Begin MSMask.MaskEdBox MskNumdocumento 
      Height          =   315
      Left            =   1200
      TabIndex        =   4
      Top             =   3975
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   10
      PromptChar      =   " "
   End
   Begin VB.Label LblDarf 
      Alignment       =   1  'Right Justify
      Caption         =   "Documento:"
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
      Left            =   0
      TabIndex        =   3
      Top             =   4020
      Width           =   1140
   End
   Begin VB.Label LblNomeFantasia 
      Alignment       =   1  'Right Justify
      Caption         =   "Fornecedor:"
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
      Left            =   60
      TabIndex        =   5
      Top             =   3570
      Width           =   1050
   End
End
Attribute VB_Name = "FrmRelImpostosRetidos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub cmdCancelar_Click()
    Unload Me
End Sub
Private Sub cmdImprimir_Click()
  Dim XTipo As String
  Dim FiltroEmissao As String
  Dim FiltroPagRec As String
  Dim FiltroFornCli As String
  Dim FiltroDocumento As String
  Dim FiltroStatus As String
  Dim XLI_STATUS As Integer
  Dim XLT_FILTRO As String
  Dim XLT_STATUS As String
  Dim FiltroTipo As String

  FrmRelImpostosRetidos.MousePointer = vbHourglass
  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""
  
 
  'Período de emissão da nota
  If (Not IsNull(dtpInicioEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINImpostosRetidos.nofi_dt_emissao >= " & FunNuloData(dtpInicioEmissao.Value, NomeSgbd) & "" & _
                " AND ConsFINImpostosRetidos.nofi_dt_emissao <= " & FunNuloData(dtpFimEmissao.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroEmissao = "Emissão: " & Format$(dtpInicioEmissao.Value, "dd/mm/yy") & " a " & Format$(dtpFimEmissao.Value, "dd/mm/yy")
  ElseIf (Not IsNull(dtpInicioEmissao.Value)) And (IsNull(dtpFimEmissao.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "ConsFINImpostosRetidos.nofi_dt_emissao >= " & FunNuloData(dtpInicioEmissao.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroEmissao = "Emissão: A partir de " & Format$(dtpInicioEmissao.Value, "dd/mm/yy")
  ElseIf (IsNull(dtpInicioEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "ConsFINImpostosRetidos.nofi_dt_emissao <= " & FunNuloData(dtpFimEmissao.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroEmissao = "Emissão: Até " & Format$(dtpFimEmissao.Value, "dd/mm/yy")
  ElseIf IsNull(dtpInicioEmissao.Value) And IsNull(dtpFimEmissao.Value) Then
    FiltroEmissao = "Emissão: Geral"
  End If
  
  'Período de pag.
  If (Not IsNull(dtpInicioPagamento.Value)) And (Not IsNull(dtpFimPagamento.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINImpostosRetidos.dupl_dt_pagrec >= " & FunNuloData(dtpInicioPagamento.Value, NomeSgbd) & "" & _
                " AND ConsFINImpostosRetidos.dupl_dt_pagrec <= " & FunNuloData(dtpFimPagamento.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroPagRec = "Pag./Rec.: " & Format$(dtpInicioPagamento.Value, "dd/mm/yy") & " a " & Format$(dtpFimPagamento.Value, "dd/mm/yy")
  ElseIf (Not IsNull(dtpInicioPagamento.Value)) And (IsNull(dtpFimPagamento.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "ConsFINImpostosRetidos.dupl_dt_pagrec >= " & FunNuloData(dtpInicioPagamento.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroPagRec = "Pag./Rec.: A partir de " & Format$(dtpInicioPagamento.Value, "dd/mm/yy")
  ElseIf (IsNull(dtpInicioPagamento.Value)) And (Not IsNull(dtpFimPagamento.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "ConsFINImpostosRetidos.dupl_dt_pagrec <= " & FunNuloData(dtpFimPagamento.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroPagRec = "Pag./Rec.: Até " & Format$(dtpFimPagamento.Value, "dd/mm/yy")
  ElseIf IsNull(dtpInicioPagamento.Value) And IsNull(dtpFimPagamento.Value) Then
    FiltroPagRec = "Pag.Rec.: Geral"
  End If
            
  'Tipo
  If OptSaida.Value = True Then
    XTipo = "'S'" 'Saida
    FiltroTipo = "Tipo: Contas a pagar"
  ElseIf OptEntrada.Value = True Then
    XTipo = "'E'" 'Entrada
    FiltroTipo = "Tipo: Contas a receber"
  Else
    XTipo = "'S','E'" 'Ambos
    FiltroTipo = "Tipo: Geral"
  End If
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & " (ConsFINImpostosRetidos.nofi_tx_tipomov) IN (" & XTipo & ")"
  XGT_CONJUNCAO = " AND "
    
    
'  Status
    XLI_STATUS = 0
    XLT_FILTRO = ""
    XLT_STATUS = ""
    
    If ChkPrevisto.Value = 1 Then XLI_STATUS = XLI_STATUS + 1
    If ChkCompromissado.Value = 1 Then XLI_STATUS = XLI_STATUS + 2
    If ChkRealizado.Value = 1 Then XLI_STATUS = XLI_STATUS + 4
    If ChkCancelado.Value = 1 Then XLI_STATUS = XLI_STATUS + 8
    
    'Tipo do Status: Cancelado
    If (XLI_STATUS And 8) = 8 Then
        XLT_FILTRO = XLT_FILTRO + "'X4', 'X5', 'Z', 'X8', "
        XLI_STATUS = XLI_STATUS - 8
        
        If XLI_STATUS = 0 Then
            XLT_STATUS = XLT_STATUS & " e Cancelado"
        Else
            XLT_STATUS = XLT_STATUS & ", Cancelado"
        End If
    End If

    'Tipo do Status: Realizado
    If (XLI_STATUS And 4) = 4 Then
        XLT_FILTRO = XLT_FILTRO + "'R', "
        XLI_STATUS = XLI_STATUS - 4
        
        If XLI_STATUS = 0 Then
            XLT_STATUS = XLT_STATUS & " e Realizado"
        Else
            XLT_STATUS = XLT_STATUS & ", Realizado"
        End If
    End If
    
    'Tipo do Status: Compromissado
    If (XLI_STATUS And 2) = 2 Then
        XLT_FILTRO = XLT_FILTRO + "'C', "
        XLI_STATUS = XLI_STATUS - 2
        
        If XLI_STATUS = 0 Then
            XLT_STATUS = XLT_STATUS & " e Compromissado"
        Else
            XLT_STATUS = XLT_STATUS & ", Compromissado"
        End If
        
    End If
    
    'Tipo do Status: Previsto
    If (XLI_STATUS And 1) = 1 Then
        XLT_FILTRO = XLT_FILTRO + "'P', "
        XLI_STATUS = XLI_STATUS - 1
            
        If XLI_STATUS = 0 Then
            XLT_STATUS = XLT_STATUS & " e Previsto"
        Else
            XLT_STATUS = XLT_STATUS & ", Previsto "
        End If
        
    End If
    
    XLI_STATUS = 0
    If ChkPrevisto.Value = 1 Then XLI_STATUS = XLI_STATUS + 1
    If ChkCompromissado.Value = 1 Then XLI_STATUS = XLI_STATUS + 2
    If ChkRealizado.Value = 1 Then XLI_STATUS = XLI_STATUS + 4
    If ChkCancelado.Value = 1 Then XLI_STATUS = XLI_STATUS + 8
            
            
    If (XLI_STATUS > 0) Then
    
    
        XLT_STATUS = Mid(XLT_STATUS, 3)
        XLT_FILTRO = Mid(XLT_FILTRO, 1, Len(XLT_FILTRO) - 2)
    
        XGT_CONJUNCAO = " AND "
        
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINImpostosRetidos.nofi_tx_status in (" & XLT_FILTRO & ")"
        FiltroStatus = "Status: " & XLT_STATUS
    Else
        FiltroStatus = "Status: Geral"
    End If
    
  'Fornecedor
  If Trim$(CboFornecedor.Text) <> "" Then
    XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINImpostosRetidos.focl_cd_forncli = '" & CboFornecedor.BoundText & "'"
    If DatFornecedor.Recordset.Fields("focl_tx_classe") = "F" Then
        FiltroFornCli = "Fornecedor: " & Trim$(CboFornecedor.Text)
    Else
        FiltroFornCli = "Cliente: " & Trim$(CboFornecedor.Text)
    End If
    XGT_CONJUNCAO = " AND "
  Else
    If DatFornecedor.Recordset.Fields("focl_tx_classe") = "F" Then
        FiltroFornCli = "Fornecedor: Geral"
    Else
        FiltroFornCli = "Cliente: Geral"
    End If
  End If
        
  If Trim$(MskNumdocumento.Text) <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINImpostosRetidos.nofi_nr_documento = '" & MskNumdocumento.Text & "'"
    XGT_CONJUNCAO = " AND "
    FiltroDocumento = "Documento: " & Trim$(MskNumdocumento.Text)
  Else
    FiltroDocumento = "Documento: Geral"
  End If
          
  If XGT_SELECAO <> "" Then
     XGT_SELECAO = XGT_SELECAO + " AND empr_cd_empresa = " & PCodEmpresa & ""
  Else
     XGT_SELECAO = " empr_cd_empresa = " & PCodEmpresa & ""
  End If
  
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINImpostosRetidos WHERE " & XGT_SELECAO)
 
  If XGO_RSRELATORIO.EOF Then
    MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
    FrmRelImpostosRetidos.MousePointer = vbDefault
    Exit Sub
  End If
  
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelImpostosRetidos.rpt")
   
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
            
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("FiltroEmissao").Text = Chr(34) + FiltroEmissao + Chr(34)
    .GetItemByName("FiltroPagRec").Text = Chr(34) + FiltroPagRec + Chr(34)
    .GetItemByName("FiltroFornecedor").Text = Chr(34) + FiltroFornCli + Chr(34)
    .GetItemByName("FiltroStatus").Text = Chr(34) + FiltroStatus + Chr(34)
    .GetItemByName("CodEmpresa").Text = Chr(34) + CStr(PCodEmpresa) + Chr(34)
    .GetItemByName("FiltroDocumento").Text = Chr(34) + FiltroDocumento + Chr(34)
    .GetItemByName("FiltroTipo").Text = Chr(34) + FiltroTipo + Chr(34)
  End With
  
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
  FrmRelImpostosRetidos.MousePointer = vbDefault
End Sub

Private Sub CmdLimparForn_Click()
    CboFornecedor.Text = ""
End Sub

Private Sub Form_Activate()
     Set Formulario = FrmRelImpostosRetidos
     
End Sub

Private Sub Form_Load()
    subManutencaoJanelasAtivas "I", "FrmRelImpostosRetidos"
    subConectarControleDados DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'F' ORDER BY focl_tx_fantasia ", Estatico
    
    If XGT_ORDEMDESCONTO = "C" Then
        'Ordernar por código reduzido
        Sql = "SELECT (CASE WHEN plco_cd_CodReduzido IS NULL THEN desc_tx_descricao " & _
                " ELSE plco_cd_CodReduzido + ' - ' + desc_tx_descricao END) " & _
                " AS DescricaoCombo, * FROM ConsFINPlCDescImp " & _
                " WHERE desc_tx_classe = 'D' and (empr_cd_empresa= " & PCodEmpresa & " or (empr_cd_empresa is null)) AND NOT plco_cd_CodReduzido IS NULL ORDER BY plco_cd_CodReduzido"
    Else
        'Ordenar por Descrição
        Sql = "SELECT (CASE WHEN plco_cd_CodReduzido IS NULL THEN desc_tx_descricao " & _
                " ELSE desc_tx_descricao + ' (' + plco_cd_CodReduzido + ')' END) " & _
                " AS DescricaoCombo, * FROM ConsFINPlCDescImp " & _
                " WHERE desc_tx_classe = 'D' and (empr_cd_empresa= " & PCodEmpresa & " or (empr_cd_empresa is null)) ORDER BY desc_tx_descricao"
    End If
    subConectarControleDadosNV DatRetencao, Sql, "Estatico"
End Sub

Private Sub OptEntrada_Click()
    subConectarControleDados DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'C' ORDER BY focl_tx_fantasia ", Estatico
    
    Sql = "SELECT (CASE WHEN plco_cd_CodReduzido IS NULL THEN desc_tx_descricao " & _
                  " ELSE desc_tx_descricao + ' (' + plco_cd_CodReduzido + ')' END) " & _
                  " AS DescricaoCombo, * FROM ConsFINPlCDescImp " & _
                  " WHERE desc_tx_classe = 'I' and (empr_cd_empresa= " & PCodEmpresa & " or (empr_cd_empresa is null)) ORDER BY desc_tx_descricao"
    
    subConectarControleDadosNV DatRetencao, Sql, "Estatico"

    LblNomeFantasia.Caption = "Cliente: "
    CboFornecedor.Text = ""
    CboFornecedor.Enabled = True
    CmdLimparForn.Enabled = True
End Sub

Private Sub OptSaida_Click()
    subConectarControleDados DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'F' ORDER BY focl_tx_fantasia ", Estatico
    subConectarControleDados DatRetencao, "SELECT * FROM DescontosImpostos WHERE desc_tx_classe = 'D' ORDER BY desc_tx_Descricao ", Estatico
    
    Sql = "SELECT (CASE WHEN plco_cd_CodReduzido IS NULL THEN desc_tx_descricao " & _
                " ELSE desc_tx_descricao + ' (' + plco_cd_CodReduzido + ')' END) " & _
                " AS DescricaoCombo, * FROM ConsFINPlCDescImp " & _
                " WHERE desc_tx_classe = 'D' and (empr_cd_empresa= " & PCodEmpresa & " or (empr_cd_empresa is null)) ORDER BY desc_tx_descricao"
    
    subConectarControleDadosNV DatRetencao, Sql, "Estatico"
    LblNomeFantasia.Caption = "Fornecedor: "
    CboFornecedor.Text = ""
    CboFornecedor.Enabled = True
    CmdLimparForn.Enabled = True
    
End Sub

Private Sub OptTodas_Click()
    CboFornecedor.Enabled = False
    CmdLimparForn.Enabled = False
    CboFornecedor.Text = ""
End Sub
