VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelPagtoAutonomo 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Recibo de Pagamentos a Autônomo"
   ClientHeight    =   3330
   ClientLeft      =   1815
   ClientTop       =   2895
   ClientWidth     =   10095
   Icon            =   "FrmRelPagtoAutonomo.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3330
   ScaleWidth      =   10095
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FraEmissao 
      Caption         =   "Emissão"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   60
      TabIndex        =   14
      Top             =   60
      Width           =   4950
      Begin MSComCtl2.DTPicker dtpFimEmissao 
         Height          =   315
         Left            =   3240
         TabIndex        =   15
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   88670209
         CurrentDate     =   37459
      End
      Begin MSComCtl2.DTPicker dtpIniEmissao 
         Height          =   315
         Left            =   600
         TabIndex        =   16
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   88670209
         CurrentDate     =   37459
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Início:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   60
         TabIndex        =   18
         Top             =   360
         Width           =   510
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   2700
         TabIndex        =   17
         Top             =   330
         Width           =   495
      End
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   9000
      TabIndex        =   5
      Top             =   2880
      Width           =   1035
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir..."
      Height          =   375
      Left            =   7800
      TabIndex        =   4
      Top             =   2880
      Width           =   1035
   End
   Begin VB.Frame FraCompetencia 
      Caption         =   "Competência"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   5100
      TabIndex        =   11
      Top             =   60
      Width           =   4950
      Begin MSComCtl2.DTPicker dtpFimCompetencia 
         Height          =   315
         Left            =   3240
         TabIndex        =   1
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   88670209
         CurrentDate     =   37459
      End
      Begin MSComCtl2.DTPicker dtpInicioCompetencia 
         Height          =   315
         Left            =   600
         TabIndex        =   0
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   88670209
         CurrentDate     =   37459
      End
      Begin VB.Label LblFimEmissao 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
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
         Left            =   2700
         TabIndex        =   13
         Top             =   330
         Width           =   495
      End
      Begin VB.Label LblIniEmissao 
         Alignment       =   1  'Right Justify
         Caption         =   "Início:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   60
         TabIndex        =   12
         Top             =   360
         Width           =   510
      End
   End
   Begin VB.Frame FraEscopo 
      Caption         =   "Escopo"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1110
      Left            =   45
      TabIndex        =   8
      Top             =   1680
      Width           =   9990
      Begin VB.TextBox TxtCodTipoDoc 
         Height          =   315
         Left            =   4260
         MaxLength       =   4
         TabIndex        =   27
         Top             =   600
         Width           =   735
      End
      Begin MSAdodcLib.Adodc DatFornecedor 
         Height          =   330
         Left            =   5505
         Top             =   240
         Visible         =   0   'False
         Width           =   2355
         _ExtentX        =   4154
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
      Begin Threed.SSCommand CmdLimpaTipoDoc 
         Height          =   315
         Left            =   9540
         TabIndex        =   6
         Top             =   585
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelPagtoAutonomo.frx":2AFA
         Picture         =   "FrmRelPagtoAutonomo.frx":2B16
      End
      Begin MSDataListLib.DataCombo CboFornecedor 
         Bindings        =   "FrmRelPagtoAutonomo.frx":2C28
         Height          =   315
         Left            =   1500
         TabIndex        =   19
         Top             =   240
         Width           =   8010
         _ExtentX        =   14129
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "focl_tx_fantasia"
         BoundColumn     =   "focl_cd_forncli"
         Text            =   ""
      End
      Begin Threed.SSCommand CmdLimparForn 
         Height          =   315
         Left            =   9540
         TabIndex        =   20
         Top             =   240
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelPagtoAutonomo.frx":2C44
         Picture         =   "FrmRelPagtoAutonomo.frx":2C60
      End
      Begin MSAdodcLib.Adodc DatTipoDoc 
         Height          =   330
         Left            =   5505
         Top             =   600
         Visible         =   0   'False
         Width           =   2355
         _ExtentX        =   4154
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
         Caption         =   "DatTipoDoc"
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
      Begin MSDataListLib.DataCombo CboTipoDoc 
         Bindings        =   "FrmRelPagtoAutonomo.frx":2D72
         Height          =   315
         Left            =   5055
         TabIndex        =   28
         Top             =   600
         Width           =   4455
         _ExtentX        =   7858
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "tido_tx_descricao"
         BoundColumn     =   "tido_cd_tipodoc"
         Text            =   "CboTipoDoc"
      End
      Begin MSMask.MaskEdBox MskNumdocumento 
         Height          =   315
         Left            =   1500
         TabIndex        =   29
         Top             =   600
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         PromptChar      =   " "
      End
      Begin VB.Label LblNumDoc 
         Alignment       =   1  'Right Justify
         Caption         =   "Nª Documento:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   60
         TabIndex        =   31
         Top             =   650
         Width           =   1320
      End
      Begin VB.Label LblTipoDoc 
         Alignment       =   1  'Right Justify
         Caption         =   "Tipo Documento:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   2820
         TabIndex        =   30
         Top             =   645
         Width           =   1320
      End
      Begin VB.Label LblNomeFantasia 
         Alignment       =   1  'Right Justify
         Caption         =   "Fornecedor:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   60
         TabIndex        =   21
         Top             =   300
         Width           =   1320
      End
   End
   Begin VB.Frame FraPeriodo 
      Caption         =   "Pagamento"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   45
      TabIndex        =   7
      Top             =   855
      Width           =   4950
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   600
         TabIndex        =   2
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   88670209
         CurrentDate     =   37459
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3240
         TabIndex        =   3
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   88670209
         CurrentDate     =   37459
      End
      Begin VB.Label LblInicio 
         Alignment       =   1  'Right Justify
         Caption         =   "Início:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   60
         TabIndex        =   10
         Top             =   345
         Width           =   495
      End
      Begin VB.Label LblFim 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   2700
         TabIndex        =   9
         Top             =   345
         Width           =   495
      End
   End
   Begin Threed.SSFrame FraStatus 
      Height          =   765
      Left            =   5100
      TabIndex        =   22
      Top             =   840
      Width           =   4950
      _Version        =   65536
      _ExtentX        =   8731
      _ExtentY        =   1349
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
         Left            =   2610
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
         Left            =   1110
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
         Height          =   215
         Left            =   100
         TabIndex        =   24
         Top             =   360
         Value           =   1  'Checked
         Width           =   885
      End
      Begin VB.CheckBox ChkCancelado 
         Caption         =   "Cancelado"
         ForeColor       =   &H000000FF&
         Height          =   210
         Left            =   3720
         TabIndex        =   23
         Top             =   360
         Width           =   1095
      End
   End
End
Attribute VB_Name = "FrmRelPagtoAutonomo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdImprimir_Click()
    Dim XStatus As String               'Status Escolhido
    Dim XStatus2 As String              'Status Escolhido
    Dim XStatus3 As String              'Status Escolhido
    
    FrmRelPagtoAutonomo.MousePointer = vbHourglass
    
    XGT_SELECAO = "(ConsFINRelRPA.dupl_tx_debcred = 'D')"

    XGT_CONJUNCAO = " AND "
    
    'EMISSÃO
    If (Not IsNull(dtpIniEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "(ConsFINRelRPA.Emissao >= " & FunNuloData(dtpIniEmissao.Value, NomeSgbd) & _
            " AND ConsFINRelRPA.Emissao <= " & FunNuloData(dtpFimEmissao.Value, NomeSgbd) & ")"
        XGT_CONJUNCAO = " AND "
    ElseIf (Not IsNull(dtpIniEmissao.Value)) And (IsNull(dtpFimEmissao.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "(ConsFINRelRPA.Emissao >= " & FunNuloData(dtpIniEmissao.Value, NomeSgbd) & ")"
            XGT_CONJUNCAO = " AND "
    ElseIf (IsNull(dtpIniEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "(ConsFINRelRPA.Emissao <= " & FunNuloData(dtpFimEmissao.Value, NomeSgbd) & ")"
        XGT_CONJUNCAO = " AND "
    End If
    
    'COMPETÊNCIA
    If (Not IsNull(dtpInicioCompetencia.Value)) And (Not IsNull(dtpFimCompetencia.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "(ConsFINRelRPA.Competencia >= " & FunNuloData(dtpInicioCompetencia.Value, NomeSgbd) & _
            " AND ConsFINRelRPA.Competencia <= " & FunNuloData(dtpFimCompetencia.Value, NomeSgbd) & " )"
        XGT_CONJUNCAO = " AND "
    ElseIf (Not IsNull(dtpInicioCompetencia.Value) And IsNull(dtpFimCompetencia.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "(ConsFINRelRPA.Competencia >= " & FunNuloData(dtpInicioCompetencia.Value, NomeSgbd) & ")"
        XGT_CONJUNCAO = " AND "
    ElseIf (IsNull(dtpInicioCompetencia.Value)) And (Not IsNull(dtpFimCompetencia.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "(ConsFINRelRPA.Competencia <= " & FunNuloData(dtpFimCompetencia.Value, NomeSgbd) & ")"
        XGT_CONJUNCAO = " AND "
    End If

    'PAGAMENTO
    If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            " (ConsFINRelRPA.Pagamento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
            " AND ConsFINRelRPA.Pagamento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
        XGT_CONJUNCAO = " AND "
    ElseIf (Not IsNull(dtpInicio.Value) And IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            " (ConsFINRelRPA.Pagamento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ")"
        XGT_CONJUNCAO = " AND "
    ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            " (ConsFINRelRPA.Pagamento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
        XGT_CONJUNCAO = " AND "
    End If
    
                       
    'Status
    If ChkPrevisto.Value = ChkCompromissado.Value And ChkPrevisto.Value = ChkRealizado.Value And ChkPrevisto.Value = ChkCancelado.Value Then
        XStatus = "T" 'Todos
    Else
        If ChkPrevisto.Value = 1 Then
            If ChkCompromissado.Value = 1 Then  'Previsto e Compromissado
                XStatus = "P"
                XStatus2 = "C"
            ElseIf ChkRealizado.Value = 1 Then  'Previsto e Realizado
                XStatus = "P"
                XStatus2 = "R"
            ElseIf ChkCancelado.Value = 1 Then ' Previsto e Cancelado
                XStatus = "P"
                XStatus2 = "X"
            Else
                XStatus = "P" 'Previsto
            End If
        ElseIf ChkCompromissado.Value = 1 Then
            If ChkRealizado.Value = 1 Then   'Compromissado e Realizado
                XStatus = "C"
                XStatus2 = "R"
            ElseIf ChkCancelado.Value = 1 Then 'Compromissado e Cancelado
                XStatus = "C"
                XStatus2 = "X"
            Else
                XStatus = "C" 'Compromissado
            End If
        ElseIf ChkRealizado.Value = 1 Then
            If ChkCancelado.Value = 1 Then
                XStatus = "R" 'Realizado e Cancelado
                XStatus2 = "X"
            End If
        End If
            
        If ChkCancelado.Value = 0 And ChkRealizado.Value = 1 And ChkCompromissado.Value = 0 And ChkPrevisto.Value = 0 Then
            XStatus = "R" 'Realizado
        End If
        
        If ChkCancelado.Value = 1 And XStatus2 = "" And XStatus3 = "" Then
            XStatus = "X" 'Cancelado
        End If
    End If
        
    If XStatus <> "T" Then
        If ChkPrevisto.Value = 1 Then
            If ChkCompromissado.Value = 1 Then
                If ChkRealizado.Value = 1 Then  'Previsto, Compromissado e Realizado
                    XStatus = "P"
                    XStatus2 = "C"
                    XStatus3 = "R"
                End If
            End If
            If ChkCancelado.Value = 1 Then
                If ChkRealizado.Value = 1 Then  'Previsto, Realizado e Cancelado
                    XStatus = "P"
                    XStatus2 = "X"
                    XStatus3 = "R"
                End If
            End If
            If ChkCompromissado.Value = 1 Then
                If ChkCancelado.Value = 1 Then  'Previsto, Compromissado e Cancelado
                    XStatus = "P"
                    XStatus2 = "C"
                    XStatus3 = "X"
                End If
            End If
        End If

        If XStatus <> "T" Then
            If ChkCompromissado.Value = 1 Then
                If ChkRealizado.Value = 1 Then
                    If ChkCancelado.Value = 1 Then  'Compromissado, Realizadoe Cancelado
                        XStatus = "C"
                        XStatus2 = "R"
                        XStatus3 = "X"
                    End If
                End If
            End If
        End If
    End If

    If XStatus3 <> "" Then 'Foram escolhidos três status
        XGT_CONJUNCAO = " AND "
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "(ConsFINRelRPA.dupl_tx_status = '" & XStatus & "'" & _
        " OR ConsFINRelRPA.dupl_tx_status = '" & XStatus2 & "' or ConsFINRelRPA.dupl_tx_status = '" & XStatus3 & "')"
    ElseIf XStatus2 <> "" Then 'Foram escolhidos dois status
        XGT_CONJUNCAO = " AND "
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "(ConsFINRelRPA.dupl_tx_status = '" & XStatus & "'" & _
        " OR ConsFINRelRPA.dupl_tx_status = '" & XStatus2 & "')"
    ElseIf XStatus <> "" And XStatus <> "T" Then 'Foi escolhido apenas um status
        XGT_CONJUNCAO = " AND "
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINRelRPA.dupl_tx_status = '" & XStatus & "'"
    End If
       
    'Fornecedor
    If Trim$(CboFornecedor.Text) <> "" Then
        XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINRelRPA.focl_cd_forncli = " & CboFornecedor.BoundText & " "
    End If
    
    'Nª Documento
    If Trim$(MskNumdocumento.Text) <> "" Then
        XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINRelRPA.Recibo = '" & MskNumdocumento.Text & "' "
    End If
    
    'Tipo Documento
    If Trim$(CboTipoDoc.Text) <> "" Then
        XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINRelRPA.tido_cd_TipoDoc = " & CboTipoDoc.BoundText & " "
    End If
    
    XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINRelRPA.empr_cd_empresa = " & PCodEmpresa
    
    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelRPA WHERE " & XGT_SELECAO)
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        FrmRelPagtoBaseCompetencia.MousePointer = vbDefault
        Exit Sub
    End If
    
    'Carrega o relatório
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.path + "\Relatorios\RelPagtoAutonomo.rpt")
    
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
       
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSRELATORIO, "ado"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    FrmRelPagtoBaseCompetencia.MousePointer = vbDefault
End Sub

Private Sub CmdLimparForn_Click()
    CboFornecedor.BoundText = 0
    CboFornecedor.Text = ""
End Sub

Private Sub CmdLimpaTipoDoc_Click()
    CboTipoDoc.BoundText = 0
    TxtCodTipoDoc.Text = ""
End Sub

Private Sub TxtCodTipoDoc_GotFocus()
    Call subSelecionaTXT(TxtCodTipoDoc)
End Sub

Private Sub TxtCodTipoDoc_LostFocus()
    If TxtCodTipoDoc.Text <> "" Then
        CboTipoDoc.BoundText = TxtCodTipoDoc.Text
        If CboTipoDoc.Text = "" Then
            MsgBox "Não existe Tipo de Documento com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            TxtCodTipoDoc.SetFocus
        End If
    End If
End Sub

Private Sub CboTipoDoc_Change()
    If CboTipoDoc.Text <> "" Then
        DatTipoDoc.Recordset.bookmark = CboTipoDoc.SelectedItem
        TxtCodTipoDoc.Text = CboTipoDoc.BoundText
    End If
End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub Form_Load()
  
  subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_Tipo = 'F' AND focl_tx_classe = 'F' ORDER BY focl_tx_fantasia ", Estatico
  subConectarControleDadosNV DatTipoDoc, "SELECT * FROM Tipodocumentos ORDER BY tido_tx_descricao", Estatico

End Sub
