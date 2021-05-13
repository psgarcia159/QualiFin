VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form FrmRelFaturamentoNF 
   Caption         =   "Faturamento Por NF"
   ClientHeight    =   1770
   ClientLeft      =   3090
   ClientTop       =   3630
   ClientWidth     =   3735
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "FrmRelFaturamentoNF"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1719.138
   ScaleMode       =   0  'User
   ScaleWidth      =   4601.685
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   2520
      TabIndex        =   3
      Top             =   1200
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
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   3315
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   960
         TabIndex        =   1
         Top             =   255
         Width           =   1755
         _ExtentX        =   3096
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
         DateIsNull      =   -1  'True
         Format          =   200736769
         CurrentDate     =   37456
      End
      Begin VB.Label Lblfim 
         Alignment       =   2  'Center
         Caption         =   "Data Fim:"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   300
         Width           =   855
      End
   End
   Begin VB.CommandButton CmdExportar 
      Caption         =   "&Exportar..."
      Height          =   375
      Left            =   1320
      TabIndex        =   2
      Top             =   1200
      Width           =   1035
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   720
      Top             =   1080
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "FrmRelFaturamentoNF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdExportar_Click()
    Dim XLO_EXPORTANF As ADODB.Recordset
    Dim XLO_EXPORTANFRetido As ADODB.Recordset
    Dim XLO_COMANDO As New ADODB.Command
    
'    With XLO_COMANDO
'        .CommandTimeout = 0
'        .CommandText = "pr_sel_faturamentoNF"
'        .CommandType = adCmdStoredProc
'        Set XLO_COMANDO.ActiveConnection = Conexao
'        'Cria automaticamente todos os parâmetros dentro do objeto Comando
'        .Parameters.Refresh
'    End With
'
'    'Adiciona os parâmetros a procedure
'    XLO_COMANDO.Parameters(1).Value = Format(dtpFim.Value, "yyyy/MM/dd")
'
'    Set XLO_EXPORTANF = XLO_COMANDO.Execute
            
    'SubQOpenRecordset XLO_EXPORTANF, "EXEC pr_sel_faturamentoNF @fim = " & "'" & Format(dtpFim.Value, "yyyy/MM/dd") & "'", Estatico
    'Set XLO_EXPORTANF = Conexao.Execute("EXEC pr_sel_faturamentoNF @fim = " & "'" & Format(dtpFim.Value, "yyyy/MM/dd") & "'")
    
    XGT_SELECAO = ""
    
    XGT_SELECAO = "EXEC pr_sel_faturamentoNF @fim = " & FunNuloData(dtpFim.Value, NomeSgbd)
    
    Set XLO_EXPORTANF = Conexao.Execute(XGT_SELECAO)
    
    'subCarregaDadosNV adoExportaNF, "", "", "", "EXEC pr_sel_faturamentoNF @fim = " & "'" & Format(dtpFim.Value, "yyyy/MM/dd") & "'"
    
    ' Sets the Dialog Title to Save File
    CommonDialog1.DialogTitle = "Salvar arquivo"

    ' Sets the File List box to Text File and All Files
    CommonDialog1.Filter = "Arquivo CSV (*.csv)|*.csv"

    ' Set the default files type to Text File
    CommonDialog1.FilterIndex = 1

    ' Sets the flags - Hide Read only, prompt to overwrite, and path must exist
    CommonDialog1.Flags = cdlOFNHideReadOnly + cdlOFNOverwritePrompt + cdlOFNPathMustExist

    ' Set dialog box so an error occurs if the dialogbox is cancelled
    CommonDialog1.CancelError = True

    ' Enables error handling to catch cancel error
    On Error Resume Next
    ' display the dialog box
    CommonDialog1.ShowSave
    If Err Then
        ' This code runs if the dialog was cancelled
        Exit Sub
    End If
    
    'Call your export function
    outFile = CommonDialog1.FileName
    tmpFile = outFile & ".tmp"
 
    Close tmpFile
    
    'Now use this to add the Headers (to a new file)
    Open tmpFile For Input As #1
    Open outFile For Output As #2

     'Write contents of original file
    Do Until XLO_EXPORTANF.EOF
         Line Input #1, sLine
         Print #2, sLine
    Loop
 
    Close #1
    Close #2
 
    Kill tmpFile
        
    FrmRelFaturamentoNF.MousePointer = vbDefault
End Sub
Private Sub Form_Load()
    Set Formulario = FrmRelFaturamentoNF
    subManutencaoJanelasAtivas "I", "FrmRelFaturamentoNF"
End Sub
