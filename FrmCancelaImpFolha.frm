VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmCancelaImpFolha 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cancelamento de Lote de Importação de Folha"
   ClientHeight    =   1455
   ClientLeft      =   3705
   ClientTop       =   3540
   ClientWidth     =   4650
   Icon            =   "FrmCancelaImpFolha.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1455
   ScaleWidth      =   4650
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSComDlg.CommonDialog DlgAbrirFigura 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin Threed.SSPanel SSPanel1 
      Height          =   1365
      Left            =   45
      TabIndex        =   0
      Top             =   45
      Width           =   4560
      _Version        =   65536
      _ExtentX        =   8043
      _ExtentY        =   2408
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
      Begin VB.Frame FraTipo 
         Height          =   735
         Left            =   405
         TabIndex        =   3
         Top             =   90
         Width           =   3720
         Begin MSComCtl2.DTPicker DtpData 
            Height          =   315
            Left            =   1935
            TabIndex        =   4
            Top             =   270
            Width           =   1335
            _ExtentX        =   2355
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
            Format          =   67239937
            CurrentDate     =   38324.397349537
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Data de Importação:"
            Height          =   195
            Left            =   360
            TabIndex        =   5
            Top             =   315
            Width           =   1530
         End
      End
      Begin Threed.SSCommand CmdConfirmar 
         Height          =   330
         Left            =   2475
         TabIndex        =   1
         Top             =   945
         Width           =   960
         _Version        =   65536
         _ExtentX        =   1693
         _ExtentY        =   582
         _StockProps     =   78
         Caption         =   "&Confirmar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   1
         Outline         =   0   'False
      End
      Begin Threed.SSCommand CmdDesistir 
         Height          =   330
         Left            =   3510
         TabIndex        =   2
         Top             =   945
         Width           =   960
         _Version        =   65536
         _ExtentX        =   1693
         _ExtentY        =   582
         _StockProps     =   78
         Caption         =   "&Desistir"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   1
         Outline         =   0   'False
      End
   End
End
Attribute VB_Name = "FrmCancelaImpFolha"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CmdConfirmar_Click()
On Error GoTo TrataErro

    Dim XLO_NOTA As New ADODB.Recordset
    Dim XLO_DUPLICATA As New ADODB.Recordset
    
    Set Formulario = Me
    
    SubQOpenRecordset XLO_NOTA, "SELECT * FROM NotasFiscais WHERE nofi_dt_entrada = " & FunNuloData(DtpData.Value, NomeSgbd) & " and nofi_tx_FolhaPagto = 'S'", Estatico
    
    If Not XLO_NOTA.EOF Then
        If MsgBox("Todas as importações de folha de pagamento dessa empresa serão excluidas. Deseja continuar?", vbCritical + vbYesNo, "CUIDADO") = vbYes Then
            Conexao.BeginTrans
            
            While Not XLO_NOTA.EOF
                '***************CONTABILIDADE*******************
                'Exclui a parte da contabilidade
                Conexao.Execute "DELETE FROM Lancamentos " & _
                                " WHERE lanc_cd_OrigemFin = " & XLO_NOTA!nofi_cd_notafiscal & "" & _
                                " AND lanc_tx_Origem = 'FN' " & _
                                " AND empr_cd_empresa = " & PCodEmpresa & ""
        
                SubQOpenRecordset XLO_DUPLICATA, "SELECT * FROM Duplicatas WHERE dupl_nr_Fatura = " & XLO_NOTA!nofi_nr_fatura & " and dupl_tx_Status='R'", Estatico
                While Not XLO_DUPLICATA.EOF
                    Conexao.Execute "DELETE FROM Lancamentos " & _
                                " WHERE lanc_cd_OrigemFin= " & XLO_DUPLICATA!dupl_cd_Duplicata & "" & _
                                " AND lanc_tx_Origem = 'FD'  " & _
                                " AND empr_cd_empresa = " & PCodEmpresa & ""
                    XLO_DUPLICATA.MoveNext
                Wend
                XLO_DUPLICATA.Close
                '***********************************************
                   
                'QUALIFIN
                Conexao.Execute "DELETE FROM Distribuicao WHERE nofi_cd_notafiscal=" & XLO_NOTA!nofi_cd_notafiscal & ""
                Conexao.Execute "DELETE FROM NotasFiscais WHERE nofi_cd_notafiscal=" & XLO_NOTA!nofi_cd_notafiscal & ""
                Conexao.Execute "DELETE FROM Duplicatas WHERE dupl_nr_fatura = " & XLO_NOTA!nofi_nr_fatura & ""
                Conexao.Execute "DELETE FROM DescontosNF WHERE deen_nr_fatura = " & XLO_NOTA!nofi_nr_fatura & ""
                
                XLO_NOTA.MoveNext
            Wend
            
            Conexao.CommitTrans
        End If
        XLO_NOTA.Close
    Else
        MsgBox "Não existem lancamentos nesta data.", vbCritical, "ATENÇÃO"
    End If
    Exit Sub
    
TrataErro:

    Conexao.RollbackTrans

    funTrataErros ComMensagem
    
    
   
    
End Sub

Private Sub CmdDesistir_Click()
    Unload Me
End Sub

Private Sub Form_Activate()
  Set Formulario = Me

End Sub

Private Sub Form_Load()
   
   DtpData.Value = Format(Now, "dd/MM/yyyy")
   subManutencaoJanelasAtivas "I", "FrmCancelaImpFolha"

End Sub

