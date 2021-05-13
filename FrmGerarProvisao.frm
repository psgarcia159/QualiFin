VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmGerarProvisao 
   Caption         =   "Gerar Provisão"
   ClientHeight    =   1500
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5535
   LinkTopic       =   "Form1"
   ScaleHeight     =   1500
   ScaleWidth      =   5535
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton CmdGeraProvisao 
      Caption         =   "Gerar Provisão"
      Height          =   495
      Left            =   2040
      TabIndex        =   4
      Top             =   720
      Width           =   1335
   End
   Begin MSComCtl2.DTPicker DtpInicio 
      Height          =   315
      Left            =   1320
      TabIndex        =   1
      Top             =   120
      Width           =   1275
      _ExtentX        =   2249
      _ExtentY        =   556
      _Version        =   393216
      Format          =   64094209
      CurrentDate     =   40360
   End
   Begin MSComCtl2.DTPicker DtpFim 
      Height          =   315
      Left            =   4080
      TabIndex        =   3
      Top             =   120
      Width           =   1275
      _ExtentX        =   2249
      _ExtentY        =   556
      _Version        =   393216
      Format          =   64094209
      CurrentDate     =   40390
   End
   Begin VB.Label LblDataInicio 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      BackStyle       =   0  'Transparent
      Caption         =   "Data Inicial"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1125
   End
   Begin VB.Label LblDataFim 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      BackStyle       =   0  'Transparent
      Caption         =   "Data Final"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   2760
      TabIndex        =   2
      Top             =   120
      Width           =   1125
   End
End
Attribute VB_Name = "FrmGerarProvisao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmdGeraProvisao_Click()
    Dim XLO_NotasSemProvisao As Object
    Dim XLO_Duplicatas As Object
    Dim XLO_VerificaConsolidado As Object
    Dim XLT_Consulta As String
        
    If dtpInicio.Value > dtpFim.Value Then
        MsgBox "A data maior é menor que a data final!", vbInformation + vbOKOnly, "ATENÇÃO"
        dtpInicio.SetFocus
        Exit Sub
    End If
    
    'Consulta notas que não têm lançamentos de provisão
    XLT_Consulta = "SELECT " & _
        "    Distinct " & _
        "    nofi_dt_entrada, " & _
        "    NOTASFISCAIS.nofi_cd_notafiscal, " & _
        "    NOTASFISCAIS.nofi_nr_fatura " & _
        "FROM " & _
        "NOTASFISCAIS " & _
        "    INNER JOIN Duplicatas ON Duplicatas.dupl_nr_fatura = NotasFiscais.nofi_nr_fatura " & _
        "    LEFT JOIN Lancamentos ON Lancamentos.lanc_cd_OrigemFin = NotasFiscais.nofi_cd_notafiscal and Lancamentos.lanc_tx_Origem = 'FN' " & _
        "    INNER JOIN FornClientes ON FornClientes.focl_cd_FornCli = NotasFiscais.focl_cd_FornCli " & _
        "    INNER JOIN PlCCustoFornCli ON PlCCustoFornCli.focl_cd_FornCli = FornClientes.focl_cd_FornCli AND PlCCustoFornCli.empr_cd_Empresa = 1 AND PlCCustoFornCli.plco_cd_ContaCusto IS NOT NULL" & _
        "    INNER JOIN Distribuicao ON Distribuicao.nofi_cd_notafiscal = NotasFiscais.nofi_cd_notafiscal " & _
        "    INNER JOIN TipoDocumentos ON TipoDocumentos.tido_cd_TipoDoc = NotasFiscais.tido_cd_TipoDoc " & _
        "WHERE " & _
        "    nofi_dt_entrada Between '" & Format$(dtpInicio.Value, "MM/DD/YYYY") & "' AND '" & Format$(dtpFim.Value, "MM/DD/YYYY") & "'" & _
        "    AND DATEDIFF(DAY,  nofi_dt_entrada, COALESCE(Duplicatas.dupl_dt_pagrec, Duplicatas.dupl_dt_vencimento)) >= 1 " & _
        "    AND Lancamentos.lanc_cd_OrigemFin IS NULL " & _
        "ORDER BY nofi_dt_entrada, NOTASFISCAIS.nofi_cd_notafiscal "
    
    SubQOpenRecordset XLO_NotasSemProvisao, XLT_Consulta, Estatico
    
    Conexao.BeginTrans
    
    'Gera os lançamentos de provisão e corrige os lançamentos de baixa para cada nota
    While Not XLO_NotasSemProvisao.EOF
        If Not IsNull(XLO_NotasSemProvisao!nofi_nr_fatura) And Not IsNull(XLO_NotasSemProvisao!nofi_dt_entrada) Then
            'Provisão
            SubProvisao XLO_NotasSemProvisao!nofi_nr_fatura, XLO_NotasSemProvisao!nofi_dt_entrada
            
            'Correção dos lançamentos de baixa
            
            SubQOpenRecordset XLO_Duplicatas, "SELECT dupl_cd_duplicata, dupl_dt_pagrec, " & _
                            " dupl_tx_Status, dupl_tx_TipoPagRec, coco_cd_codigo, " & _
                            " dupl_tx_docpagrec, dupl_vl_valor, dupl_tx_estorno, dupl_tx_debcred " & _
                            " FROM Duplicatas WHERE dupl_nr_fatura = " & XLO_NotasSemProvisao!nofi_nr_fatura & "", Estatico
                            
            While Not XLO_Duplicatas.EOF
                If XLO_Duplicatas!dupl_tx_status = "R" And XLO_Duplicatas!dupl_vl_valor > 0 And (IsNull(XLO_Duplicatas!dupl_tx_Estorno) Or XLO_Duplicatas!dupl_tx_Estorno <> "S") Then
                    XLT_Consulta = "SELECT Count(*) as ContReg FROM (tipodocumentos " & _
                                    " RIGHT JOIN notasfiscais ON tipodocumentos.tido_cd_tipodoc = notasfiscais.tido_cd_tipodoc) " & _
                                    " RIGHT JOIN (duplicatas LEFT JOIN consfinrelfinanceirodescacresc ON " & _
                                    " duplicatas.dupl_cd_duplicata = consfinrelfinanceirodescacresc.dupl_cd_duplicata) ON " & _
                                    " notasfiscais.nofi_nr_fatura = duplicatas.dupl_nr_fatura WHERE dupl_tx_tipopagrec ='" & XLO_Duplicatas!dupl_tx_TipoPagRec & _
                                    "' AND coco_cd_codigo = " & XLO_Duplicatas!coco_cd_codigo & " " & _
                                    " AND dupl_tx_docpagrec= '" & XLO_Duplicatas!dupl_tx_DocPagRec & _
                                    "' AND tido_tx_nec='0' and dupl_dt_PagRec = " & FunNuloData(XLO_Duplicatas!dupl_dt_PagRec, NomeSgbd) & " " & _
                                    " AND (dupl_tx_estorno is null or dupl_tx_estorno = 'N'  or dupl_tx_estorno = '')"
                                    
                    SubQOpenRecordset XLO_VerificaConsolidado, XLT_Consulta, Estatico
                    
                    If XLO_VerificaConsolidado!ContReg > 1 Then
                        SubContabilizarParcela XLO_Duplicatas!dupl_cd_Duplicata, XLO_Duplicatas!dupl_dt_PagRec, True, False
                    Else
                        SubContabilizarParcela XLO_Duplicatas!dupl_cd_Duplicata, XLO_Duplicatas!dupl_dt_PagRec, False, False
                    End If
                End If
            
                XLO_Duplicatas.MoveNext
            Wend
                            
        End If
        
        XLO_NotasSemProvisao.MoveNext
    Wend
    
    XLO_NotasSemProvisao.Close
    XLO_VerificaConsolidado.Close
    XLO_Duplicatas.Close
        
    
    Conexao.CommitTrans
    
    MsgBox "Lançamentos de provisão gerados com sucesso!", vbInformation + vbOKOnly, "AVISO"
    
    Exit Sub
End Sub
