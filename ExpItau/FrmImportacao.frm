VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FrmImportacao 
   Caption         =   "Retorno de Pagamento Eletrônico - ITAÚ"
   ClientHeight    =   4155
   ClientLeft      =   1995
   ClientTop       =   1515
   ClientWidth     =   5085
   Icon            =   "FrmImportacao.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   4155
   ScaleWidth      =   5085
   WindowState     =   2  'Maximized
   Begin MSComDlg.CommonDialog DlgAbrirFigura 
      Left            =   2302
      Top             =   1837
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "FrmImportacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Caminho As String

Sub subImprimePendencias(XLT_LOTE As String)
  Dim XLT_FiltroLote As String
  
  'Abre o recordset
  Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM ConsFINOcorreciasImportacao")
  Set XGO_RSCABECALHO = Conexao.Execute("SELECT * FROM Empresas")
  
  'Verifica se o recordset possui registros
  If XGO_RSRELATORIO.EOF Then
    MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
    Exit Sub
  End If
  
  'Carrega o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelOcorrencias.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("Codigo").Text = PCodEmpresa
    .GetItemByName("FiltroLote").Text = Chr(34) & XLT_LOTE & Chr(34)
  End With
  
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
End Sub

Private Sub Form_Activate()
    Dim XLO_PARCELA As ADODB.Recordset   'Recordset para abrir as parcelas
    Dim XLT_TEXTO As String              'Armazena o arquivo texto
    Dim XLT_TITULO As String             'Armazena o nº do título (nº da fatura)
    Dim XLT_PARCELA As String            'Armazena o cód. da parcela
    Dim XLD_DATAPAG As Date              'Data de Pagamento
    Dim XLF_VALORPAGO As Double          'Valor pago
    Dim XLT_LOTE As String               'Lote de importacao
    Dim XLT_SQL As String                'Prepara Select
    Dim XLT_CONTROLE As String           'Nº de controle qdo for t. bancária
    Dim XLT_SIGLA As String              'Sigla do Tipo de documento
    Dim XLL_CODDUPL As Long              'Código da duplicata
    Dim XLI_SEQUENCIA As Integer         'Codigo sequencial de baixa
    Dim XLL_NRFATURA As Long
    Dim XLI_LINHA As Integer
    Dim XLT_OCORRENCIA As String
    Dim XLT_CODEMPRESA As Integer         'Código da empresa
        
    Set Formulario = Me
    
    DlgAbrirFigura.CancelError = False
    DlgAbrirFigura.FileName = DlgAbrirFigura.Filter
    DlgAbrirFigura.ShowOpen
    
    If DlgAbrirFigura.FileName = "" Then
        Unload Me
        Exit Sub
    Else
        XGT_LOCALARQ = DlgAbrirFigura.FileName
        XGT_ARQUIVO = DlgAbrirFigura.FileTitle
    End If

    Open XGT_LOCALARQ For Input Access Read As #1
    
    Conexao.Execute "DELETE FROM RelacaoOcorrencias"
    XLI_SEQUENCIA = 0
    XLI_LINHA = 1
    
    While Not EOF(1)
        Input #1, XLT_TEXTO
          
        If XLI_LINHA = 1 And ((Mid(XLT_TEXTO, 19, 2) + "." + Mid(XLT_TEXTO, 21, 3) + "." + Mid(XLT_TEXTO, 24, 3) + "/" + Mid(XLT_TEXTO, 27, 4) + "-" + Mid(XLT_TEXTO, 31, 2)) <> XGT_CGC) Then
            MsgBox ("O arquivo pertence a uma empresa diferente da empresa ativa!" + Chr(13) + "Saia do programa de exportação, ative a empresa desejada e tente novamente.")
            Close #1
            Exit Sub
        End If
        
'''        'Pega o código da empresa
'''        If XLI_LINHA = 1 Then
'''            XLT_CODEMPRESA = CInt(Mid(XLT_TEXTO, 101, 2))
'''        End If
        
        XLI_LINHA = XLI_LINHA + 1

        If Mid(XLT_TEXTO, 8, 1) = "3" Then
            XLT_LOTE = Mid(XLT_TEXTO, 4, 4)
            
            If Mid(XLT_TEXTO, 14, 1) = "A" Then
                XLT_TITULO = Left(Trim(Mid(XLT_TEXTO, 74, 20)), Len(Trim(Mid(XLT_TEXTO, 74, 20))) - 2)
                XLT_TITULO = Trim(XLT_TITULO)
                XLT_PARCELA = Right(Trim(Mid(XLT_TEXTO, 74, 20)), 1)
                XLD_DATAPAG = (Mid(XLT_TEXTO, 155, 2) & "/" & Mid(XLT_TEXTO, 157, 2) & "/" & Mid(XLT_TEXTO, 161, 2))
                XLF_VALORPAGO = (Mid(XLT_TEXTO, 163, 15) / 100)
            ElseIf Mid(XLT_TEXTO, 14, 1) = "O" Then
                XLT_TITULO = Left(Trim(Mid(XLT_TEXTO, 175, 20)), Len(Trim(Mid(XLT_TEXTO, 175, 20))) - 2)
                XLT_TITULO = Trim(XLT_TITULO)
                XLT_PARCELA = Right(Trim(Mid(XLT_TEXTO, 175, 20)), 1)
                XLD_DATAPAG = (Mid(XLT_TEXTO, 137, 2) & "/" & Mid(XLT_TEXTO, 139, 2) & "/" & Mid(XLT_TEXTO, 141, 4))
                XLF_VALORPAGO = (Mid(XLT_TEXTO, 145, 15) / 100)
            'Pagamento de tributos sem código de barras
            ElseIf Mid(XLT_TEXTO, 14, 1) = "N" Then
                XLT_TITULO = Left(Trim(Mid(XLT_TEXTO, 196, 20)), Len(Trim(Mid(XLT_TEXTO, 196, 20))) - 2)
                XLT_TITULO = Trim(XLT_TITULO)
                XLT_PARCELA = Right(Trim(Mid(XLT_TEXTO, 196, 20)), 1)
                
                'GPS
                If Mid(XLT_TEXTO, 18, 2) = "01" Then
                    XLD_DATAPAG = (Mid(XLT_TEXTO, 100, 2) & "/" & Mid(XLT_TEXTO, 102, 2) & "/" & Mid(XLT_TEXTO, 104, 4))
                    XLF_VALORPAGO = (Mid(XLT_TEXTO, 86, 14) / 100)
                'Darf Normal ou Simples
                ElseIf Mid(XLT_TEXTO, 18, 2) = "02" Or Mid(XLT_TEXTO, 18, 2) = "03" Then
                    XLD_DATAPAG = (Mid(XLT_TEXTO, 128, 2) & "/" & Mid(XLT_TEXTO, 130, 2) & "/" & Mid(XLT_TEXTO, 132, 4))
                    XLF_VALORPAGO = (Mid(XLT_TEXTO, 106, 14) / 100)
                'Darj
                ElseIf Mid(XLT_TEXTO, 18, 2) = "04" Then
                    XLD_DATAPAG = (Mid(XLT_TEXTO, 142, 2) & "/" & Mid(XLT_TEXTO, 144, 2) & "/" & Mid(XLT_TEXTO, 146, 4))
                    XLF_VALORPAGO = (Mid(XLT_TEXTO, 120, 14) / 100)
                'FGTS - GRF/GRRF/GRDE
                ElseIf Mid(XLT_TEXTO, 18, 2) = "11" Then
                    XLD_DATAPAG = (Mid(XLT_TEXTO, 144, 2) & "/" & Mid(XLT_TEXTO, 146, 2) & "/" & Mid(XLT_TEXTO, 148, 4))
                    XLF_VALORPAGO = (Mid(XLT_TEXTO, 152, 14) / 100)
                End If
                
            Else
                XLT_TITULO = Left(Trim(Mid(XLT_TEXTO, 183, 20)), Len(Trim(Mid(XLT_TEXTO, 183, 20))) - 2)
                XLT_TITULO = Trim(XLT_TITULO)
                XLT_PARCELA = Right(Trim(Mid(XLT_TEXTO, 183, 20)), 1)
                XLD_DATAPAG = (Mid(XLT_TEXTO, 145, 2) & "/" & Mid(XLT_TEXTO, 147, 2) & "/" & Mid(XLT_TEXTO, 149, 4))
                XLF_VALORPAGO = (Mid(XLT_TEXTO, 153, 15) / 100)
            End If
            
            'Código de Ocorrência
            XLT_OCORRENCIA = Mid(XLT_TEXTO, 231, 2)
          
            If Mid(XLT_TEXTO, 231, 2) = "00" And (Mid(XLT_TEXTO, 14, 1) = "A" Or Mid(XLT_TEXTO, 14, 1) = "J" Or Mid(XLT_TEXTO, 14, 1) = "O" Or Mid(XLT_TEXTO, 14, 1) = "N") Then
                XLT_SQL = _
                        "SELECT TipoDocumentos.tido_tx_Sigla, " & _
                            "  NotasFiscais.nofi_tx_controle, " & _
                            "  Duplicatas.* " & _
                        " FROM NotasFiscais LEFT OUTER JOIN " & _
                            "  TipoDocumentos ON NotasFiscais.tido_cd_TipoDoc = TipoDocumentos.tido_cd_TipoDoc LEFT OUTER JOIN " & _
                            "  Duplicatas ON NotasFiscais.nofi_nr_fatura = Duplicatas.dupl_nr_fatura " & _
                        " WHERE dupl_nr_Fatura = " & XLT_TITULO & _
                            "  AND dupl_nr_duplicata = '" & XLT_PARCELA & "'"
'''                            "  AND empr_cd_empresa = " & XLT_CODEMPRESA
                
                SubQOpenRecordset XLO_PARCELA, XLT_SQL, Estatico
                'XLT_OCORRENCIA = Mid(XLT_TEXTO, 231, 2)
            
                If Not XLO_PARCELA.EOF Then
                    XLT_CONTROLE = FunNulo(XLO_PARCELA!nofi_tx_controle)
                    XLT_SIGLA = FunNulo(XLO_PARCELA!tido_tx_sigla)
                    XLO_PARCELA.Close
    
                    XLT_SQL = _
                            "SELECT dupl_tx_Status, " & _
                                "  dupl_dt_PagRec, " & _
                                "  dupl_tx_DocPagrec, " & _
                                "  dupl_cd_Duplicata, " & _
                                "  dupl_nr_fatura " & _
                            " FROM Duplicatas INNER JOIN NotasFiscais ON Duplicatas.dupl_nr_Fatura = NotasFiscais.nofi_nr_fatura" & _
                            " WHERE dupl_nr_Fatura = " & XLT_TITULO & _
                                "  AND dupl_nr_duplicata = '" & XLT_PARCELA & "'"
'''                                "  AND empr_cd_empresa = " & XLT_CODEMPRESA
                                
                    SubQOpenRecordset XLO_PARCELA, XLT_SQL, Dinamico
                    
                    
                    If XLO_PARCELA!dupl_tx_Status <> "R" Then 'Incluído para impedir a alteração de duplicatas já realizadas - Larissa 02/10/09

                        XLI_SEQUENCIA = XLI_SEQUENCIA + 1
                        
                        If Not XLO_PARCELA.EOF Then
                            XLO_PARCELA!dupl_tx_Status = "R"
                            XLO_PARCELA!dupl_dt_pagRec = XLD_DATAPAG
                            XLO_PARCELA!dupl_tx_DocPagRec = Mid(XGT_ARQUIVO, 1, Len(XGT_ARQUIVO) - 4) + Format(XLI_SEQUENCIA, "00")
                            XLL_CODDUPL = XLO_PARCELA!dupl_cd_Duplicata
                        End If
                        
                        XLO_PARCELA.Update
                        XLL_NRFATURA = FunNulo(XLO_PARCELA("dupl_nr_fatura").Value)
                        XLO_PARCELA.Close
        
                        subAtualizaNotasFiscais XLL_NRFATURA
                        SubContabilizarParcela XLL_CODDUPL, XLD_DATAPAG, False, False
                    
                        If XLT_SIGLA = "TB" Then 'Transferencia Bancaria
                            SubQOpenRecordset XLO_PARCELA, "SELECT nofi_nr_Fatura FROM NotasFiscais WHERE nofi_tx_Controle = '" & XLT_CONTROLE & "' AND empr_cd_empresa = " & XLT_CODEMPRESA, Estatico 'Alterado em 21/10/09
                            
                            While Not XLO_PARCELA.EOF
                                If XLO_PARCELA!nofi_nr_fatura <> XLT_TITULO Then
                                    XLT_SQL = _
                                            "UPDATE Duplicatas " & _
                                            " SET dupl_tx_Status = 'R', " & _
                                                "dupl_dt_PagRec = " & FunNuloData(XLD_DATAPAG, NomeSgbd) & "," & _
                                                "dupl_tx_DocPagrec = '" & Mid(XGT_ARQUIVO, 1, Len(XGT_ARQUIVO) - 4) + Format(XLI_SEQUENCIA, "00") & "'" & _
                                            " WHERE dupl_nr_Fatura = " & XLO_PARCELA!nofi_nr_fatura & ""
                                    Conexao.Execute XLT_SQL
                                End If
                                
                                XLO_PARCELA.MoveNext
                            Wend
                            
                            XLO_PARCELA.Close
                        End If
                        
                        '******************REGISTRA LOG DA OPERAÇÃO**************************
                        ReDim XGM_MATRIZLOG(3, 2) As Variant
                        
                        XGM_MATRIZLOG(0, 0) = "Duplicata"
                        XGM_MATRIZLOG(1, 0) = "Data Pag/Rec"
                        XGM_MATRIZLOG(2, 0) = "Doc. Pag/Rec"
                        
                        XGM_MATRIZLOG(0, 1) = XLT_TITULO + "-" + XLT_PARCELA
                        XGM_MATRIZLOG(1, 1) = FunNuloData(XLD_DATAPAG, NomeSgbd)
                        XGM_MATRIZLOG(2, 1) = Mid(XGT_ARQUIVO, 1, Len(XGT_ARQUIVO) - 4) + Format(XLI_SEQUENCIA, "00")
                        
                        Call subRegistraLog("TelaExpBancaria", "2", funCriaDescricaoLog(XGM_MATRIZLOG, IMPORTACAO_FIN, PAGAMENTO_ELETRONICO_ITAU))
                        '*******************************************************************
                        
                    Else
                        XLT_OCORRENCIA = "XX" 'Nº de PP inexistente
                    End If
                End If
            End If
          
            '*********OCORRÊNCIAS***********
            XLT_SQL = "INSERT INTO RelacaoOcorrencias (ocor_cd_Codigo,banc_cd_Codigo, " & _
                            "dupl_nr_Fatura, dupl_nr_Duplicata, reoc_vl_ValorPago, " & _
                            "reoc_dt_Pagamento, reoc_nr_Lote) " & _
                        "VALUES ('" & XLT_OCORRENCIA & "', '" & Mid(XLT_TEXTO, 1, 3) & "', " & _
                            "" & XLT_TITULO & ",'" & XLT_PARCELA & "'," & FunTrataFloat(XLF_VALORPAGO) & ", " & _
                            "" & FunNuloData(XLD_DATAPAG, NomeSgbd) & ",'" & XLT_LOTE & "')"
                   
            Conexao.Execute XLT_SQL
            '*******************************
        End If
    Wend
    MsgBox ("Importacao realizada c/ sucesso !")
Close #1
    
    If (MsgBox("Deseja imprimir Relatório de Ocorrências ?", vbYesNo + vbQuestion, "ATENÇÃO")) = 6 Then
        Call subImprimePendencias("ARQUIVO: " & XGT_ARQUIVO & "        LOTE: " & XLT_LOTE)
    End If
    
End Sub

Sub subAtualizaNotasFiscais(FaturaDupl As Long)
  Dim StatusDupl As String
  Dim ResNF As ADODB.Recordset
  Dim xsigla As String, XControle As String

  'Verifica Se todas as duplicatas de uma nota já forma pagas. Se sim atualiza a nota
  SubQOpenRecordset ResNF, _
    "SELECT dupl_tx_status " & _
    "FROM Duplicatas where dupl_nr_fatura =" & FaturaDupl, _
    "Estatico"
  ResNF.MoveFirst
  
  While Not ResNF.EOF
    If ResNF!dupl_tx_Status <> "R" Then StatusDupl = ResNF!dupl_tx_Status
    ResNF.MoveNext
  Wend
  
  ResNF.Close
  
  If StatusDupl = "" Then StatusDupl = "R"
  
  If StatusDupl = "R" Then Conexao.Execute _
    "UPDATE NotasFiscais SET " & _
    "  nofi_tx_status = '" & StatusDupl & "' " & _
    "WHERE nofi_nr_fatura =" & FaturaDupl
  
End Sub
