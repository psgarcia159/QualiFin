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
  Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM ConsFINOcorreciasImportacao WHERE reoc_nr_Lote = '" & XLT_LOTE & "'")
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
    Set Formulario = FrmImportacao

    Dim XLO_PARCELA As Object   'Recordset para abrir as parcelas
    Dim XLT_TEXTO As String     'Armazena o arquivo texto
    Dim XLT_CODDUPLICATA As String  'Armazena o código chave da duplicata (título - nº da fatura)
    Dim XLT_TITULO As Integer   'Armazena o nº do título (nº da fatura)
    Dim XLT_PARCELA As String   'Armazena o cód. da parcela
    Dim XLD_DATAPAG As Date     'Data de Pagamento
    Dim XLF_VALORPAGO As Double 'Valor pago
    Dim XLT_LOTE As String      'Lote de importacao
    Dim XLT_SQL As String       'Prepara Select
    Dim XLT_CONTROLE As String  'Nº de controle qdo for t. bancária
    Dim XLT_SIGLA As String     'Sigla do Tipo de documento
       
    DlgAbrirFigura.CancelError = False
    DlgAbrirFigura.FileName = DlgAbrirFigura.Filter
    DlgAbrirFigura.ShowOpen
    
    If DlgAbrirFigura.FileName = "" Then
        Unload Me
        Exit Sub
    End If
    
    If DlgAbrirFigura.FileName <> "" Then
        XGT_LOCALARQ = DlgAbrirFigura.FileName
        XGT_ARQUIVO = DlgAbrirFigura.FileTitle
    End If

    XLT_LOTE = Right(Format(Now, "yyMMdd"), 5)
    Open XGT_LOCALARQ For Input Access Read As #1
    While Not EOF(1)
       Input #1, XLT_TEXTO

      If Mid(XLT_TEXTO, 8, 1) = "1" Or Mid(XLT_TEXTO, 8, 1) = "2" Then
          If (Mid(XLT_TEXTO, 8, 1) = "1" And Mid(XLT_TEXTO, 376, 2) = "17") Or _
             (Mid(XLT_TEXTO, 8, 1) = "2" And Mid(XLT_TEXTO, 376, 2) = "52") Then
              If Mid(XLT_TEXTO, 8, 1) = "1" Then
                  XLT_CODDUPLICATA = Mid(XLT_TEXTO, 42, 25)
                  XLD_DATAPAG = (Mid(XLT_TEXTO, 378, 2) & _
                               "/" & Mid(XLT_TEXTO, 380, 2) & _
                               "/" & Mid(XLT_TEXTO, 382, 2))
                  XLF_VALORPAGO = (Mid(XLT_TEXTO, 488, 13) / 100)
              Else
                  XLT_CODDUPLICATA = Mid(XLT_TEXTO, 80, 14)
                  XLD_DATAPAG = (Mid(XLT_TEXTO, 378, 2) & _
                               "/" & Mid(XLT_TEXTO, 380, 2) & _
                               "/" & Mid(XLT_TEXTO, 382, 2))
                  XLF_VALORPAGO = (Mid(XLT_TEXTO, 66, 13) / 100)
              End If
                
              XLT_SQL = "SELECT TipoDocumentos.tido_tx_Sigla, NotasFiscais.nofi_tx_controle, " & _
                            "Duplicatas.* FROM NotasFiscais LEFT OUTER JOIN " & _
                            "TipoDocumentos ON NotasFiscais.tido_cd_TipoDoc = TipoDocumentos.tido_cd_TipoDoc LEFT OUTER JOIN " & _
                            "Duplicatas ON NotasFiscais.nofi_nr_fatura = Duplicatas.dupl_nr_fatura " & _
                            "WHERE dupl_cd_duplicata = " & XLT_CODDUPLICATA
              SubQOpenRecordset XLO_PARCELA, XLT_SQL, Estatico
              'Não posso fazer tudo pelo código da duplicata ? Eliminaria XLT_TITULO e XLT_PARCELA
              XLT_TITULO = XLO_PARCELA!dupl_nr_Fatura
              XLT_PARCELA = XLO_PARCELA!dupl_nr_duplicata
              XLT_CONTROLE = XLO_PARCELA!nofi_tx_controle
              XLT_SIGLA = XLO_PARCELA!tido_tx_Sigla
              XLO_PARCELA.Close

              XLT_SQL = "UPDATE Duplicatas " & _
                        "SET dupl_tx_Status = 'R', " & _
                        "dupl_dt_PagRec = " & FunNuloData(XLD_DATAPAG, NomeSgbd) & "," & _
                        "dupl_tx_DocPagrec = '" & Mid(XGT_ARQUIVO, 1, Len(XGT_ARQUIVO) - 4) & "'" & _
                        "WHERE dupl_nr_Fatura = " & XLT_TITULO & " AND dupl_nr_duplicata = '" & XLT_PARCELA & "'"
              Conexao.Execute XLT_SQL
              subAtualizaNotasFiscais XLT_TITULO
              
              
              If XLT_SIGLA = "TB" Then 'Transferencia Bancaria
                   SubQOpenRecordset XLO_PARCELA, "SELECT nofi_nr_Fatura FROM NotasFiscais WHERE nofi_tx_Controle = '" & XLT_CONTROLE & "'", Estatico
                   While Not XLO_PARCELA.EOF
                        If XLO_PARCELA!nofi_nr_Fatura <> XLT_TITULO Then
                            XLT_SQL = "UPDATE Duplicatas " & _
                                        "SET dupl_tx_Status = 'R', " & _
                                        "dupl_dt_PagRec = " & FunNuloData(XLD_DATAPAG, NomeSgbd) & "," & _
                                        "dupl_tx_DocPagrec = '" & Mid(XGT_ARQUIVO, 1, Len(XGT_ARQUIVO) - 4) & "'" & _
                                        "WHERE dupl_nr_Fatura = " & XLO_PARCELA!nofi_nr_Fatura & ""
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
                XGM_MATRIZLOG(2, 1) = Mid(XGT_ARQUIVO, 1, Len(XGT_ARQUIVO) - 4)
                
                Call subRegistraLog("TelaExpBancaria", "2", funCriaDescricaoLog(XGM_MATRIZLOG, IMPORTACAO_FIN, PAGAMENTO_ELETRONICO_UNIBANCO))
                '*******************************************************************
                        

          End If
      
          '*********OCORRÊNCIAS***********
          XLT_SQL = "INSERT INTO RelacaoOcorrencias (ocor_cd_Codigo,banc_cd_Codigo, " & _
                        "dupl_nr_Fatura, dupl_nr_Duplicata, reoc_vl_ValorPago, " & _
                        "reoc_dt_Pagamento, reoc_nr_Lote) " & _
                    "VALUES ('" & Mid(XLT_TEXTO, 231, 2) & "', '" & Mid(XLT_TEXTO, 1, 3) & "', " & _
                        "" & XLT_TITULO & ",'" & XLT_PARCELA & "'," & XLF_VALORPAGO & ", " & _
                        "" & FunNuloData(XLD_DATAPAG, NomeSgbd) & ",'" & XLT_LOTE & "')"
                   
          Conexao.Execute XLT_SQL
          '*******************************
      End If
    Wend
    MsgBox ("Importacao realizada c/ sucesso !")
Close #1
    
    If (MsgBox("Deseja imprimir Relatório de Ocorrências ?", vbYesNo + vbQuestion, "ATENÇÃO")) = 6 Then
        Call subImprimePendencias(XLT_LOTE)
    End If
    
End Sub


Private Sub Form_Unload(Cancel As Integer)
  'Call subFechaConexaoQualifin
End Sub

Sub subAtualizaNotasFiscais(FaturaDupl As Integer)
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
    If ResNF!dupl_tx_status <> "R" Then StatusDupl = ResNF!dupl_tx_status
    ResNF.MoveNext
  Wend
  ResNF.Close
  If StatusDupl = "" Then StatusDupl = "R"
  If StatusDupl = "R" Then Conexao.Execute _
    "UPDATE NotasFiscais SET " & _
    "  nofi_tx_status = '" & StatusDupl & "' " & _
    "WHERE nofi_nr_fatura =" & FaturaDupl
  ResNF.Close
End Sub

