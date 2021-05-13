Attribute VB_Name = "ModQualiFin"
Option Explicit

'Variável que guarda o texto já mascarado
'Global TextoMascara As String
''Variável que Guarda o tipo de Pessoa: F:Fisica,J:Juridica,3:Jurídica Produtos,4:Jurídica Produtos e Serviços
'Global Pessoa As String * 1
''Variável que guarda a classe C:Cliente ou F:Fornecedor
'Global FornClie As String
'Guarda o ultimo valor da duplicata: 1 entrada pode ter até 3 duplicatas
'Global Duplic As String
'Global Chave As Variant 'Declarada no módulo de Variáveis Globais
'Global ChaveF As Variant  'Controla o código da fatura
Global ChaveD As Variant 'controla o código do desconto
Global ChaveDp As Variant 'controla o código da duplicata
Global ChaveGlosaDev As Variant 'controla o código da glosa ou devolucao
Global NFatura As Variant 'Nova fatura
'Global ChaveBanco As Variant
'Global xChave As Variant 'Armazena o valor do bookmark
'Global XFormulario As String 'Indica a partir de que formulario a tela foi chamada
'Global XFormForn As String 'indica qual formulário chamou o formulário de fornecedores
Global XControleTransf As String 'Armazena o nº de controle de um registro

'Variável utilizada na rotina de Prestação de Contas
'Global XPrestContas As String  'Informa se é uma Prestação de Contas ou um Cancelamento.

'Variáveis utilizadas na rotina de TelaDescAcresc
Global XVlDupl As Double 'Armazena o valor do da duplicata utilizado na TelaDuplicatas e TelaDescAcresc

'Variável que guarda a classe E:Entrada ou S:Saída
Global EntSaida As String

'Variável que guarda o tipode Recolhimento 1:ISS ou 2:IRRF
Global TipoRecolhi As String

'Variável que guarda o tipo de pagamento Ch:Cheque, B1:Borderô1 ou B2:Borderô2
Global TipoPagto As String


Sub subImprimePP(NumFat As Long, XLB_FATURA As Boolean)
  Dim FiltroCCusto As String
  Dim ResNF As Object
  Dim ResProc As Object
  Dim XFatura As Long
  Dim Qtd As Integer, x As Integer
  Dim XDtVenc As String, Xvalor As String
  Dim Xhistorico As String, Sql As String
  Dim XL0_RSSUBRELATORIO As ADODB.Recordset
  Dim XL0_RSSUBRELATORIO2 As ADODB.Recordset
  Dim XL0_RSSUBRELATORIO3 As ADODB.Recordset
  Dim XLD_VALORBRUTO As Double
  Dim XLT_EXISTE As String
  Dim XLT_PARCELA As String
  Dim XLT_DISTRIBUIDO As String

  FiltroCCusto = ""
        
  'Preparação do Arquivo de Impressão
  If XControle <> "" Then
    Sql = "DELETE FROM ProcPagto_Temp WHERE prte_cd_controle = '" & XControle & "'"
    Conexao.Execute Sql
  End If
  XControle = Trim(CStr(func_cd_operador)) + CStr(Date) + CStr(Time())
  XLD_VALORBRUTO = 0
  
  'Verifica se Foi distribuído
  SubQOpenRecordset ResNF, "SELECT nofi_tx_distribuir, sum(nofi_vl_valor) as VALOR FROM NotasFiscais WHERE nofi_nr_Fatura = " & NumFat & " group by nofi_tx_distribuir", Estatico
  While Not ResNF.EOF
     XLD_VALORBRUTO = XLD_VALORBRUTO + ResNF!Valor
     ResNF.MoveNext
  Wend
  
  ResNF.MoveFirst
  If Not ResNF.EOF Then
    If ResNF!nofi_tx_distribuir = "S" Or XLB_FATURA Then
        XLT_DISTRIBUIDO = "S"
    Else
        XLT_DISTRIBUIDO = "N"
    End If
    'XLD_VALORBRUTO = XLD_VALORBRUTO + ResNF!Valor
  End If
  ResNF.Close
  
  'Inserção dos Registros de Duplicatas
  Sql = "SELECT * FROM ConsFINProcPagto WHERE nofi_nr_fatura = " & NumFat & " order by dupl_nr_duplicata"
  SubQOpenRecordset ResProc, Sql, Estatico
  x = 1
  Qtd = ResProc.RecordCount
  While Not ResProc.EOF
    'XLD_VALORBRUTO = XLD_VALORBRUTO + ResProc!dupl_vl_valor
    XFatura = ResProc!nofi_nr_fatura
    Xhistorico = ResProc!historico
    Xvalor = ResProc!dupl_vl_valor
    Sql = "INSERT INTO ProcPagto_Temp (prte_cd_Controle, prte_tx_descricao,prte_vl_valor,nofi_nr_fatura,prte_nr_parcela) " _
        & "Values('" & XControle & "','" & Xhistorico & "'," & FunTrataFloat(Xvalor) & "," & XFatura & "," & x & ")"
    Conexao.Execute Sql
    x = x + 1
    ResProc.MoveNext
  Wend
  
  If Not ResProc.EOF Then
    ResProc.MovePrevious
  Else
    ResProc.MoveLast
  End If
  XDtVenc = ResProc!dupl_dt_vencimento
  XLT_PARCELA = ResProc!dupl_nr_duplicata
  
  ResProc.Close
  
  'Inserção dos Registros de Desconsto/Acréscimo
  Sql = "SELECT * FROM ConsFINProcPagtoDescAcresc WHERE dupl_nr_fatura = " & NumFat & " and dupl_nr_duplicata = '" & XLT_PARCELA & "'"
  SubQOpenRecordset ResProc, Sql, Estatico
  Do While Not ResProc.EOF
    XFatura = ResProc!dupl_nr_fatura
    Xhistorico = FunNulo(ResProc!deac_tx_descricao)
    Xvalor = FunNulo(ResProc!DA)
    Sql = "INSERT INTO ProcPagto_Temp (prte_cd_Controle, prte_tx_descricao,prte_vl_valor,nofi_nr_fatura) " _
        & "Values('" & XControle & "','" & Xhistorico & "'," & FunTrataFloat(Xvalor) & "," & XFatura & ")"
    Conexao.Execute Sql
    ResProc.MoveNext
  Loop
  ResProc.Close
  
  'Inserção dos Registros de DescontosNF
  Sql = "SELECT * FROM ConsFINProcPagtoDesc WHERE nofi_nr_fatura = " & NumFat
  SubQOpenRecordset ResProc, Sql, Estatico
  Do While Not ResProc.EOF
    'XLD_VALORBRUTO = XLD_VALORBRUTO + ResProc!deen_vl_valor
    XFatura = ResProc!nofi_nr_fatura
    Xhistorico = FunNulo(ResProc!desc_tx_descricao)
    Xvalor = FunNulo(ResProc!deen_vl_valor)
    Sql = "INSERT INTO ProcPagto_Temp (prte_cd_Controle, prte_tx_descricao,prte_vl_valor,nofi_nr_fatura) " _
        & "Values('" & XControle & "','" & Xhistorico & "'," & FunTrataFloat(Xvalor) & "," & XFatura & ")"
    Conexao.Execute Sql
    ResProc.MoveNext
  Loop
  ResProc.Close
        
  'Verifica a quantidade de parcelas
  SubQOpenRecordset ResNF, "SELECT dupl_cd_duplicata FROM Duplicatas where dupl_nr_fatura =" & NumFat, "Estatico"
  If Not ResNF.EOF Then
    ResNF.MoveFirst
  Dim Cont As String
    Cont = "0"
    While Not ResNF.EOF
        Cont = CStr(CInt(Cont) + 1)
        ResNF.MoveNext
    Wend
  End If
  ResNF.Close
        
  XGT_SELECAO = "ConsFINFluxoCaixa.dupl_nr_fatura = " & NumFat & ""
  
  'Abre os recordsets e verificar se eles possuem dados
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINFluxoCaixa WHERE " & XGT_SELECAO)
  Set XL0_RSSUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ProcPagto_Temp WHERE prte_cd_Controle='" & XControle & "'")
  Set XL0_RSSUBRELATORIO2 = ConexaoRelatorio.Execute("SELECT * FROM ConsFINDistribCopiaCheque WHERE nofi_nr_fatura=" & NumFat & "")
  Set XL0_RSSUBRELATORIO3 = ConexaoRelatorio.Execute("SELECT * FROM ConsFINDescAcresc")
  If XGO_RSRELATORIO.EOF Then
    MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
    'FrmRelChEmitidos.MousePointer = vbDefault
    Exit Sub
  End If
  
  'Abre o relatório
  FrmVisRelatoriosImprimeDireto.Caption = "Processo de Pagamento"
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\ProcessoPagto.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Atualiza a tabela de Duplicatas
  SubQOpenRecordset ResNF, "SELECT dupl_dt_ProcPagamento FROM Duplicatas where dupl_nr_fatura =" & NumFat, Dinamico
  ResNF.MoveFirst
  While Not ResNF.EOF
    If IsNull(ResNF!dupl_dt_ProcPagamento) Then
        XLT_EXISTE = "N" 'O processo foi impresso pela 1ª vez
        ResNF!dupl_dt_ProcPagamento = Format(Now, "DD/MM/YY")
    Else
        XLT_EXISTE = "S" 'O processo já foi impresso anteriormente
    End If
    ResNF.MoveNext
  Wend
  ResNF.Close
  
  '********** Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CCusto").Text = Chr(34) + FiltroCCusto + Chr(34)
    .GetItemByName("QuantParcela").Text = Chr(34) + Cont + Chr(34)
    .GetItemByName("VlBrutoNF1").Text = Chr(34) + CStr(XLD_VALORBRUTO) + Chr(34)
    .GetItemByName("VencParcela").Text = Chr(34) + XDtVenc + Chr(34)
    .GetItemByName("Empresa").Text = Chr(34) + PEmpresa + Chr(34)
    .GetItemByName("JaFoiImpresso").Text = Chr(34) + XLT_EXISTE + Chr(34)
    .GetItemByName("Distribuido").Text = Chr(34) + XLT_DISTRIBUIDO + Chr(34)
  End With
  FrmVisRelatoriosImprimeDireto.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XL0_RSSUBRELATORIO, "ProcPagto_Temp"
  FrmVisRelatoriosImprimeDireto.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XL0_RSSUBRELATORIO2, "ConsFINDistribCopiaCheque"
  FrmVisRelatoriosImprimeDireto.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XL0_RSSUBRELATORIO3, "ConsFINDescAcresc"
  FrmVisRelatoriosImprimeDireto.SubVerRelatorio XGR_RELATORIO, ""

  '///////Impressão do Anexo do Processo (p/notas distribuidas)//////
  If XLT_DISTRIBUIDO = "S" Then
    Dim XLO_RSRELATORIOANEXO As New ADODB.Recordset
    Dim XLR_RELATORIOANEXO As New CRAXDRT.Report
  
    Set XLO_RSRELATORIOANEXO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINDistribCopiaCheque WHERE nofi_nr_fatura=" & NumFat & "")
      
    'Abre o relatório
    FrmVisRelatoriosImprimeDireto.Caption = "Anexo do Processo de Pagamento"
    Set XLR_RELATORIOANEXO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\AnexoProcPagto.rpt")
  
    'Passa o recordset para o relatório
    XLR_RELATORIOANEXO.Database.SetDataSource XLO_RSRELATORIOANEXO, 3, 1
  
    '********** Ativa os Relatórios
    With XLR_RELATORIOANEXO.FormulaFields
        .GetItemByName("NumProcesso2").Text = Chr(34) + CStr(NumFat) + Chr(34)
    End With
    FrmVisRelatoriosImprimeDireto.SubVerRelatorio XLR_RELATORIOANEXO, ""
  End If
  '//////////////////////////////////////////////////////////////////
  

  
  XFormulario = "TelaNotasFiscais"
  '*************** Imprimir relação de notas da fatura *******************
  If XLB_FATURA Then
    If MsgBox("Deseja imprimir a relação de Notas Fiscais desta Fatura?", vbQuestion + vbOKCancel, "ATENÇÃO") = vbOK Then
      Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINNotasFiscais where nofi_nr_fatura = " & NumFat & "")
      Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
            
      'Abre o relatório
      FrmVisRelatoriosImprimeDireto.Caption = "Relação de Notas da Fatura Nº " + CStr(NumFat)
      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelNotasProcPagto.rpt")
      
      'Passa o recordset para o relatório
      XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1

      '********** Ativa os Relatórios
      XGR_RELATORIO.FormulaFields.GetItemByName("CodEmpresa").Text = Chr(34) & _
        CStr(PCodEmpresa) & Chr(34)
      FrmVisRelatoriosImprimeDireto.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
      FrmVisRelatoriosImprimeDireto.SubVerRelatorio XGR_RELATORIO, ""
    Else
      Exit Sub
    End If
  End If
End Sub


Sub SubContabilizarConsolidado(XLL_CODCCORRENTE As Long, XLT_TIPOPAGTO As String, XLT_DOCPAGREC As String, _
    XLD_PAGREC As Date, XLI_LOTE As Integer, XLF_VLCONSOLIDADO As Currency)
    'Essa procedure tem o objetivo de contabilizar a parte total de um pagto/Rec consolidado
    'Ela deverá ser chamada da tela de cheque, crédito/débito em CC e borderôs
    '**********PARÂMETROS**************
    'XLL_CODCCORRENTE   'Código da Conta corrente
    'XLT_DOCPAGREC      'Nº do Doc PagRec
    'XLD_PAGREC         'Data do Pagto/Rec
    'XLI_LOTE           'Lote do lançamento contábil
    '**********************************
    Dim XLT_SQL As String
    Dim XLO_PARCELA As Object
    Dim XLT_TIPO As String
    Dim XLT_CONTACREDITO As String
    Dim XLT_CONTADEBITO As String
    Dim XLT_PCRCREDITO As String
    Dim XLT_PCRDEBITO As String
    Dim XLT_HISTORICO As String
    Dim XLT_HISTCUSTO As String   'Armazena Historico do Custos
    Dim XLI_CODLANC As String
    Dim XLL_CODDUPL As Long     'Código da duplicata
    
    'XLT_SQL = "SELECT codCCorrente FROM ConsFINExpContabilidade2 " & _
                "WHERE coco_cd_codigo = " & XLL_CODCCORRENTE & "" & _
                " and empr_cd_empresa = " & PCodEmpresa & ""
                
    XLT_SQL = "SELECT * FROM ConsFINExpContabilidade2 " & _
                        " WHERE coco_cd_codigo = " & XLL_CODCCORRENTE & "" & _
                        " AND dupl_tx_tipopagrec ='" & XLT_TIPOPAGTO & "'" & _
                        " AND dupl_tx_docpagrec= '" & XLT_DOCPAGREC & "' AND dupl_dt_pagrec= " & FunNuloData(XLD_PAGREC, NomeSgbd) & "" & _
                        " AND empr_cd_empresa = " & PCodEmpresa & ""
        
    SubQOpenRecordset XLO_PARCELA, XLT_SQL, Estatico
    XLT_TIPO = XLO_PARCELA!dupl_tx_debcred
    XLL_CODDUPL = XLO_PARCELA!dupl_cd_Duplicata
    If XLT_TIPO = "D" Then
        If XLO_PARCELA!dupl_vl_valor > 0 Then
            XLT_CONTACREDITO = XLO_PARCELA!plcocontacc
            XLT_CONTADEBITO = ""
        Else
            XLT_CONTACREDITO = ""
            XLT_CONTADEBITO = XLO_PARCELA!plcocontacc
        End If
    Else
        If XLO_PARCELA!dupl_vl_valor > 0 Then
            XLT_CONTACREDITO = ""
            XLT_CONTADEBITO = XLO_PARCELA!plcocontacc
        Else
            XLT_CONTADEBITO = ""
            XLT_CONTACREDITO = XLO_PARCELA!plcocontacc
        End If
    End If
    XLT_PCRCREDITO = ""
    XLT_PCRDEBITO = ""
    'XLT_HISTORICO = Mid("Total do cheque consolidado nº: " + XLO_PARCELA!dupl_tx_DocPagRec + "C/C: " + XLO_PARCELA!coco_cd_agencia + XLO_PARCELA!coco_tx_conta, 1, 60)
    If XGB_PQUALICONT Then 'possui contabilidade, o histórico pode ser maior
        XLT_HISTORICO = Mid("TOTAL CONSOLIDADO Nº DOC: " + XLO_PARCELA!dupl_tx_DocPagRec + "C/C: " + XLO_PARCELA!coco_cd_agencia + XLO_PARCELA!coco_tx_conta, 1, 120)
    Else
        XLT_HISTORICO = Mid("TOTAL CONSOLIDADO Nº DOC: " + XLO_PARCELA!dupl_tx_DocPagRec + "C/C: " + XLO_PARCELA!coco_cd_agencia + XLO_PARCELA!coco_tx_conta, 1, 60)
    End If
    
    'Gravar o Banco com o valor do ch. consolidado
    XLI_CODLANC = funDefinirCodigoLanc(XLD_PAGREC, XLI_LOTE)
    XLT_SQL = "INSERT INTO Lancamentos(lanc_nr_Lote, lanc_cd_Lanc, " & _
            " lanc_dt_Data, " & _
            " cere_cd_pcrCreditar, cere_cd_pcrDebitar, " & _
            " plco_cd_Credito, plco_cd_Debito," & _
            " lanc_tx_historico, lanc_vl_valor," & _
            " empr_cd_empresa, lanc_tx_DescCustos, " & _
            " iden_cd_Projeto, lanc_cd_OrigemFin, lanc_tx_Origem) " & _
        " VALUES (" & XLI_LOTE & ", " & XLI_CODLANC & "," & _
            "" & FunNuloData(XLD_PAGREC, NomeSgbd) & "," & _
            "" & FunNuloBanco(XLT_PCRCREDITO) & "," & FunNuloBanco(XLT_PCRDEBITO) & "," & _
            "" & FunNuloBanco(XLT_CONTACREDITO) & "," & FunNuloBanco(XLT_CONTADEBITO) & "," & _
            "'" & FunNulo(FunTrataString(XLT_HISTORICO)) & "'," & FunTrataFloat(XLF_VLCONSOLIDADO) & "," & _
            "" & PCodEmpresa & ",'" & FunNulo(FunTrataString(XLO_PARCELA!nofi_tx_historico)) & "'," & _
            "" & FunNuloBanco(XLO_PARCELA!iden_cd_Projeto) & ", " & XLL_CODDUPL & ",'FD')"
    Conexao.Execute XLT_SQL
End Sub


Function TextoExisteGrid(ControleDados As Object, Campo As String, Valor As Variant, TipoValor As String, Mascara As MaskEdBox, TextoErro As String, Campo1 As String, Formato As String) As String
 '******** NÃO ESTÁ SENDO UTILIZADA *********
'    'TextoExisteGrid -> Retorna Campo texto p/ Pnl ou Txt
'    'ControleDados   -> Data que será filtrado
'    'Campo              -> Campo que será filtrado
'    'Valor                 -> Valor que será procurado
'    'TipoValor           -> N:numérico ; T:texto
'    'Mascara            -> MaskEdBox onde será pego o valor
'    'TextoErro          -> Texto apresentado caso não encontrado
'    'Campo1            -> Campo texto p/ Pnl ou Txt
'    'Formato            -> Colocar máscara usando 0 ex.: ## fica "00"
'
'    Dim Selecao As String
'    Dim RecSelecao As Object
'    Dim Ordem As String
'
'    Selecao = UCase(ControleDados.RecordSource)
'    If InStr(Selecao, "ORDER BY") <> 0 Then
'        Ordem = Mid$(Selecao, InStr(Selecao, "ORDER BY"))
'        Selecao = Mid$(Selecao, 1, Len(Selecao) - Len(Ordem))
'    Else
'        Ordem = ""
'    End If
'    If InStr(Selecao, "WHERE") = 0 Then
'        If TipoValor = "N" Then
'            Selecao = Selecao + " WHERE " + Campo + "=" + Str$(Valor)
'        Else
'            Selecao = Selecao + " WHERE " + Campo + "='" + UCase(Valor) + "'"
'        End If
'    Else
'        If TipoValor = "N" Then
'            Selecao = Selecao + " AND " + Campo + "=" + Str$(Valor)
'        Else
'            Selecao = Selecao + " AND " + Campo + "='" + UCase(Valor) + "'"
'        End If
'    End If
'    subQOpenRecordset RecSelecao, Selecao + " " + Ordem, "Estatico"
'    If RecSelecao.EOF And RecSelecao.BOF Then
'        MsgBox TextoErro, vbCritical, "ATENÇÃO"
'        TextoExisteGrid = ""
'        Mascara.Text = "" 'Limpa o campo caso o nº digitado não exista
'        Mascara.SetFocus
'    Else
'        If TipoValor = "N" Then
'            Mascara.Text = Format$(Val(Mascara.Text), Formato)
'        End If
'        TextoExisteGrid = RecSelecao(Campo1)
'    End If
End Function
Sub SubContabilizarParcela(XLL_CODDUPLICATA As Long, XLD_PAGTOREC As Date, XLB_CONSOLIDADO As Boolean, XLB_ALTERACONSOLIDADO As Boolean)
    '********************DECRIÇÃO DA PROCEDURE***********************************
    'Contabilização de registros parte do caixa(parcela) - Base provisão ou caixa
    '****************************************************************************
    
    '**************PARÂMETROS*************************
    'XLL_FATURA (Nº da fatura da Parcela)
    'XLD_PAGTOREC (Data de PagtoRec da Parcela)
    'XLB_CONSOLIDADO (Indica se o pagto é consolidado)
    '*************************************************
    
    Dim XLL_FATURA As Long          'Nº da Fatura
    Dim XLL_CODCCORRENTE As Long    'Código da conta corrente
    Dim XLI_CODLANC As Integer      'Código para a tabela de Lançamentos
    Dim XLI_LOTE As Integer         'Nº do Lote
    Dim XLI_CODLANCBANCO As Integer 'Código de lançamento do banco
    Dim XLI_CONT As Integer         'Contador para o nº de parcelas
    Dim XLI_IDENTIFICADOR As Integer 'Código do identificador
    Dim XLO_PARCELA As Object       'Recordset com os dados das parcelas
    Dim XLO_VLCONSOLIDADO As Object 'Recordset para obter o valor do pagto consolidado
    Dim XLO_DESCONTOS As Object     'Recordset com os dados das parcelas
    Dim XLO_PARCESPECIAL As Object  'Recordset para tipos de documentos como TB, DEV, REST etc.
    Dim XLO_CHECK As Object         'Recordset para  definir o lote
    Dim XLB_PROVISIONADO As Boolean 'Indica se o lançamento foi provisionado
    Dim XLT_SQL As String           'Prepara Select
    Dim XLT_HISTBANCO As String     'Histórico utilizado para o Banco
    Dim XLT_TIPOPAGTO As String     'Tipo de Pagto/rec (se cheque, dinheiro...)
    Dim XLT_PCRDEBITO As String, XLT_PCRCREDITO As String         'C. Custo de débito e crédito
    Dim XLT_CONTADEBITO As String, XLT_CONTACREDITO As String     'C. Contábil de débito e crédito
    Dim XLT_CONTADEBITOCC As String, XLT_CONTACREDITOCC As String 'C. Contábil (Banco ou forn) de débito e crédito
    Dim XLT_HISTORICO As String     'Histórico Contábil
    Dim XLT_HISTCUSTO As String     'Histórico do Custos = financeiro
    Dim XLT_TIPO As String          'Tipo do lançamento(crédito ou débito)
    Dim XLT_DOCPAGREC As String     'Nº do doc pag/rec
    Dim XLF_VALOR As Currency       'Valor do lançamento
    Dim XLF_VALORBANCO As Currency  'Valor da parte do Banco
    Dim XLF_VALORDESC As Currency   'Valor de Desconto
    Dim XLF_VALORDESCACRESC As Currency  'Valor do desconto acrescimo
    Dim XLF_VLCONSOLIDADO As Currency 'Total de valores consolidados
    Dim XLF_VALORDUPL As Currency     'Valor da parcela
    Dim XLV_POSICAO As Variant      'Armazena a posição do grid
    Dim XLB_GRAVARBANCO As Boolean  'INDICA SE A PARTE DO BANCO JÁ PODE SER GRAVADA
    Dim XLB_GRAVARDESCACRESC As Boolean 'INDICA SE A PARTE DE DESC ACREC JÁ PODE SER GRAVADA
    Dim XLL_DUPLICATA As Long       'Identificar os descontos acréscimos dessa duplicata
    Dim XLL_FATURAANT As Long
    Dim XLL_FATURAATUAL As Long
    Dim XLL_CODDESC As Long
    Dim XLL_CODDESCPROX As Long
    Dim XLF_TOTALPORCODDESC As Currency
    Dim XLI_CONTDESC As Integer
    Dim XLO_CHECAESTOQUE As Object
    Dim XLT_SIGLAANT As String
    Dim XLT_SIGLA As String
    Dim XLF_TOTALDISTRIB As Currency    'Controla o total de distribuição para evitar erros de aproximação
    Dim XLF_TOTALGERALDESC As Currency
    Dim XLB_CONTABILIZOUDESCACRESC As Boolean  'Para indicar se o desc/acresc da parcela já foi contabilizado
    
    XLB_GRAVARBANCO = False
    XLB_GRAVARDESCACRESC = False
    'Pegar o número do Lote e Lancamento para cadastrar no mesmo lote do dia
    'Origem = FN - Financeiro Nota ou FD - Financeiro Duplicata
    XLT_SQL = "SELECT lanc_dt_data,lanc_nr_Lote,lanc_cd_Lanc,empr_cd_empresa FROM Lancamentos " & _
                "WHERE lanc_dt_data = " & FunNuloData(XLD_PAGTOREC, NomeSgbd) & " AND " & _
                    "lanc_tx_origem LIKE 'F%' AND " & _
                    "empr_cd_empresa = " & PCodEmpresa & _
                 " ORDER BY lanc_nr_lote DESC, lanc_cd_lanc DESC"
    SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
    If XLO_CHECK.EOF Then
        XLI_LOTE = (FunDefinirUltimoLote(XLD_PAGTOREC))
        'XLI_LANCAMENTO = 0
    Else
        XLI_LOTE = XLO_CHECK!lanc_nr_lote
        'XLI_LANCAMENTO = XLO_CHECK!lanc_cd_lanc
    End If
    XLO_CHECK.Close
    
    XLL_DUPLICATA = XLL_CODDUPLICATA 'Se não for pagto consolidado já recebe o cód. duplicata p/ verificar os desc/Acresc
    'Prever se tem estorno. Qdo tiver e está alterando a parcela estornada, não precisa considerar o estorno
    'Só considerar o estorno quando estiver alterando um outro documento que faça parte do consolidado
    XLT_SQL = "SELECT * FROM ConsFINExpContabilidade2 " & _
                "WHERE dupl_cd_duplicata = " & XLL_CODDUPLICATA & "" & _
                    " AND (dupl_tx_Estorno is null OR dupl_tx_Estorno = 'N' OR dupl_tx_Estorno = '') " & _
                    " AND empr_cd_empresa = " & PCodEmpresa & ""
    SubQOpenRecordset XLO_PARCELA, XLT_SQL, Estatico
    If Not XLO_PARCELA.EOF Then
        XLI_CONT = XLO_PARCELA.RecordCount
        XLT_TIPO = XLO_PARCELA!dupl_tx_debcred
        XLT_TIPOPAGTO = XLO_PARCELA!dupl_tx_TipoPagRec
        XLL_FATURA = XLO_PARCELA!dupl_nr_fatura
        XLL_CODCCORRENTE = FunNuloVal(XLO_PARCELA!coco_cd_codigo)
        XLT_DOCPAGREC = XLO_PARCELA!dupl_tx_DocPagRec
    
        'Apagar os Lançamentos contábeis relacionados com esta Duplicata para gravar novos
        If XLB_ALTERACONSOLIDADO = False Then
            XLT_SQL = "DELETE FROM Lancamentos " & _
                        "WHERE lanc_cd_OrigemFin = " & XLO_PARCELA!dupl_cd_Duplicata & " AND " & _
                                "lanc_tx_Origem = 'FD' AND " & _
                                "empr_cd_empresa = " & PCodEmpresa
            Conexao.Execute XLT_SQL
        End If
        
        ''******Verifica se foi provisionado**********
        XLT_SQL = "SELECT lancamentos.lanc_cd_lanc FROM lancamentos LEFT JOIN notasfiscais ON lancamentos.lanc_cd_origemfin = notasfiscais.nofi_cd_notafiscal " & _
                    "WHERE   (lanc_tx_Origem = 'FN' or lanc_tx_Origem = 'T')  AND nofi_nr_fatura = " & XLL_FATURA & ""
        SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
                
        If XLO_CHECK.EOF Then 'NAO FOI PROVISIONADO
            '//////VERIFICAR QUANDO POSSUIR ESTOQUE O LANÇAMENTO NO QUALICONT EXP. PELO QUALIMAT////
            If XGB_PQUALIEST Then
                XLT_SQL = "SELECT lancamentos.lanc_cd_lanc FROM Lancamentos " & _
                        " WHERE lanc_tx_Origem = 'EE' AND " & _
                        " empr_cd_empresa = " & PCodEmpresa & " AND " & _
                        " lanc_cd_Estoque =(SELECT enma_nr_Ordem FROM EntradaMateriais " & _
                        " WHERE  nofi_cd_NotaFiscal = (SELECT min(nofi_cd_NotaFiscal) " & _
                        " FROM NotasFiscais WHERE nofi_nr_fatura = " & XLL_FATURA & "))"

                SubQOpenRecordset XLO_CHECAESTOQUE, XLT_SQL, Estatico
                If Not XLO_CHECAESTOQUE.EOF Then
                    XLB_PROVISIONADO = True
                Else
                    XLB_PROVISIONADO = False
                End If
                XLO_CHECAESTOQUE.Close
            Else
            '/////////////////////////////////////////////////////////////////////
                XLB_PROVISIONADO = False
            End If
        Else
            XLB_PROVISIONADO = True
        End If
        XLO_CHECK.Close
        ''********************************************
        
        If XLB_CONSOLIDADO Then
        'se o pagto é consolidado será necessário pegar o valor total para posterior
        'contabilização da parte do banco
            XLT_SQL = "SELECT sum((CASE WHEN Duplicatas.dupl_vl_valor > 0 THEN Duplicatas.dupl_vl_valor else 0 END)  + ConsFINRelFinanceiroDescAcresc.desconto + ConsFINRelFinanceiroDescAcresc.acrescimo ) as ValorChCons,  " & _
                    " count(Duplicatas.dupl_cd_duplicata) as TotalCheques FROM (tipodocumentos " & _
                    " RIGHT JOIN notasfiscais ON tipodocumentos.tido_cd_tipodoc = notasfiscais.tido_cd_tipodoc) " & _
                    " RIGHT JOIN (duplicatas LEFT JOIN consfinrelfinanceirodescacresc ON " & _
                    " duplicatas.dupl_cd_duplicata = consfinrelfinanceirodescacresc.dupl_cd_duplicata) ON " & _
                    " notasfiscais.nofi_nr_fatura = duplicatas.dupl_nr_fatura " & _
                    " where dupl_tx_tipopagrec ='" & XLT_TIPOPAGTO & "' and coco_cd_codigo = " & XLO_PARCELA!coco_cd_codigo & " " & _
                    " and dupl_tx_docpagrec= '" & XLO_PARCELA!dupl_tx_DocPagRec & "' and tido_tx_nec='0' and dupl_dt_PagRec = " & FunNuloData(XLD_PAGTOREC, NomeSgbd) & ""
    
            SubQOpenRecordset XLO_VLCONSOLIDADO, XLT_SQL, Estatico
            XLF_VLCONSOLIDADO = XLO_VLCONSOLIDADO!ValorChCons
            XLO_VLCONSOLIDADO.Close
            
            XLO_PARCELA.Close
            
            If XLB_ALTERACONSOLIDADO = False Then
                XLT_SQL = "SELECT * FROM ConsFINExpContabilidade2 " & _
                                " WHERE coco_cd_codigo = " & XLL_CODCCORRENTE & "" & _
                                " AND dupl_tx_tipopagrec ='" & XLT_TIPOPAGTO & "'" & _
                                " AND dupl_tx_docpagrec= '" & XLT_DOCPAGREC & "'" & _
                                " AND empr_cd_empresa = " & PCodEmpresa & "" & _
                                " AND dupl_dt_PagRec = " & FunNuloData(XLD_PAGTOREC, NomeSgbd) & ""
            Else
                XLT_SQL = "SELECT * FROM ConsFINExpContabilidade2 " & _
                                " WHERE dupl_cd_Duplicata = " & XLL_CODDUPLICATA & ""
            End If
            SubQOpenRecordset XLO_PARCELA, XLT_SQL, Estatico
        End If
        
        XLI_CONTDESC = 0
        XLF_TOTALDISTRIB = 0
        While Not XLO_PARCELA.EOF
            If XLB_CONSOLIDADO Then
                If XLL_FATURA <> XLO_PARCELA!dupl_nr_fatura Then
                    'O próximo lançamento não faz parte da mesma fatura
                    XLI_CONTDESC = 0
                    XLF_TOTALDISTRIB = 0
                    XLB_CONTABILIZOUDESCACRESC = False
                End If
                XLL_FATURA = XLO_PARCELA!dupl_nr_fatura
                XLL_DUPLICATA = XLO_PARCELA!dupl_cd_Duplicata
                SubQOpenRecordset XLO_CHECK, "SELECT count(dupl_cd_Duplicata) as Registros FROM ConsFINExpContabilidade2 " & _
                                " WHERE dupl_cd_duplicata = " & XLL_DUPLICATA & "" & _
                                " and empr_cd_empresa = " & PCodEmpresa & "", Estatico
                'SubQOpenRecordset XLO_CHECK, "select count(dupl_cd_Duplicata) as Registros From duplicatas WHERE dupl_nr_Fatura = " & XLL_FATURA & "", Estatico
                XLI_CONT = XLO_CHECK!Registros
                XLO_CHECK.Close
                
                ''******Verifica se foi provisionado**********
                XLT_SQL = "SELECT lancamentos.lanc_cd_lanc FROM lancamentos LEFT JOIN notasfiscais ON lancamentos.lanc_cd_origemfin = notasfiscais.nofi_cd_notafiscal " & _
                            "WHERE  (lanc_tx_Origem = 'FN' or lanc_tx_Origem = 'T') AND nofi_nr_fatura = " & XLL_FATURA & ""
                SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
                
                If XLO_CHECK.EOF Then 'NAO FOI PROVISIONADO
                    '//////VERIFICAR QUANDO POSSUIR ESTOQUE O LANÇAMENTO NO QUALICONT EXP. PELO QUALIMAT////
                    If XGB_PQUALIEST Then
                        XLT_SQL = "SELECT lancamentos.lanc_cd_lanc FROM Lancamentos " & _
                                " WHERE lanc_tx_Origem = 'EE' AND " & _
                                " empr_cd_empresa = " & PCodEmpresa & " AND " & _
                                " lanc_cd_Estoque =(SELECT enma_nr_Ordem FROM EntradaMateriais " & _
                                " WHERE  nofi_cd_NotaFiscal = (SELECT min(nofi_cd_NotaFiscal) " & _
                                " FROM NotasFiscais WHERE nofi_nr_fatura = " & XLL_FATURA & "))"
        
                        SubQOpenRecordset XLO_CHECAESTOQUE, XLT_SQL, Estatico
                        If Not XLO_CHECAESTOQUE.EOF Then
                            XLB_PROVISIONADO = True
                        Else
                            XLB_PROVISIONADO = False
                        End If
                        XLO_CHECAESTOQUE.Close
                    Else
                    '/////////////////////////////////////////////////////////////////////
                        XLB_PROVISIONADO = False
                    End If
                Else
                    XLB_PROVISIONADO = True
                End If
                XLO_CHECK.Close
                ''********************************************
                'ZERAR VARIÁVEIS
                XLT_CONTADEBITO = ""
                XLT_PCRDEBITO = ""
                XLT_CONTACREDITO = ""
                XLT_PCRCREDITO = ""
            'Else
                'XLF_TOTALDISTRIB = XLF_TOTALDISTRIB + XLO_PARCELA!distvalor
                'XLF_TOTALDISTRIB = XLF_TOTALDISTRIB + ((XLO_PARCELA!distvalor * 100 \ 1) / 100)
            End If
            If IsNull(XLO_PARCELA!tido_tx_Sigla) Or (XLO_PARCELA!tido_tx_Sigla <> "TB" _
                And XLO_PARCELA!tido_tx_PrestContas = "0" And XLO_PARCELA!tido_tx_Sigla <> "DEV" _
                And XLO_PARCELA!tido_tx_Adiantamento = "0" And XLO_PARCELA!tido_tx_Sigla <> "REST" _
                And XLO_PARCELA!tido_tx_Sigla <> "NP") Then
                XLF_VALORDESC = "0"
                '**************************************DESCONTOS*************************************
                If XLO_PARCELA!dupl_nr_duplicata = "U" Or XLO_PARCELA!dupl_nr_duplicata = "A" Then
                    XLT_SQL = "SELECT sum(deen_vl_valor) as Valor FROM ConsFINExpDescontosNF2 WHERE deen_nr_fatura = " & XLL_FATURA & " and empr_cd_empresa = " & PCodEmpresa & ""
                    SubQOpenRecordset XLO_DESCONTOS, XLT_SQL, Estatico
                    If Not IsNull(XLO_DESCONTOS!Valor) Then
                        XLF_VALORDESC = XLO_DESCONTOS!Valor
                    End If
                    XLO_DESCONTOS.Close
                End If
                '************************************************************************************
                XLF_VALOR = 0
                XLF_VALORDESC = XLF_VALORDESC / XLI_CONT
                'TESTE XLF_VALORBANCO = "0"
            
                XLI_CODLANC = funDefinirCodigoLanc(XLD_PAGTOREC, XLI_LOTE)
                                         
                If XLT_TIPO = "D" Then
                    'Para Cheque: não deve ser estorno
                    'Para os demais: Quando for estorno, deve ser > 0
                    If (XLT_TIPOPAGTO = "1" _
                        And (XLO_PARCELA!dupl_tx_Estorno = "N" Or IsNull(XLO_PARCELA!dupl_tx_Estorno) Or XLO_PARCELA!dupl_tx_Estorno = "")) _
                        Or (XLT_TIPOPAGTO <> "1" And XLO_PARCELA!dupl_vl_valor > 0) Then
                        If Not XLB_PROVISIONADO Or XGT_TIPOEXPORTACAO = "CX" Then
                            'Não existe provisão. Contabilizar Despesa contra Banco.
                            XLT_CONTADEBITO = XLO_PARCELA!ContaRecDesp
                            If XLO_PARCELA!NaturezaRecDesp = 1 Or XLO_PARCELA!NaturezaRecDesp = 2 Then
                                XLT_PCRDEBITO = ""
                            Else
                                XLT_PCRDEBITO = XLO_PARCELA!cere_cd_Pcr
                            End If
                            'XLB_PROVISIONADO = False
                        Else
                            'Foi provisionado anteriormente. Contabilizar Fornecedor contra Banco.
                            'XLT_CONTADEBITO = XLO_PARCELA!Contaforn
                            XLT_CONTADEBITO = XLO_PARCELA!plco_cd_ContaCusto 'Conta de Passivo
                            XLT_PCRDEBITO = ""
                            XLF_VALORDESC = "0"
                            'XLB_PROVISIONADO = True
                        End If
                        XLT_CONTACREDITO = ""
                        XLT_CONTACREDITOCC = XLO_PARCELA!plcocontacc
                        XLT_PCRCREDITO = ""
                        'XLF_VALOR = XLF_VALORDESC + XLO_PARCELA!distvalor
                        XLF_VALOR = ((XLF_VALORDESC * 100 \ 1) / 100) + ((XLO_PARCELA!distvalor * 100 \ 1) / 100)
                        
                        'Evitar problemas com aproximação
                        XLF_TOTALDISTRIB = XLF_TOTALDISTRIB + ((XLO_PARCELA!distvalor * 100 \ 1) / 100)
                        If (XLF_TOTALDISTRIB - XLO_PARCELA!dupl_vl_valor) = -0.01 Then
                            XLF_VALOR = XLF_VALOR + 0.01
                        ElseIf (XLF_TOTALDISTRIB - XLO_PARCELA!dupl_vl_valor) = 0.01 Then
                            XLF_VALOR = XLF_VALOR - 0.01
                        'Ajuste de aproximação implementado em 22/06/05
                        ElseIf (((((XLF_VALORDESC * 100 \ 1) / 100) * XLI_CONT) + XLF_TOTALDISTRIB) - XLO_PARCELA!VALORNF) = -0.01 Then
                            XLF_VALOR = XLF_VALOR + 0.01
                        'Ajuste de aproximação implementado em 22/06/05
                        ElseIf (((((XLF_VALORDESC * 100 \ 1) / 100) * XLI_CONT) + XLF_TOTALDISTRIB) - XLO_PARCELA!VALORNF) = 0.01 Then
                            XLF_VALOR = XLF_VALOR - 0.01
                        End If
                        
                        'Contabilização do darf, dam, inss sem ratiar por Centro de custo (sol. Alberto)
                        If (XLO_PARCELA!tido_tx_Sigla = "DAM") Or (XLO_PARCELA!tido_tx_Sigla.Value = "DARF") _
                            Or (XLO_PARCELA!tido_tx_Sigla = "INSS") Or (XLO_PARCELA!tido_tx_Sigla = "OUTR") Then
                            XLT_PCRDEBITO = ""
                            XLT_CONTADEBITO = XLO_PARCELA!ContaRecDesp
                            XLF_VALOR = 0
                            XLL_FATURAANT = XLO_PARCELA!dupl_nr_fatura
                            XLL_FATURAATUAL = XLO_PARCELA!dupl_nr_fatura
                            XLT_SIGLAANT = XLO_PARCELA!tido_tx_Sigla
                            XLT_SIGLA = XLO_PARCELA!tido_tx_Sigla

                            'While Not XLO_PARCELA.EOF And XLL_FATURA = XLL_FATURAANT And XLT_SIGLAANT = XLT_SIGLA
                            While Not XLO_PARCELA.EOF And XLL_FATURAATUAL = XLL_FATURAANT And XLT_SIGLAANT = XLT_SIGLA
                                XLL_FATURAANT = XLO_PARCELA!dupl_nr_fatura
                                    
                                'XLF_VALOR = XLF_VALOR + XLF_VALORDESC + XLO_PARCELA!distvalor
                                'XLF_VALOR = XLF_VALOR + XLO_PARCELA!dupl_vl_valor
                                XLF_VALOR = XLF_VALOR + XLO_PARCELA!distvalor
                            
                                XLO_PARCELA.MoveNext
                                If Not XLO_PARCELA.EOF Then
                                    XLL_FATURAATUAL = XLO_PARCELA!dupl_nr_fatura
                                    If Not IsNull(XLO_PARCELA!tido_tx_Sigla) Then
                                        XLT_SIGLA = XLO_PARCELA!tido_tx_Sigla
                                    Else
                                        XLT_SIGLA = ""
                                    End If
                                End If
                            Wend
                            XLO_PARCELA.MovePrevious

                            If (XLO_PARCELA!Desconto <> 0 Or XLO_PARCELA!Acrescimo <> 0) Then
                                XLB_GRAVARDESCACRESC = True
                                XLB_GRAVARBANCO = True
                            Else
                                If Not XLB_CONSOLIDADO And XLI_CONT > 1 Then
                                    XLT_CONTACREDITO = XLO_PARCELA!plcocontacc
                                End If
                            End If
                            
                            'If XLF_VALOR > XLO_PARCELA!dupl_vl_valor Then
                            '    XLF_VALOR = XLF_VALOR - 0.01
                            'ElseIf XLF_VALOR < XLO_PARCELA!dupl_vl_valor Then
                            '    XLF_VALOR = XLF_VALOR + (XLO_PARCELA!dupl_vl_valor - XLF_VALOR)
                            'End If
                        End If
                        
                        If XGB_PQUALICONT Then 'possui contabilidade, o histórico pode ser maior
                            If XLT_TIPOPAGTO = "1" Then 'Cheque
                                If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Nº automatico
                                    XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-" + "PAGTO. CHQ. Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 120)
                                Else
                                    XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-Doc: " + XLO_PARCELA!nofi_nr_documento + "-" + "PAGTO. CHQ. Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 120)
                                End If
                            ElseIf XLT_TIPOPAGTO = "2" Or XLT_TIPOPAGTO = "3" Then 'Borderô
                                If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Nº automatico
                                    XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-" + "PAGTO. BORDERÔ Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 120)
                                Else
                                    XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-Doc: " + XLO_PARCELA!nofi_nr_documento + "-" + "PAGTO. BORDERÔ Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 120)
                                End If
                            Else
                                If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Nº automatico
                                    XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-" + "PAGTO. " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 120)
                                Else
                                    XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-Doc: " + XLO_PARCELA!nofi_nr_documento + "-" + "PAGTO. " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 120)
                                End If
                            End If
                        Else
                            If XLT_TIPOPAGTO = "1" Then 'Cheque
                                If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Nº automatico
                                    XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-" + "PAGTO. CHQ. Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 60)
                                Else
                                    XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-Doc: " + XLO_PARCELA!nofi_nr_documento + "-" + "PAGTO. CHQ. Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 60)
                                End If
                            ElseIf XLT_TIPOPAGTO = "2" Or XLT_TIPOPAGTO = "3" Then 'Borderô
                                If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Nº automatico
                                    XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-" + "PAGTO. BORDERÔ Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 60)
                                Else
                                    XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-Doc: " + XLO_PARCELA!nofi_nr_documento + "-" + "PAGTO. BORDERÔ Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 60)
                                End If
                            Else
                                If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Nº automatico
                                    XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-" + "PAGTO. " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 60)
                                Else
                                    XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-Doc: " + XLO_PARCELA!nofi_nr_documento + "-" + "PAGTO. " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 60)
                                End If
                            End If
                        End If
'                    Else
'                       O trecho do código, que estava aqui, para contabilização do estorno foi
'                       copiado para o arquivo (contabilizacao do Estorno Antigo.doc) dentro de diversos do qualifin
                    End If
                Else
                    'If XLO_PARCELA!dupl_vl_valor > 0 Then
                    'Para Cheque: não deve ser estorno
                    'Para os demais: Quando for estorno, deve ser > 0
                    If (XLT_TIPOPAGTO = "1" _
                        And (XLO_PARCELA!dupl_tx_Estorno = "N" Or IsNull(XLO_PARCELA!dupl_tx_Estorno) Or XLO_PARCELA!dupl_tx_Estorno = "")) _
                        Or (XLT_TIPOPAGTO <> "1" And XLO_PARCELA!dupl_vl_valor > 0) Then

                        'Checar se é reapresentação de glosa
                        If XLO_PARCELA!tido_tx_Sigla = "RGLO" Then 'Reapresentação de GLOSA - débito de Glosa a Recuperar
                            XLT_SQL = "SELECT plco_cd_Conta FROM PlanoContas WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_cd_codreduzido = '" & Trim(XGT_CONTAGLOSA) & "'"
                            SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
                            If Not XLO_CHECK.EOF Then
                                XLT_CONTACREDITO = FunNulo(XLO_CHECK!plco_cd_conta)
                                XLT_PCRCREDITO = ""
                            Else
                                XLT_CONTACREDITO = FunNulo(XLO_PARCELA!ContaRecDesp)
                            End If
                            XLO_CHECK.Close
                        'If (((XLO_PARCELA!nofi_dt_entrada - XLO_PARCELA!dupl_dt_pagrec) < XGI_QTDDIASPROVISAO) _
                            Or (XLO_PARCELA!tido_tx_Sigla = "DAM") Or (XLO_PARCELA!tido_tx_Sigla = "DARF") _
                            Or (XLO_PARCELA!tido_tx_Sigla = "INSS") Or (XLO_PARCELA!nofi_dt_entrada - XLO_PARCELA!dupl_dt_pagrec) = 0) Or XGT_TIPOEXPORTACAO = "CX" Then
                         ElseIf ((Not XLB_PROVISIONADO) _
                            Or (XLO_PARCELA!tido_tx_Sigla = "DAM") Or (XLO_PARCELA!tido_tx_Sigla = "DARF") _
                            Or (XLO_PARCELA!tido_tx_Sigla = "INSS") Or (XLO_PARCELA!tido_tx_Sigla = "OUTR")) Or XGT_TIPOEXPORTACAO = "CX" Then
                            'Não existe provisão. Contabilizar Despesa contra Banco.
                            XLT_CONTACREDITO = XLO_PARCELA!ContaRecDesp
                            If XLO_PARCELA!NaturezaRecDesp = 1 Or XLO_PARCELA!NaturezaRecDesp = 2 Then
                                XLT_PCRCREDITO = ""
                            Else
                                XLT_PCRCREDITO = XLO_PARCELA!cere_cd_Pcr
                            End If
                            'XLB_PROVISIONADO = False
                        Else
                            'Foi provisionado anteriormente. Contabilizar Fornecedor contra Banco.
                            'XLT_CONTACREDITO = XLO_PARCELA!Contaforn
                            XLT_CONTACREDITO = XLO_PARCELA!plco_cd_ContaCusto
                            XLT_PCRCREDITO = ""
                            XLF_VALORDESC = "0"
                            'XLB_PROVISIONADO = True
                        End If
                        XLT_CONTADEBITO = ""
                        XLT_CONTADEBITOCC = XLO_PARCELA!plcocontacc
                        XLT_CONTACREDITOCC = ""
                        XLT_PCRDEBITO = ""
                        XLF_VALOR = XLF_VALORDESC + ((XLO_PARCELA!distvalor * 100 \ 1) / 100)
                        
                        'Evitar problemas com aproximação
                        XLF_TOTALDISTRIB = XLF_TOTALDISTRIB + ((XLO_PARCELA!distvalor * 100 \ 1) / 100)
                        If (XLF_TOTALDISTRIB - XLO_PARCELA!dupl_vl_valor) = -0.01 Then
                            XLF_VALOR = XLF_VALOR + 0.01
                        ElseIf (XLF_TOTALDISTRIB - XLO_PARCELA!dupl_vl_valor) = 0.01 Then
                            XLF_VALOR = XLF_VALOR - 0.01
                        End If
                        
                        If XGB_PQUALICONT Then 'possui contabilidade, o histórico pode ser maior
                            If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then
                                XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-" + "RECEB. DE " + XLO_PARCELA!focl_tx_RazaoSocial, 1, 120)
                            Else
                                XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-Doc: " + XLO_PARCELA!nofi_nr_documento + "-" + "RECEB. DE " + XLO_PARCELA!focl_tx_RazaoSocial, 1, 120)
                            End If
                        Else
                            If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then
                                XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-" + "RECEB. DE " + XLO_PARCELA!focl_tx_RazaoSocial, 1, 60)
                            Else
                                XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-Doc: " + XLO_PARCELA!nofi_nr_documento + "-" + "RECEB. DE " + XLO_PARCELA!focl_tx_RazaoSocial, 1, 60)
                            End If
                        End If
'                    Else
'                       O trecho do código, que estava aqui, para contabilização do estorno foi
'                       copiado para o arquivo (contabilizacao do Estorno Antigo.doc) dentro de diversos do qualifin
                    End If
                End If
                 
                If XLT_CONTADEBITO <> "" Or XLT_CONTACREDITO <> "" Then
                    XLT_SQL = "INSERT INTO Lancamentos(lanc_nr_Lote, lanc_cd_Lanc, " & _
                                " lanc_dt_Data, " & _
                                " cere_cd_pcrCreditar, cere_cd_pcrDebitar, " & _
                                " plco_cd_Credito, plco_cd_Debito," & _
                                " lanc_tx_historico, lanc_vl_valor," & _
                                " empr_cd_empresa, lanc_tx_DescCustos, " & _
                                " iden_cd_Projeto, lanc_cd_OrigemFin, lanc_tx_Origem) " & _
                            " VALUES (" & XLI_LOTE & ", " & XLI_CODLANC & "," & _
                                "" & FunNuloData(XLD_PAGTOREC, NomeSgbd) & "," & _
                                "" & FunNuloBanco(XLT_PCRCREDITO) & "," & FunNuloBanco(XLT_PCRDEBITO) & "," & _
                                "" & FunNuloBanco(XLT_CONTACREDITO) & "," & FunNuloBanco(XLT_CONTADEBITO) & "," & _
                                "'" & FunNulo(Left(FunTrataString(XLT_HISTORICO), 60)) & "'," & FunTrataFloat(XLF_VALOR) & "," & _
                                "" & PCodEmpresa & ",'" & FunNulo(FunTrataString(XLO_PARCELA!nofi_tx_historico)) & "'," & _
                                "" & FunNuloBanco(XLO_PARCELA!iden_cd_Projeto) & "," & XLO_PARCELA!dupl_cd_Duplicata & ",'FD')"
                    Conexao.Execute XLT_SQL
            
                    XLF_VALORBANCO = XLF_VALORBANCO + XLF_VALOR - XLF_VALORDESC
                    XLI_CODLANCBANCO = XLI_CODLANC
                    XLT_HISTBANCO = XLT_HISTORICO
                    XLF_VALOR = 0
                End If
                                                                    
                '*********************DESCONTOS SOBRE NOTA FISCAL*********************************
                XLV_POSICAO = XLO_PARCELA.Bookmark
                If Not XLB_CONSOLIDADO Then XLO_PARCELA.MoveFirst
                If (Not XLB_PROVISIONADO And (XLO_PARCELA!dupl_nr_duplicata = "U" Or XLO_PARCELA!dupl_nr_duplicata = "A")) Or (XGT_TIPOEXPORTACAO = "CX" And (XLO_PARCELA!dupl_nr_duplicata = "U" Or XLO_PARCELA!dupl_nr_duplicata = "A")) Then
                    If XLI_CONTDESC = 0 Then
                        XLI_CONTDESC = 1
                        'XLI_CODLANC = funDefinirCodigoLanc(XLD_PAGTOREC, XLI_LOTE)
                        XLT_SQL = "SELECT * FROM ConsFINExpDescontosNF WHERE deen_nr_fatura = " & XLL_FATURA & " and empr_cd_empresa = " & PCodEmpresa & ""
                        SubQOpenRecordset XLO_DESCONTOS, XLT_SQL, Estatico
                        While Not XLO_DESCONTOS.EOF
                            XLL_CODDESC = XLO_DESCONTOS!deen_cd_desconto
                            XLL_CODDESCPROX = XLO_DESCONTOS!deen_cd_desconto
                            If XLT_TIPO = "D" Then 'Contas a Pagar
                                'Se for receita ou despesa, deve informar o Centro de custo
                                If XLO_DESCONTOS!natu_cd_natureza = 3 Or XLO_DESCONTOS!natu_cd_natureza = 4 Then
                                    XLT_PCRCREDITO = XLO_DESCONTOS!cere_cd_Pcr
                                    XLF_VALOR = ((XLO_DESCONTOS!deen_vl_valor * 100) \ 1) / 100
                                    XLF_TOTALPORCODDESC = XLF_TOTALPORCODDESC + XLF_VALOR
                                    
                                    XLO_DESCONTOS.MoveNext
                                    If Not XLO_DESCONTOS.EOF Then
                                        If XLL_CODDESC <> XLO_DESCONTOS!deen_cd_desconto Then
                                            XLO_DESCONTOS.MovePrevious
                                            If XLF_TOTALPORCODDESC > XLO_DESCONTOS!TOTALDESC Then
                                                XLF_VALOR = XLF_VALOR - (XLF_TOTALPORCODDESC - XLO_DESCONTOS!TOTALDESC)
                                            ElseIf XLF_TOTALPORCODDESC < XLO_DESCONTOS!TOTALDESC Then
                                                XLF_VALOR = XLF_VALOR + (XLO_DESCONTOS!TOTALDESC - XLF_TOTALPORCODDESC)
                                            End If
                                            XLF_TOTALPORCODDESC = 0
                                        Else
                                            XLO_DESCONTOS.MovePrevious
                                        End If
                                    Else
                                        XLO_DESCONTOS.MovePrevious
                                        If XLF_TOTALPORCODDESC > XLO_DESCONTOS!TOTALDESC Then
                                            XLF_VALOR = XLF_VALOR - (XLF_TOTALPORCODDESC - XLO_DESCONTOS!TOTALDESC)
                                        Else
                                            XLF_VALOR = XLF_VALOR + (XLO_DESCONTOS!TOTALDESC - XLF_TOTALPORCODDESC)
                                        End If
                                        XLF_TOTALPORCODDESC = 0
                                    End If
                                Else
                                    XLF_VALOR = 0
                                    While XLL_CODDESC = XLL_CODDESCPROX And Not XLO_DESCONTOS.EOF
                                        XLF_VALOR = XLF_VALOR + XLO_DESCONTOS!deen_vl_valor
                                        XLO_DESCONTOS.MoveNext
                                        If Not XLO_DESCONTOS.EOF Then
                                            XLL_CODDESCPROX = XLO_DESCONTOS!deen_cd_desconto
                                            If XLL_CODDESC = XLL_CODDESCPROX Then
                                                XLF_VALORDESC = XLF_VALORDESC + XLO_DESCONTOS!deen_vl_valor
                                            End If
                                        End If
                                    Wend
                                    XLO_DESCONTOS.MovePrevious
                                    
                                    XLT_PCRCREDITO = ""
                                End If
                                    
                                If XLO_DESCONTOS!desc_tx_tipo = "DA" Then 'Desconto Adiantamento
                                    If XGB_PQUALICONT Then 'possui contabilidade, o histórico pode ser maior
                                        If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Automático
                                            XLT_HISTORICO = Mid("DESCONTO DE ADIANTAMENTO REF. A " + XLO_PARCELA!focl_tx_RazaoSocial, 1, 120)
                                        Else
                                            XLT_HISTORICO = Mid("DESCONTO DE ADIANTAMENTO REF. A " + XLO_PARCELA!focl_tx_RazaoSocial + "-Doc: " + XLO_PARCELA!nofi_nr_documento, 1, 120)
                                        End If
                                    Else
                                        If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Automático
                                            XLT_HISTORICO = Mid("DESCONTO DE ADIANTAMENTO REF. A " + XLO_PARCELA!focl_tx_RazaoSocial, 1, 60)
                                        Else
                                            XLT_HISTORICO = Mid("DESCONTO DE ADIANTAMENTO REF. A " + XLO_PARCELA!focl_tx_RazaoSocial + "-Doc: " + XLO_PARCELA!nofi_nr_documento, 1, 60)
                                        End If
                                    End If
                                    XLT_CONTACREDITO = XLO_DESCONTOS!CodContaForn
                                Else
                                    XLT_CONTACREDITO = XLO_DESCONTOS!CodContaDescImp
                                    If IsNull(XLO_DESCONTOS!desc_tx_tipobase) Then
                                        If XGB_PQUALICONT Then 'possui contabilidade, o histórico pode ser maior
                                            If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Automático
                                                XLT_HISTORICO = Mid(XLO_DESCONTOS!desc_tx_descricao + "-" + XLO_PARCELA!focl_tx_RazaoSocial, 1, 120)
                                            Else
                                                XLT_HISTORICO = Mid(XLO_DESCONTOS!desc_tx_descricao + "-" + XLO_PARCELA!focl_tx_RazaoSocial + "-Doc: " + XLO_PARCELA!nofi_nr_documento, 1, 120)
                                            End If
                                        Else
                                            If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Automático
                                                XLT_HISTORICO = Mid(XLO_DESCONTOS!desc_tx_descricao + "-" + XLO_PARCELA!focl_tx_RazaoSocial, 1, 60)
                                            Else
                                                XLT_HISTORICO = Mid(XLO_DESCONTOS!desc_tx_descricao + "-" + XLO_PARCELA!focl_tx_RazaoSocial + "-Doc: " + XLO_PARCELA!nofi_nr_documento, 1, 60)
                                            End If
                                        End If
                                    Else
                                        If XGB_PQUALICONT Then 'possui contabilidade, o histórico pode ser maior
                                            If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Automático
                                                XLT_HISTORICO = Mid("RETENÇÃO REF. A " + XLO_DESCONTOS!desc_tx_descricao + "-" + XLO_PARCELA!focl_tx_RazaoSocial, 1, 120)
                                            Else
                                                XLT_HISTORICO = Mid("RETENÇÃO REF. A " + XLO_DESCONTOS!desc_tx_descricao + "-" + XLO_PARCELA!focl_tx_RazaoSocial + "-Doc: " + XLO_PARCELA!nofi_nr_documento, 1, 120)
                                            End If
                                        Else
                                            If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Automático
                                                XLT_HISTORICO = Mid("RETENÇÃO REF. A " + XLO_DESCONTOS!desc_tx_descricao + "-" + XLO_PARCELA!focl_tx_RazaoSocial, 1, 60)
                                            Else
                                                XLT_HISTORICO = Mid("RETENÇÃO REF. A " + XLO_DESCONTOS!desc_tx_descricao + "-" + XLO_PARCELA!focl_tx_RazaoSocial + "-Doc: " + XLO_PARCELA!nofi_nr_documento, 1, 60)
                                            End If
                                        End If
                                    End If
                                End If
                                XLT_CONTADEBITO = ""
                                XLT_PCRDEBITO = ""
                            Else 'Contas a Receber
                                'Se for receita ou despesa, deve informar o Centro de custo
                                If XLO_DESCONTOS!natu_cd_natureza = 3 Or XLO_DESCONTOS!natu_cd_natureza = 4 Then
                                    XLT_PCRDEBITO = XLO_DESCONTOS!cere_cd_Pcr
                                    'XLF_VALOR = XLO_DESCONTOS!deen_vl_valor
                                    XLF_VALOR = ((XLO_DESCONTOS!deen_vl_valor * 100) \ 1) / 100
                                    XLF_TOTALPORCODDESC = XLF_TOTALPORCODDESC + XLF_VALOR
                                    
                                    XLO_DESCONTOS.MoveNext
                                    If Not XLO_DESCONTOS.EOF Then
                                        If XLL_CODDESC <> XLO_DESCONTOS!deen_cd_desconto Then
                                            XLO_DESCONTOS.MovePrevious
                                            If XLF_TOTALPORCODDESC > XLO_DESCONTOS!TOTALDESC Then
                                                XLF_VALOR = XLF_VALOR - (XLF_TOTALPORCODDESC - XLO_DESCONTOS!TOTALDESC)
                                            ElseIf XLF_TOTALPORCODDESC < XLO_DESCONTOS!TOTALDESC Then
                                                XLF_VALOR = XLF_VALOR + (XLO_DESCONTOS!TOTALDESC - XLF_TOTALPORCODDESC)
                                            End If
                                            XLF_TOTALPORCODDESC = 0
                                        Else
                                            XLO_DESCONTOS.MovePrevious
                                        End If
                                    Else
                                        XLO_DESCONTOS.MovePrevious
                                        If XLF_TOTALPORCODDESC > XLO_DESCONTOS!TOTALDESC Then
                                            XLF_VALOR = XLF_VALOR - (XLF_TOTALPORCODDESC - XLO_DESCONTOS!TOTALDESC)
                                        Else
                                            XLF_VALOR = XLF_VALOR + (XLO_DESCONTOS!TOTALDESC - XLF_TOTALPORCODDESC)
                                        End If
                                    End If
                                Else
                                    XLF_VALOR = 0
                                    While XLL_CODDESC = XLL_CODDESCPROX And Not XLO_DESCONTOS.EOF
                                        XLF_VALOR = XLF_VALOR + XLO_DESCONTOS!deen_vl_valor
                                        XLO_DESCONTOS.MoveNext
                                        If Not XLO_DESCONTOS.EOF Then
                                            XLL_CODDESCPROX = XLO_DESCONTOS!deen_cd_desconto
                                            If XLL_CODDESC = XLL_CODDESCPROX Then
                                                XLF_VALORDESC = XLF_VALORDESC + XLO_DESCONTOS!deen_vl_valor
                                            End If
                                        End If
                                    Wend
                                    XLO_DESCONTOS.MovePrevious
                                    
                                    XLT_PCRDEBITO = ""
                                End If
                                
                                If XGB_PQUALICONT Then 'possui contabilidade, o histórico pode ser maior
                                    If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Automático
                                        XLT_HISTORICO = Mid("DESCONTO REF. A " + XLO_DESCONTOS!desc_tx_descricao + "-" + XLO_PARCELA!focl_tx_RazaoSocial, 1, 120)
                                    Else
                                        XLT_HISTORICO = Mid("DESCONTO REF. A " + XLO_DESCONTOS!desc_tx_descricao + "-" + XLO_PARCELA!focl_tx_RazaoSocial + "-Doc: " + XLO_PARCELA!nofi_nr_documento, 1, 120)
                                    End If
                                Else
                                    If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Automático
                                        XLT_HISTORICO = Mid("DESCONTO REF. A " + XLO_DESCONTOS!desc_tx_descricao + "-" + XLO_PARCELA!focl_tx_RazaoSocial, 1, 60)
                                    Else
                                        XLT_HISTORICO = Mid("DESCONTO REF. A " + XLO_DESCONTOS!desc_tx_descricao + "-" + XLO_PARCELA!focl_tx_RazaoSocial + "-Doc: " + XLO_PARCELA!nofi_nr_documento, 1, 60)
                                    End If
                                End If
                                XLT_CONTADEBITO = XLO_DESCONTOS!CodContaDescImp
                                XLT_CONTACREDITO = ""
                                XLT_PCRCREDITO = ""
                            End If
                            
                            XLI_CODLANC = funDefinirCodigoLanc(XLD_PAGTOREC, XLI_LOTE)
                            XLT_SQL = "INSERT INTO Lancamentos(lanc_nr_Lote, lanc_cd_Lanc, " & _
                                            " lanc_dt_Data, " & _
                                            " cere_cd_pcrCreditar, cere_cd_pcrDebitar, " & _
                                            " plco_cd_Credito, plco_cd_Debito," & _
                                            " lanc_tx_historico, lanc_vl_valor," & _
                                            " empr_cd_empresa, lanc_tx_DescCustos, " & _
                                            " iden_cd_Projeto, lanc_cd_OrigemFin, lanc_tx_Origem) " & _
                                        " VALUES (" & XLI_LOTE & ", " & XLI_CODLANC & "," & _
                                            "" & FunNuloData(XLD_PAGTOREC, NomeSgbd) & "," & _
                                            "" & FunNuloBanco(XLT_PCRCREDITO) & "," & FunNuloBanco(XLT_PCRDEBITO) & "," & _
                                            "" & FunNuloBanco(XLT_CONTACREDITO) & "," & FunNuloBanco(XLT_CONTADEBITO) & "," & _
                                            "'" & FunNulo(FunTrataString(XLT_HISTORICO)) & "'," & FunTrataFloat(XLF_VALOR) & "," & _
                                            "" & PCodEmpresa & ",'" & FunNulo(FunTrataString(XLO_PARCELA!nofi_tx_historico)) & "'," & _
                                            "" & FunNuloBanco(XLO_PARCELA!iden_cd_Projeto) & "," & XLO_PARCELA!dupl_cd_Duplicata & ",'FD')"
                            Conexao.Execute XLT_SQL
                                
                            XLO_DESCONTOS.MoveNext
                        Wend
                        XLO_DESCONTOS.Close
                    End If
                End If
                            
                '******************************DESCONTOS/ACRÉSCIMOS******************************
                'Se existir atualizar o valor da duplicata e gravar o registro do desconto/acrescimo
                If XLO_PARCELA!Desconto <> 0 Or XLO_PARCELA!Acrescimo <> 0 Then
                    XLB_GRAVARDESCACRESC = True
                End If
                If XLI_CONT = 1 And (XLO_PARCELA!Desconto <> 0 Or XLO_PARCELA!Acrescimo <> 0) Then 'SE SÓ EXISTIR  UM REGISTRO
                    XLB_GRAVARBANCO = True
                End If
                If XLI_CONT = 1 And XLF_VALORDESC <> 0 Then
                    XLB_GRAVARBANCO = True
                End If
                If XLI_CONT > 1 And XLB_CONTABILIZOUDESCACRESC Then
                    'duplicata distribuida com desc/acresc. Esse trecho de código evita que o desc/acresc seja duplicado
                    XLB_GRAVARDESCACRESC = False
                End If
                
                If XLB_GRAVARDESCACRESC And (XLO_PARCELA!Desconto <> 0 Or XLO_PARCELA!Acrescimo <> 0) Then
                    XLT_SQL = "SELECT * FROM ConsFINExpDescacresc WHERE dupl_cd_duplicata = " & XLL_DUPLICATA & " and empr_cd_empresa = " & PCodEmpresa & ""
                    SubQOpenRecordset XLO_DESCONTOS, XLT_SQL, Estatico
                        
                    XLF_TOTALGERALDESC = 0
                    XLF_TOTALPORCODDESC = 0
                    While Not XLO_DESCONTOS.EOF
                        XLL_CODDESC = XLO_DESCONTOS!deac_cd_descacresc
                        XLL_CODDESCPROX = XLO_DESCONTOS!deac_cd_descacresc
                        If XGB_PQUALICONT Then 'possui contabilidade, o histórico pode ser maior
                            If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then
                                XLT_HISTORICO = Mid(XLO_DESCONTOS!deac_tx_descricao + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 120)
                            Else
                                XLT_HISTORICO = Mid(XLO_DESCONTOS!deac_tx_descricao + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial) + "-Doc: " + XLO_PARCELA!nofi_nr_documento, 1, 120)
                            End If
                        Else
                            If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then
                                XLT_HISTORICO = Mid(XLO_DESCONTOS!deac_tx_descricao + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 60)
                            Else
                                XLT_HISTORICO = Mid(XLO_DESCONTOS!deac_tx_descricao + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial) + "-Doc: " + XLO_PARCELA!nofi_nr_documento, 1, 60)
                            End If
                        End If
                        If XLT_TIPO = "D" Then
                            'Se for receita ou despesa, deve informar o Centro de custo
                            If XLO_DESCONTOS!natu_cd_natureza = 3 Or XLO_DESCONTOS!natu_cd_natureza = 4 Then
                                If XLO_DESCONTOS!deac_tx_tipo = "A" Then 'Acréscimo
                                    XLT_CONTADEBITO = XLO_DESCONTOS!plco_cd_conta
                                    XLT_PCRDEBITO = XLO_DESCONTOS!cere_cd_Pcr
                                    XLT_PCRCREDITO = ""
                                    XLT_CONTACREDITO = ""
                                Else 'Desconto
                                    XLT_CONTACREDITO = XLO_DESCONTOS!plco_cd_conta
                                    XLT_PCRCREDITO = XLO_DESCONTOS!cere_cd_Pcr
                                    XLT_PCRDEBITO = ""
                                    XLT_CONTADEBITO = ""
                                End If
                                XLF_VALOR = ((XLO_DESCONTOS!dude_vl_descacresc * 100) \ 1) / 100
                                XLF_TOTALPORCODDESC = XLF_TOTALPORCODDESC + XLF_VALOR
                                
                                XLO_DESCONTOS.MoveNext
                                If Not XLO_DESCONTOS.EOF Then
                                    If XLL_CODDESC <> XLO_DESCONTOS!deac_cd_descacresc Then
                                        XLO_DESCONTOS.MovePrevious
                                        If XLF_TOTALPORCODDESC > XLO_DESCONTOS!TOTALDESCACRESC Then
                                            XLF_VALOR = XLF_VALOR - 0.01
                                        ElseIf XLF_TOTALPORCODDESC < XLO_DESCONTOS!TOTALDESCACRESC Then
                                            XLF_VALOR = XLF_VALOR + (XLO_DESCONTOS!TOTALDESCACRESC - XLF_TOTALPORCODDESC)
                                        End If
                                        XLF_TOTALPORCODDESC = 0
                                    Else
                                        XLO_DESCONTOS.MovePrevious
                                    End If
                                Else
                                    XLO_DESCONTOS.MovePrevious
                                    If XLF_TOTALPORCODDESC > XLO_DESCONTOS!TOTALDESCACRESC Then
                                        XLF_VALOR = XLF_VALOR - 0.01
                                    Else
                                        XLF_VALOR = XLF_VALOR + (XLO_DESCONTOS!TOTALDESCACRESC - XLF_TOTALPORCODDESC)
                                    End If
                                    XLF_TOTALPORCODDESC = 0
                                End If
                            Else
                                If XLO_DESCONTOS!deac_tx_tipo = "A" Then 'Acréscimo
                                    XLT_CONTADEBITO = XLO_DESCONTOS!plco_cd_conta
                                    XLT_PCRDEBITO = ""
                                    XLT_PCRCREDITO = ""
                                    XLT_CONTACREDITO = ""
                                Else 'Desconto
                                    XLT_CONTACREDITO = XLO_DESCONTOS!plco_cd_conta
                                    XLT_PCRCREDITO = ""
                                    XLT_PCRDEBITO = ""
                                    XLT_CONTADEBITO = ""
                                End If
                                
                                XLF_VALOR = 0
                                While XLL_CODDESC = XLL_CODDESCPROX And Not XLO_DESCONTOS.EOF
                                    XLF_VALOR = XLF_VALOR + ((XLO_DESCONTOS!dude_vl_descacresc * 100) \ 1) / 100
                                    XLO_DESCONTOS.MoveNext
                                    If Not XLO_DESCONTOS.EOF Then
                                        XLL_CODDESCPROX = XLO_DESCONTOS!deac_cd_descacresc
                                        If XLL_CODDESC = XLL_CODDESCPROX Then
                                            XLF_VALORDESC = XLF_VALORDESC + ((XLO_DESCONTOS!dude_vl_descacresc * 100) \ 1) / 100
                                        End If
                                    End If
                                Wend
                                XLO_DESCONTOS.MovePrevious
                                
                                If XLF_VALOR > XLO_DESCONTOS!TOTALDESCACRESC Then
                                    XLF_VALOR = XLF_VALOR - 0.01
                                Else
                                    XLF_VALOR = XLF_VALOR + (XLO_DESCONTOS!TOTALDESCACRESC - XLF_VALOR)
                                End If
                                XLF_TOTALPORCODDESC = 0
                            End If
                                                                                    
                            '*********
                            XLF_TOTALGERALDESC = XLF_TOTALGERALDESC + XLF_VALOR
                            'A segunda condição foi incluída pois existem desc/acrescimo = 0,01, e qdo isso acontecia o desc/acrescimo era gravado = 0.00
                            If (XLF_TOTALGERALDESC - (XLO_PARCELA!Desconto * -1)) = 0.01 And XLF_TOTALGERALDESC > 0.01 Then
                                XLF_VALOR = XLF_VALOR - 0.01
                            End If
                            '*********
                        Else
                            'Se for receita ou despesa, deve informar o Centro de custo
                            If XLO_DESCONTOS!natu_cd_natureza = 3 Or XLO_DESCONTOS!natu_cd_natureza = 4 Then
                                If XLO_DESCONTOS!deac_tx_tipo = "A" Then 'Acréscimo
                                    'XLF_VALORDESC = XLF_VALORDESC + XLO_PARCELA!dude_vl_descacresc
                                    'XLF_VALOR = XLO_DESCONTOS!dude_vl_descacresc
                                    XLT_CONTACREDITO = XLO_DESCONTOS!plco_cd_conta
                                    XLT_PCRCREDITO = XLO_DESCONTOS!cere_cd_Pcr
                                    XLT_PCRDEBITO = ""
                                    XLT_CONTADEBITO = ""
                                Else 'Desconto
                                    'XLF_VALORDESC = XLF_VALORDESC - XLO_PARCELA!dude_vl_descacresc
                                    'XLF_VALOR = XLO_DESCONTOS!dude_vl_descacresc
                                    XLT_CONTADEBITO = XLO_DESCONTOS!plco_cd_conta
                                    XLT_PCRDEBITO = XLO_DESCONTOS!cere_cd_Pcr
                                    XLT_PCRCREDITO = ""
                                    XLT_CONTACREDITO = ""
                                End If
                                XLF_VALOR = ((XLO_DESCONTOS!dude_vl_descacresc * 100) \ 1) / 100
                                XLF_TOTALPORCODDESC = XLF_TOTALPORCODDESC + XLF_VALOR
                                
                                XLO_DESCONTOS.MoveNext
                                If Not XLO_DESCONTOS.EOF Then
                                    If XLL_CODDESC <> XLO_DESCONTOS!deac_cd_descacresc Then
                                        XLO_DESCONTOS.MovePrevious
                                        If XLF_TOTALPORCODDESC > XLO_DESCONTOS!TOTALDESCACRESC Then
                                            XLF_VALOR = XLF_VALOR - 0.01
                                        ElseIf XLF_TOTALPORCODDESC < XLO_DESCONTOS!TOTALDESCACRESC Then
                                            XLF_VALOR = XLF_VALOR + (XLO_DESCONTOS!TOTALDESCACRESC - XLF_TOTALPORCODDESC)
                                        End If
                                        XLF_TOTALPORCODDESC = 0
                                    Else
                                        XLO_DESCONTOS.MovePrevious
                                    End If
                                Else
                                    XLO_DESCONTOS.MovePrevious
                                    If XLF_TOTALPORCODDESC > XLO_DESCONTOS!TOTALDESCACRESC Then
                                        XLF_VALOR = XLF_VALOR - 0.01
                                    Else
                                        XLF_VALOR = XLF_VALOR + (XLO_DESCONTOS!TOTALDESCACRESC - XLF_TOTALPORCODDESC)
                                    End If
                                    XLF_TOTALPORCODDESC = 0
                                End If
                            Else
                                If XLO_DESCONTOS!deac_tx_tipo = "A" Then 'Acréscimo
                                    XLT_CONTADEBITO = XLO_DESCONTOS!plco_cd_conta
                                    XLT_PCRDEBITO = ""
                                    XLT_PCRCREDITO = ""
                                    XLT_CONTACREDITO = ""
                                Else 'Desconto
                                    XLT_CONTACREDITO = XLO_DESCONTOS!plco_cd_conta
                                    XLT_PCRCREDITO = ""
                                    XLT_PCRDEBITO = ""
                                    XLT_CONTADEBITO = ""
                                End If
                                
                                XLF_VALOR = 0
                                While XLL_CODDESC = XLL_CODDESCPROX And Not XLO_DESCONTOS.EOF
                                    XLF_VALOR = XLF_VALOR + ((XLO_DESCONTOS!dude_vl_descacresc * 100) \ 1) / 100
                                    XLO_DESCONTOS.MoveNext
                                    If Not XLO_DESCONTOS.EOF Then
                                        XLL_CODDESCPROX = XLO_DESCONTOS!deac_cd_descacresc
                                        If XLL_CODDESC = XLL_CODDESCPROX Then
                                            XLF_VALORDESC = XLF_VALORDESC + ((XLO_DESCONTOS!dude_vl_descacresc * 100) \ 1) / 100
                                        End If
                                    End If
                                Wend
                                XLO_DESCONTOS.MovePrevious
                                
                                If XLF_VALOR > XLO_DESCONTOS!TOTALDESCACRESC Then
                                    XLF_VALOR = XLF_VALOR - 0.01
                                Else
                                    XLF_VALOR = XLF_VALOR + (XLO_DESCONTOS!TOTALDESCACRESC - XLF_VALOR)
                                End If
                                XLF_TOTALPORCODDESC = 0
                            End If
                            
                            '*********
                            'A segunda condição foi incluída pois existem desc/acrescimo = 0,01, e qdo isso acontecia o desc/acrescimo era gravado = 0.00
                            XLF_TOTALGERALDESC = XLF_TOTALGERALDESC + XLF_VALOR
                            If (XLF_TOTALGERALDESC - (XLO_PARCELA!Desconto * -1)) = 0.01 And XLF_TOTALGERALDESC > 0.01 Then
                                XLF_VALOR = XLF_VALOR - 0.01
                            End If
                            '*********
                        End If
                        
                        XLB_CONTABILIZOUDESCACRESC = True
                        XLI_CODLANC = funDefinirCodigoLanc(XLD_PAGTOREC, XLI_LOTE)
                        XLT_SQL = "INSERT INTO Lancamentos(lanc_nr_Lote, lanc_cd_Lanc, " & _
                                " lanc_dt_Data, " & _
                                " cere_cd_pcrCreditar, cere_cd_pcrDebitar, " & _
                                " plco_cd_Credito, plco_cd_Debito," & _
                                " lanc_tx_historico, lanc_vl_valor," & _
                                " empr_cd_empresa, lanc_tx_DescCustos, " & _
                                " iden_cd_Projeto, lanc_cd_OrigemFin, lanc_tx_Origem) " & _
                            " VALUES (" & XLI_LOTE & ", " & XLI_CODLANC & "," & _
                                "" & FunNuloData(XLD_PAGTOREC, NomeSgbd) & "," & _
                                "" & FunNuloBanco(XLT_PCRCREDITO) & "," & FunNuloBanco(XLT_PCRDEBITO) & "," & _
                                "" & FunNuloBanco(XLT_CONTACREDITO) & "," & FunNuloBanco(XLT_CONTADEBITO) & "," & _
                                "'" & FunNulo(FunTrataString(XLT_HISTORICO)) & "'," & FunTrataFloat(XLF_VALOR) & "," & _
                                "" & PCodEmpresa & ",'" & FunNulo(FunTrataString(XLO_PARCELA!nofi_tx_historico)) & "'," & _
                                "" & FunNuloBanco(XLO_PARCELA!iden_cd_Projeto) & "," & XLO_PARCELA!dupl_cd_Duplicata & ",'FD')"
                        Conexao.Execute XLT_SQL
                        XLO_DESCONTOS.MoveNext
                    Wend
                    XLO_DESCONTOS.Close
                End If
                            
                '*****************************BANCO***********************************
                If Not XLB_CONSOLIDADO Then
                    If XLI_CONT = 1 And XLO_PARCELA!Desconto = 0 And XLO_PARCELA!Acrescimo = 0 And XLF_VALORDESC = 0 Then
                        'ATUALIZAR TABELA COM A CONTA BANCO
                        If XLT_CONTACREDITOCC <> "" Then
                            XLT_SQL = "UPDATE Lancamentos SET " & _
                                            " lanc_dt_data = " & FunNuloData(XLO_PARCELA!dupl_dt_pagrec, NomeSgbd) & "," & _
                                            " plco_cd_Credito=" & FunNulo(XLT_CONTACREDITOCC) & "," & _
                                            " lanc_vl_valor=" & FunTrataFloat(XLF_VALORBANCO) & "" & _
                                        " WHERE lanc_dt_data = " & FunNuloData(XLO_PARCELA!dupl_dt_pagrec, NomeSgbd) & " AND " & _
                                            " lanc_nr_Lote = " & XLI_LOTE & " AND " & _
                                            " lanc_cd_Lanc = " & XLI_CODLANCBANCO & " AND" & _
                                            " empr_cd_empresa = " & PCodEmpresa
                            Conexao.Execute XLT_SQL
                        Else
                            XLT_SQL = "UPDATE Lancamentos SET " & _
                                            " lanc_dt_data = " & FunNuloData(XLO_PARCELA!dupl_dt_pagrec, NomeSgbd) & "," & _
                                            " plco_cd_debito=" & FunNulo(XLT_CONTADEBITOCC) & "," & _
                                            " lanc_vl_valor=" & FunTrataFloat(XLF_VALORBANCO) & "" & _
                                        " WHERE lanc_dt_data = " & FunNuloData(XLO_PARCELA!dupl_dt_pagrec, NomeSgbd) & " AND " & _
                                            " lanc_nr_Lote = " & XLI_LOTE & " AND " & _
                                            " lanc_cd_Lanc = " & XLI_CODLANCBANCO & " AND" & _
                                            " empr_cd_empresa = " & PCodEmpresa
                            Conexao.Execute XLT_SQL
                        End If
                        XLT_CONTACREDITOCC = ""
                        XLT_CONTADEBITOCC = ""
                    Else
                        'GRAVA REGISTRO DO BANCO
                        If XLB_GRAVARBANCO Then
                            'If XLO_PARCELA!Desconto = 0 Or XLO_PARCELA!Acrescimo = 0 Then
                            XLF_VALORDESCACRESC = (XLO_PARCELA!Desconto + XLO_PARCELA!Acrescimo) '/ XLI_CONT
                            XLF_VALORBANCO = XLF_VALORBANCO + XLF_VALORDESCACRESC
                            'End If
                            XLI_CODLANC = funDefinirCodigoLanc(XLD_PAGTOREC, XLI_LOTE)
                            
                            'acompanhar para ver se resolveu o problema de aproximação
                            XLF_VALORBANCO = (((XLF_VALORBANCO * 100) \ 1) / 100)
                            XLT_SQL = "INSERT INTO Lancamentos(lanc_nr_Lote, lanc_cd_Lanc, " & _
                                            " lanc_dt_Data, " & _
                                            " plco_cd_Credito, plco_cd_Debito," & _
                                            " lanc_tx_historico, lanc_vl_valor," & _
                                            " empr_cd_empresa, lanc_tx_DescCustos, " & _
                                            " iden_cd_Projeto, lanc_cd_OrigemFin, lanc_tx_Origem) " & _
                                        " VALUES (" & XLI_LOTE & ", " & XLI_CODLANC & "," & _
                                            "" & FunNuloData(XLD_PAGTOREC, NomeSgbd) & "," & _
                                            "" & FunNuloBanco(XLT_CONTACREDITOCC) & "," & FunNuloBanco(XLT_CONTADEBITOCC) & "," & _
                                            "'" & FunNulo(XLT_HISTBANCO) & "'," & FunTrataFloat(XLF_VALORBANCO) & "," & _
                                            "" & PCodEmpresa & ",'" & FunTrataString(FunNulo(XLO_PARCELA!nofi_tx_historico)) & "'," & _
                                            "" & FunNuloBanco(XLO_PARCELA!iden_cd_Projeto) & "," & XLO_PARCELA!dupl_cd_Duplicata & ",'FD')"
                            Conexao.Execute XLT_SQL
                            XLB_GRAVARBANCO = False
                        End If
                    End If
                   'TESTE XLF_VALORBANCO = 0
                End If
            'Else
                'SubBaseCaixa XLL_CODDUPLICATA, XLD_PAGTOREC, XLB_CONSOLIDADO
            '*******************************TRANSFERÊNCIA BANCÁRIA*********************************
            ElseIf XLO_PARCELA!tido_tx_Sigla = "TB" Then
                Dim XControleTransf As String
                Dim XPartes As Integer
                XControleTransf = XLO_PARCELA!nofi_tx_controle
                '***XLO_PARCELA.Close
                XLT_SQL = "SELECT * FROM ConsFINExpContabilidade2 " & _
                            " WHERE nofi_tx_controle = '" & XControleTransf & "'" & _
                            " and empr_cd_empresa = " & PCodEmpresa & ""
                SubQOpenRecordset XLO_PARCESPECIAL, XLT_SQL, Estatico
                XPartes = XLO_PARCESPECIAL.RecordCount
                XLF_VALORDUPL = 0
                    
                XLI_CODLANC = funDefinirCodigoLanc(XLO_PARCESPECIAL!dupl_dt_pagrec, XLI_LOTE)
                If Not XLO_PARCELA.EOF Then
                    XLV_POSICAO = XLO_PARCELA.Bookmark
                End If
                While Not XLO_PARCESPECIAL.EOF
                    If Not XLO_PARCELA.EOF Then
                       ' XLV_POSICAO = XLO_PARCELA.Bookmark
                        XLO_PARCELA.MoveNext 'Passar par o próximo registro do recordset principal
                    End If
                    If XGB_PQUALICONT Then 'possui contabilidade, o histórico pode ser maior
                        If XLT_TIPOPAGTO = "1" Then 'Cheque
                            If Mid(XLO_PARCESPECIAL!nofi_nr_documento, 1, 1) = "A" Then 'Automático
                                XLT_HISTORICO = Mid("PAGTO. CHQ. Nº " + XLO_PARCESPECIAL!dupl_tx_DocPagRec + " " + XLO_PARCESPECIAL!nofi_tx_historico, 1, 120)
                            Else
                                XLT_HISTORICO = Mid("PAGTO. CHQ. Nº " + XLO_PARCESPECIAL!dupl_tx_DocPagRec + " " + XLO_PARCESPECIAL!nofi_tx_historico + " - Doc: " + XLO_PARCESPECIAL!nofi_nr_documento, 1, 120)
                            End If
                        Else
                            If Mid(XLO_PARCESPECIAL!nofi_nr_documento, 1, 1) = "A" Then 'Automático
                                XLT_HISTORICO = Mid(XLO_PARCESPECIAL!nofi_tx_historico, 1, 120)
                            Else
                                XLT_HISTORICO = Mid(XLO_PARCESPECIAL!nofi_tx_historico + " - Doc: " + XLO_PARCESPECIAL!nofi_nr_documento, 1, 120)
                            End If
                        End If
                    Else
                        If XLT_TIPOPAGTO = "1" Then 'Cheque
                            If Mid(XLO_PARCESPECIAL!nofi_nr_documento, 1, 1) = "A" Then 'Automático
                                XLT_HISTORICO = Mid("PAGTO. CHQ. Nº " + XLO_PARCESPECIAL!dupl_tx_DocPagRec + " " + XLO_PARCESPECIAL!nofi_tx_historico, 1, 60)
                            Else
                                XLT_HISTORICO = Mid("PAGTO. CHQ. Nº " + XLO_PARCESPECIAL!dupl_tx_DocPagRec + " " + XLO_PARCESPECIAL!nofi_tx_historico + " - Doc: " + XLO_PARCESPECIAL!nofi_nr_documento, 1, 60)
                            End If
                        Else
                            If Mid(XLO_PARCESPECIAL!nofi_nr_documento, 1, 1) = "A" Then 'Automático
                                XLT_HISTORICO = Mid(XLO_PARCESPECIAL!nofi_tx_historico, 1, 60)
                            Else
                                XLT_HISTORICO = Mid(XLO_PARCESPECIAL!nofi_tx_historico + " - Doc: " + XLO_PARCESPECIAL!nofi_nr_documento, 1, 60)
                            End If
                        End If
                    End If
                    XLT_HISTCUSTO = XLO_PARCESPECIAL!nofi_tx_historico
                    XLI_IDENTIFICADOR = FunNuloVal(XLO_PARCESPECIAL!iden_cd_Projeto)
                    XLF_VALORDESC = XLO_PARCESPECIAL!Desconto
                    XLF_VALORDESC = XLF_VALORDESC + XLO_PARCESPECIAL!Acrescimo
                    XLD_PAGTOREC = XLO_PARCESPECIAL!dupl_dt_pagrec
                    'Xlf_ValorDupl = XLF_VALORDESC + ResParcela!distvalor
                    'If XLO_PARCESPECIAL!ContaRecDesp = XLO_PARCESPECIAL!PlcoContaCC Then
                    If Mid(XLO_PARCESPECIAL!nofi_nr_documento, 1, 1) <> "R" Then
                        If XLO_PARCESPECIAL!dupl_tx_debcred = "D" Then
                            'XLT_PCRCREDITO = XLO_PARCESPECIAL!cere_cd_pcr - Será sempre conta de ativo
                            XLT_PCRCREDITO = ""
                            If XLB_CONSOLIDADO = False Then
                                XLT_CONTACREDITO = XLO_PARCESPECIAL!plcocontacc
                                XLF_VALOR = XLF_VALORDESC + XLO_PARCESPECIAL!distvalor
                            Else
                                XLT_CONTACREDITO = ""
                                XLF_VALOR = 0
                            End If
                        Else
                            'XLT_PCRDEBITO = XLO_PARCESPECIAL!cere_cd_pcr
                            XLT_PCRDEBITO = ""
                            XLT_CONTADEBITO = XLO_PARCESPECIAL!plcocontacc
                            XLF_VALOR = XLF_VALORDESC + XLO_PARCESPECIAL!distvalor
                        End If
                    Else 'É um complemento 'Testar valor do complemento
                        If XLO_PARCESPECIAL!dupl_tx_debcred = "D" Then
                            'XTotDebito = XTotDebito + XValorDupl
                            XLT_PCRDEBITO = XLO_PARCESPECIAL!cere_cd_Pcr
                            XLT_CONTADEBITO = XLO_PARCESPECIAL!ContaRecDesp
                            XLT_PCRCREDITO = ""
                            XLT_CONTACREDITO = ""
                        Else
                            'XTotCredito = XTotCredito + CDbl(XValorDdupl)
                            XLT_PCRCREDITO = XLO_PARCESPECIAL!cere_cd_Pcr
                            XLT_CONTACREDITO = XLO_PARCESPECIAL!ContaRecDesp
                            XLT_PCRDEBITO = ""
                            XLT_CONTADEBITO = ""
                        End If
                    End If
                    
                    'Atualizar Parcela com o cod. lanc e o lote
                    'Conexao.Execute "UPDATE Duplicatas SET" & _
                                        " lanc_cd_Lanc=" & XLI_CODLANC & "," & _
                                        " lanc_nr_Lote=" & XLI_LOTE & "" & _
                                    " WHERE dupl_nr_fatura = " & XLO_PARCESPECIAL!dupl_nr_fatura & ""
                    
                    XLO_PARCESPECIAL.MoveNext
                Wend
                XLO_PARCESPECIAL.Close
                
                XLT_SQL = "INSERT INTO Lancamentos(lanc_nr_Lote, lanc_cd_Lanc, " & _
                            " lanc_dt_Data, " & _
                            " cere_cd_pcrCreditar, cere_cd_pcrDebitar, " & _
                            " plco_cd_Credito, plco_cd_Debito," & _
                            " lanc_tx_historico, lanc_vl_valor," & _
                            " empr_cd_empresa, lanc_tx_DescCustos, " & _
                            " iden_cd_Projeto, lanc_cd_OrigemFin, lanc_tx_Origem) " & _
                        " VALUES (" & XLI_LOTE & ", " & XLI_CODLANC & "," & _
                            "" & FunNuloData(XLD_PAGTOREC, NomeSgbd) & "," & _
                            "" & FunNuloBanco(XLT_PCRCREDITO) & "," & FunNuloBanco(XLT_PCRDEBITO) & "," & _
                            "" & FunNuloBanco(XLT_CONTACREDITO) & "," & FunNuloBanco(XLT_CONTADEBITO) & "," & _
                            "'" & FunNulo(FunTrataString(XLT_HISTORICO)) & "'," & FunTrataFloat(XLF_VALOR) & "," & _
                            "" & PCodEmpresa & ",'" & FunNulo(FunTrataString(XLT_HISTCUSTO)) & "'," & _
                            "" & FunNuloBanco(XLI_IDENTIFICADOR) & "," & XLL_CODDUPLICATA & ",'FD')"
                Conexao.Execute XLT_SQL
                
            '***********************************PRESTAÇÃO DE CONTAS***********************************
            ElseIf XLO_PARCELA!tido_tx_PrestContas = "1" And XLO_PARCELA!tido_tx_Sigla <> "DEV" And XLO_PARCELA!tido_tx_Sigla <> "REST" Then
                '***XLO_PARCELA.Close
                XLV_POSICAO = XLO_PARCELA.Bookmark
                XLO_PARCELA.MoveNext 'Passar par o próximo registro do recordset principal
                XLT_SQL = "SELECT * FROM ConsFINExpcontabilidade2 " & _
                            " WHERE nofi_nr_fatura = " & XLL_FATURA & "" & _
                            " and empr_cd_empresa = " & PCodEmpresa & ""
                SubQOpenRecordset XLO_PARCESPECIAL, XLT_SQL, Estatico
                                    
                XLD_PAGTOREC = XLO_PARCESPECIAL!dupl_dt_pagrec
                XLF_VALORDUPL = XLO_PARCESPECIAL!dupl_vl_valor
                XLT_PCRDEBITO = XLO_PARCESPECIAL!cere_cd_Pcr
                XLT_CONTADEBITO = XLO_PARCESPECIAL!ContaRecDesp 'Debitar na conta da despesa
                XLT_PCRCREDITO = ""
                XLT_CONTACREDITO = FunNulo(XLO_PARCESPECIAL!plco_cd_contaprovadiant) 'Creditar na conta Adiant. do fornecedor
                XLT_HISTCUSTO = XLO_PARCESPECIAL!nofi_tx_historico
                XLI_IDENTIFICADOR = FunNuloVal(XLO_PARCESPECIAL!iden_cd_Projeto)
                If XGB_PQUALICONT Then 'possui contabilidade, o histórico pode ser maior
                    XLT_HISTORICO = Mid("PRESTAÇÃO DE CONTAS - " + XLO_PARCESPECIAL!focl_tx_RazaoSocial + "-Doc: " + XLO_PARCESPECIAL!nofi_nr_documento, 1, 120)
                Else
                    XLT_HISTORICO = Mid("PRESTAÇÃO DE CONTAS - " + XLO_PARCESPECIAL!focl_tx_RazaoSocial + "-Doc: " + XLO_PARCESPECIAL!nofi_nr_documento, 1, 60)
                End If
                XLF_VALORDESC = XLO_PARCESPECIAL!Desconto + XLO_PARCESPECIAL!Acrescimo
                XLF_VALORDUPL = XLF_VALORDESC + XLO_PARCESPECIAL!distvalor
                
                XLI_CODLANC = funDefinirCodigoLanc(XLO_PARCESPECIAL!dupl_dt_pagrec, XLI_LOTE)
                XLO_PARCESPECIAL.Close
                
                XLT_SQL = "INSERT INTO Lancamentos(lanc_nr_Lote, lanc_cd_Lanc, " & _
                                " lanc_dt_Data, " & _
                                " cere_cd_pcrCreditar, cere_cd_pcrDebitar, " & _
                                " plco_cd_Credito, plco_cd_Debito," & _
                                " lanc_tx_historico, lanc_vl_valor," & _
                                " empr_cd_empresa, lanc_tx_DescCustos, " & _
                                " iden_cd_Projeto, lanc_cd_OrigemFin, lanc_tx_Origem) " & _
                            " VALUES (" & XLI_LOTE & ", " & XLI_CODLANC & "," & _
                                "" & FunNuloData(XLD_PAGTOREC, NomeSgbd) & "," & _
                                "" & FunNuloBanco(XLT_PCRCREDITO) & "," & FunNuloBanco(XLT_PCRDEBITO) & "," & _
                                "" & FunNuloBanco(XLT_CONTACREDITO) & "," & FunNuloBanco(XLT_CONTADEBITO) & "," & _
                                "'" & FunNulo(FunTrataString(XLT_HISTORICO)) & "'," & FunTrataFloat(XLF_VALORDUPL) & "," & _
                                "" & PCodEmpresa & ",'" & FunNulo(FunTrataString(XLT_HISTCUSTO)) & "'," & _
                                "" & FunNuloBanco(XLI_IDENTIFICADOR) & "," & XLL_CODDUPLICATA & ",'FD')"
                Conexao.Execute XLT_SQL
            '**************************DEVOLUÇÃO DE ADIANTAMENTO***************************
            ElseIf XLO_PARCELA!tido_tx_Sigla = "DEV" Then
                '***XLO_PARCELA.Close
                XLV_POSICAO = XLO_PARCELA.Bookmark
                XLO_PARCELA.MoveNext 'Passar par o próximo registro do recordset principal
                XLT_SQL = "SELECT * FROM ConsFINExpcontabilidade2 " & _
                            " WHERE nofi_nr_fatura = " & XLL_FATURA & "" & _
                            " and empr_cd_empresa = " & PCodEmpresa & ""
                SubQOpenRecordset XLO_PARCESPECIAL, XLT_SQL, Estatico
                    
                'XLT_PCRDEBITO = XLO_PARCESPECIAL!cere_cd_pcr  - Será sempre conta de ativo
                XLT_PCRDEBITO = ""
                XLT_CONTADEBITO = XLO_PARCESPECIAL!plcocontacc 'Debitar no Banco
                XLT_PCRCREDITO = ""
                'XLT_CONTACREDITO = XLO_PARCESPECIAL!ContaForn 'Creditar na Conta do fornecedor
                XLT_CONTACREDITO = XLO_PARCESPECIAL!plco_cd_contaprovadiant 'Creditar na conta Adiant. do fornecedor
                'XLT_HISTORICO = Mid(XLO_PARCESPECIAL!nofi_tx_historico + "-" + TDBGrid1.Columns("Fornecedor/Cliente") + "-Doc: " + TDBGrid1.Columns("Nº Doc."), 1, 60)
                XLT_HISTCUSTO = XLO_PARCESPECIAL!nofi_tx_historico
                XLI_IDENTIFICADOR = FunNuloVal(XLO_PARCESPECIAL!iden_cd_Projeto)
                If XGB_PQUALICONT Then 'possui contabilidade, o histórico pode ser maior
                    XLT_HISTORICO = Mid("DEVOLUÇÃO DE ADIANTAMENTO - " + XLO_PARCESPECIAL!focl_tx_RazaoSocial + "-Doc: " + XLO_PARCESPECIAL!nofi_nr_documento, 1, 120)
                Else
                    XLT_HISTORICO = Mid("DEVOLUÇÃO DE ADIANTAMENTO - " + XLO_PARCESPECIAL!focl_tx_RazaoSocial + "-Doc: " + XLO_PARCESPECIAL!nofi_nr_documento, 1, 60)
                End If
                XLF_VALORDESC = XLO_PARCESPECIAL!Desconto + XLO_PARCESPECIAL!Acrescimo
                XLF_VALORDUPL = XLF_VALORDESC + XLO_PARCESPECIAL!distvalor
                XLI_CODLANC = funDefinirCodigoLanc(XLO_PARCESPECIAL!dupl_dt_pagrec, XLI_LOTE)
                XLO_PARCESPECIAL.Close
                
                XLT_SQL = "INSERT INTO Lancamentos(lanc_nr_Lote, lanc_cd_Lanc, " & _
                                " lanc_dt_Data, " & _
                                " cere_cd_pcrCreditar, cere_cd_pcrDebitar, " & _
                                " plco_cd_Credito, plco_cd_Debito," & _
                                " lanc_tx_historico, lanc_vl_valor," & _
                                " empr_cd_empresa, lanc_tx_DescCustos, " & _
                                " iden_cd_Projeto, lanc_cd_OrigemFin, lanc_tx_Origem) " & _
                            " VALUES (" & XLI_LOTE & ", " & XLI_CODLANC & "," & _
                                "" & FunNuloData(XLD_PAGTOREC, NomeSgbd) & "," & _
                                "" & FunNuloBanco(XLT_PCRCREDITO) & "," & FunNuloBanco(XLT_PCRDEBITO) & "," & _
                                "" & FunNuloBanco(XLT_CONTACREDITO) & "," & FunNuloBanco(XLT_CONTADEBITO) & "," & _
                                "'" & FunNulo(FunTrataString(XLT_HISTORICO)) & "'," & FunTrataFloat(XLF_VALORDUPL) & "," & _
                                "" & PCodEmpresa & ",'" & FunNulo(FunTrataString(XLT_HISTCUSTO)) & "'," & _
                                "" & FunNuloBanco(XLI_IDENTIFICADOR) & "," & XLL_CODDUPLICATA & ",'FD')"
                Conexao.Execute XLT_SQL
            '****************************RESTITUIÇÃO DE ADIANTAMENTO********************************
            ElseIf XLO_PARCELA!tido_tx_Sigla = "REST" Then
                '***XLO_PARCELA.Close
                XLV_POSICAO = XLO_PARCELA.Bookmark
                XLO_PARCELA.MoveNext 'Passar par o próximo registro do recordset principal
                XLT_SQL = "SELECT * FROM ConsFINExpcontabilidade2 " & _
                            " WHERE nofi_nr_fatura = " & XLL_FATURA & "" & _
                            " AND empr_cd_empresa = " & PCodEmpresa & ""
                SubQOpenRecordset XLO_PARCESPECIAL, XLT_SQL, Estatico
                                
                'XLT_CONTADEBITO = XLO_PARCESPECIAL!ContaForn 'Debitar Fornecedor
                XLT_PCRCREDITO = ""
                XLT_CONTACREDITO = XLO_PARCESPECIAL!plcocontacc 'Creditar no Banco
                XLT_CONTADEBITO = XLO_PARCESPECIAL!plco_cd_contaprovadiant 'Debitar na conta Adiant. do fornecedor
                'XLT_PCRDEBITO = XLO_PARCESPECIAL!cere_cd_pcr - Será sempre conta de ativo
                XLT_PCRDEBITO = ""
                      
                If XGB_PQUALICONT Then 'possui contabilidade, o histórico pode ser maior
                    If XLT_TIPOPAGTO = "1" Then 'Cheque
                        XLT_HISTORICO = Mid("PAGTO. CHQ. Nº " + XLO_PARCESPECIAL!dupl_tx_DocPagRec + " REF. A RESTITUIÇÃO DE DESPESAS - " + XLO_PARCESPECIAL!focl_tx_RazaoSocial + "-Doc: " + XLO_PARCESPECIAL!nofi_nr_documento, 1, 120)
                    Else
                        XLT_HISTORICO = Mid("PAGTO. " + XLO_PARCESPECIAL!dupl_tx_DocPagRec + " REF. A RESTITUIÇÃO DE DESPESAS - " + XLO_PARCESPECIAL!focl_tx_RazaoSocial + "-Doc: " + XLO_PARCESPECIAL!nofi_nr_documento, 1, 120)
                    End If
                Else
                    If XLT_TIPOPAGTO = "1" Then 'Cheque
                        XLT_HISTORICO = Mid("PAGTO. CHQ. Nº " + XLO_PARCESPECIAL!dupl_tx_DocPagRec + " REF. A RESTITUIÇÃO DE DESPESAS - " + XLO_PARCESPECIAL!focl_tx_RazaoSocial + "-Doc: " + XLO_PARCESPECIAL!nofi_nr_documento, 1, 60)
                    Else
                        XLT_HISTORICO = Mid("PAGTO. " + XLO_PARCESPECIAL!dupl_tx_DocPagRec + " REF. A RESTITUIÇÃO DE DESPESAS - " + XLO_PARCESPECIAL!focl_tx_RazaoSocial + "-Doc: " + XLO_PARCESPECIAL!nofi_nr_documento, 1, 60)
                    End If
                End If
                XLT_HISTCUSTO = XLO_PARCESPECIAL!nofi_tx_historico
                XLI_IDENTIFICADOR = FunNuloVal(XLO_PARCESPECIAL!iden_cd_Projeto)
                XLF_VALORDESC = XLO_PARCESPECIAL!Desconto + XLO_PARCESPECIAL!Acrescimo
                XLF_VALORDUPL = XLF_VALORDESC + XLO_PARCESPECIAL!distvalor
                XLI_CODLANC = funDefinirCodigoLanc(XLO_PARCESPECIAL!dupl_dt_pagrec, XLI_LOTE)
                
                XLO_PARCESPECIAL.Close
                
                XLT_SQL = "INSERT INTO Lancamentos(lanc_nr_Lote, lanc_cd_Lanc, " & _
                                " lanc_dt_Data, " & _
                                " cere_cd_pcrCreditar, cere_cd_pcrDebitar, " & _
                                " plco_cd_Credito, plco_cd_Debito," & _
                                " lanc_tx_historico, lanc_vl_valor," & _
                                " empr_cd_empresa, lanc_tx_DescCustos, " & _
                                " iden_cd_Projeto, lanc_cd_OrigemFin, lanc_tx_Origem) " & _
                            " VALUES (" & XLI_LOTE & ", " & XLI_CODLANC & "," & _
                                "" & FunNuloData(XLD_PAGTOREC, NomeSgbd) & "," & _
                                "" & FunNuloBanco(XLT_PCRCREDITO) & "," & FunNuloBanco(XLT_PCRDEBITO) & "," & _
                                "" & FunNuloBanco(XLT_CONTACREDITO) & "," & FunNuloBanco(XLT_CONTADEBITO) & "," & _
                                "'" & FunNulo(FunTrataString(XLT_HISTORICO)) & "'," & FunTrataFloat(XLF_VALORDUPL) & "," & _
                                "" & PCodEmpresa & ",'" & FunNulo(FunTrataString(XLT_HISTCUSTO)) & "'," & _
                                "" & FunNuloBanco(XLI_IDENTIFICADOR) & "," & XLL_CODDUPLICATA & ",'FD')"
                Conexao.Execute XLT_SQL
            '****************************RECIBO DE ADIANTAMENTO***************************
            ElseIf XLO_PARCELA!tido_tx_Adiantamento = "1" Then
                Dim XLI_CONTESPECIAL As Integer
                
                '***XLO_PARCELA.Close
                XLV_POSICAO = XLO_PARCELA.Bookmark
                'XLO_PARCELA.MoveNext 'Passar par o próximo registro do recordset principal
                XLT_SQL = "SELECT * FROM ConsFINExpcontabilidade2 " & _
                            " WHERE nofi_nr_fatura = " & XLL_FATURA & "" & _
                            " AND empr_cd_empresa = " & PCodEmpresa & "" & _
                            " AND (dupl_tx_estorno = 'N' OR dupl_tx_estorno = '' OR dupl_tx_estorno is null)"
                SubQOpenRecordset XLO_PARCESPECIAL, XLT_SQL, Estatico
                                
                XLI_CONTESPECIAL = XLO_PARCESPECIAL.RecordCount
                XLF_VALORDUPL = 0
                While Not XLO_PARCESPECIAL.EOF 'Prevê a possibilidade de um adiantamento ter mais de um CR
                    XLF_VALORDUPL = XLF_VALORDUPL + XLO_PARCESPECIAL!distvalor
                    XLO_PARCESPECIAL.MoveNext
                Wend
                XLO_PARCESPECIAL.MovePrevious
                
                'XLT_PCRDEBITO = XLO_PARCESPECIAL!cere_cd_pcr - Será sempre conta de ativo
                XLT_PCRDEBITO = ""
                XLT_CONTADEBITO = XLO_PARCESPECIAL!plco_cd_contaprovadiant 'Debitar na conta Adiant. do fornecedor
                XLT_PCRCREDITO = ""
                
                If XLB_CONSOLIDADO Then
                    XLT_CONTACREDITO = ""
                Else
                    XLT_CONTACREDITO = XLO_PARCESPECIAL!plcocontacc 'Creditar no Banco
                End If
                XLT_HISTCUSTO = FunNulo(XLO_PARCESPECIAL!nofi_tx_historico)
                XLI_IDENTIFICADOR = FunNuloVal(XLO_PARCESPECIAL!iden_cd_Projeto)
                If XGB_PQUALICONT Then 'possui contabilidade, o histórico pode ser maior
                    XLT_HISTORICO = Mid("PAGTO. CHQ. Nº " + XLO_PARCESPECIAL!dupl_tx_DocPagRec + " REF. A ADIANTAMENTO - " + XLO_PARCESPECIAL!focl_tx_RazaoSocial + "-Doc: " + XLO_PARCESPECIAL!nofi_nr_documento, 1, 60)
                Else
                    XLT_HISTORICO = Mid("PAGTO. CHQ. Nº " + XLO_PARCESPECIAL!dupl_tx_DocPagRec + " REF. A ADIANTAMENTO - " + XLO_PARCESPECIAL!focl_tx_RazaoSocial + "-Doc: " + XLO_PARCESPECIAL!nofi_nr_documento, 1, 60)
                End If
                XLF_VALORDESC = XLO_PARCESPECIAL!Desconto + XLO_PARCESPECIAL!Acrescimo
                'XLF_VALORDUPL = XLF_VALORDESC + XLO_PARCESPECIAL!distvalor
                XLF_VALORDUPL = XLF_VALORDESC + XLF_VALORDUPL
                
                XLI_CODLANC = funDefinirCodigoLanc(XLO_PARCESPECIAL!dupl_dt_pagrec, XLI_LOTE)
                XLO_PARCESPECIAL.Close
                
                'Move o cursor principal para o último registro referente ao adiantamento.
                XLO_PARCELA.Bookmark = XLO_PARCELA.Bookmark + (XLI_CONTESPECIAL - 1)
                XLV_POSICAO = XLO_PARCELA.Bookmark
                 
                XLT_SQL = "INSERT INTO Lancamentos(lanc_nr_Lote, lanc_cd_Lanc, " & _
                                " lanc_dt_Data, " & _
                                " cere_cd_pcrCreditar, cere_cd_pcrDebitar, " & _
                                " plco_cd_Credito, plco_cd_Debito," & _
                                " lanc_tx_historico, lanc_vl_valor," & _
                                " empr_cd_empresa, lanc_tx_DescCustos, " & _
                                " iden_cd_Projeto, lanc_cd_OrigemFin, lanc_tx_Origem) " & _
                            " VALUES (" & XLI_LOTE & ", " & XLI_CODLANC & "," & _
                                "" & FunNuloData(XLD_PAGTOREC, NomeSgbd) & "," & _
                                "" & FunNuloBanco(XLT_PCRCREDITO) & "," & FunNuloBanco(XLT_PCRDEBITO) & "," & _
                                "" & FunNuloBanco(XLT_CONTACREDITO) & "," & FunNuloBanco(XLT_CONTADEBITO) & "," & _
                                "'" & FunNulo(FunTrataString(XLT_HISTORICO)) & "'," & FunTrataFloat(XLF_VALORDUPL) & "," & _
                                "" & PCodEmpresa & ",'" & FunNulo(FunTrataString(XLT_HISTCUSTO)) & "'," & _
                                "" & FunNuloBanco(XLI_IDENTIFICADOR) & "," & XLL_CODDUPLICATA & ",'FD')"
                Conexao.Execute XLT_SQL
            '**********************NOTA PROMISSÓRIA***********************************
            ElseIf XLO_PARCELA!tido_tx_Sigla = "NP" Then
'Está sendo contabilizado pelo Qualicapi
'                '***XLO_PARCELA.Close
'                XLV_POSICAO = XLO_PARCELA.Bookmark
'                XLO_PARCELA.MoveNext 'Passar par o próximo registro do recordset principal
'                XLT_SQL = "SELECT * FROM ConsFINExpcontabilidade2 " & _
'                            " WHERE nofi_nr_fatura = " & XLL_FATURA & "" & _
'                            " AND empr_cd_empresa = " & PCodEmpresa & ""
'                SubQOpenRecordset XLO_PARCESPECIAL, XLT_SQL, Estatico
'
'                XLT_PCRCREDITO = XLO_PARCESPECIAL!cere_cd_Pcr
'                XLT_CONTACREDITO = XLO_PARCESPECIAL!ContaRecDesp
'                XLT_PCRDEBITO = ""
'                XLT_CONTADEBITO = "" 'Debitar depois a soma total do dia
'                If XGB_PQUALICONT Then 'possui contabilidade, o histórico pode ser maior
'                    XLT_HISTORICO = Mid(XLO_PARCESPECIAL!nofi_tx_historico + "-" + XLO_PARCESPECIAL!focl_tx_RazaoSocial + "-Doc: " + XLO_PARCESPECIAL!nofi_nr_documento, 1, 120)
'                Else
'                    XLT_HISTORICO = Mid(XLO_PARCESPECIAL!nofi_tx_historico + "-" + XLO_PARCESPECIAL!focl_tx_RazaoSocial + "-Doc: " + XLO_PARCESPECIAL!nofi_nr_documento, 1, 60)
'                End If
'                XLT_HISTCUSTO = XLO_PARCESPECIAL!nofi_tx_historico
'                XLI_IDENTIFICADOR = FunNuloVal(XLO_PARCESPECIAL!iden_cd_Projeto)
'                XLD_PAGTOREC = XLO_PARCESPECIAL!dupl_dt_pagrec
'                XLF_VALORDESC = XLO_PARCESPECIAL!Desconto + XLO_PARCESPECIAL!Acrescimo
'                XLF_VALORDUPL = XLF_VALORDESC + XLO_PARCESPECIAL!distvalor
'                XLF_VALORBANCO = 0
'
'                XLI_CODLANC = funDefinirCodigoLanc(XLO_PARCESPECIAL!dupl_dt_pagrec, XLI_LOTE)
'                XLO_PARCESPECIAL.Close
'
'                XLT_SQL = "INSERT INTO Lancamentos(lanc_nr_Lote, lanc_cd_Lanc, " & _
'                                " lanc_dt_Data, " & _
'                                " cere_cd_pcrCreditar, cere_cd_pcrDebitar, " & _
'                                " plco_cd_Credito, plco_cd_Debito," & _
'                                " lanc_tx_historico, lanc_vl_valor," & _
'                                " empr_cd_empresa, lanc_tx_DescCustos, " & _
'                                " iden_cd_Projeto, lanc_cd_OrigemFin, lanc_tx_Origem) " & _
'                            " VALUES (" & XLI_LOTE & ", " & XLI_CODLANC & "," & _
'                                "" & FunNuloData(XLD_PAGTOREC, NomeSgbd) & "," & _
'                                "" & FunNuloBanco(XLT_PCRCREDITO) & "," & FunNuloBanco(XLT_PCRDEBITO) & "," & _
'                                "" & FunNuloBanco(XLT_CONTACREDITO) & "," & FunNuloBanco(XLT_CONTADEBITO) & "," & _
'                                "'" & FunNulo(FunTrataString(XLT_HISTORICO)) & "'," & FunTrataFloat(XLF_VALORDUPL) & "," & _
'                                "" & PCodEmpresa & ",'" & FunNulo(FunTrataString(XLT_HISTCUSTO)) & "'," & _
'                                "" & FunNuloBanco(XLI_IDENTIFICADOR) & "," & XLL_CODDUPLICATA & ",'FD')"
'                Conexao.Execute XLT_SQL
            End If
        
    '        If XLB_CONSOLIDADO Then
    '            SubContabilizarConsolidado XLL_CODCCORRENTE, XLT_TIPOPAGTO, XLT_DOCPAGREC, XLD_PAGTOREC, XLI_LOTE, XLF_VLCONSOLIDADO
    '        End If
            
        'Wend
        'XLO_PARCELA.Close
                   
    'FALTA NOTA PROMISSORIA
    '    '*********************PARTE DO BANCO DA NOTA PROMISSÓRIA********************
    '    Dim XDataNP As String, XValorNP As String
    '    Dim XCodCCNP As Integer
    '
    '    XValorNP = 0
    '    XLT_HISTORICO = ""
    '    While Not TDBGrid1.EOF
    '        If TDBGrid1.Columns("Exportar").Value = "S" And ExpTexto(TDBGrid1.Columns("Codigo")) = "N" And TDBGrid1.Columns("Sigla").Value = "NP" Then
    '            If XPosicao = "" Then XPosicao = TDBGrid1.Bookmark
    '            'XValorNP = CStr(CDbl(XValorNP) + CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("Desc./Acrésc.").Value))
    '            XDataNP = TDBGrid1.Columns("Pag./Rec.").Value
    '            XCodCCNP = TDBGrid1.Columns("CodCCorrente").Value
    '            Xhistorico = Xhistorico + "-" + TDBGrid1.Columns("Nº Doc.")
    '
    '            If TDBGrid1.Columns("Pag./Rec.").Value = XDataNP And TDBGrid1.Columns("CodCCorrente").Value = XCodCCNP Then
    '                XValorNP = CStr(CDbl(XValorNP) + (CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("Desc./Acrésc.").Value)))
    '                ExpTexto.Remove TDBGrid1.Columns("Codigo")
    '                ExpTexto.Add "S", TDBGrid1.Columns("Codigo")
    '            End If
    '
    '            TDBGrid1.Bookmark = XPosicao
    '        End If
    '        TDBGrid1.MoveNext
    '    Wend
    '
    '    If CDbl(XValorNP) > 0 Then
    '        Sql = "SELECT codCCorrente FROM ConsFINExpContabilidade2 WHERE coco_cd_codigo = " & XCodCCNP & "  and empr_cd_empresa = " & PCodEmpresa & ""
    '        SubQOpenRecordset ResParcela, Sql, Estatico
    '
    '        Xhistorico = Mid("Total diário de Notas Promissória" + Xhistorico, 1, 60)
    '        XContaDebito = ResParcela!codCCorrente
    '        XContaCredito = ""
    '        XPcrCredito = ""
    '        XPcrDebito = ""
    '        XValorBanco = ""
    '        XLancamento = XLancamento + 1
    '        'Gravar o Banco com o valor da soma diária das notas promissórias
    '        Sql = "INSERT INTO ExpContabilidade_Temp(expc_cd_codigo,expc_cd_controle,expc_dt_data,cere_cd_pcrCredito,cere_cd_pcrDebito,plco_cd_contaCredito,plco_cd_contaDebito,expc_tx_historico,expc_vl_valordebito,expc_vl_valorcredito)" & _
    '            " VALUES ('" & Format$(XLancamento, "00000") & "','" & XControle & "'," & FunNuloData(XDataNP, NomeSgbd) & ",'" & FunNulo(XPcrCredito) & "','" & FunNulo(XPcrDebito) & "','" & FunNulo(XContaCredito) & "','" & FunNulo(XContaDebito) & "','" & FunNulo(Xhistorico) & "'," & FunNuloVal(FunTrataFloat(XValorNP)) & "," & FunNuloVal(FunTrataFloat(XValorBanco)) & ")"
    '        Conexao.Execute Sql
    '    End If
            'End If
            If XLV_POSICAO <> Empty Then XLO_PARCELA.Bookmark = XLV_POSICAO
            If Not XLO_PARCELA.EOF Then
                XLO_PARCELA.MoveNext
                If Not XLO_PARCELA.EOF Then
                    If XLO_PARCELA.Bookmark = XLI_CONT Then
                        XLB_GRAVARBANCO = True
                        XLB_GRAVARDESCACRESC = True
                    End If
                End If
            End If
        Wend
        XLO_PARCELA.Close
        If XLB_CONSOLIDADO And XLB_ALTERACONSOLIDADO = False Then
            If XLF_VLCONSOLIDADO > 0 Then
                SubContabilizarConsolidado XLL_CODCCORRENTE, XLT_TIPOPAGTO, XLT_DOCPAGREC, XLD_PAGTOREC, XLI_LOTE, XLF_VLCONSOLIDADO
            End If
        End If
    End If
End Sub


Function FunContabilizarEstorno(XLL_CODDUPLICATA As Long, XLT_TIPOPAGTO As String, XLT_DEBCRED As String, XLD_PAGTOREC As Date, XLL_FATURA As Long) As Boolean
    '********************DECRIÇÃO DA PROCEDURE***********************************
    'Contabilização de registros de estorno
    '****************************************************************************

    '**************PARÂMETROS*************************
    'XLL_FATURA (Nº da fatura da Parcela)
    'XLT_TIPOPAGTO (Tipo de Pagto/rec (se cheque, dinheiro...))
    'XLT_DEBCRED (Indica se é Débito ou Crédito)
    '*************************************************
    Dim XLI_CODLANC As Integer      'Código para a tabela de Lançamentos
    Dim XLI_LOTE As Integer         'Nº do Lote
    Dim XLO_PARCELA As Object       'Recordset com os dados das parcelas
    Dim XLO_CHECK As Object         'Recordset para  definir o lote
    Dim XLT_SQL As String           'Prepara Select
    Dim XLT_PCRDEBITO As String, XLT_PCRCREDITO As String         'C. Custo de débito e crédito
    Dim XLT_CONTADEBITO As String, XLT_CONTACREDITO As String     'C. Contábil de débito e crédito
    Dim XLT_HISTORICO As String     'Histórico Contábil
    Dim XLF_VALOR As Currency       'Valor do lançamento
    Dim XLF_VALORDESC As Currency   'Valor de Desconto
    Dim XLL_FATURAANT As Long
    Dim XLF_TOTALDISTRIB As Currency    'Controla o total de distribuição para evitar erros de aproximação
    Dim XLT_SIGLAANT As String
    Dim XLT_SIGLA As String
    Dim XLB_PROVISIONADO As Boolean 'Indica se o lançamento foi provisionado
    Dim XLO_CHECAESTOQUE As Object

    'Pegar o número do Lote e Lancamento para cadastrar no mesmo lote do dia
    'Origem = FN - Financeiro Nota ou FD - Financeiro Duplicata
    XLT_SQL = "SELECT * FROM Lancamentos " & _
                "WHERE lanc_dt_data = " & FunNuloData(XLD_PAGTOREC, NomeSgbd) & " AND " & _
                    "lanc_tx_origem LIKE 'F%' AND " & _
                    "empr_cd_empresa = " & PCodEmpresa & _
                 " ORDER BY lanc_nr_lote DESC, lanc_cd_lanc DESC"
    SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
    If XLO_CHECK.EOF Then
        XLI_LOTE = (FunDefinirUltimoLote(XLD_PAGTOREC))
    Else
        XLI_LOTE = XLO_CHECK!lanc_nr_lote
    End If
    XLO_CHECK.Close

    ''******Verifica se foi provisionado**********
    XLT_SQL = "SELECT * FROM lancamentos LEFT JOIN notasfiscais ON lancamentos.lanc_cd_origemfin = notasfiscais.nofi_cd_notafiscal " & _
                "WHERE lanc_tx_Origem = 'FN' AND nofi_nr_fatura = " & XLL_FATURA & ""
    SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
            
    If XLO_CHECK.EOF Then 'NAO FOI PROVISIONADO
        '//////VERIFICAR QUANDO POSSUIR ESTOQUE O LANÇAMENTO NO QUALICONT EXP. PELO QUALIMAT////
        If XGB_PQUALIEST Then
            XLT_SQL = "SELECT * FROM Lancamentos " & _
                    " WHERE lanc_tx_Origem = 'EE' AND " & _
                    " empr_cd_empresa = " & PCodEmpresa & " AND " & _
                    " lanc_cd_Estoque =(SELECT enma_nr_Ordem FROM EntradaMateriais " & _
                    " WHERE  nofi_cd_NotaFiscal = (SELECT min(nofi_cd_NotaFiscal) " & _
                    " FROM NotasFiscais WHERE nofi_nr_fatura = " & XLL_FATURA & "))"

            SubQOpenRecordset XLO_CHECAESTOQUE, XLT_SQL, Estatico
            If Not XLO_CHECAESTOQUE.EOF Then
                XLB_PROVISIONADO = True
            Else
                XLB_PROVISIONADO = False
            End If
            XLO_CHECAESTOQUE.Close
        Else
            XLB_PROVISIONADO = False
        End If
    Else
        XLB_PROVISIONADO = True
    End If
    XLO_CHECK.Close
    ''********************************************

    XLT_SQL = "SELECT * FROM ConsFINExpContabilidade2 " & _
                "WHERE dupl_cd_duplicata = " & XLL_CODDUPLICATA & "" & _
                    " and empr_cd_empresa = " & PCodEmpresa & ""
    SubQOpenRecordset XLO_PARCELA, XLT_SQL, Estatico
    
    While Not XLO_PARCELA.EOF
        XLI_CODLANC = funDefinirCodigoLanc(XLD_PAGTOREC, XLI_LOTE)

        If XLT_DEBCRED = "D" Then
            If XLB_PROVISIONADO Then
                XLT_CONTACREDITO = XLO_PARCELA!plco_cd_ContaCusto
                XLT_PCRCREDITO = ""
            Else
                XLT_CONTACREDITO = XLO_PARCELA!ContaRecDesp
                
                If XLO_PARCELA!NaturezaRecDesp = 1 Or XLO_PARCELA!NaturezaRecDesp = 2 Then
                    XLT_PCRCREDITO = ""
                Else
                    XLT_PCRCREDITO = XLO_PARCELA!cere_cd_Pcr
                End If
            End If
            
            XLT_PCRDEBITO = ""
            XLT_CONTADEBITO = XLO_PARCELA!plcocontacc

            XLF_VALOR = XLF_VALORDESC + XLO_PARCELA!distvalor

            If XGB_PQUALICONT Then 'possui contabilidade, o histórico pode ser maior
                If XLT_TIPOPAGTO = "1" Then 'Cheque
                    If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Automático
                        XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-" + "ESTORNO REF. A PAGTO. CHQ. Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + XLO_PARCELA!focl_tx_RazaoSocial, 1, 120)
                    Else
                        XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-Doc: " + XLO_PARCELA!nofi_nr_documento + "-" + "ESTORNO REF. A PAGTO. CHQ. Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + XLO_PARCELA!focl_tx_RazaoSocial, 1, 120)
                    End If
                ElseIf XLT_TIPOPAGTO = "2" Or XLT_TIPOPAGTO = "3" Or XLT_TIPOPAGTO = "7" Then 'Borderô
                    If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Automático
                        XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-" + "ESTORNO REF. A PAGTO. BORDERÔ Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + XLO_PARCELA!focl_tx_RazaoSocial, 1, 120)
                    Else
                        XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-Doc: " + XLO_PARCELA!nofi_nr_documento + "-" + "ESTORNO REF. A PAGTO. BORDERÔ Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + XLO_PARCELA!focl_tx_RazaoSocial, 1, 120)
                    End If
                End If
            Else
                If XLT_TIPOPAGTO = "1" Then 'Cheque
                    If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Automático
                        XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-" + "ESTORNO REF. A PAGTO. CHQ. Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + XLO_PARCELA!focl_tx_RazaoSocial, 1, 60)
                    Else
                        XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-Doc: " + XLO_PARCELA!nofi_nr_documento + "-" + "ESTORNO REF. A PAGTO. CHQ. Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + XLO_PARCELA!focl_tx_RazaoSocial, 1, 60)
                    End If
                ElseIf XLT_TIPOPAGTO = "2" Or XLT_TIPOPAGTO = "3" Or XLT_TIPOPAGTO = "7" Then 'Borderô
                    If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Automático
                        XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-" + "ESTORNO REF. A PAGTO. BORDERÔ Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + XLO_PARCELA!focl_tx_RazaoSocial, 1, 60)
                    Else
                        XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-Doc: " + XLO_PARCELA!nofi_nr_documento + "-" + "ESTORNO REF. A PAGTO. BORDERÔ Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + XLO_PARCELA!focl_tx_RazaoSocial, 1, 60)
                    End If
                End If
            End If
        Else
            If XLB_PROVISIONADO Then
                XLT_CONTADEBITO = XLO_PARCELA!plco_cd_ContaCusto
                XLT_PCRDEBITO = ""
            Else
                XLT_CONTADEBITO = XLO_PARCELA!ContaRecDesp
                If XLO_PARCELA!NaturezaRecDesp = 1 Or XLO_PARCELA!NaturezaRecDesp = 2 Then
                    XLT_PCRDEBITO = ""
                Else
                    XLT_PCRDEBITO = XLO_PARCELA!cere_cd_Pcr
                End If
            End If
            XLT_PCRCREDITO = ""
            XLT_CONTACREDITO = XLO_PARCELA!plcocontacc
            
            XLF_VALOR = XLF_VALORDESC + XLO_PARCELA!distvalor

            If XGB_PQUALICONT Then 'possui contabilidade, o histórico pode ser maior
                If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Automático
                    XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-" + "ESTORNO REF. A RECEB. DE " + XLO_PARCELA!focl_tx_RazaoSocial, 1, 120)
                Else
                    XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-Doc: " + XLO_PARCELA!nofi_nr_documento + "-" + "ESTORNO REF. A RECEB. DE " + XLO_PARCELA!focl_tx_RazaoSocial, 1, 120)
                End If
            Else
                If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Automático
                    XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-" + "ESTORNO REF. A RECEB. DE " + XLO_PARCELA!focl_tx_RazaoSocial, 1, 60)
                Else
                    XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-Doc: " + XLO_PARCELA!nofi_nr_documento + "-" + "ESTORNO REF. A RECEB. DE " + XLO_PARCELA!focl_tx_RazaoSocial, 1, 60)
                End If
            End If
        End If

        XLT_SQL = "INSERT INTO Lancamentos(lanc_nr_Lote, lanc_cd_Lanc, " & _
                        " lanc_dt_Data, " & _
                        " cere_cd_pcrCreditar, cere_cd_pcrDebitar, " & _
                        " plco_cd_Credito, plco_cd_Debito," & _
                        " lanc_tx_historico, lanc_vl_valor," & _
                        " empr_cd_empresa, lanc_tx_DescCustos, " & _
                        " iden_cd_Projeto, lanc_cd_OrigemFin, lanc_tx_Origem) " & _
                    " VALUES (" & XLI_LOTE & ", " & XLI_CODLANC & "," & _
                        "" & FunNuloData(XLD_PAGTOREC, NomeSgbd) & "," & _
                        "" & FunNuloBanco(XLT_PCRCREDITO) & "," & FunNuloBanco(XLT_PCRDEBITO) & "," & _
                        "" & FunNuloBanco(XLT_CONTACREDITO) & "," & FunNuloBanco(XLT_CONTADEBITO) & "," & _
                        "'" & FunNulo(FunTrataString(XLT_HISTORICO)) & "'," & FunTrataFloat(XLF_VALOR) & "," & _
                        "" & PCodEmpresa & ",'" & FunNulo(FunTrataString(XLO_PARCELA!nofi_tx_historico)) & "'," & _
                        "" & FunNuloBanco(XLO_PARCELA!iden_cd_Projeto) & "," & XLO_PARCELA!dupl_cd_Duplicata & ",'FE')"
        Conexao.Execute XLT_SQL
        
        'Se for cheque, será necessário inserir um novo registro prevendo a reapresentação
        If XLT_DEBCRED = "D" And XLT_TIPOPAGTO = "1" Then
            XLT_CONTADEBITO = XLO_PARCELA!ContaRecDesp
            If XLO_PARCELA!NaturezaRecDesp = 1 Or XLO_PARCELA!NaturezaRecDesp = 2 Then
                XLT_PCRDEBITO = ""
            Else
                XLT_PCRDEBITO = XLO_PARCELA!cere_cd_Pcr
            End If
            XLT_CONTACREDITO = XLO_PARCELA!plcocontacc
            XLT_PCRCREDITO = ""
                        
            XLF_VALOR = XLF_VALORDESC + ((XLO_PARCELA!distvalor * 100 \ 1) / 100)
                        
            'Evitar problemas com aproximação
            XLF_TOTALDISTRIB = XLF_TOTALDISTRIB + ((XLO_PARCELA!distvalor * 100 \ 1) / 100)
            If (XLF_TOTALDISTRIB - XLO_PARCELA!dupl_vl_valor) = -0.01 Then
                XLF_VALOR = XLF_VALOR + 0.01
            ElseIf (XLF_TOTALDISTRIB - XLO_PARCELA!dupl_vl_valor) = 0.01 Then
                XLF_VALOR = XLF_VALOR - 0.01
            End If
            
'            'Contabilização do darf, dam, inss sem ratiar por Centro de custo (sol. Alberto)
'            If (XLO_PARCELA!tido_tx_Sigla = "DAM") Or (XLO_PARCELA!tido_tx_Sigla.Value = "DARF") _
'                Or (XLO_PARCELA!tido_tx_Sigla = "INSS") Or (XLO_PARCELA!tido_tx_Sigla = "OUTR") Then
'                XLT_PCRDEBITO = ""
'                XLT_CONTADEBITO = XLO_PARCELA!ContaRecDesp
'                XLF_VALOR = 0
'                XLL_FATURAANT = XLO_PARCELA!dupl_nr_fatura
'                XLT_SIGLAANT = XLO_PARCELA!tido_tx_Sigla
'                XLT_SIGLA = XLO_PARCELA!tido_tx_Sigla
'
'                While Not XLO_PARCELA.EOF And XLL_FATURA = XLL_FATURAANT And XLT_SIGLAANT = XLT_SIGLA
'                    XLL_FATURAANT = XLO_PARCELA!dupl_nr_fatura
'
'                    XLF_VALOR = XLF_VALOR + XLO_PARCELA!distvalor
'
'                    XLO_PARCELA.MoveNext
'                    If Not XLO_PARCELA.EOF Then
'                        If Not IsNull(XLO_PARCELA!tido_tx_Sigla) Then
'                            XLT_SIGLA = XLO_PARCELA!tido_tx_Sigla
'                        Else
'                            XLT_SIGLA = ""
'                        End If
'                    End If
'                Wend
'                XLO_PARCELA.MovePrevious
'
'                If XLF_VALOR > XLO_PARCELA!dupl_vl_valor Then
'                    XLF_VALOR = XLF_VALOR - 0.01
'                ElseIf XLF_VALOR < XLO_PARCELA!dupl_vl_valor Then
'                    XLF_VALOR = XLF_VALOR + (XLO_PARCELA!dupl_vl_valor - XLF_VALOR)
'                End If
'            End If

            If XGB_PQUALICONT Then 'possui contabilidade, o histórico pode ser maior
                If XLT_TIPOPAGTO = "1" Then 'Cheque
                    If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Nº automatico
                        XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-" + "PAGTO. CHQ. Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 120)
                    Else
                        XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-Doc: " + XLO_PARCELA!nofi_nr_documento + "-" + "PAGTO. CHQ. Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 120)
                    End If
                ElseIf XLT_TIPOPAGTO = "2" Or XLT_TIPOPAGTO = "3" Then 'Borderô
                    If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Nº automatico
                        XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-" + "PAGTO. BORDERÔ Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 120)
                    Else
                        XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-Doc: " + XLO_PARCELA!nofi_nr_documento + "-" + "PAGTO. BORDERÔ Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 120)
                    End If
                Else
                    If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Nº automatico
                        XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-" + "PAGTO. " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 120)
                    Else
                        XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-Doc: " + XLO_PARCELA!nofi_nr_documento + "-" + "PAGTO. " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 120)
                    End If
                End If
            Else
                If XLT_TIPOPAGTO = "1" Then 'Cheque
                    If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Nº automatico
                        XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-" + "PAGTO. CHQ. Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 60)
                    Else
                        XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-Doc: " + XLO_PARCELA!nofi_nr_documento + "-" + "PAGTO. CHQ. Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 60)
                    End If
                ElseIf XLT_TIPOPAGTO = "2" Or XLT_TIPOPAGTO = "3" Then 'Borderô
                    If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Nº automatico
                        XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-" + "PAGTO. BORDERÔ Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 60)
                    Else
                        XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-Doc: " + XLO_PARCELA!nofi_nr_documento + "-" + "PAGTO. BORDERÔ Nº " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 60)
                    End If
                Else
                    If Mid(XLO_PARCELA!nofi_nr_documento, 1, 1) = "A" Then 'Nº automatico
                        XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-" + "PAGTO. " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 60)
                    Else
                        XLT_HISTORICO = Mid(XLO_PARCELA!tido_tx_descricao + "-Doc: " + XLO_PARCELA!nofi_nr_documento + "-" + "PAGTO. " + XLO_PARCELA!dupl_tx_DocPagRec + "-" + FunNulo(XLO_PARCELA!focl_tx_RazaoSocial), 1, 60)
                    End If
                End If
            End If
        End If
        FunContabilizarEstorno = True
        
        XLO_PARCELA.MoveNext
    Wend
    
    XLO_PARCELA.Close
End Function

Sub SubProvisao(XLL_FATURA As Long, XLD_COMPETENCIA As Date)
    '********************DECRIÇÃO DA PROCEDURE*********************
    'Contabilização de registros base Provisão para empresas que optarem por esse tipo
    'Utilizarão essa função, se a diferença da dt.entrada para dt.venc >= qtd dias p/provisao:
    '                        Notas cadastradas como Compromissda
    '**************************************************************
    
    '***********PARÂMETROS****************
    'XLL_FATURA (Nº da fatura da NF)
    'XLT_INSERIR (I-Inserir / A-Alterar)
    'XLD_COMPETENCIA (Data de competência da NF (Provisionar NF e DescImpostos c/ essa Data))
    '*************************************
    
    Dim XLO_REGISTRO As Object   'Dados da nota para realizar o lançamento contábil
    Dim XLO_DESCONTOS As Object  'Dados dos descontos da NF para realizar o lançamento contábil
    Dim XLO_LANCAMENTO As Object 'recordset para a Tabela de Lancamentos
    Dim XLO_CHECK As Object      'recordset para definir o lote
    Dim XLT_TIPO As String       'Tipo de movimentação
    Dim XLT_SQL As String        'Armazena string de select
    Dim XLI_LOTE As Integer      'Nº do lote
    Dim XLI_CODLANC As Integer   'Código de lançamento
    Dim XLI_CONT As Integer      'Contador para totalizar a qtd. de descontos para uma nota
    Dim XLT_PCRDEBITO As String, XLT_PCRCREDITO As String           'Armazena o PCR de Débito e de Crédito, respectivamente
    Dim XLT_CONTADEBITO As String, XLT_CONTACREDITO As String       'Armazena o Conta Contábil de Débito e de Crédito, respectivamente
    Dim XLT_CONTADEBITOCC As String, XLT_CONTACREDITOCC As String   'Armazena o Conta Contábil (Banco e Forn) de Débito e de Crédito, respectivamente
    Dim XLT_HISTORICO As String  'Armazenar o Histórico do lançamento
    Dim XLF_VALORBANCO As Currency  'Valor do valor do banco
    Dim XLF_VALORDESC As Currency   'Valor de Desconto
    Dim XLF_VALOR As Currency       'Valor do lançamento
    Dim XLI_CODLANCALT As Integer  'Código do lançamento utilizado na alteração
    Dim XLL_CODDESC As Long ' Código do desconto
    Dim XLL_CODDESCPROX As Long 'Código do desconto próximo
    Dim XLF_TOTALPORCODDESC As Currency 'armazena o total de desconto por código (resolver problema de aproximação)
    Dim XLT_CODESTOQUE As String ' Código da NF no sistema de Materiais
    Dim XLF_TOTALNOTA As Currency
    Dim XLF_TOTALDESC As Currency
    
    'Conexao.BeginTrans
    'Pegar o número do Lote e Lancamento para cadastrar no mesmo lote do dia
    'Origem = FN - Financeiro Nota ou FD - Financeiro Duplicata
    XLT_SQL = "SELECT * FROM Lancamentos " & _
                "WHERE lanc_dt_data = " & FunNuloData(XLD_COMPETENCIA, NomeSgbd) & " AND " & _
                    "lanc_tx_origem LIKE 'F%' AND " & _
                    "empr_cd_empresa = " & PCodEmpresa & _
                 " ORDER BY lanc_nr_lote DESC, lanc_cd_lanc DESC"
    SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
    If XLO_CHECK.EOF Then
        XLI_LOTE = (FunDefinirUltimoLote(XLD_COMPETENCIA))
        'XLI_LANCAMENTO = 0
    Else
        XLI_LOTE = XLO_CHECK!lanc_nr_lote
        'XLI_LANCAMENTO = XLO_CHECK!lanc_cd_lanc
    End If
    XLO_CHECK.Close
       
    XLT_SQL = "SELECT * FROM ConsFINExpContabProvisao2 WHERE nofi_nr_fatura = " & XLL_FATURA & " and empr_cd_empresa = " & PCodEmpresa & ""
    SubQOpenRecordset XLO_REGISTRO, XLT_SQL, Estatico
    XLT_TIPO = XLO_REGISTRO!nofi_tx_tipomov
    XLI_CODLANCALT = 0
    
    'Apagar os Lançamentos contábeis relacionados com esta NF para gravar novos
    XLT_SQL = "DELETE FROM Lancamentos " & _
                "WHERE lanc_cd_OrigemFin = " & XLO_REGISTRO!nofi_cd_notafiscal & " AND " & _
                        "  (lanc_tx_Origem = 'FN' or lanc_tx_Origem = 'T') AND " & _
                        "empr_cd_empresa = " & PCodEmpresa
    Conexao.Execute XLT_SQL
    
    '//////VARIFICAR QUANDO POSSUIR ESTOQUE O LANÇAMENTO NO QUALICONT EXP. PELO QUALIMAT////
    XLT_CODESTOQUE = "Null"
    If XGB_PQUALIEST Then
        XLT_SQL = "SELECT enma_nr_Ordem FROM EntradaMateriais " & _
                "WHERE  nofi_cd_NotaFiscal= " & XLO_REGISTRO!nofi_cd_notafiscal
                
        SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
        If Not XLO_CHECK.EOF Then
            XLT_CODESTOQUE = Str(XLO_CHECK!enma_nr_Ordem)
            XLT_SQL = "DELETE FROM Lancamentos " & _
                        "WHERE lanc_cd_Estoque = " & XLO_CHECK!enma_nr_Ordem & " AND " & _
                                "lanc_tx_Origem = 'EE' AND " & _
                                "empr_cd_empresa = " & PCodEmpresa
            Conexao.Execute XLT_SQL
        End If
        XLO_CHECK.Close
    End If
    
    '***********************DESCONTOS SOBRE NOTA FISCAL********************
    XLF_VALORDESC = 0
    XLT_SQL = "SELECT * FROM ConsFINExpDescontosNF WHERE deen_nr_fatura = " & XLL_FATURA & " and empr_cd_empresa = " & PCodEmpresa & ""
    SubQOpenRecordset XLO_DESCONTOS, XLT_SQL, Estatico
    While Not XLO_DESCONTOS.EOF
        XLL_CODDESC = XLO_DESCONTOS!deen_cd_desconto
        XLL_CODDESCPROX = XLO_DESCONTOS!deen_cd_desconto
        XLI_CODLANC = funDefinirCodigoLanc(XLO_REGISTRO!nofi_dt_entrada, XLI_LOTE)
        XLI_CODLANCALT = XLI_CODLANCALT + 1

        XLF_VALORDESC = XLF_VALORDESC + XLO_DESCONTOS!deen_vl_valor
        XLF_VALORBANCO = 0
        If XLT_TIPO = "S" Then
            'Se for receita ou despesa, deve informar o Centro de custo
            If XLO_DESCONTOS!natu_cd_natureza = 3 Or XLO_DESCONTOS!natu_cd_natureza = 4 Then
                XLT_PCRCREDITO = XLO_DESCONTOS!cere_cd_Pcr
                XLF_VALOR = ((XLO_DESCONTOS!deen_vl_valor * 100) \ 1) / 100
                XLF_TOTALPORCODDESC = XLF_TOTALPORCODDESC + XLF_VALOR
                
                XLO_DESCONTOS.MoveNext
                If Not XLO_DESCONTOS.EOF Then
                    If XLL_CODDESC <> XLO_DESCONTOS!deen_cd_desconto Then
                        XLO_DESCONTOS.MovePrevious
                        If XLF_TOTALPORCODDESC > XLO_DESCONTOS!TOTALDESC Then
                            XLF_VALOR = XLF_VALOR - 0.01
                        ElseIf XLF_TOTALPORCODDESC < XLO_DESCONTOS!TOTALDESC Then
                            XLF_VALOR = XLF_VALOR + (XLO_DESCONTOS!TOTALDESC - XLF_TOTALPORCODDESC)
                        End If
                        XLF_TOTALPORCODDESC = 0
                    Else
                        XLO_DESCONTOS.MovePrevious
                    End If
                Else
                    XLO_DESCONTOS.MovePrevious
                    If XLF_TOTALPORCODDESC > XLO_DESCONTOS!TOTALDESC Then
                        XLF_VALOR = XLF_VALOR - 0.01
                    Else
                        XLF_VALOR = XLF_VALOR + (XLO_DESCONTOS!TOTALDESC - XLF_TOTALPORCODDESC)
                    End If
                End If
            Else
                XLF_VALOR = 0
                While XLL_CODDESC = XLL_CODDESCPROX And Not XLO_DESCONTOS.EOF
                    XLF_VALOR = XLF_VALOR + XLO_DESCONTOS!deen_vl_valor
                    XLO_DESCONTOS.MoveNext
                    If Not XLO_DESCONTOS.EOF Then
                        XLL_CODDESCPROX = XLO_DESCONTOS!deen_cd_desconto
                        If XLL_CODDESC = XLL_CODDESCPROX Then
                            XLF_VALORDESC = XLF_VALORDESC + XLO_DESCONTOS!deen_vl_valor
                        End If
                    End If
                Wend
                XLO_DESCONTOS.MovePrevious
                
                XLT_PCRCREDITO = ""
            End If
            
            If XGB_PQUALICONT Then 'possui contabilidade, o histórico pode ser maior
                If XLO_DESCONTOS!desc_tx_tipo = "DA" Then 'Desconto Adiantamento
                    XLT_HISTORICO = Mid("DESCONTO DE ADIANTAMENTO REF. A " + XLO_REGISTRO!focl_tx_RazaoSocial + "-Doc: " + XLO_REGISTRO!nofi_nr_documento, 1, 120)
                    XLT_CONTACREDITO = XLO_DESCONTOS!CodContaForn
                Else
                    XLT_CONTACREDITO = XLO_DESCONTOS!CodContaDescImp
                    If IsNull(XLO_DESCONTOS!desc_tx_tipobase) Then
                        XLT_HISTORICO = Mid(XLO_DESCONTOS!desc_tx_descricao + "-" + XLO_REGISTRO!focl_tx_RazaoSocial + "-Doc: " + XLO_REGISTRO!nofi_nr_documento, 1, 120)
                    Else
                        XLT_HISTORICO = Mid("RETENÇÃO REF. A " + XLO_DESCONTOS!desc_tx_descricao + "-" + XLO_REGISTRO!focl_tx_RazaoSocial + "-Doc: " + XLO_REGISTRO!nofi_nr_documento, 1, 120)
                    End If
                End If
            Else
                If XLO_DESCONTOS!desc_tx_tipo = "DA" Then 'Desconto Adiantamento
                    XLT_HISTORICO = Mid("DESCONTO DE ADIANTAMENTO REF. A " + XLO_REGISTRO!focl_tx_RazaoSocial + "-Doc: " + XLO_REGISTRO!nofi_nr_documento, 1, 60)
                    XLT_CONTACREDITO = XLO_DESCONTOS!CodContaForn
                Else
                    XLT_CONTACREDITO = XLO_DESCONTOS!CodContaDescImp
                    If IsNull(XLO_DESCONTOS!desc_tx_tipobase) Then
                        XLT_HISTORICO = Mid(XLO_DESCONTOS!desc_tx_descricao + "-" + XLO_REGISTRO!focl_tx_RazaoSocial + "-Doc: " + XLO_REGISTRO!nofi_nr_documento, 1, 60)
                    Else
                        XLT_HISTORICO = Mid("RETENÇÃO REF. A " + XLO_DESCONTOS!desc_tx_descricao + "-" + XLO_REGISTRO!focl_tx_RazaoSocial + "-Doc: " + XLO_REGISTRO!nofi_nr_documento, 1, 60)
                    End If
                End If
            End If
            XLT_CONTADEBITO = ""
            XLT_PCRDEBITO = ""
        Else 'Contas a Receber
            'Se for receita ou despesa, deve informar o Centro de custo
            If XLO_DESCONTOS!natu_cd_natureza = 3 Or XLO_DESCONTOS!natu_cd_natureza = 4 Then
                XLT_PCRDEBITO = XLO_DESCONTOS!cere_cd_Pcr
                'XLF_VALOR = XLO_DESCONTOS!deen_vl_valor
                XLF_VALOR = ((XLO_DESCONTOS!deen_vl_valor * 100) \ 1) / 100
                XLF_TOTALPORCODDESC = XLF_TOTALPORCODDESC + XLF_VALOR
                
                XLO_DESCONTOS.MoveNext
                If Not XLO_DESCONTOS.EOF Then
                    If XLL_CODDESC <> XLO_DESCONTOS!deen_cd_desconto Then
                        XLO_DESCONTOS.MovePrevious
                        If XLF_TOTALPORCODDESC > XLO_DESCONTOS!TOTALDESC Then
                            XLF_VALOR = XLF_VALOR - 0.01
                        ElseIf XLF_TOTALPORCODDESC < XLO_DESCONTOS!TOTALDESC Then
                            XLF_VALOR = XLF_VALOR + (XLO_DESCONTOS!TOTALDESC - XLF_TOTALPORCODDESC)
                        End If
                        XLF_TOTALPORCODDESC = 0
                    Else
                        XLO_DESCONTOS.MovePrevious
                    End If
                Else
                    XLO_DESCONTOS.MovePrevious
                    If XLF_TOTALPORCODDESC > XLO_DESCONTOS!TOTALDESC Then
                        XLF_VALOR = XLF_VALOR - 0.01
                    Else
                        XLF_VALOR = XLF_VALOR + (XLO_DESCONTOS!TOTALDESC - XLF_TOTALPORCODDESC)
                    End If
                End If
            Else
                XLF_VALOR = 0
                While XLL_CODDESC = XLL_CODDESCPROX And Not XLO_DESCONTOS.EOF
                    XLF_VALOR = XLF_VALOR + XLO_DESCONTOS!deen_vl_valor
                    XLO_DESCONTOS.MoveNext
                    If Not XLO_DESCONTOS.EOF Then
                        XLL_CODDESCPROX = XLO_DESCONTOS!deen_cd_desconto
                        If XLL_CODDESC = XLL_CODDESCPROX Then
                            XLF_VALORDESC = XLF_VALORDESC + XLO_DESCONTOS!deen_vl_valor
                        End If
                    End If
                Wend
                XLO_DESCONTOS.MovePrevious
                
                XLT_PCRDEBITO = ""
            End If
            
            If XGB_PQUALICONT Then 'possui contabilidade, o histórico pode ser maior
                XLT_HISTORICO = Mid("DESCONTO REF. A " + XLO_DESCONTOS!desc_tx_descricao + "-" + XLO_REGISTRO!focl_tx_RazaoSocial + "-Doc: " + XLO_REGISTRO!nofi_nr_documento, 1, 120)
            Else
                XLT_HISTORICO = Mid("DESCONTO REF. A " + XLO_DESCONTOS!desc_tx_descricao + "-" + XLO_REGISTRO!focl_tx_RazaoSocial + "-Doc: " + XLO_REGISTRO!nofi_nr_documento, 1, 60)
            End If
            'XLF_VALOR = XLO_DESCONTOS!deen_vl_valor
            XLT_CONTADEBITO = XLO_DESCONTOS!CodContaDescImp
            XLT_CONTACREDITO = ""
            XLT_PCRCREDITO = ""
        End If
        
        XLT_SQL = "INSERT INTO Lancamentos(lanc_nr_Lote, lanc_cd_Lanc, " & _
                    " lanc_dt_Data, " & _
                    " cere_cd_pcrCreditar, cere_cd_pcrDebitar, " & _
                    " plco_cd_Credito, plco_cd_Debito," & _
                    " lanc_tx_historico, lanc_vl_valor," & _
                    " empr_cd_empresa, lanc_tx_DescCustos, " & _
                    " iden_cd_Projeto, lanc_cd_OrigemFin,lanc_tx_Origem, " & _
                    " lanc_cd_estoque) " & _
                " VALUES (" & XLI_LOTE & ", " & XLI_CODLANC & "," & _
                    "" & FunNuloData(XLD_COMPETENCIA, NomeSgbd) & "," & _
                    "" & FunNuloBanco(XLT_PCRCREDITO) & "," & FunNuloBanco(XLT_PCRDEBITO) & "," & _
                    "" & FunNuloBanco(XLT_CONTACREDITO) & "," & FunNuloBanco(XLT_CONTADEBITO) & "," & _
                    "'" & FunNulo(FunTrataString(XLT_HISTORICO)) & "'," & FunTrataFloat(XLF_VALOR) & "," & _
                    "" & PCodEmpresa & ",'" & FunNulo(FunTrataString(XLO_REGISTRO!nofi_tx_historico)) & "'," & _
                    "" & FunNuloBanco(XLO_REGISTRO!iden_cd_Projeto) & "," & XLO_REGISTRO!nofi_cd_notafiscal & ",'FN', " & _
                    "" & XLT_CODESTOQUE & ")"
        
        Conexao.Execute XLT_SQL
        XLO_DESCONTOS.MoveNext
    Wend
    XLO_DESCONTOS.Close
        
    XLI_CONT = XLO_REGISTRO.RecordCount
    XLF_TOTALDESC = XLF_VALORDESC
    XLF_VALORDESC = (((XLF_VALORDESC / XLI_CONT) * 100) \ 1) / 100
    XLF_TOTALNOTA = 0
    While Not XLO_REGISTRO.EOF
        '********************************NOTA FISCAL*********************************
        XLI_CODLANC = funDefinirCodigoLanc(XLO_REGISTRO!nofi_dt_entrada, XLI_LOTE)
        XLI_CODLANCALT = XLI_CODLANCALT + 1
        XLF_VALOR = 0
        XLT_CONTADEBITOCC = ""
        XLT_CONTACREDITOCC = ""
        
        XLF_VALORBANCO = 0
        XLD_COMPETENCIA = XLO_REGISTRO!nofi_dt_entrada
        
        If XGB_PQUALICONT Then 'possui contabilidade, o histórico pode ser maior
            If Mid(XLO_REGISTRO!nofi_nr_documento, 1, 1) = "A" Then 'O Nº doc é automático e não importa para a contabilidade
                XLT_HISTORICO = Mid(XLO_REGISTRO!tido_tx_descricao + "-" + XLO_REGISTRO!focl_tx_RazaoSocial, 1, 120)
            Else
                XLT_HISTORICO = Mid(XLO_REGISTRO!tido_tx_descricao + "-Doc: " + XLO_REGISTRO!nofi_nr_documento + "-" + XLO_REGISTRO!focl_tx_RazaoSocial, 1, 120)
            End If
        Else
            If Mid(XLO_REGISTRO!nofi_nr_documento, 1, 1) = "A" Then 'O Nº doc é automático e não importa para a contabilidade
                XLT_HISTORICO = Mid(XLO_REGISTRO!tido_tx_descricao + "-" + XLO_REGISTRO!focl_tx_RazaoSocial, 1, 60)
            Else
                XLT_HISTORICO = Mid(XLO_REGISTRO!tido_tx_descricao + "-Doc: " + XLO_REGISTRO!nofi_nr_documento + "-" + XLO_REGISTRO!focl_tx_RazaoSocial, 1, 60)
            End If
        End If
            
        If XLT_TIPO = "S" Then
              'XLF_VALOR = XLF_VALORDESC + XLO_REGISTRO!dist_vl_valor (verificar com NA)
            XLF_VALOR = XLO_REGISTRO!dist_vl_valor + XLO_REGISTRO!dist_vl_GlosaDevolucao
            If XLO_REGISTRO!nofi_vl_valor > 0 Then
                If XLO_REGISTRO!natu_cd_natureza <> 1 And XLO_REGISTRO!natu_cd_natureza <> 2 Then
                    XLT_PCRDEBITO = XLO_REGISTRO!cere_cd_Pcr
                Else
                    XLT_PCRDEBITO = ""
                End If
                XLT_CONTADEBITO = XLO_REGISTRO!plco_cd_conta
                XLT_CONTACREDITO = ""
                XLT_PCRCREDITO = ""
    
                If XLO_REGISTRO!tido_tx_Sigla = "GLOS" Then 'GLOSA - débito de Glosa a Recuperar e crédito de cliente
                    XLT_SQL = "SELECT plco_cd_Conta FROM PlanoContas WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_cd_codreduzido = '" & Trim(XGT_CONTAGLOSA) & "'"
                    SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
                    If Not XLO_CHECK.EOF Then
                        XLT_CONTADEBITO = FunNulo(XLO_CHECK!plco_cd_conta)
                        XLT_PCRDEBITO = ""
                    End If
                    XLO_CHECK.Close
                End If
                XLT_CONTACREDITOCC = FunNulo(XLO_REGISTRO!plco_cd_ContaCusto)
            Else
                If XLO_REGISTRO!natu_cd_natureza <> 1 And XLO_REGISTRO!natu_cd_natureza <> 2 Then
                    XLT_PCRCREDITO = XLO_REGISTRO!cere_cd_Pcr
                Else
                    XLT_PCRCREDITO = ""
                End If
                XLT_CONTACREDITO = XLO_REGISTRO!plco_cd_conta
                XLT_CONTADEBITO = ""
                XLT_PCRDEBITO = ""
                XLT_CONTADEBITOCC = XLO_REGISTRO!plco_cd_ContaCusto
            End If
        Else
            'XLF_VALOR = XLF_VALORDESC + XLO_DESCONTOS!dist_vl_valor
            XLF_VALOR = XLO_REGISTRO!dist_vl_valor
            If XLO_REGISTRO!nofi_vl_valor > 0 Then
                If XLO_REGISTRO!natu_cd_natureza <> 1 And XLO_REGISTRO!natu_cd_natureza <> 2 Then
                    XLT_PCRCREDITO = XLO_REGISTRO!cere_cd_Pcr
                Else
                    XLT_PCRCREDITO = ""
                End If
                XLT_CONTACREDITO = XLO_REGISTRO!plco_cd_conta
                XLT_CONTADEBITO = ""
                XLT_PCRDEBITO = ""
                XLT_CONTADEBITOCC = XLO_REGISTRO!plco_cd_ContaCusto
            Else
                If XLO_REGISTRO!natu_cd_natureza <> 1 And XLO_REGISTRO!natu_cd_natureza <> 2 Then
                    XLT_PCRDEBITO = XLO_REGISTRO!cere_cd_Pcr
                Else
                    XLT_PCRDEBITO = ""
                End If
                XLT_CONTADEBITO = XLO_REGISTRO!plco_cd_conta
                XLT_CONTACREDITO = ""
                XLT_PCRCREDITO = ""
                XLT_CONTACREDITOCC = XLO_REGISTRO!plco_cd_ContaCusto
            End If
        End If
        
        XLT_SQL = "INSERT INTO Lancamentos(lanc_nr_Lote, lanc_cd_Lanc, " & _
                    " lanc_dt_Data, " & _
                    " cere_cd_pcrCreditar, cere_cd_pcrDebitar, " & _
                    " plco_cd_Credito, plco_cd_Debito," & _
                    " lanc_tx_historico, lanc_vl_valor," & _
                    " empr_cd_empresa, lanc_tx_DescCustos, " & _
                    " iden_cd_Projeto, lanc_cd_OrigemFin, lanc_tx_Origem) " & _
                " VALUES (" & XLI_LOTE & ", " & XLI_CODLANC & "," & _
                    "" & FunNuloData(XLD_COMPETENCIA, NomeSgbd) & "," & _
                    "" & FunNuloBanco(XLT_PCRCREDITO) & "," & FunNuloBanco(XLT_PCRDEBITO) & "," & _
                    "" & FunNuloBanco(XLT_CONTACREDITO) & "," & FunNuloBanco(XLT_CONTADEBITO) & "," & _
                    "'" & FunNulo(FunTrataString(XLT_HISTORICO)) & "'," & FunTrataFloat(XLF_VALOR) & "," & _
                    "" & PCodEmpresa & ",'" & FunNulo(FunTrataString(XLO_REGISTRO!nofi_tx_historico)) & "'," & _
                    "" & FunNuloBanco(XLO_REGISTRO!iden_cd_Projeto) & "," & XLO_REGISTRO!nofi_cd_notafiscal & ",'FN')"

        Conexao.Execute XLT_SQL
        
        XLF_VALORBANCO = XLF_VALORBANCO + XLF_VALOR - XLF_VALORDESC
        XLF_TOTALNOTA = XLF_TOTALNOTA + XLF_VALORBANCO
        If XLO_REGISTRO.Bookmark = XLI_CONT Then
            If XLO_REGISTRO!nofi_vl_valor < (XLF_TOTALNOTA + XLF_TOTALDESC) Then
                XLF_VALORBANCO = XLF_VALORBANCO - (XLF_TOTALNOTA + XLF_TOTALDESC - XLO_REGISTRO!nofi_vl_valor)
            ElseIf XLO_REGISTRO!nofi_vl_valor > (XLF_TOTALNOTA + XLF_TOTALDESC) Then
                XLF_VALORBANCO = XLF_VALORBANCO + (XLO_REGISTRO!nofi_vl_valor - (XLF_TOTALNOTA + XLF_TOTALDESC))
            End If
        End If
        XLF_VALOR = 0
            
        'XLO_REGISTRO.Close
            
        '*************************FORNECEDOR/CLIENTE****************************
        If XLI_CONT = 1 And XLF_VALORDESC = "0" Then
            'ATUALIZAR TABELA COM A CONTA FORNECEDOR/CLIENTE
            'If XLT_INSERIR = "I" Then
                If XLT_CONTACREDITOCC <> "" Then 'Crédito
                    XLT_SQL = "UPDATE Lancamentos SET " & _
                                " plco_cd_Credito='" & FunNulo(XLT_CONTACREDITOCC) & "'," & _
                                " lanc_vl_valor=" & FunTrataFloat(XLF_VALORBANCO) & "" & _
                            " WHERE lanc_dt_data = " & FunNuloData(XLO_REGISTRO!nofi_dt_entrada, NomeSgbd) & " AND " & _
                                " lanc_nr_Lote = " & XLI_LOTE & " AND " & _
                                " lanc_cd_Lanc = " & XLI_CODLANC & " AND" & _
                                " empr_cd_empresa = " & PCodEmpresa
                    Conexao.Execute XLT_SQL
                Else 'Débito
                    XLT_SQL = "UPDATE Lancamentos SET " & _
                                " plco_cd_Debito='" & FunNulo(XLT_CONTADEBITOCC) & "'," & _
                                " lanc_vl_valor=" & FunTrataFloat(XLF_VALORBANCO) & "" & _
                            " WHERE lanc_dt_data = " & FunNuloData(XLO_REGISTRO!nofi_dt_entrada, NomeSgbd) & " AND " & _
                                " lanc_nr_Lote = " & XLI_LOTE & " AND " & _
                                " lanc_cd_Lanc = " & XLI_CODLANC & " AND " & _
                                " empr_cd_empresa = " & PCodEmpresa
                    Conexao.Execute XLT_SQL
                End If
'            Else
'                If XLT_CONTACREDITOCC <> "" Then 'Crédito
'                    XLT_SQL = "UPDATE Lancamentos SET " & _
'                                " plco_cd_Credito='" & FunNulo(XLT_CONTACREDITOCC) & "'," & _
'                                " lanc_vl_valor=" & FunTrataFloat(XLF_VALORBANCO) & "" & _
'                            "WHERE lanc_cd_OrigemFin = " & XLO_REGISTRO!nofi_cd_notafiscal & " AND " & _
'                                " lanc_cd_Lanc = " & XLI_CODLANCALT & "AND" & _
'                                " empr_cd_empresa = " & PCodEmpresa
'                    Conexao.Execute XLT_SQL
'                Else 'Débito
'                    XLT_SQL = "UPDATE Lancamentos SET " & _
'                                " plco_cd_Debito='" & FunNulo(XLT_CONTADEBITOCC) & "'," & _
'                                " lanc_vl_valor=" & FunTrataFloat(XLF_VALORBANCO) & "" & _
'                            "WHERE lanc_cd_OrigemFin = " & XLO_REGISTRO!nofi_cd_notafiscal & " AND " & _
'                                " lanc_cd_Lanc = " & XLI_CODLANCALT & "AND" & _
'                                " empr_cd_empresa = " & PCodEmpresa
'                    Conexao.Execute XLT_SQL
'                End If
'            End If
            XLT_CONTACREDITOCC = ""
            XLT_CONTADEBITOCC = ""
        Else
            XLI_CODLANC = funDefinirCodigoLanc(XLO_REGISTRO!nofi_dt_entrada, XLI_LOTE)
            XLI_CODLANCALT = XLI_CODLANCALT + 1
            'GRAVA REGISTRO COM A CONTA FORNECEDOR/CLIENTE
            'If XLT_CONTACREDITOCC <> "" Then 'Crédito
            'If XLT_INSERIR = "I" Then
                XLT_SQL = "INSERT INTO Lancamentos(lanc_nr_Lote, lanc_cd_Lanc, " & _
                        " lanc_dt_Data, " & _
                        " plco_cd_Credito, plco_cd_Debito," & _
                        " lanc_tx_historico, lanc_vl_valor," & _
                        " empr_cd_empresa, lanc_tx_DescCustos, " & _
                        " iden_cd_Projeto, lanc_cd_OrigemFin, lanc_tx_Origem) " & _
                    " VALUES (" & XLI_LOTE & ", " & XLI_CODLANC & "," & _
                        "" & FunNuloData(XLD_COMPETENCIA, NomeSgbd) & "," & _
                        "" & FunNuloBanco(XLT_CONTACREDITOCC) & "," & FunNuloBanco(XLT_CONTADEBITOCC) & "," & _
                        "'" & FunNulo(FunTrataString(XLT_HISTORICO)) & "'," & FunTrataFloat(XLF_VALORBANCO) & "," & _
                        "" & PCodEmpresa & ",'" & FunNulo(FunTrataString(XLO_REGISTRO!nofi_tx_historico)) & "'," & _
                        "" & FunNuloBanco(XLO_REGISTRO!iden_cd_Projeto) & "," & XLO_REGISTRO!nofi_cd_notafiscal & ", 'FN')"
'            Else
'                XLT_SQL = "UPDATE Lancamentos SET " & _
'                        " lanc_dt_data = " & FunNuloData(XLO_REGISTRO!nofi_dt_entrada, NomeSgbd) & "," & _
'                        " cere_cd_pcrCreditar= " & FunNuloBanco(XLT_PCRCREDITO) & "," & _
'                        " cere_cd_pcrDebitar= " & FunNuloBanco(XLT_PCRDEBITO) & "," & _
'                        " plco_cd_Debito=" & FunNuloBanco(XLT_CONTADEBITOCC) & "," & _
'                        " plco_cd_Credito=" & FunNuloBanco(XLT_CONTACREDITOCC) & "," & _
'                        " lanc_vl_valor=" & FunTrataFloat(XLF_VALORBANCO) & "" & _
'                    "WHERE lanc_cd_OrigemFin = " & XLO_REGISTRO!nofi_cd_notafiscal & " AND " & _
'                        " lanc_cd_Lanc = " & XLI_CODLANCALT & "AND" & _
'                        " empr_cd_empresa = " & PCodEmpresa
'            End If
            Conexao.Execute XLT_SQL
        End If
        XLO_REGISTRO.MoveNext
    Wend
End Sub


Function funVerificaStatus(Status As Integer) As String
    If Status = 0 Then 'Previsto
        funVerificaStatus = "P"
    ElseIf Status = 1 Then 'Compromissado
        funVerificaStatus = "C"
    ElseIf Status = 2 Then 'Realizado
        funVerificaStatus = "R"
    End If
End Function



'Global xLocalDescricao As String   'Variavel que definirá o label de Localizar
'Global xLocalCampo As String       'Variável que definirá o campo que será mostrado na lista do combo de Localizar

Function NuloBanco(Texto As Variant) As String
'********* NÃO ESTÁ SENDO UTILIZADA **********
'    If IsNull(Texto) Or Texto = Empty Then
'        NuloBanco = "Null"
'    Else
'        NuloBanco = "'" + Texto + "'"
'    End If
End Function

Function NuloBancoVal(Texto As Variant) As String
'********* NÃO ESTÁ SENDO UTILIZADA **********
'    If IsNull(Texto) Or Texto = Empty Then
'        NuloBancoVal = "Null"
'    Else
'        NuloBancoVal = Str(Texto)
'    End If
End Function
