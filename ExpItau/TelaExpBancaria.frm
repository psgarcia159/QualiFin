VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form TelaExpBancaria 
   Caption         =   "Exportação Bancária - ITAÚ"
   ClientHeight    =   9075
   ClientLeft      =   75
   ClientTop       =   1470
   ClientWidth     =   16800
   Icon            =   "TelaExpBancaria.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9075
   ScaleWidth      =   16800
   WindowState     =   2  'Maximized
   Begin TrueDBGrid70.TDBGrid TDBGrid1Antigo 
      Height          =   3090
      Left            =   30
      TabIndex        =   18
      Top             =   1575
      Visible         =   0   'False
      Width           =   8835
      _ExtentX        =   15584
      _ExtentY        =   5450
      _LayoutType     =   4
      _RowHeight      =   42
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Venc."
      Columns(0).DataField=   ""
      Columns(0).NumberFormat=   "dd/MM/yyyy"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   68
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Exp."
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Proc. Pagto."
      Columns(2).FooterText=   "T"
      Columns(2).DataField=   "Parcela"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Fornecedor"
      Columns(3).FooterText=   "T"
      Columns(3).DataField=   "focl_tx_RazaoSocial"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Valor"
      Columns(4).FooterText=   "N"
      Columns(4).DataField=   "dupl_vl_Valor"
      Columns(4).NumberFormat=   "Standard"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Desc./Acrésc."
      Columns(5).FooterText=   "N"
      Columns(5).DataField=   "DA"
      Columns(5).NumberFormat=   "Standard"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   1
      Columns(6)._MaxComboItems=   17
      Columns(6).ValueItems(0)._DefaultItem=   0
      Columns(6).ValueItems(0).Value=   "01 - CRÉDITO EM CONTA CORRENTE NO ITAÚ"
      Columns(6).ValueItems(0).Value.vt=   8
      Columns(6).ValueItems(0).DisplayValue=   "01 - CRÉDITO EM CONTA CORRENTE NO ITAÚ"
      Columns(6).ValueItems(0).DisplayValue.vt=   8
      Columns(6).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(1)._DefaultItem=   0
      Columns(6).ValueItems(1).Value=   "45 - PIX"
      Columns(6).ValueItems(1).Value.vt=   8
      Columns(6).ValueItems(1).DisplayValue=   "45 - PIX"
      Columns(6).ValueItems(1).DisplayValue.vt=   8
      Columns(6).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(2)._DefaultItem=   0
      Columns(6).ValueItems(2).Value=   "02 - CHEQUE PAGAMENTO/ADMINISTRATIVO"
      Columns(6).ValueItems(2).Value.vt=   8
      Columns(6).ValueItems(2).DisplayValue=   "02 - CHEQUE PAGAMENTO/ADMINISTRATIVO"
      Columns(6).ValueItems(2).DisplayValue.vt=   8
      Columns(6).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(3)._DefaultItem=   0
      Columns(6).ValueItems(3).Value=   "03 - DOC ""C"" - OUTRO TITULAR"
      Columns(6).ValueItems(3).Value.vt=   8
      Columns(6).ValueItems(3).DisplayValue=   "03 - DOC C"
      Columns(6).ValueItems(3).DisplayValue.vt=   8
      Columns(6).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(4)._DefaultItem=   0
      Columns(6).ValueItems(4).Value=   "05 - CRÉDITO EM CONTA POUPANÇA NO ITAÚ"
      Columns(6).ValueItems(4).Value.vt=   8
      Columns(6).ValueItems(4).DisplayValue=   "05 - CRÉDITO EM CONTA POUPANÇA NO ITAÚ"
      Columns(6).ValueItems(4).DisplayValue.vt=   8
      Columns(6).ValueItems(4)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(5)._DefaultItem=   0
      Columns(6).ValueItems(5).Value=   "06 - CRÉDITO EM CONTA CORRENTE DE MESMA TITULARIDADE"
      Columns(6).ValueItems(5).Value.vt=   8
      Columns(6).ValueItems(5).DisplayValue=   "06 - CRÉDITO EM CONTA POUPANÇA DE MESMA TITULARIDADE"
      Columns(6).ValueItems(5).DisplayValue.vt=   8
      Columns(6).ValueItems(5)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(6)._DefaultItem=   0
      Columns(6).ValueItems(6).Value=   "07 - DOC ""D"" - MESMO TITULAR"
      Columns(6).ValueItems(6).Value.vt=   8
      Columns(6).ValueItems(6).DisplayValue=   "07 - DOC ""D"""
      Columns(6).ValueItems(6).DisplayValue.vt=   8
      Columns(6).ValueItems(6)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(7)._DefaultItem=   0
      Columns(6).ValueItems(7).Value=   "10 - ORDEM DE PAGAMENTO A DISPOSIÇÃO"
      Columns(6).ValueItems(7).Value.vt=   8
      Columns(6).ValueItems(7).DisplayValue=   "10 - ORDEM DE PAGAMENTO A DISPOSIÇÃO"
      Columns(6).ValueItems(7).DisplayValue.vt=   8
      Columns(6).ValueItems(7)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(8)._DefaultItem=   0
      Columns(6).ValueItems(8).Value=   "13 - PAGTO DE CONCESSIONÁRIAS"
      Columns(6).ValueItems(8).Value.vt=   8
      Columns(6).ValueItems(8).DisplayValue=   "13 - PAGAMENTO DE CONCESSIONÁRIAS"
      Columns(6).ValueItems(8).DisplayValue.vt=   8
      Columns(6).ValueItems(8)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(9)._DefaultItem=   0
      Columns(6).ValueItems(9).Value=   "16 - DARF NORMAL"
      Columns(6).ValueItems(9).Value.vt=   8
      Columns(6).ValueItems(9).DisplayValue=   "16 - DARF NORMAL"
      Columns(6).ValueItems(9).DisplayValue.vt=   8
      Columns(6).ValueItems(9)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(10)._DefaultItem=   0
      Columns(6).ValueItems(10).Value=   "17 - GPS - GUIA DA PREVIDÊNCIA SOCIAL"
      Columns(6).ValueItems(10).Value.vt=   8
      Columns(6).ValueItems(10).DisplayValue=   "17 - GPS - GUIA DA PREVIDÊNCIA SOCIAL"
      Columns(6).ValueItems(10).DisplayValue.vt=   8
      Columns(6).ValueItems(10)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(11)._DefaultItem=   0
      Columns(6).ValueItems(11).Value=   "18 - DARF SIMPLES"
      Columns(6).ValueItems(11).Value.vt=   8
      Columns(6).ValueItems(11).DisplayValue=   "18 - DARF SIMPLES"
      Columns(6).ValueItems(11).DisplayValue.vt=   8
      Columns(6).ValueItems(11)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(12)._DefaultItem=   0
      Columns(6).ValueItems(12).Value=   "19 - IPTU/ISS/OUTROS TRIBUTOS MUNICIPAIS"
      Columns(6).ValueItems(12).Value.vt=   8
      Columns(6).ValueItems(12).DisplayValue=   "19 - IPTU/ISS/OUTROS TRIBUTOS MUNICIPAIS"
      Columns(6).ValueItems(12).DisplayValue.vt=   8
      Columns(6).ValueItems(12)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(13)._DefaultItem=   0
      Columns(6).ValueItems(13).Value=   "21 - DARJ"
      Columns(6).ValueItems(13).Value.vt=   8
      Columns(6).ValueItems(13).DisplayValue=   "21 - DARJ"
      Columns(6).ValueItems(13).DisplayValue.vt=   8
      Columns(6).ValueItems(13)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(14)._DefaultItem=   0
      Columns(6).ValueItems(14).Value=   "22 - GARE - SP ICMS"
      Columns(6).ValueItems(14).Value.vt=   8
      Columns(6).ValueItems(14).DisplayValue=   "22 - GARE - SP ICMS"
      Columns(6).ValueItems(14).DisplayValue.vt=   8
      Columns(6).ValueItems(14)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(15)._DefaultItem=   0
      Columns(6).ValueItems(15).Value=   "25 - IPVA"
      Columns(6).ValueItems(15).Value.vt=   8
      Columns(6).ValueItems(15).DisplayValue=   "25 - IPVA"
      Columns(6).ValueItems(15).DisplayValue.vt=   8
      Columns(6).ValueItems(15)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(16)._DefaultItem=   0
      Columns(6).ValueItems(16).Value=   "30 - PAGTO DE TÍTULOS EM COBRANÇA NO ITAÚ"
      Columns(6).ValueItems(16).Value.vt=   8
      Columns(6).ValueItems(16).DisplayValue=   "30 - PAGTO DE TÍTULOS EM COBRANÇA NO ITAÚ"
      Columns(6).ValueItems(16).DisplayValue.vt=   8
      Columns(6).ValueItems(16)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(17)._DefaultItem=   0
      Columns(6).ValueItems(17).Value=   "31 - PAGTO DE TÍTULOS EM COBRANÇA EM OUTROS BANCOS"
      Columns(6).ValueItems(17).Value.vt=   8
      Columns(6).ValueItems(17).DisplayValue=   "31 - PAGTO DE TÍTULOS EM COBRANÇA EM OUTROS "
      Columns(6).ValueItems(17).DisplayValue.vt=   8
      Columns(6).ValueItems(17)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(18)._DefaultItem=   0
      Columns(6).ValueItems(18).Value=   "35 - FGTS - GFIP"
      Columns(6).ValueItems(18).Value.vt=   8
      Columns(6).ValueItems(18).DisplayValue=   "35 - FGTS - GFIP"
      Columns(6).ValueItems(18).DisplayValue.vt=   8
      Columns(6).ValueItems(18)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(19)._DefaultItem=   0
      Columns(6).ValueItems(19).Value=   "41 - TED ""C"" - OUTRO TITULAR"
      Columns(6).ValueItems(19).Value.vt=   8
      Columns(6).ValueItems(19).DisplayValue=   "41 - TED ""C"" - OUTRO TITULAR"
      Columns(6).ValueItems(19).DisplayValue.vt=   8
      Columns(6).ValueItems(19)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(20)._DefaultItem=   0
      Columns(6).ValueItems(20).Value=   "43 - TED ""D"" - MESMO TITULAR"
      Columns(6).ValueItems(20).Value.vt=   8
      Columns(6).ValueItems(20).DisplayValue=   "43 - TED ""D"" - MESMO TITULAR"
      Columns(6).ValueItems(20).DisplayValue.vt=   8
      Columns(6).ValueItems(20)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(21)._DefaultItem=   0
      Columns(6).ValueItems(21).Value=   "91 - GNRE E TRIBUTOS COM CÓDIGO DE BARRAS"
      Columns(6).ValueItems(21).Value.vt=   8
      Columns(6).ValueItems(21).DisplayValue=   "91 - GNRE E TRIBUTOS COM CÓDIGO DE BARRAS"
      Columns(6).ValueItems(21).DisplayValue.vt=   8
      Columns(6).ValueItems(21)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems.Count=   22
      Columns(6).Caption=   "Forma Pagto."
      Columns(6).FooterText=   "T"
      Columns(6).DataField=   "FORMAPAGTO"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   1
      Columns(7)._MaxComboItems=   14
      Columns(7).ValueItems(0)._DefaultItem=   0
      Columns(7).ValueItems(0).Value=   "01 - CRÉDITO EM CONTA"
      Columns(7).ValueItems(0).Value.vt=   8
      Columns(7).ValueItems(0).DisplayValue=   "01 - CRÉDITO EM CONTA"
      Columns(7).ValueItems(0).DisplayValue.vt=   8
      Columns(7).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(1)._DefaultItem=   0
      Columns(7).ValueItems(1).Value=   "02 - PAGAMENTO DE ALUGUEL/CONDOMÍNIO"
      Columns(7).ValueItems(1).Value.vt=   8
      Columns(7).ValueItems(1).DisplayValue=   "02 - PAGAMENTO DE ALUGUEL/CONDOMÍNIO"
      Columns(7).ValueItems(1).DisplayValue.vt=   8
      Columns(7).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(2)._DefaultItem=   0
      Columns(7).ValueItems(2).Value=   "03 - PAGAMENTO DE DUPLICATAS/TÍTULOS"
      Columns(7).ValueItems(2).Value.vt=   8
      Columns(7).ValueItems(2).DisplayValue=   "03 - PAGAMENTO DE DUPLICATAS/TÍTULOS"
      Columns(7).ValueItems(2).DisplayValue.vt=   8
      Columns(7).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(3)._DefaultItem=   0
      Columns(7).ValueItems(3).Value=   "04 - PAGAMENTO DE DIVIDENDOS"
      Columns(7).ValueItems(3).Value.vt=   8
      Columns(7).ValueItems(3).DisplayValue=   "04 - PAGAMENTO DE DIVIDENDOS"
      Columns(7).ValueItems(3).DisplayValue.vt=   8
      Columns(7).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(4)._DefaultItem=   0
      Columns(7).ValueItems(4).Value=   "05 - PAGAMENTO DE MENSALIDADE ESCOLAR"
      Columns(7).ValueItems(4).Value.vt=   8
      Columns(7).ValueItems(4).DisplayValue=   "05 - PAGAMENTO DE MENSALIDADE ESCOLAR"
      Columns(7).ValueItems(4).DisplayValue.vt=   8
      Columns(7).ValueItems(4)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(5)._DefaultItem=   0
      Columns(7).ValueItems(5).Value=   "06 - PAGAMENTO DE SALÁRIOS"
      Columns(7).ValueItems(5).Value.vt=   8
      Columns(7).ValueItems(5).DisplayValue=   "06 - PAGAMENTO DE SALÁRIOS"
      Columns(7).ValueItems(5).DisplayValue.vt=   8
      Columns(7).ValueItems(5)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(6)._DefaultItem=   0
      Columns(7).ValueItems(6).Value=   "07 - PAGAMENTO DE FORNECEDORES/HONORÁRIOS"
      Columns(7).ValueItems(6).Value.vt=   8
      Columns(7).ValueItems(6).DisplayValue=   "07 - PAGAMENTO DE FORNECEDORES/HONORÁRIOS"
      Columns(7).ValueItems(6).DisplayValue.vt=   8
      Columns(7).ValueItems(6)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(7)._DefaultItem=   0
      Columns(7).ValueItems(7).Value=   "08 - OPERAÇÕES DE CAMBIO/FUNDOS"
      Columns(7).ValueItems(7).Value.vt=   8
      Columns(7).ValueItems(7).DisplayValue=   "08 - OPERAÇÕES DE CAMBIO/FUNDOS"
      Columns(7).ValueItems(7).DisplayValue.vt=   8
      Columns(7).ValueItems(7)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(8)._DefaultItem=   0
      Columns(7).ValueItems(8).Value=   "09 - REPASSE DE ARRECADAÇÃO/PAGAMENTO DE TRIBUTOS"
      Columns(7).ValueItems(8).Value.vt=   8
      Columns(7).ValueItems(8).DisplayValue=   "09 - REPASSE DE ARRECADAÇÃO/PAGAMENTO DE TRIBUTOS"
      Columns(7).ValueItems(8).DisplayValue.vt=   8
      Columns(7).ValueItems(8)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(9)._DefaultItem=   0
      Columns(7).ValueItems(9).Value=   "10 - TRANSFERÊNCIA INTERNACIONAL DE REAIS"
      Columns(7).ValueItems(9).Value.vt=   8
      Columns(7).ValueItems(9).DisplayValue=   "10 - TRANSFERÊNCIA INTERNACIONAL DE REAIS"
      Columns(7).ValueItems(9).DisplayValue.vt=   8
      Columns(7).ValueItems(9)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(10)._DefaultItem=   0
      Columns(7).ValueItems(10).Value=   "11 - DOC PARA POUPANÇA"
      Columns(7).ValueItems(10).Value.vt=   8
      Columns(7).ValueItems(10).DisplayValue=   "11 - DOC PARA POUPANÇA"
      Columns(7).ValueItems(10).DisplayValue.vt=   8
      Columns(7).ValueItems(10)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(11)._DefaultItem=   0
      Columns(7).ValueItems(11).Value=   "12 - DOC PARA DEPÓSITO JUDICIAL"
      Columns(7).ValueItems(11).Value.vt=   8
      Columns(7).ValueItems(11).DisplayValue=   "12 - DOC PARA DEPÓSITO JUDICIAL"
      Columns(7).ValueItems(11).DisplayValue.vt=   8
      Columns(7).ValueItems(11)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(12)._DefaultItem=   0
      Columns(7).ValueItems(12).Value=   "13 - PENSÃO ALIMENTÍCA"
      Columns(7).ValueItems(12).Value.vt=   8
      Columns(7).ValueItems(12).DisplayValue=   "13 - PENSÃO ALIMENTÍCA"
      Columns(7).ValueItems(12).DisplayValue.vt=   8
      Columns(7).ValueItems(12)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(13)._DefaultItem=   0
      Columns(7).ValueItems(13).Value=   "99 - OUTROS"
      Columns(7).ValueItems(13).Value.vt=   8
      Columns(7).ValueItems(13).DisplayValue=   "99 - OUTROS"
      Columns(7).ValueItems(13).DisplayValue.vt=   8
      Columns(7).ValueItems(13)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems.Count=   14
      Columns(7).Caption=   "Finalidade DOC"
      Columns(7).DataField=   "FinalidadeDOC"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   1
      Columns(8)._MaxComboItems=   6
      Columns(8).ValueItems(0)._DefaultItem=   0
      Columns(8).ValueItems(0).Value=   "00004 - PAGAMENTO DE SALÁRIOS"
      Columns(8).ValueItems(0).Value.vt=   8
      Columns(8).ValueItems(0).DisplayValue=   "00004 - PAGAMENTO DE SALÁRIOS"
      Columns(8).ValueItems(0).DisplayValue.vt=   8
      Columns(8).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems(1)._DefaultItem=   0
      Columns(8).ValueItems(1).Value=   "00005 - PAGAMENTO DE FORNECEDORES"
      Columns(8).ValueItems(1).Value.vt=   8
      Columns(8).ValueItems(1).DisplayValue=   "00005 - PAGAMENTO DE FORNECEDORES"
      Columns(8).ValueItems(1).DisplayValue.vt=   8
      Columns(8).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems(2)._DefaultItem=   0
      Columns(8).ValueItems(2).Value=   "00010 - CRÉDITO EM CONTA"
      Columns(8).ValueItems(2).Value.vt=   8
      Columns(8).ValueItems(2).DisplayValue=   "00010 - CRÉDITO EM CONTA"
      Columns(8).ValueItems(2).DisplayValue.vt=   8
      Columns(8).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems(3)._DefaultItem=   0
      Columns(8).ValueItems(3).Value=   "00100 - DEPÓSITO JUDICIAL"
      Columns(8).ValueItems(3).Value.vt=   8
      Columns(8).ValueItems(3).DisplayValue=   "00100 - DEPÓSITO JUDICIAL"
      Columns(8).ValueItems(3).DisplayValue.vt=   8
      Columns(8).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems(4)._DefaultItem=   0
      Columns(8).ValueItems(4).Value=   "00101 - PENSÃO ALIMENTÍCIA"
      Columns(8).ValueItems(4).Value.vt=   8
      Columns(8).ValueItems(4).DisplayValue=   "00101 - PENSÃO ALIMENTÍCIA"
      Columns(8).ValueItems(4).DisplayValue.vt=   8
      Columns(8).ValueItems(4)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems(5)._DefaultItem=   0
      Columns(8).ValueItems(5).Value=   "99999 - OUTROS"
      Columns(8).ValueItems(5).Value.vt=   8
      Columns(8).ValueItems(5).DisplayValue=   "99999 - OUTROS"
      Columns(8).ValueItems(5).DisplayValue.vt=   8
      Columns(8).ValueItems(5)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems.Count=   6
      Columns(8).Caption=   "Finalidade TED"
      Columns(8).DataField=   "FinalidadeTED"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   1
      Columns(9)._MaxComboItems=   5
      Columns(9).ValueItems(0)._DefaultItem=   0
      Columns(9).ValueItems(0).Value=   "0 - NÃO EMITE AVISO"
      Columns(9).ValueItems(0).Value.vt=   8
      Columns(9).ValueItems(0).DisplayValue=   "0 - TESTE1"
      Columns(9).ValueItems(0).DisplayValue.vt=   8
      Columns(9).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(9).ValueItems(1)._DefaultItem=   0
      Columns(9).ValueItems(1).Value=   "3 - EMITE AVISO AO FAVORECIDO NO AGENDAMENTO"
      Columns(9).ValueItems(1).Value.vt=   8
      Columns(9).ValueItems(1).DisplayValue=   "1 - TESTE2"
      Columns(9).ValueItems(1).DisplayValue.vt=   8
      Columns(9).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(9).ValueItems(2)._DefaultItem=   0
      Columns(9).ValueItems(2).Value=   "5 - EMITE AVISO AO FAVORECIDO APÓS PAGAMENTO"
      Columns(9).ValueItems(2).Value.vt=   8
      Columns(9).ValueItems(2).DisplayValue=   "5 - EMITE AVISO AO FAVORECIDO APÓS PAGAMENTO"
      Columns(9).ValueItems(2).DisplayValue.vt=   8
      Columns(9).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(9).ValueItems(3)._DefaultItem=   0
      Columns(9).ValueItems(3).Value=   "9 - EMITE AVISO AO FAVORECIDO NO AGEND. E PAGTO"
      Columns(9).ValueItems(3).Value.vt=   8
      Columns(9).ValueItems(3).DisplayValue=   "9 - EMITE AVISO AO FAVORECIDO NO AGENDAMENTO E PAGAMENTO"
      Columns(9).ValueItems(3).DisplayValue.vt=   8
      Columns(9).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
      Columns(9).ValueItems.Count=   4
      Columns(9).Caption=   "Aviso"
      Columns(9).FooterText=   "T"
      Columns(9).DataField=   "AVISO"
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "Nº Bloqueto"
      Columns(10).DataField=   ""
      Columns(10).DataWidth=   48
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "Marca"
      Columns(11).DataField=   ""
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "Código"
      Columns(12).DataField=   ""
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "Banco"
      Columns(13).DataField=   ""
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(14)._VlistStyle=   0
      Columns(14)._MaxComboItems=   5
      Columns(14).Caption=   "Agência"
      Columns(14).DataField=   ""
      Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(15)._VlistStyle=   0
      Columns(15)._MaxComboItems=   5
      Columns(15).Caption=   "Conta"
      Columns(15).DataField=   ""
      Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(16)._VlistStyle=   0
      Columns(16)._MaxComboItems=   5
      Columns(16).Caption=   "DAC"
      Columns(16).DataField=   ""
      Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(17)._VlistStyle=   0
      Columns(17)._MaxComboItems=   5
      Columns(17).Caption=   "TipoForn"
      Columns(17).DataField=   ""
      Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(18)._VlistStyle=   0
      Columns(18)._MaxComboItems=   5
      Columns(18).Caption=   "CGC_CPF"
      Columns(18).DataField=   ""
      Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(19)._VlistStyle=   0
      Columns(19)._MaxComboItems=   5
      Columns(19).Caption=   "CodForn"
      Columns(19).DataField=   ""
      Columns(19)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(20)._VlistStyle=   0
      Columns(20)._MaxComboItems=   5
      Columns(20).Caption=   "Histórico"
      Columns(20).DataField=   ""
      Columns(20)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(21)._VlistStyle=   0
      Columns(21)._MaxComboItems=   5
      Columns(21).Caption=   "Cod GPS/Receita"
      Columns(21).DataField=   ""
      Columns(21).DataWidth=   4
      Columns(21)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(22)._VlistStyle=   0
      Columns(22)._MaxComboItems=   5
      Columns(22).Caption=   "Vlr INSS"
      Columns(22).DataField=   ""
      Columns(22).DataWidth=   14
      Columns(22)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(23)._VlistStyle=   0
      Columns(23)._MaxComboItems=   5
      Columns(23).Caption=   "Vlr Outras Entidades"
      Columns(23).DataField=   ""
      Columns(23).DataWidth=   14
      Columns(23)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(24)._VlistStyle=   0
      Columns(24)._MaxComboItems=   5
      Columns(24).Caption=   "Vlr Receita Acumulada (DAS)"
      Columns(24).DataField=   ""
      Columns(24).DataWidth=   14
      Columns(24)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(25)._VlistStyle=   0
      Columns(25)._MaxComboItems=   5
      Columns(25).Caption=   "Vlr Perc Acum (DAS)"
      Columns(25).DataField=   ""
      Columns(25).DataWidth=   14
      Columns(25)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(26)._VlistStyle=   0
      Columns(26)._MaxComboItems=   5
      Columns(26).Caption=   "Vlr Multa"
      Columns(26).DataField=   ""
      Columns(26).DataWidth=   14
      Columns(26)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(27)._VlistStyle=   0
      Columns(27)._MaxComboItems=   5
      Columns(27).Caption=   "Ident. FGTS"
      Columns(27).DataField=   ""
      Columns(27).DataWidth=   16
      Columns(27)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   28
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   4
      Splits(0).RecordSelectorWidth=   503
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=28"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1667"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1588"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=529"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=847"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=767"
      Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=529"
      Splits(0)._ColumnProps(13)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(14)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(15)=   "Column(2).Width=1323"
      Splits(0)._ColumnProps(16)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(17)=   "Column(2)._WidthInPix=1244"
      Splits(0)._ColumnProps(18)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._ColStyle=8721"
      Splits(0)._ColumnProps(20)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(21)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(22)=   "Column(3).Width=2646"
      Splits(0)._ColumnProps(23)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(24)=   "Column(3)._WidthInPix=2566"
      Splits(0)._ColumnProps(25)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(26)=   "Column(3)._ColStyle=8720"
      Splits(0)._ColumnProps(27)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(28)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(29)=   "Column(4).Width=2037"
      Splits(0)._ColumnProps(30)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(31)=   "Column(4)._WidthInPix=1958"
      Splits(0)._ColumnProps(32)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(33)=   "Column(4)._ColStyle=8978"
      Splits(0)._ColumnProps(34)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(35)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(36)=   "Column(4)._MinWidth=-1"
      Splits(0)._ColumnProps(37)=   "Column(5).Width=1323"
      Splits(0)._ColumnProps(38)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(39)=   "Column(5)._WidthInPix=1244"
      Splits(0)._ColumnProps(40)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(41)=   "Column(5)._ColStyle=8978"
      Splits(0)._ColumnProps(42)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(43)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(44)=   "Column(6).Width=3704"
      Splits(0)._ColumnProps(45)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(46)=   "Column(6)._WidthInPix=3625"
      Splits(0)._ColumnProps(47)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(48)=   "Column(6)._ColStyle=528"
      Splits(0)._ColumnProps(49)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(50)=   "Column(6).Button=1"
      Splits(0)._ColumnProps(51)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(52)=   "Column(7).Width=2725"
      Splits(0)._ColumnProps(53)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(54)=   "Column(7)._WidthInPix=2646"
      Splits(0)._ColumnProps(55)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(56)=   "Column(7)._ColStyle=20"
      Splits(0)._ColumnProps(57)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(58)=   "Column(7).Button=1"
      Splits(0)._ColumnProps(59)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(60)=   "Column(8).Width=2725"
      Splits(0)._ColumnProps(61)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(62)=   "Column(8)._WidthInPix=2646"
      Splits(0)._ColumnProps(63)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(64)=   "Column(8)._ColStyle=20"
      Splits(0)._ColumnProps(65)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(66)=   "Column(8).Button=1"
      Splits(0)._ColumnProps(67)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(68)=   "Column(9).Width=3228"
      Splits(0)._ColumnProps(69)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(70)=   "Column(9)._WidthInPix=3149"
      Splits(0)._ColumnProps(71)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(72)=   "Column(9)._ColStyle=528"
      Splits(0)._ColumnProps(73)=   "Column(9).WrapText=1"
      Splits(0)._ColumnProps(74)=   "Column(9).Button=1"
      Splits(0)._ColumnProps(75)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(76)=   "Column(10).Width=3784"
      Splits(0)._ColumnProps(77)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(78)=   "Column(10)._WidthInPix=3704"
      Splits(0)._ColumnProps(79)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(80)=   "Column(10)._ColStyle=528"
      Splits(0)._ColumnProps(81)=   "Column(10).WrapText=1"
      Splits(0)._ColumnProps(82)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(83)=   "Column(11).Width=3254"
      Splits(0)._ColumnProps(84)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(85)=   "Column(11)._WidthInPix=3175"
      Splits(0)._ColumnProps(86)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(87)=   "Column(11).AllowSizing=0"
      Splits(0)._ColumnProps(88)=   "Column(11)._ColStyle=8720"
      Splits(0)._ColumnProps(89)=   "Column(11).Visible=0"
      Splits(0)._ColumnProps(90)=   "Column(11).WrapText=1"
      Splits(0)._ColumnProps(91)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(92)=   "Column(12).Width=3254"
      Splits(0)._ColumnProps(93)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(94)=   "Column(12)._WidthInPix=3175"
      Splits(0)._ColumnProps(95)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(96)=   "Column(12).AllowSizing=0"
      Splits(0)._ColumnProps(97)=   "Column(12)._ColStyle=20"
      Splits(0)._ColumnProps(98)=   "Column(12).Visible=0"
      Splits(0)._ColumnProps(99)=   "Column(12).WrapText=1"
      Splits(0)._ColumnProps(100)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(101)=   "Column(13).Width=1111"
      Splits(0)._ColumnProps(102)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(103)=   "Column(13)._WidthInPix=1032"
      Splits(0)._ColumnProps(104)=   "Column(13)._EditAlways=0"
      Splits(0)._ColumnProps(105)=   "Column(13).AllowSizing=0"
      Splits(0)._ColumnProps(106)=   "Column(13)._ColStyle=530"
      Splits(0)._ColumnProps(107)=   "Column(13).WrapText=1"
      Splits(0)._ColumnProps(108)=   "Column(13).Order=14"
      Splits(0)._ColumnProps(109)=   "Column(14).Width=1376"
      Splits(0)._ColumnProps(110)=   "Column(14).DividerColor=0"
      Splits(0)._ColumnProps(111)=   "Column(14)._WidthInPix=1296"
      Splits(0)._ColumnProps(112)=   "Column(14)._EditAlways=0"
      Splits(0)._ColumnProps(113)=   "Column(14).AllowSizing=0"
      Splits(0)._ColumnProps(114)=   "Column(14)._ColStyle=530"
      Splits(0)._ColumnProps(115)=   "Column(14).WrapText=1"
      Splits(0)._ColumnProps(116)=   "Column(14).Order=15"
      Splits(0)._ColumnProps(117)=   "Column(15).Width=1032"
      Splits(0)._ColumnProps(118)=   "Column(15).DividerColor=0"
      Splits(0)._ColumnProps(119)=   "Column(15)._WidthInPix=953"
      Splits(0)._ColumnProps(120)=   "Column(15)._EditAlways=0"
      Splits(0)._ColumnProps(121)=   "Column(15).AllowSizing=0"
      Splits(0)._ColumnProps(122)=   "Column(15)._ColStyle=530"
      Splits(0)._ColumnProps(123)=   "Column(15).WrapText=1"
      Splits(0)._ColumnProps(124)=   "Column(15).Order=16"
      Splits(0)._ColumnProps(125)=   "Column(16).Width=979"
      Splits(0)._ColumnProps(126)=   "Column(16).DividerColor=0"
      Splits(0)._ColumnProps(127)=   "Column(16)._WidthInPix=900"
      Splits(0)._ColumnProps(128)=   "Column(16)._EditAlways=0"
      Splits(0)._ColumnProps(129)=   "Column(16).AllowSizing=0"
      Splits(0)._ColumnProps(130)=   "Column(16)._ColStyle=530"
      Splits(0)._ColumnProps(131)=   "Column(16).WrapText=1"
      Splits(0)._ColumnProps(132)=   "Column(16).Order=17"
      Splits(0)._ColumnProps(133)=   "Column(17).Width=2725"
      Splits(0)._ColumnProps(134)=   "Column(17).DividerColor=0"
      Splits(0)._ColumnProps(135)=   "Column(17)._WidthInPix=2646"
      Splits(0)._ColumnProps(136)=   "Column(17)._EditAlways=0"
      Splits(0)._ColumnProps(137)=   "Column(17).AllowSizing=0"
      Splits(0)._ColumnProps(138)=   "Column(17)._ColStyle=20"
      Splits(0)._ColumnProps(139)=   "Column(17).Visible=0"
      Splits(0)._ColumnProps(140)=   "Column(17).WrapText=1"
      Splits(0)._ColumnProps(141)=   "Column(17).Order=18"
      Splits(0)._ColumnProps(142)=   "Column(17)._MinWidth=79406448"
      Splits(0)._ColumnProps(143)=   "Column(18).Width=2725"
      Splits(0)._ColumnProps(144)=   "Column(18).DividerColor=0"
      Splits(0)._ColumnProps(145)=   "Column(18)._WidthInPix=2646"
      Splits(0)._ColumnProps(146)=   "Column(18)._EditAlways=0"
      Splits(0)._ColumnProps(147)=   "Column(18).AllowSizing=0"
      Splits(0)._ColumnProps(148)=   "Column(18)._ColStyle=20"
      Splits(0)._ColumnProps(149)=   "Column(18).Visible=0"
      Splits(0)._ColumnProps(150)=   "Column(18).WrapText=1"
      Splits(0)._ColumnProps(151)=   "Column(18).Order=19"
      Splits(0)._ColumnProps(152)=   "Column(19).Width=2725"
      Splits(0)._ColumnProps(153)=   "Column(19).DividerColor=0"
      Splits(0)._ColumnProps(154)=   "Column(19)._WidthInPix=2646"
      Splits(0)._ColumnProps(155)=   "Column(19)._EditAlways=0"
      Splits(0)._ColumnProps(156)=   "Column(19).AllowSizing=0"
      Splits(0)._ColumnProps(157)=   "Column(19)._ColStyle=20"
      Splits(0)._ColumnProps(158)=   "Column(19).Visible=0"
      Splits(0)._ColumnProps(159)=   "Column(19).WrapText=1"
      Splits(0)._ColumnProps(160)=   "Column(19).Order=20"
      Splits(0)._ColumnProps(161)=   "Column(20).Width=2725"
      Splits(0)._ColumnProps(162)=   "Column(20).DividerColor=0"
      Splits(0)._ColumnProps(163)=   "Column(20)._WidthInPix=2646"
      Splits(0)._ColumnProps(164)=   "Column(20)._EditAlways=0"
      Splits(0)._ColumnProps(165)=   "Column(20)._ColStyle=20"
      Splits(0)._ColumnProps(166)=   "Column(20).Visible=0"
      Splits(0)._ColumnProps(167)=   "Column(20).WrapText=1"
      Splits(0)._ColumnProps(168)=   "Column(20).Order=21"
      Splits(0)._ColumnProps(169)=   "Column(21).Width=2725"
      Splits(0)._ColumnProps(170)=   "Column(21).DividerColor=0"
      Splits(0)._ColumnProps(171)=   "Column(21)._WidthInPix=2646"
      Splits(0)._ColumnProps(172)=   "Column(21)._EditAlways=0"
      Splits(0)._ColumnProps(173)=   "Column(21)._ColStyle=532"
      Splits(0)._ColumnProps(174)=   "Column(21).WrapText=1"
      Splits(0)._ColumnProps(175)=   "Column(21).Order=22"
      Splits(0)._ColumnProps(176)=   "Column(22).Width=1323"
      Splits(0)._ColumnProps(177)=   "Column(22).DividerColor=0"
      Splits(0)._ColumnProps(178)=   "Column(22)._WidthInPix=1244"
      Splits(0)._ColumnProps(179)=   "Column(22)._EditAlways=0"
      Splits(0)._ColumnProps(180)=   "Column(22)._ColStyle=530"
      Splits(0)._ColumnProps(181)=   "Column(22).WrapText=1"
      Splits(0)._ColumnProps(182)=   "Column(22).Order=23"
      Splits(0)._ColumnProps(183)=   "Column(23).Width=1773"
      Splits(0)._ColumnProps(184)=   "Column(23).DividerColor=0"
      Splits(0)._ColumnProps(185)=   "Column(23)._WidthInPix=1693"
      Splits(0)._ColumnProps(186)=   "Column(23)._EditAlways=0"
      Splits(0)._ColumnProps(187)=   "Column(23)._ColStyle=530"
      Splits(0)._ColumnProps(188)=   "Column(23).WrapText=1"
      Splits(0)._ColumnProps(189)=   "Column(23).Order=24"
      Splits(0)._ColumnProps(190)=   "Column(24).Width=1773"
      Splits(0)._ColumnProps(191)=   "Column(24).DividerColor=0"
      Splits(0)._ColumnProps(192)=   "Column(24)._WidthInPix=1693"
      Splits(0)._ColumnProps(193)=   "Column(24)._EditAlways=0"
      Splits(0)._ColumnProps(194)=   "Column(24)._ColStyle=530"
      Splits(0)._ColumnProps(195)=   "Column(24).WrapText=1"
      Splits(0)._ColumnProps(196)=   "Column(24).Order=25"
      Splits(0)._ColumnProps(197)=   "Column(25).Width=1773"
      Splits(0)._ColumnProps(198)=   "Column(25).DividerColor=0"
      Splits(0)._ColumnProps(199)=   "Column(25)._WidthInPix=1693"
      Splits(0)._ColumnProps(200)=   "Column(25)._EditAlways=0"
      Splits(0)._ColumnProps(201)=   "Column(25)._ColStyle=530"
      Splits(0)._ColumnProps(202)=   "Column(25).WrapText=1"
      Splits(0)._ColumnProps(203)=   "Column(25).Order=26"
      Splits(0)._ColumnProps(204)=   "Column(26).Width=1323"
      Splits(0)._ColumnProps(205)=   "Column(26).DividerColor=0"
      Splits(0)._ColumnProps(206)=   "Column(26)._WidthInPix=1244"
      Splits(0)._ColumnProps(207)=   "Column(26)._EditAlways=0"
      Splits(0)._ColumnProps(208)=   "Column(26)._ColStyle=530"
      Splits(0)._ColumnProps(209)=   "Column(26).WrapText=1"
      Splits(0)._ColumnProps(210)=   "Column(26).Order=27"
      Splits(0)._ColumnProps(211)=   "Column(27).Width=1773"
      Splits(0)._ColumnProps(212)=   "Column(27).DividerColor=0"
      Splits(0)._ColumnProps(213)=   "Column(27)._WidthInPix=1693"
      Splits(0)._ColumnProps(214)=   "Column(27)._EditAlways=0"
      Splits(0)._ColumnProps(215)=   "Column(27)._ColStyle=532"
      Splits(0)._ColumnProps(216)=   "Column(27).WrapText=1"
      Splits(0)._ColumnProps(217)=   "Column(27).Order=28"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   3
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      AllowAddNew     =   -1  'True
      DataMode        =   4
      DefColWidth     =   0
      HeadLines       =   2
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   12632256
      RowDividerColor =   12632256
      RowSubDividerColor=   12632256
      DirectionAfterEnter=   1
      MaxRows         =   250000
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
      _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
      _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(14)  =   ":id=3,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(15)  =   ":id=3,.fontname=MS Sans Serif"
      _StyleDefs(16)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(17)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
      _StyleDefs(18)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(19)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(20)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(21)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(22)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
      _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
      _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
      _StyleDefs(27)  =   "Splits(0).FooterStyle:id=15,.parent=3"
      _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
      _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
      _StyleDefs(30)  =   "Splits(0).EditorStyle:id=17,.parent=7"
      _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8,.bgcolor=&H0&"
      _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
      _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
      _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
      _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.alignment=2"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14,.alignment=2"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=46,.parent=13,.alignment=2"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=43,.parent=14,.alignment=2"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=44,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=45,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=50,.parent=13,.alignment=2,.locked=-1"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=47,.parent=14,.alignment=2"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=48,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=49,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=58,.parent=13,.alignment=0,.locked=-1"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=55,.parent=14,.alignment=2"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=56,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=57,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=62,.parent=13,.alignment=1,.locked=-1"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=59,.parent=14,.alignment=1"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=60,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=61,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=66,.parent=13,.alignment=1,.locked=-1"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=63,.parent=14,.alignment=1"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=64,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=65,.parent=17"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=70,.parent=13,.alignment=0,.locked=0"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=67,.parent=14,.alignment=2"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=68,.parent=15"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=69,.parent=17"
      _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=110,.parent=13"
      _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=107,.parent=14"
      _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=108,.parent=15"
      _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=109,.parent=17"
      _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=114,.parent=13"
      _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=111,.parent=14"
      _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=112,.parent=15"
      _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=113,.parent=17"
      _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=74,.parent=13,.alignment=0,.locked=0"
      _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=71,.parent=14,.alignment=2"
      _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=72,.parent=15"
      _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=73,.parent=17"
      _StyleDefs(76)  =   "Splits(0).Columns(10).Style:id=78,.parent=13,.alignment=0,.locked=0"
      _StyleDefs(77)  =   "Splits(0).Columns(10).HeadingStyle:id=75,.parent=14,.alignment=2"
      _StyleDefs(78)  =   "Splits(0).Columns(10).FooterStyle:id=76,.parent=15"
      _StyleDefs(79)  =   "Splits(0).Columns(10).EditorStyle:id=77,.parent=17"
      _StyleDefs(80)  =   "Splits(0).Columns(11).Style:id=82,.parent=13,.alignment=0,.locked=-1"
      _StyleDefs(81)  =   "Splits(0).Columns(11).HeadingStyle:id=79,.parent=14,.alignment=2"
      _StyleDefs(82)  =   "Splits(0).Columns(11).FooterStyle:id=80,.parent=15"
      _StyleDefs(83)  =   "Splits(0).Columns(11).EditorStyle:id=81,.parent=17"
      _StyleDefs(84)  =   "Splits(0).Columns(12).Style:id=86,.parent=13"
      _StyleDefs(85)  =   "Splits(0).Columns(12).HeadingStyle:id=83,.parent=14"
      _StyleDefs(86)  =   "Splits(0).Columns(12).FooterStyle:id=84,.parent=15"
      _StyleDefs(87)  =   "Splits(0).Columns(12).EditorStyle:id=85,.parent=17"
      _StyleDefs(88)  =   "Splits(0).Columns(13).Style:id=32,.parent=13,.alignment=1"
      _StyleDefs(89)  =   "Splits(0).Columns(13).HeadingStyle:id=29,.parent=14,.alignment=2"
      _StyleDefs(90)  =   "Splits(0).Columns(13).FooterStyle:id=30,.parent=15"
      _StyleDefs(91)  =   "Splits(0).Columns(13).EditorStyle:id=31,.parent=17"
      _StyleDefs(92)  =   "Splits(0).Columns(14).Style:id=54,.parent=13,.alignment=1"
      _StyleDefs(93)  =   "Splits(0).Columns(14).HeadingStyle:id=51,.parent=14,.alignment=2"
      _StyleDefs(94)  =   "Splits(0).Columns(14).FooterStyle:id=52,.parent=15"
      _StyleDefs(95)  =   "Splits(0).Columns(14).EditorStyle:id=53,.parent=17"
      _StyleDefs(96)  =   "Splits(0).Columns(15).Style:id=90,.parent=13,.alignment=1"
      _StyleDefs(97)  =   "Splits(0).Columns(15).HeadingStyle:id=87,.parent=14,.alignment=2"
      _StyleDefs(98)  =   "Splits(0).Columns(15).FooterStyle:id=88,.parent=15"
      _StyleDefs(99)  =   "Splits(0).Columns(15).EditorStyle:id=89,.parent=17"
      _StyleDefs(100) =   "Splits(0).Columns(16).Style:id=94,.parent=13,.alignment=1"
      _StyleDefs(101) =   "Splits(0).Columns(16).HeadingStyle:id=91,.parent=14,.alignment=2"
      _StyleDefs(102) =   "Splits(0).Columns(16).FooterStyle:id=92,.parent=15"
      _StyleDefs(103) =   "Splits(0).Columns(16).EditorStyle:id=93,.parent=17"
      _StyleDefs(104) =   "Splits(0).Columns(17).Style:id=98,.parent=13"
      _StyleDefs(105) =   "Splits(0).Columns(17).HeadingStyle:id=95,.parent=14"
      _StyleDefs(106) =   "Splits(0).Columns(17).FooterStyle:id=96,.parent=15"
      _StyleDefs(107) =   "Splits(0).Columns(17).EditorStyle:id=97,.parent=17"
      _StyleDefs(108) =   "Splits(0).Columns(18).Style:id=102,.parent=13"
      _StyleDefs(109) =   "Splits(0).Columns(18).HeadingStyle:id=99,.parent=14"
      _StyleDefs(110) =   "Splits(0).Columns(18).FooterStyle:id=100,.parent=15"
      _StyleDefs(111) =   "Splits(0).Columns(18).EditorStyle:id=101,.parent=17"
      _StyleDefs(112) =   "Splits(0).Columns(19).Style:id=106,.parent=13"
      _StyleDefs(113) =   "Splits(0).Columns(19).HeadingStyle:id=103,.parent=14"
      _StyleDefs(114) =   "Splits(0).Columns(19).FooterStyle:id=104,.parent=15"
      _StyleDefs(115) =   "Splits(0).Columns(19).EditorStyle:id=105,.parent=17"
      _StyleDefs(116) =   "Splits(0).Columns(20).Style:id=118,.parent=13"
      _StyleDefs(117) =   "Splits(0).Columns(20).HeadingStyle:id=115,.parent=14"
      _StyleDefs(118) =   "Splits(0).Columns(20).FooterStyle:id=116,.parent=15"
      _StyleDefs(119) =   "Splits(0).Columns(20).EditorStyle:id=117,.parent=17"
      _StyleDefs(120) =   "Splits(0).Columns(21).Style:id=122,.parent=13"
      _StyleDefs(121) =   "Splits(0).Columns(21).HeadingStyle:id=119,.parent=14,.alignment=2"
      _StyleDefs(122) =   "Splits(0).Columns(21).FooterStyle:id=120,.parent=15"
      _StyleDefs(123) =   "Splits(0).Columns(21).EditorStyle:id=121,.parent=17"
      _StyleDefs(124) =   "Splits(0).Columns(22).Style:id=126,.parent=13,.alignment=1"
      _StyleDefs(125) =   "Splits(0).Columns(22).HeadingStyle:id=123,.parent=14,.alignment=2"
      _StyleDefs(126) =   "Splits(0).Columns(22).FooterStyle:id=124,.parent=15"
      _StyleDefs(127) =   "Splits(0).Columns(22).EditorStyle:id=125,.parent=17"
      _StyleDefs(128) =   "Splits(0).Columns(23).Style:id=130,.parent=13,.alignment=1"
      _StyleDefs(129) =   "Splits(0).Columns(23).HeadingStyle:id=127,.parent=14,.alignment=2"
      _StyleDefs(130) =   "Splits(0).Columns(23).FooterStyle:id=128,.parent=15"
      _StyleDefs(131) =   "Splits(0).Columns(23).EditorStyle:id=129,.parent=17"
      _StyleDefs(132) =   "Splits(0).Columns(24).Style:id=134,.parent=13,.alignment=1"
      _StyleDefs(133) =   "Splits(0).Columns(24).HeadingStyle:id=131,.parent=14,.alignment=2"
      _StyleDefs(134) =   "Splits(0).Columns(24).FooterStyle:id=132,.parent=15"
      _StyleDefs(135) =   "Splits(0).Columns(24).EditorStyle:id=133,.parent=17"
      _StyleDefs(136) =   "Splits(0).Columns(25).Style:id=138,.parent=13,.alignment=1"
      _StyleDefs(137) =   "Splits(0).Columns(25).HeadingStyle:id=135,.parent=14,.alignment=2"
      _StyleDefs(138) =   "Splits(0).Columns(25).FooterStyle:id=136,.parent=15"
      _StyleDefs(139) =   "Splits(0).Columns(25).EditorStyle:id=137,.parent=17"
      _StyleDefs(140) =   "Splits(0).Columns(26).Style:id=142,.parent=13,.alignment=1"
      _StyleDefs(141) =   "Splits(0).Columns(26).HeadingStyle:id=139,.parent=14,.alignment=2"
      _StyleDefs(142) =   "Splits(0).Columns(26).FooterStyle:id=140,.parent=15"
      _StyleDefs(143) =   "Splits(0).Columns(26).EditorStyle:id=141,.parent=17"
      _StyleDefs(144) =   "Splits(0).Columns(27).Style:id=146,.parent=13"
      _StyleDefs(145) =   "Splits(0).Columns(27).HeadingStyle:id=143,.parent=14,.alignment=2"
      _StyleDefs(146) =   "Splits(0).Columns(27).FooterStyle:id=144,.parent=15"
      _StyleDefs(147) =   "Splits(0).Columns(27).EditorStyle:id=145,.parent=17"
      _StyleDefs(148) =   "Named:id=33:Normal"
      _StyleDefs(149) =   ":id=33,.parent=0"
      _StyleDefs(150) =   "Named:id=34:Heading"
      _StyleDefs(151) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(152) =   ":id=34,.wraptext=-1"
      _StyleDefs(153) =   "Named:id=35:Footing"
      _StyleDefs(154) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(155) =   "Named:id=36:Selected"
      _StyleDefs(156) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(157) =   "Named:id=37:Caption"
      _StyleDefs(158) =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(159) =   "Named:id=38:HighlightRow"
      _StyleDefs(160) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(161) =   "Named:id=39:EvenRow"
      _StyleDefs(162) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(163) =   "Named:id=40:OddRow"
      _StyleDefs(164) =   ":id=40,.parent=33"
      _StyleDefs(165) =   "Named:id=41:RecordSelector"
      _StyleDefs(166) =   ":id=41,.parent=34"
      _StyleDefs(167) =   "Named:id=42:FilterBar"
      _StyleDefs(168) =   ":id=42,.parent=33"
   End
   Begin Threed.SSPanel PanPeriodo 
      Height          =   1395
      Left            =   45
      TabIndex        =   12
      Top             =   30
      Width           =   8820
      _Version        =   65536
      _ExtentX        =   15557
      _ExtentY        =   2461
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
      Begin VB.TextBox TxtCCorrente2 
         Height          =   330
         Left            =   1485
         MaxLength       =   4
         TabIndex        =   0
         Top             =   60
         Width           =   450
      End
      Begin VB.CommandButton CmdPesquisar 
         Caption         =   "&Pesquisar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   7560
         TabIndex        =   4
         Top             =   960
         Width           =   1170
      End
      Begin MSDataListLib.DataCombo CboCCorrente 
         Bindings        =   "TelaExpBancaria.frx":08CA
         Height          =   330
         Left            =   1965
         TabIndex        =   1
         Top             =   60
         Width           =   6765
         _ExtentX        =   11933
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "coco_cd_codigo"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSPanel SSPanel1 
         Height          =   390
         Left            =   1470
         TabIndex        =   14
         Top             =   930
         Width           =   4680
         _Version        =   65536
         _ExtentX        =   8255
         _ExtentY        =   688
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
         Begin MSComCtl2.DTPicker dtpInicio 
            Height          =   300
            Left            =   840
            TabIndex        =   2
            Top             =   45
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   529
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   92667905
            CurrentDate     =   37455
         End
         Begin MSComCtl2.DTPicker dtpFim 
            Height          =   300
            Left            =   3000
            TabIndex        =   3
            Top             =   45
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   529
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   92667905
            CurrentDate     =   37455
         End
         Begin VB.Label Lblinicio 
            Alignment       =   2  'Center
            Caption         =   "Início:"
            Height          =   255
            Left            =   210
            TabIndex        =   16
            Top             =   75
            Width           =   735
         End
         Begin VB.Label Lblfim 
            Alignment       =   2  'Center
            Caption         =   "Fim:"
            Height          =   255
            Left            =   2610
            TabIndex        =   15
            Top             =   75
            Width           =   375
         End
      End
      Begin MSAdodcLib.Adodc DatContaCorrente 
         Height          =   330
         Left            =   1635
         Top             =   0
         Visible         =   0   'False
         Width           =   1815
         _ExtentX        =   3201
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
         Caption         =   "DatContaCorrente"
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
      Begin MSDataListLib.DataCombo CboEscolheEmpresa 
         Bindings        =   "TelaExpBancaria.frx":08E9
         Height          =   330
         Left            =   1485
         TabIndex        =   20
         Top             =   480
         Width           =   7245
         _ExtentX        =   12779
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "empr_tx_Fantasia"
         BoundColumn     =   "empr_tx_CGC"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSAdodcLib.Adodc DatEscolheEmpresa 
         Height          =   330
         Left            =   5640
         Top             =   720
         Visible         =   0   'False
         Width           =   1815
         _ExtentX        =   3201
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
         Caption         =   "DatEscolheEmpresa"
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
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Empresa:"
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
         Left            =   60
         TabIndex        =   21
         Top             =   525
         Width           =   1365
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Vencimento:"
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
         Left            =   60
         TabIndex        =   17
         Top             =   1005
         Width           =   1365
      End
      Begin VB.Label LblCCorrente 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Corrente:"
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
         Left            =   60
         TabIndex        =   13
         Top             =   105
         Width           =   1365
      End
   End
   Begin Threed.SSPanel PanBotoes 
      Height          =   450
      Left            =   30
      TabIndex        =   11
      Top             =   4680
      Width           =   8835
      _Version        =   65536
      _ExtentX        =   15584
      _ExtentY        =   794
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
      BevelOuter      =   0
      Begin VB.CommandButton CmdDesmarcar 
         Caption         =   "&Desmarcar Todos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1431
         TabIndex        =   6
         Top             =   75
         Width           =   1680
      End
      Begin VB.CommandButton CmdMarcar 
         Caption         =   "&Marcar Todos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   0
         TabIndex        =   5
         Top             =   75
         Width           =   1350
      End
      Begin VB.CommandButton CmdImprimir 
         Caption         =   "Im&primir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   6054
         TabIndex        =   9
         Top             =   75
         Width           =   1350
      End
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "&Seleções"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   3192
         TabIndex        =   7
         Top             =   75
         Width           =   1350
      End
      Begin VB.CommandButton CmdExportacao 
         Caption         =   "&Exportar"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   4623
         TabIndex        =   8
         Top             =   75
         Width           =   1350
      End
      Begin VB.CommandButton CmdSair 
         Caption         =   "&Sair"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   7485
         TabIndex        =   10
         Top             =   75
         Width           =   1350
      End
   End
   Begin MSComDlg.CommonDialog CdbImpressora 
      Left            =   0
      Top             =   1920
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSComDlg.CommonDialog DlgSalvar 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin TrueDBGrid70.TDBGrid TDBGrid1 
      Height          =   3090
      Left            =   0
      TabIndex        =   19
      Top             =   5595
      Width           =   8835
      _ExtentX        =   15584
      _ExtentY        =   5450
      _LayoutType     =   4
      _RowHeight      =   42
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Venc."
      Columns(0).DataField=   ""
      Columns(0).NumberFormat=   "dd/MM/yy"
      Columns(0).EditMaskRight=   -1  'True
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   68
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Exp."
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Proc. Pagto."
      Columns(2).FooterText=   "T"
      Columns(2).DataField=   "Parcela"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Fornecedor"
      Columns(3).FooterText=   "T"
      Columns(3).DataField=   "focl_tx_RazaoSocial"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Valor"
      Columns(4).FooterText=   "N"
      Columns(4).DataField=   "dupl_vl_Valor"
      Columns(4).NumberFormat=   "Standard"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Desc./Acrésc."
      Columns(5).FooterText=   "N"
      Columns(5).DataField=   "DA"
      Columns(5).NumberFormat=   "Standard"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   1
      Columns(6)._MaxComboItems=   17
      Columns(6).ValueItems(0)._DefaultItem=   0
      Columns(6).ValueItems(0).Value=   "01 - CRÉDITO EM CONTA CORRENTE NO ITAÚ"
      Columns(6).ValueItems(0).Value.vt=   8
      Columns(6).ValueItems(0).DisplayValue=   "01 - CRÉDITO EM CONTA CORRENTE NO ITAÚ"
      Columns(6).ValueItems(0).DisplayValue.vt=   8
      Columns(6).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(1)._DefaultItem=   0
      Columns(6).ValueItems(1).Value=   "02 - CHEQUE PAGAMENTO/ADMINISTRATIVO"
      Columns(6).ValueItems(1).Value.vt=   8
      Columns(6).ValueItems(1).DisplayValue=   "02 - CHEQUE PAGAMENTO/ADMINISTRATIVO"
      Columns(6).ValueItems(1).DisplayValue.vt=   8
      Columns(6).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(2)._DefaultItem=   0
      Columns(6).ValueItems(2).Value=   "03 - DOC ""C"" - OUTRO TITULAR"
      Columns(6).ValueItems(2).Value.vt=   8
      Columns(6).ValueItems(2).DisplayValue=   "03 - DOC C"
      Columns(6).ValueItems(2).DisplayValue.vt=   8
      Columns(6).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(3)._DefaultItem=   0
      Columns(6).ValueItems(3).Value=   "05 - CRÉDITO EM CONTA POUPANÇA NO ITAÚ"
      Columns(6).ValueItems(3).Value.vt=   8
      Columns(6).ValueItems(3).DisplayValue=   "05 - CRÉDITO EM CONTA POUPANÇA NO ITAÚ"
      Columns(6).ValueItems(3).DisplayValue.vt=   8
      Columns(6).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(4)._DefaultItem=   0
      Columns(6).ValueItems(4).Value=   "06 - CRÉDITO EM CONTA CORRENTE DE MESMA TITULARIDADE"
      Columns(6).ValueItems(4).Value.vt=   8
      Columns(6).ValueItems(4).DisplayValue=   "06 - CRÉDITO EM CONTA POUPANÇA DE MESMA TITULARIDADE"
      Columns(6).ValueItems(4).DisplayValue.vt=   8
      Columns(6).ValueItems(4)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(5)._DefaultItem=   0
      Columns(6).ValueItems(5).Value=   "07 - DOC ""D"" - MESMO TITULAR"
      Columns(6).ValueItems(5).Value.vt=   8
      Columns(6).ValueItems(5).DisplayValue=   "07 - DOC ""D"""
      Columns(6).ValueItems(5).DisplayValue.vt=   8
      Columns(6).ValueItems(5)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(6)._DefaultItem=   0
      Columns(6).ValueItems(6).Value=   "10 - ORDEM DE PAGAMENTO A DISPOSIÇÃO"
      Columns(6).ValueItems(6).Value.vt=   8
      Columns(6).ValueItems(6).DisplayValue=   "10 - ORDEM DE PAGAMENTO A DISPOSIÇÃO"
      Columns(6).ValueItems(6).DisplayValue.vt=   8
      Columns(6).ValueItems(6)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(7)._DefaultItem=   0
      Columns(6).ValueItems(7).Value=   "13 - PAGTO DE CONCESSIONÁRIAS"
      Columns(6).ValueItems(7).Value.vt=   8
      Columns(6).ValueItems(7).DisplayValue=   "13 - PAGAMENTO DE CONCESSIONÁRIAS"
      Columns(6).ValueItems(7).DisplayValue.vt=   8
      Columns(6).ValueItems(7)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(8)._DefaultItem=   0
      Columns(6).ValueItems(8).Value=   "16 - DARF NORMAL"
      Columns(6).ValueItems(8).Value.vt=   8
      Columns(6).ValueItems(8).DisplayValue=   "16 - DARF NORMAL"
      Columns(6).ValueItems(8).DisplayValue.vt=   8
      Columns(6).ValueItems(8)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(9)._DefaultItem=   0
      Columns(6).ValueItems(9).Value=   "17 - GPS - GUIA DA PREVIDÊNCIA SOCIAL"
      Columns(6).ValueItems(9).Value.vt=   8
      Columns(6).ValueItems(9).DisplayValue=   "17 - GPS - GUIA DA PREVIDÊNCIA SOCIAL"
      Columns(6).ValueItems(9).DisplayValue.vt=   8
      Columns(6).ValueItems(9)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(10)._DefaultItem=   0
      Columns(6).ValueItems(10).Value=   "18 - DARF SIMPLES"
      Columns(6).ValueItems(10).Value.vt=   8
      Columns(6).ValueItems(10).DisplayValue=   "18 - DARF SIMPLES"
      Columns(6).ValueItems(10).DisplayValue.vt=   8
      Columns(6).ValueItems(10)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(11)._DefaultItem=   0
      Columns(6).ValueItems(11).Value=   "19 - IPTU/ISS/OUTROS TRIBUTOS MUNICIPAIS"
      Columns(6).ValueItems(11).Value.vt=   8
      Columns(6).ValueItems(11).DisplayValue=   "19 - IPTU/ISS/OUTROS TRIBUTOS MUNICIPAIS"
      Columns(6).ValueItems(11).DisplayValue.vt=   8
      Columns(6).ValueItems(11)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(12)._DefaultItem=   0
      Columns(6).ValueItems(12).Value=   "30 - PAGTO DE TÍTULOS EM COBRANÇA NO ITAÚ"
      Columns(6).ValueItems(12).Value.vt=   8
      Columns(6).ValueItems(12).DisplayValue=   "30 - PAGTO DE TÍTULOS EM COBRANÇA NO ITAÚ"
      Columns(6).ValueItems(12).DisplayValue.vt=   8
      Columns(6).ValueItems(12)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(13)._DefaultItem=   0
      Columns(6).ValueItems(13).Value=   "31 - PAGTO DE TÍTULOS EM COBRANÇA EM OUTROS BANCOS"
      Columns(6).ValueItems(13).Value.vt=   8
      Columns(6).ValueItems(13).DisplayValue=   "31 - PAGTO DE TÍTULOS EM COBRANÇA EM OUTROS "
      Columns(6).ValueItems(13).DisplayValue.vt=   8
      Columns(6).ValueItems(13)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(14)._DefaultItem=   0
      Columns(6).ValueItems(14).Value=   "35 - FGTS - GFIP"
      Columns(6).ValueItems(14).Value.vt=   8
      Columns(6).ValueItems(14).DisplayValue=   "35 - FGTS - GFIP"
      Columns(6).ValueItems(14).DisplayValue.vt=   8
      Columns(6).ValueItems(14)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(15)._DefaultItem=   0
      Columns(6).ValueItems(15).Value=   "41 - TED ""C"" - OUTRO TITULAR"
      Columns(6).ValueItems(15).Value.vt=   8
      Columns(6).ValueItems(15).DisplayValue=   "41 - TED ""C"" - OUTRO TITULAR"
      Columns(6).ValueItems(15).DisplayValue.vt=   8
      Columns(6).ValueItems(15)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(16)._DefaultItem=   0
      Columns(6).ValueItems(16).Value=   "43 - TED ""D"" - MESMO TITULAR"
      Columns(6).ValueItems(16).Value.vt=   8
      Columns(6).ValueItems(16).DisplayValue=   "43 - TED ""D"" - MESMO TITULAR"
      Columns(6).ValueItems(16).DisplayValue.vt=   8
      Columns(6).ValueItems(16)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(17)._DefaultItem=   0
      Columns(6).ValueItems(17).Value=   "91 - GNRE E TRIBUTOS COM CÓDIGO DE BARRAS"
      Columns(6).ValueItems(17).Value.vt=   8
      Columns(6).ValueItems(17).DisplayValue=   "91 - GNRE E TRIBUTOS COM CÓDIGO DE BARRAS"
      Columns(6).ValueItems(17).DisplayValue.vt=   8
      Columns(6).ValueItems(17)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(18)._DefaultItem=   0
      Columns(6).ValueItems(18).Value=   "45 - PIX"
      Columns(6).ValueItems(18).Value.vt=   8
      Columns(6).ValueItems(18).DisplayValue=   "45 - PIX"
      Columns(6).ValueItems(18).DisplayValue.vt=   8
      Columns(6).ValueItems(18)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems.Count=   19
      Columns(6).Caption=   "Forma Pagto."
      Columns(6).FooterText=   "T"
      Columns(6).DataField=   "FORMAPAGTO"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   1
      Columns(7)._MaxComboItems=   14
      Columns(7).ValueItems(0)._DefaultItem=   0
      Columns(7).ValueItems(0).Value=   "01 - CRÉDITO EM CONTA"
      Columns(7).ValueItems(0).Value.vt=   8
      Columns(7).ValueItems(0).DisplayValue=   "01 - CRÉDITO EM CONTA"
      Columns(7).ValueItems(0).DisplayValue.vt=   8
      Columns(7).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(1)._DefaultItem=   0
      Columns(7).ValueItems(1).Value=   "02 - PAGAMENTO DE ALUGUEL/CONDOMÍNIO"
      Columns(7).ValueItems(1).Value.vt=   8
      Columns(7).ValueItems(1).DisplayValue=   "02 - PAGAMENTO DE ALUGUEL/CONDOMÍNIO"
      Columns(7).ValueItems(1).DisplayValue.vt=   8
      Columns(7).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(2)._DefaultItem=   0
      Columns(7).ValueItems(2).Value=   "03 - PAGAMENTO DE DUPLICATAS/TÍTULOS"
      Columns(7).ValueItems(2).Value.vt=   8
      Columns(7).ValueItems(2).DisplayValue=   "03 - PAGAMENTO DE DUPLICATAS/TÍTULOS"
      Columns(7).ValueItems(2).DisplayValue.vt=   8
      Columns(7).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(3)._DefaultItem=   0
      Columns(7).ValueItems(3).Value=   "04 - PAGAMENTO DE DIVIDENDOS"
      Columns(7).ValueItems(3).Value.vt=   8
      Columns(7).ValueItems(3).DisplayValue=   "04 - PAGAMENTO DE DIVIDENDOS"
      Columns(7).ValueItems(3).DisplayValue.vt=   8
      Columns(7).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(4)._DefaultItem=   0
      Columns(7).ValueItems(4).Value=   "05 - PAGAMENTO DE MENSALIDADE ESCOLAR"
      Columns(7).ValueItems(4).Value.vt=   8
      Columns(7).ValueItems(4).DisplayValue=   "05 - PAGAMENTO DE MENSALIDADE ESCOLAR"
      Columns(7).ValueItems(4).DisplayValue.vt=   8
      Columns(7).ValueItems(4)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(5)._DefaultItem=   0
      Columns(7).ValueItems(5).Value=   "06 - PAGAMENTO DE SALÁRIOS"
      Columns(7).ValueItems(5).Value.vt=   8
      Columns(7).ValueItems(5).DisplayValue=   "06 - PAGAMENTO DE SALÁRIOS"
      Columns(7).ValueItems(5).DisplayValue.vt=   8
      Columns(7).ValueItems(5)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(6)._DefaultItem=   0
      Columns(7).ValueItems(6).Value=   "07 - PAGAMENTO DE FORNECEDORES/HONORÁRIOS"
      Columns(7).ValueItems(6).Value.vt=   8
      Columns(7).ValueItems(6).DisplayValue=   "07 - PAGAMENTO DE FORNECEDORES/HONORÁRIOS"
      Columns(7).ValueItems(6).DisplayValue.vt=   8
      Columns(7).ValueItems(6)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(7)._DefaultItem=   0
      Columns(7).ValueItems(7).Value=   "08 - OPERAÇÕES DE CAMBIO/FUNDOS"
      Columns(7).ValueItems(7).Value.vt=   8
      Columns(7).ValueItems(7).DisplayValue=   "08 - OPERAÇÕES DE CAMBIO/FUNDOS"
      Columns(7).ValueItems(7).DisplayValue.vt=   8
      Columns(7).ValueItems(7)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(8)._DefaultItem=   0
      Columns(7).ValueItems(8).Value=   "09 - REPASSE DE ARRECADAÇÃO/PAGAMENTO DE TRIBUTOS"
      Columns(7).ValueItems(8).Value.vt=   8
      Columns(7).ValueItems(8).DisplayValue=   "09 - REPASSE DE ARRECADAÇÃO/PAGAMENTO DE TRIBUTOS"
      Columns(7).ValueItems(8).DisplayValue.vt=   8
      Columns(7).ValueItems(8)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(9)._DefaultItem=   0
      Columns(7).ValueItems(9).Value=   "10 - TRANSFERÊNCIA INTERNACIONAL DE REAIS"
      Columns(7).ValueItems(9).Value.vt=   8
      Columns(7).ValueItems(9).DisplayValue=   "10 - TRANSFERÊNCIA INTERNACIONAL DE REAIS"
      Columns(7).ValueItems(9).DisplayValue.vt=   8
      Columns(7).ValueItems(9)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(10)._DefaultItem=   0
      Columns(7).ValueItems(10).Value=   "11 - DOC PARA POUPANÇA"
      Columns(7).ValueItems(10).Value.vt=   8
      Columns(7).ValueItems(10).DisplayValue=   "11 - DOC PARA POUPANÇA"
      Columns(7).ValueItems(10).DisplayValue.vt=   8
      Columns(7).ValueItems(10)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(11)._DefaultItem=   0
      Columns(7).ValueItems(11).Value=   "12 - DOC PARA DEPÓSITO JUDICIAL"
      Columns(7).ValueItems(11).Value.vt=   8
      Columns(7).ValueItems(11).DisplayValue=   "12 - DOC PARA DEPÓSITO JUDICIAL"
      Columns(7).ValueItems(11).DisplayValue.vt=   8
      Columns(7).ValueItems(11)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(12)._DefaultItem=   0
      Columns(7).ValueItems(12).Value=   "13 - PENSÃO ALIMENTÍCA"
      Columns(7).ValueItems(12).Value.vt=   8
      Columns(7).ValueItems(12).DisplayValue=   "13 - PENSÃO ALIMENTÍCA"
      Columns(7).ValueItems(12).DisplayValue.vt=   8
      Columns(7).ValueItems(12)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(13)._DefaultItem=   0
      Columns(7).ValueItems(13).Value=   "99 - OUTROS"
      Columns(7).ValueItems(13).Value.vt=   8
      Columns(7).ValueItems(13).DisplayValue=   "99 - OUTROS"
      Columns(7).ValueItems(13).DisplayValue.vt=   8
      Columns(7).ValueItems(13)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems.Count=   14
      Columns(7).Caption=   "Finalidade DOC"
      Columns(7).DataField=   "FinalidadeDOC"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   1
      Columns(8)._MaxComboItems=   6
      Columns(8).ValueItems(0)._DefaultItem=   0
      Columns(8).ValueItems(0).Value=   "00004 - PAGAMENTO DE SALÁRIOS"
      Columns(8).ValueItems(0).Value.vt=   8
      Columns(8).ValueItems(0).DisplayValue=   "00004 - PAGAMENTO DE SALÁRIOS"
      Columns(8).ValueItems(0).DisplayValue.vt=   8
      Columns(8).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems(1)._DefaultItem=   0
      Columns(8).ValueItems(1).Value=   "00005 - PAGAMENTO DE FORNECEDORES"
      Columns(8).ValueItems(1).Value.vt=   8
      Columns(8).ValueItems(1).DisplayValue=   "00005 - PAGAMENTO DE FORNECEDORES"
      Columns(8).ValueItems(1).DisplayValue.vt=   8
      Columns(8).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems(2)._DefaultItem=   0
      Columns(8).ValueItems(2).Value=   "00010 - CRÉDITO EM CONTA"
      Columns(8).ValueItems(2).Value.vt=   8
      Columns(8).ValueItems(2).DisplayValue=   "00010 - CRÉDITO EM CONTA"
      Columns(8).ValueItems(2).DisplayValue.vt=   8
      Columns(8).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems(3)._DefaultItem=   0
      Columns(8).ValueItems(3).Value=   "00100 - DEPÓSITO JUDICIAL"
      Columns(8).ValueItems(3).Value.vt=   8
      Columns(8).ValueItems(3).DisplayValue=   "00100 - DEPÓSITO JUDICIAL"
      Columns(8).ValueItems(3).DisplayValue.vt=   8
      Columns(8).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems(4)._DefaultItem=   0
      Columns(8).ValueItems(4).Value=   "00101 - PENSÃO ALIMENTÍCIA"
      Columns(8).ValueItems(4).Value.vt=   8
      Columns(8).ValueItems(4).DisplayValue=   "00101 - PENSÃO ALIMENTÍCIA"
      Columns(8).ValueItems(4).DisplayValue.vt=   8
      Columns(8).ValueItems(4)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems(5)._DefaultItem=   0
      Columns(8).ValueItems(5).Value=   "99999 - OUTROS"
      Columns(8).ValueItems(5).Value.vt=   8
      Columns(8).ValueItems(5).DisplayValue=   "99999 - OUTROS"
      Columns(8).ValueItems(5).DisplayValue.vt=   8
      Columns(8).ValueItems(5)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems.Count=   6
      Columns(8).Caption=   "Finalidade TED"
      Columns(8).DataField=   "FinalidadeTED"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   1
      Columns(9)._MaxComboItems=   5
      Columns(9).ValueItems(0)._DefaultItem=   0
      Columns(9).ValueItems(0).Value=   "0 - NÃO EMITE AVISO"
      Columns(9).ValueItems(0).Value.vt=   8
      Columns(9).ValueItems(0).DisplayValue=   "0 - TESTE1"
      Columns(9).ValueItems(0).DisplayValue.vt=   8
      Columns(9).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(9).ValueItems(1)._DefaultItem=   0
      Columns(9).ValueItems(1).Value=   "3 - EMITE AVISO AO FAVORECIDO NO AGENDAMENTO"
      Columns(9).ValueItems(1).Value.vt=   8
      Columns(9).ValueItems(1).DisplayValue=   "1 - TESTE2"
      Columns(9).ValueItems(1).DisplayValue.vt=   8
      Columns(9).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(9).ValueItems(2)._DefaultItem=   0
      Columns(9).ValueItems(2).Value=   "5 - EMITE AVISO AO FAVORECIDO APÓS PAGAMENTO"
      Columns(9).ValueItems(2).Value.vt=   8
      Columns(9).ValueItems(2).DisplayValue=   "5 - EMITE AVISO AO FAVORECIDO APÓS PAGAMENTO"
      Columns(9).ValueItems(2).DisplayValue.vt=   8
      Columns(9).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(9).ValueItems(3)._DefaultItem=   0
      Columns(9).ValueItems(3).Value=   "9 - EMITE AVISO AO FAVORECIDO NO AGEND. E PAGTO"
      Columns(9).ValueItems(3).Value.vt=   8
      Columns(9).ValueItems(3).DisplayValue=   "9 - EMITE AVISO AO FAVORECIDO NO AGENDAMENTO E PAGAMENTO"
      Columns(9).ValueItems(3).DisplayValue.vt=   8
      Columns(9).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
      Columns(9).ValueItems.Count=   4
      Columns(9).Caption=   "Aviso"
      Columns(9).FooterText=   "T"
      Columns(9).DataField=   "AVISO"
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "Nº Bloqueto"
      Columns(10).DataField=   ""
      Columns(10).DataWidth=   48
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "Marca"
      Columns(11).DataField=   ""
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "Código"
      Columns(12).DataField=   ""
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "Banco"
      Columns(13).DataField=   ""
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(14)._VlistStyle=   0
      Columns(14)._MaxComboItems=   5
      Columns(14).Caption=   "Agência"
      Columns(14).DataField=   ""
      Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(15)._VlistStyle=   0
      Columns(15)._MaxComboItems=   5
      Columns(15).Caption=   "Conta"
      Columns(15).DataField=   ""
      Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(16)._VlistStyle=   0
      Columns(16)._MaxComboItems=   5
      Columns(16).Caption=   "DAC"
      Columns(16).DataField=   ""
      Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(17)._VlistStyle=   0
      Columns(17)._MaxComboItems=   5
      Columns(17).Caption=   "TipoForn"
      Columns(17).DataField=   ""
      Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(18)._VlistStyle=   0
      Columns(18)._MaxComboItems=   5
      Columns(18).Caption=   "CGC_CPF"
      Columns(18).DataField=   ""
      Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(19)._VlistStyle=   0
      Columns(19)._MaxComboItems=   5
      Columns(19).Caption=   "CodForn"
      Columns(19).DataField=   ""
      Columns(19)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(20)._VlistStyle=   0
      Columns(20)._MaxComboItems=   5
      Columns(20).Caption=   "Histórico"
      Columns(20).DataField=   ""
      Columns(20)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(21)._VlistStyle=   0
      Columns(21)._MaxComboItems=   5
      Columns(21).Caption=   "Cod GPS/Receita"
      Columns(21).DataField=   ""
      Columns(21).DataWidth=   4
      Columns(21)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(22)._VlistStyle=   0
      Columns(22)._MaxComboItems=   5
      Columns(22).Caption=   "CPF/CNPJ Contribuinte"
      Columns(22).DataField=   ""
      Columns(22).DataWidth=   14
      Columns(22)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(23)._VlistStyle=   0
      Columns(23)._MaxComboItems=   5
      Columns(23).Caption=   "Competência"
      Columns(23).DataField=   ""
      Columns(23).NumberFormat=   "dd/MM/yyyy"
      Columns(23)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(24)._VlistStyle=   0
      Columns(24)._MaxComboItems=   5
      Columns(24).Caption=   "Vlr Principal"
      Columns(24).DataField=   ""
      Columns(24).NumberFormat=   "Standard"
      Columns(24)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(25)._VlistStyle=   0
      Columns(25)._MaxComboItems=   5
      Columns(25).Caption=   "Vlr Outras Entidades"
      Columns(25).DataField=   ""
      Columns(25).DataWidth=   14
      Columns(25)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(26)._VlistStyle=   0
      Columns(26)._MaxComboItems=   5
      Columns(26).Caption=   "Vlr Receita Acumulada (DAS)"
      Columns(26).DataField=   ""
      Columns(26).DataWidth=   14
      Columns(26)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(27)._VlistStyle=   0
      Columns(27)._MaxComboItems=   5
      Columns(27).Caption=   "Vlr Perc Acum (DAS)"
      Columns(27).DataField=   ""
      Columns(27).DataWidth=   14
      Columns(27)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(28)._VlistStyle=   0
      Columns(28)._MaxComboItems=   5
      Columns(28).Caption=   "Vlr Multa"
      Columns(28).DataField=   ""
      Columns(28).DataWidth=   14
      Columns(28)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(29)._VlistStyle=   32
      Columns(29)._MaxComboItems=   5
      Columns(29).Caption=   "Ident. FGTS"
      Columns(29).DataField=   ""
      Columns(29).DataWidth=   16
      Columns(29)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(30)._VlistStyle=   1
      Columns(30)._MaxComboItems=   5
      Columns(30).ValueItems(0)._DefaultItem=   0
      Columns(30).ValueItems(0).Value=   "01 - Telefone"
      Columns(30).ValueItems(0).Value.vt=   8
      Columns(30).ValueItems(0).DisplayValue=   "01 - Telefone"
      Columns(30).ValueItems(0).DisplayValue.vt=   8
      Columns(30).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(30).ValueItems(1)._DefaultItem=   0
      Columns(30).ValueItems(1).Value=   "02 - E-mail"
      Columns(30).ValueItems(1).Value.vt=   8
      Columns(30).ValueItems(1).DisplayValue=   "02 - E-mail"
      Columns(30).ValueItems(1).DisplayValue.vt=   8
      Columns(30).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(30).ValueItems(2)._DefaultItem=   0
      Columns(30).ValueItems(2).Value=   "03 - CPF/CNPJ"
      Columns(30).ValueItems(2).Value.vt=   8
      Columns(30).ValueItems(2).DisplayValue=   "03 - CPF/CNPJ"
      Columns(30).ValueItems(2).DisplayValue.vt=   8
      Columns(30).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(30).ValueItems(3)._DefaultItem=   0
      Columns(30).ValueItems(3).Value=   "04 - Chave Aleatoria"
      Columns(30).ValueItems(3).Value.vt=   8
      Columns(30).ValueItems(3).DisplayValue=   "04 - Chave Aleatoria"
      Columns(30).ValueItems(3).DisplayValue.vt=   8
      Columns(30).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
      Columns(30).ValueItems.Count=   4
      Columns(30).Caption=   "Tipo Chave Pix"
      Columns(30).DataField=   "focl_tx_tipochavepix"
      Columns(30)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(31)._VlistStyle=   0
      Columns(31)._MaxComboItems=   5
      Columns(31).Caption=   "Chave PIX"
      Columns(31).DataField=   "focl_tx_chavepix"
      Columns(31)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   32
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   4
      Splits(0).RecordSelectorWidth=   503
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=32"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1667"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1588"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=529"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=847"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=767"
      Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=529"
      Splits(0)._ColumnProps(13)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(14)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(15)=   "Column(2).Width=1588"
      Splits(0)._ColumnProps(16)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(17)=   "Column(2)._WidthInPix=1508"
      Splits(0)._ColumnProps(18)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._ColStyle=8721"
      Splits(0)._ColumnProps(20)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(21)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(22)=   "Column(3).Width=3519"
      Splits(0)._ColumnProps(23)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(24)=   "Column(3)._WidthInPix=3440"
      Splits(0)._ColumnProps(25)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(26)=   "Column(3)._ColStyle=8720"
      Splits(0)._ColumnProps(27)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(28)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(29)=   "Column(4).Width=1667"
      Splits(0)._ColumnProps(30)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(31)=   "Column(4)._WidthInPix=1588"
      Splits(0)._ColumnProps(32)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(33)=   "Column(4)._ColStyle=8722"
      Splits(0)._ColumnProps(34)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(35)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(36)=   "Column(4)._MinWidth=-1"
      Splits(0)._ColumnProps(37)=   "Column(5).Width=1905"
      Splits(0)._ColumnProps(38)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(39)=   "Column(5)._WidthInPix=1826"
      Splits(0)._ColumnProps(40)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(41)=   "Column(5)._ColStyle=8722"
      Splits(0)._ColumnProps(42)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(43)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(44)=   "Column(6).Width=2990"
      Splits(0)._ColumnProps(45)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(46)=   "Column(6)._WidthInPix=2910"
      Splits(0)._ColumnProps(47)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(48)=   "Column(6)._ColStyle=528"
      Splits(0)._ColumnProps(49)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(50)=   "Column(6).Button=1"
      Splits(0)._ColumnProps(51)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(52)=   "Column(7).Width=2725"
      Splits(0)._ColumnProps(53)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(54)=   "Column(7)._WidthInPix=2646"
      Splits(0)._ColumnProps(55)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(56)=   "Column(7)._ColStyle=20"
      Splits(0)._ColumnProps(57)=   "Column(7).Visible=0"
      Splits(0)._ColumnProps(58)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(59)=   "Column(7).Button=1"
      Splits(0)._ColumnProps(60)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(61)=   "Column(8).Width=2725"
      Splits(0)._ColumnProps(62)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(63)=   "Column(8)._WidthInPix=2646"
      Splits(0)._ColumnProps(64)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(65)=   "Column(8)._ColStyle=20"
      Splits(0)._ColumnProps(66)=   "Column(8).Visible=0"
      Splits(0)._ColumnProps(67)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(68)=   "Column(8).Button=1"
      Splits(0)._ColumnProps(69)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(70)=   "Column(9).Width=3228"
      Splits(0)._ColumnProps(71)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(72)=   "Column(9)._WidthInPix=3149"
      Splits(0)._ColumnProps(73)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(74)=   "Column(9)._ColStyle=528"
      Splits(0)._ColumnProps(75)=   "Column(9).Visible=0"
      Splits(0)._ColumnProps(76)=   "Column(9).WrapText=1"
      Splits(0)._ColumnProps(77)=   "Column(9).Button=1"
      Splits(0)._ColumnProps(78)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(79)=   "Column(10).Width=3784"
      Splits(0)._ColumnProps(80)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(81)=   "Column(10)._WidthInPix=3704"
      Splits(0)._ColumnProps(82)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(83)=   "Column(10)._ColStyle=528"
      Splits(0)._ColumnProps(84)=   "Column(10).Visible=0"
      Splits(0)._ColumnProps(85)=   "Column(10).WrapText=1"
      Splits(0)._ColumnProps(86)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(87)=   "Column(11).Width=3254"
      Splits(0)._ColumnProps(88)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(89)=   "Column(11)._WidthInPix=3175"
      Splits(0)._ColumnProps(90)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(91)=   "Column(11).AllowSizing=0"
      Splits(0)._ColumnProps(92)=   "Column(11)._ColStyle=8720"
      Splits(0)._ColumnProps(93)=   "Column(11).Visible=0"
      Splits(0)._ColumnProps(94)=   "Column(11).WrapText=1"
      Splits(0)._ColumnProps(95)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(96)=   "Column(12).Width=3254"
      Splits(0)._ColumnProps(97)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(98)=   "Column(12)._WidthInPix=3175"
      Splits(0)._ColumnProps(99)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(100)=   "Column(12).AllowSizing=0"
      Splits(0)._ColumnProps(101)=   "Column(12)._ColStyle=20"
      Splits(0)._ColumnProps(102)=   "Column(12).Visible=0"
      Splits(0)._ColumnProps(103)=   "Column(12).WrapText=1"
      Splits(0)._ColumnProps(104)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(105)=   "Column(13).Width=1111"
      Splits(0)._ColumnProps(106)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(107)=   "Column(13)._WidthInPix=1032"
      Splits(0)._ColumnProps(108)=   "Column(13)._EditAlways=0"
      Splits(0)._ColumnProps(109)=   "Column(13).AllowSizing=0"
      Splits(0)._ColumnProps(110)=   "Column(13)._ColStyle=530"
      Splits(0)._ColumnProps(111)=   "Column(13).Visible=0"
      Splits(0)._ColumnProps(112)=   "Column(13).WrapText=1"
      Splits(0)._ColumnProps(113)=   "Column(13).Order=14"
      Splits(0)._ColumnProps(114)=   "Column(14).Width=1376"
      Splits(0)._ColumnProps(115)=   "Column(14).DividerColor=0"
      Splits(0)._ColumnProps(116)=   "Column(14)._WidthInPix=1296"
      Splits(0)._ColumnProps(117)=   "Column(14)._EditAlways=0"
      Splits(0)._ColumnProps(118)=   "Column(14).AllowSizing=0"
      Splits(0)._ColumnProps(119)=   "Column(14)._ColStyle=530"
      Splits(0)._ColumnProps(120)=   "Column(14).Visible=0"
      Splits(0)._ColumnProps(121)=   "Column(14).WrapText=1"
      Splits(0)._ColumnProps(122)=   "Column(14).Order=15"
      Splits(0)._ColumnProps(123)=   "Column(15).Width=1032"
      Splits(0)._ColumnProps(124)=   "Column(15).DividerColor=0"
      Splits(0)._ColumnProps(125)=   "Column(15)._WidthInPix=953"
      Splits(0)._ColumnProps(126)=   "Column(15)._EditAlways=0"
      Splits(0)._ColumnProps(127)=   "Column(15).AllowSizing=0"
      Splits(0)._ColumnProps(128)=   "Column(15)._ColStyle=530"
      Splits(0)._ColumnProps(129)=   "Column(15).Visible=0"
      Splits(0)._ColumnProps(130)=   "Column(15).WrapText=1"
      Splits(0)._ColumnProps(131)=   "Column(15).Order=16"
      Splits(0)._ColumnProps(132)=   "Column(16).Width=979"
      Splits(0)._ColumnProps(133)=   "Column(16).DividerColor=0"
      Splits(0)._ColumnProps(134)=   "Column(16)._WidthInPix=900"
      Splits(0)._ColumnProps(135)=   "Column(16)._EditAlways=0"
      Splits(0)._ColumnProps(136)=   "Column(16).AllowSizing=0"
      Splits(0)._ColumnProps(137)=   "Column(16)._ColStyle=530"
      Splits(0)._ColumnProps(138)=   "Column(16).Visible=0"
      Splits(0)._ColumnProps(139)=   "Column(16).WrapText=1"
      Splits(0)._ColumnProps(140)=   "Column(16).Order=17"
      Splits(0)._ColumnProps(141)=   "Column(17).Width=2725"
      Splits(0)._ColumnProps(142)=   "Column(17).DividerColor=0"
      Splits(0)._ColumnProps(143)=   "Column(17)._WidthInPix=2646"
      Splits(0)._ColumnProps(144)=   "Column(17)._EditAlways=0"
      Splits(0)._ColumnProps(145)=   "Column(17).AllowSizing=0"
      Splits(0)._ColumnProps(146)=   "Column(17)._ColStyle=20"
      Splits(0)._ColumnProps(147)=   "Column(17).Visible=0"
      Splits(0)._ColumnProps(148)=   "Column(17).WrapText=1"
      Splits(0)._ColumnProps(149)=   "Column(17).Order=18"
      Splits(0)._ColumnProps(150)=   "Column(17)._MinWidth=79406448"
      Splits(0)._ColumnProps(151)=   "Column(18).Width=2725"
      Splits(0)._ColumnProps(152)=   "Column(18).DividerColor=0"
      Splits(0)._ColumnProps(153)=   "Column(18)._WidthInPix=2646"
      Splits(0)._ColumnProps(154)=   "Column(18)._EditAlways=0"
      Splits(0)._ColumnProps(155)=   "Column(18).AllowSizing=0"
      Splits(0)._ColumnProps(156)=   "Column(18)._ColStyle=20"
      Splits(0)._ColumnProps(157)=   "Column(18).Visible=0"
      Splits(0)._ColumnProps(158)=   "Column(18).WrapText=1"
      Splits(0)._ColumnProps(159)=   "Column(18).Order=19"
      Splits(0)._ColumnProps(160)=   "Column(19).Width=2725"
      Splits(0)._ColumnProps(161)=   "Column(19).DividerColor=0"
      Splits(0)._ColumnProps(162)=   "Column(19)._WidthInPix=2646"
      Splits(0)._ColumnProps(163)=   "Column(19)._EditAlways=0"
      Splits(0)._ColumnProps(164)=   "Column(19).AllowSizing=0"
      Splits(0)._ColumnProps(165)=   "Column(19)._ColStyle=20"
      Splits(0)._ColumnProps(166)=   "Column(19).Visible=0"
      Splits(0)._ColumnProps(167)=   "Column(19).WrapText=1"
      Splits(0)._ColumnProps(168)=   "Column(19).Order=20"
      Splits(0)._ColumnProps(169)=   "Column(20).Width=2725"
      Splits(0)._ColumnProps(170)=   "Column(20).DividerColor=0"
      Splits(0)._ColumnProps(171)=   "Column(20)._WidthInPix=2646"
      Splits(0)._ColumnProps(172)=   "Column(20)._EditAlways=0"
      Splits(0)._ColumnProps(173)=   "Column(20)._ColStyle=20"
      Splits(0)._ColumnProps(174)=   "Column(20).Visible=0"
      Splits(0)._ColumnProps(175)=   "Column(20).WrapText=1"
      Splits(0)._ColumnProps(176)=   "Column(20).Order=21"
      Splits(0)._ColumnProps(177)=   "Column(21).Width=2725"
      Splits(0)._ColumnProps(178)=   "Column(21).DividerColor=0"
      Splits(0)._ColumnProps(179)=   "Column(21)._WidthInPix=2646"
      Splits(0)._ColumnProps(180)=   "Column(21)._EditAlways=0"
      Splits(0)._ColumnProps(181)=   "Column(21)._ColStyle=532"
      Splits(0)._ColumnProps(182)=   "Column(21).Visible=0"
      Splits(0)._ColumnProps(183)=   "Column(21).WrapText=1"
      Splits(0)._ColumnProps(184)=   "Column(21).Order=22"
      Splits(0)._ColumnProps(185)=   "Column(22).Width=2725"
      Splits(0)._ColumnProps(186)=   "Column(22).DividerColor=0"
      Splits(0)._ColumnProps(187)=   "Column(22)._WidthInPix=2646"
      Splits(0)._ColumnProps(188)=   "Column(22)._EditAlways=0"
      Splits(0)._ColumnProps(189)=   "Column(22)._ColStyle=20"
      Splits(0)._ColumnProps(190)=   "Column(22).Visible=0"
      Splits(0)._ColumnProps(191)=   "Column(22).WrapText=1"
      Splits(0)._ColumnProps(192)=   "Column(22).Order=23"
      Splits(0)._ColumnProps(193)=   "Column(23).Width=2725"
      Splits(0)._ColumnProps(194)=   "Column(23).DividerColor=0"
      Splits(0)._ColumnProps(195)=   "Column(23)._WidthInPix=2646"
      Splits(0)._ColumnProps(196)=   "Column(23)._EditAlways=0"
      Splits(0)._ColumnProps(197)=   "Column(23)._ColStyle=20"
      Splits(0)._ColumnProps(198)=   "Column(23).Visible=0"
      Splits(0)._ColumnProps(199)=   "Column(23).WrapText=1"
      Splits(0)._ColumnProps(200)=   "Column(23).Order=24"
      Splits(0)._ColumnProps(201)=   "Column(24).Width=2725"
      Splits(0)._ColumnProps(202)=   "Column(24).DividerColor=0"
      Splits(0)._ColumnProps(203)=   "Column(24)._WidthInPix=2646"
      Splits(0)._ColumnProps(204)=   "Column(24)._EditAlways=0"
      Splits(0)._ColumnProps(205)=   "Column(24)._ColStyle=20"
      Splits(0)._ColumnProps(206)=   "Column(24).Visible=0"
      Splits(0)._ColumnProps(207)=   "Column(24).WrapText=1"
      Splits(0)._ColumnProps(208)=   "Column(24).Order=25"
      Splits(0)._ColumnProps(209)=   "Column(25).Width=1773"
      Splits(0)._ColumnProps(210)=   "Column(25).DividerColor=0"
      Splits(0)._ColumnProps(211)=   "Column(25)._WidthInPix=1693"
      Splits(0)._ColumnProps(212)=   "Column(25)._EditAlways=0"
      Splits(0)._ColumnProps(213)=   "Column(25)._ColStyle=530"
      Splits(0)._ColumnProps(214)=   "Column(25).Visible=0"
      Splits(0)._ColumnProps(215)=   "Column(25).WrapText=1"
      Splits(0)._ColumnProps(216)=   "Column(25).Order=26"
      Splits(0)._ColumnProps(217)=   "Column(26).Width=1773"
      Splits(0)._ColumnProps(218)=   "Column(26).DividerColor=0"
      Splits(0)._ColumnProps(219)=   "Column(26)._WidthInPix=1693"
      Splits(0)._ColumnProps(220)=   "Column(26)._EditAlways=0"
      Splits(0)._ColumnProps(221)=   "Column(26)._ColStyle=530"
      Splits(0)._ColumnProps(222)=   "Column(26).Visible=0"
      Splits(0)._ColumnProps(223)=   "Column(26).WrapText=1"
      Splits(0)._ColumnProps(224)=   "Column(26).Order=27"
      Splits(0)._ColumnProps(225)=   "Column(27).Width=1773"
      Splits(0)._ColumnProps(226)=   "Column(27).DividerColor=0"
      Splits(0)._ColumnProps(227)=   "Column(27)._WidthInPix=1693"
      Splits(0)._ColumnProps(228)=   "Column(27)._EditAlways=0"
      Splits(0)._ColumnProps(229)=   "Column(27)._ColStyle=530"
      Splits(0)._ColumnProps(230)=   "Column(27).Visible=0"
      Splits(0)._ColumnProps(231)=   "Column(27).WrapText=1"
      Splits(0)._ColumnProps(232)=   "Column(27).Order=28"
      Splits(0)._ColumnProps(233)=   "Column(28).Width=1323"
      Splits(0)._ColumnProps(234)=   "Column(28).DividerColor=0"
      Splits(0)._ColumnProps(235)=   "Column(28)._WidthInPix=1244"
      Splits(0)._ColumnProps(236)=   "Column(28)._EditAlways=0"
      Splits(0)._ColumnProps(237)=   "Column(28)._ColStyle=530"
      Splits(0)._ColumnProps(238)=   "Column(28).Visible=0"
      Splits(0)._ColumnProps(239)=   "Column(28).WrapText=1"
      Splits(0)._ColumnProps(240)=   "Column(28).Order=29"
      Splits(0)._ColumnProps(241)=   "Column(29).Width=1773"
      Splits(0)._ColumnProps(242)=   "Column(29).DividerColor=0"
      Splits(0)._ColumnProps(243)=   "Column(29)._WidthInPix=1693"
      Splits(0)._ColumnProps(244)=   "Column(29)._EditAlways=0"
      Splits(0)._ColumnProps(245)=   "Column(29)._ColStyle=532"
      Splits(0)._ColumnProps(246)=   "Column(29).Visible=0"
      Splits(0)._ColumnProps(247)=   "Column(29).WrapText=1"
      Splits(0)._ColumnProps(248)=   "Column(29).Order=30"
      Splits(0)._ColumnProps(249)=   "Column(30).Width=2725"
      Splits(0)._ColumnProps(250)=   "Column(30).DividerColor=0"
      Splits(0)._ColumnProps(251)=   "Column(30)._WidthInPix=2646"
      Splits(0)._ColumnProps(252)=   "Column(30)._EditAlways=0"
      Splits(0)._ColumnProps(253)=   "Column(30)._ColStyle=20"
      Splits(0)._ColumnProps(254)=   "Column(30).Visible=0"
      Splits(0)._ColumnProps(255)=   "Column(30).WrapText=1"
      Splits(0)._ColumnProps(256)=   "Column(30).Button=1"
      Splits(0)._ColumnProps(257)=   "Column(30).Order=31"
      Splits(0)._ColumnProps(258)=   "Column(31).Width=2725"
      Splits(0)._ColumnProps(259)=   "Column(31).DividerColor=0"
      Splits(0)._ColumnProps(260)=   "Column(31)._WidthInPix=2646"
      Splits(0)._ColumnProps(261)=   "Column(31)._EditAlways=0"
      Splits(0)._ColumnProps(262)=   "Column(31)._ColStyle=20"
      Splits(0)._ColumnProps(263)=   "Column(31).Visible=0"
      Splits(0)._ColumnProps(264)=   "Column(31).WrapText=1"
      Splits(0)._ColumnProps(265)=   "Column(31).Order=32"
      Splits(1)._UserFlags=   0
      Splits(1).ExtendRightColumn=   -1  'True
      Splits(1).MarqueeStyle=   4
      Splits(1).RecordSelectorWidth=   503
      Splits(1).DividerColor=   12632256
      Splits(1).SpringMode=   0   'False
      Splits(1)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(1)._ColumnProps(0)=   "Columns.Count=32"
      Splits(1)._ColumnProps(1)=   "Column(0).Width=1667"
      Splits(1)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(1)._ColumnProps(3)=   "Column(0)._WidthInPix=1588"
      Splits(1)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(1)._ColumnProps(5)=   "Column(0)._ColStyle=529"
      Splits(1)._ColumnProps(6)=   "Column(0).Visible=0"
      Splits(1)._ColumnProps(7)=   "Column(0).WrapText=1"
      Splits(1)._ColumnProps(8)=   "Column(0).Order=1"
      Splits(1)._ColumnProps(9)=   "Column(1).Width=847"
      Splits(1)._ColumnProps(10)=   "Column(1).DividerColor=0"
      Splits(1)._ColumnProps(11)=   "Column(1)._WidthInPix=767"
      Splits(1)._ColumnProps(12)=   "Column(1)._EditAlways=0"
      Splits(1)._ColumnProps(13)=   "Column(1)._ColStyle=529"
      Splits(1)._ColumnProps(14)=   "Column(1).Visible=0"
      Splits(1)._ColumnProps(15)=   "Column(1).WrapText=1"
      Splits(1)._ColumnProps(16)=   "Column(1).Order=2"
      Splits(1)._ColumnProps(17)=   "Column(2).Width=1138"
      Splits(1)._ColumnProps(18)=   "Column(2).DividerColor=0"
      Splits(1)._ColumnProps(19)=   "Column(2)._WidthInPix=1058"
      Splits(1)._ColumnProps(20)=   "Column(2)._EditAlways=0"
      Splits(1)._ColumnProps(21)=   "Column(2)._ColStyle=8721"
      Splits(1)._ColumnProps(22)=   "Column(2).Visible=0"
      Splits(1)._ColumnProps(23)=   "Column(2).WrapText=1"
      Splits(1)._ColumnProps(24)=   "Column(2).Order=3"
      Splits(1)._ColumnProps(25)=   "Column(3).Width=2646"
      Splits(1)._ColumnProps(26)=   "Column(3).DividerColor=0"
      Splits(1)._ColumnProps(27)=   "Column(3)._WidthInPix=2566"
      Splits(1)._ColumnProps(28)=   "Column(3)._EditAlways=0"
      Splits(1)._ColumnProps(29)=   "Column(3)._ColStyle=8720"
      Splits(1)._ColumnProps(30)=   "Column(3).Visible=0"
      Splits(1)._ColumnProps(31)=   "Column(3).WrapText=1"
      Splits(1)._ColumnProps(32)=   "Column(3).Order=4"
      Splits(1)._ColumnProps(33)=   "Column(4).Width=2037"
      Splits(1)._ColumnProps(34)=   "Column(4).DividerColor=0"
      Splits(1)._ColumnProps(35)=   "Column(4)._WidthInPix=1958"
      Splits(1)._ColumnProps(36)=   "Column(4)._EditAlways=0"
      Splits(1)._ColumnProps(37)=   "Column(4)._ColStyle=8978"
      Splits(1)._ColumnProps(38)=   "Column(4).Visible=0"
      Splits(1)._ColumnProps(39)=   "Column(4).WrapText=1"
      Splits(1)._ColumnProps(40)=   "Column(4).Order=5"
      Splits(1)._ColumnProps(41)=   "Column(5).Width=1323"
      Splits(1)._ColumnProps(42)=   "Column(5).DividerColor=0"
      Splits(1)._ColumnProps(43)=   "Column(5)._WidthInPix=1244"
      Splits(1)._ColumnProps(44)=   "Column(5)._EditAlways=0"
      Splits(1)._ColumnProps(45)=   "Column(5)._ColStyle=8978"
      Splits(1)._ColumnProps(46)=   "Column(5).Visible=0"
      Splits(1)._ColumnProps(47)=   "Column(5).WrapText=1"
      Splits(1)._ColumnProps(48)=   "Column(5).Order=6"
      Splits(1)._ColumnProps(49)=   "Column(6).Width=3704"
      Splits(1)._ColumnProps(50)=   "Column(6).DividerColor=0"
      Splits(1)._ColumnProps(51)=   "Column(6)._WidthInPix=3625"
      Splits(1)._ColumnProps(52)=   "Column(6)._EditAlways=0"
      Splits(1)._ColumnProps(53)=   "Column(6)._ColStyle=528"
      Splits(1)._ColumnProps(54)=   "Column(6).Visible=0"
      Splits(1)._ColumnProps(55)=   "Column(6).WrapText=1"
      Splits(1)._ColumnProps(56)=   "Column(6).Button=1"
      Splits(1)._ColumnProps(57)=   "Column(6).Order=7"
      Splits(1)._ColumnProps(58)=   "Column(7).Width=2725"
      Splits(1)._ColumnProps(59)=   "Column(7).DividerColor=0"
      Splits(1)._ColumnProps(60)=   "Column(7)._WidthInPix=2646"
      Splits(1)._ColumnProps(61)=   "Column(7)._EditAlways=0"
      Splits(1)._ColumnProps(62)=   "Column(7)._ColStyle=131092"
      Splits(1)._ColumnProps(63)=   "Column(7).WrapText=1"
      Splits(1)._ColumnProps(64)=   "Column(7).Button=1"
      Splits(1)._ColumnProps(65)=   "Column(7).Order=8"
      Splits(1)._ColumnProps(66)=   "Column(8).Width=2725"
      Splits(1)._ColumnProps(67)=   "Column(8).DividerColor=0"
      Splits(1)._ColumnProps(68)=   "Column(8)._WidthInPix=2646"
      Splits(1)._ColumnProps(69)=   "Column(8)._EditAlways=0"
      Splits(1)._ColumnProps(70)=   "Column(8)._ColStyle=532"
      Splits(1)._ColumnProps(71)=   "Column(8).WrapText=1"
      Splits(1)._ColumnProps(72)=   "Column(8).Button=1"
      Splits(1)._ColumnProps(73)=   "Column(8).Order=9"
      Splits(1)._ColumnProps(74)=   "Column(9).Width=3228"
      Splits(1)._ColumnProps(75)=   "Column(9).DividerColor=0"
      Splits(1)._ColumnProps(76)=   "Column(9)._WidthInPix=3149"
      Splits(1)._ColumnProps(77)=   "Column(9)._EditAlways=0"
      Splits(1)._ColumnProps(78)=   "Column(9)._ColStyle=528"
      Splits(1)._ColumnProps(79)=   "Column(9).WrapText=1"
      Splits(1)._ColumnProps(80)=   "Column(9).Button=1"
      Splits(1)._ColumnProps(81)=   "Column(9).Order=10"
      Splits(1)._ColumnProps(82)=   "Column(10).Width=3784"
      Splits(1)._ColumnProps(83)=   "Column(10).DividerColor=0"
      Splits(1)._ColumnProps(84)=   "Column(10)._WidthInPix=3704"
      Splits(1)._ColumnProps(85)=   "Column(10)._EditAlways=0"
      Splits(1)._ColumnProps(86)=   "Column(10)._ColStyle=528"
      Splits(1)._ColumnProps(87)=   "Column(10).WrapText=1"
      Splits(1)._ColumnProps(88)=   "Column(10).Order=11"
      Splits(1)._ColumnProps(89)=   "Column(11).Width=3254"
      Splits(1)._ColumnProps(90)=   "Column(11).DividerColor=0"
      Splits(1)._ColumnProps(91)=   "Column(11)._WidthInPix=3175"
      Splits(1)._ColumnProps(92)=   "Column(11)._EditAlways=0"
      Splits(1)._ColumnProps(93)=   "Column(11).AllowSizing=0"
      Splits(1)._ColumnProps(94)=   "Column(11)._ColStyle=8720"
      Splits(1)._ColumnProps(95)=   "Column(11).Visible=0"
      Splits(1)._ColumnProps(96)=   "Column(11).WrapText=1"
      Splits(1)._ColumnProps(97)=   "Column(11).Order=12"
      Splits(1)._ColumnProps(98)=   "Column(12).Width=3254"
      Splits(1)._ColumnProps(99)=   "Column(12).DividerColor=0"
      Splits(1)._ColumnProps(100)=   "Column(12)._WidthInPix=3175"
      Splits(1)._ColumnProps(101)=   "Column(12)._EditAlways=0"
      Splits(1)._ColumnProps(102)=   "Column(12).AllowSizing=0"
      Splits(1)._ColumnProps(103)=   "Column(12)._ColStyle=20"
      Splits(1)._ColumnProps(104)=   "Column(12).Visible=0"
      Splits(1)._ColumnProps(105)=   "Column(12).WrapText=1"
      Splits(1)._ColumnProps(106)=   "Column(12).Order=13"
      Splits(1)._ColumnProps(107)=   "Column(13).Width=1111"
      Splits(1)._ColumnProps(108)=   "Column(13).DividerColor=0"
      Splits(1)._ColumnProps(109)=   "Column(13)._WidthInPix=1032"
      Splits(1)._ColumnProps(110)=   "Column(13)._EditAlways=0"
      Splits(1)._ColumnProps(111)=   "Column(13).AllowSizing=0"
      Splits(1)._ColumnProps(112)=   "Column(13)._ColStyle=530"
      Splits(1)._ColumnProps(113)=   "Column(13).WrapText=1"
      Splits(1)._ColumnProps(114)=   "Column(13).Order=14"
      Splits(1)._ColumnProps(115)=   "Column(14).Width=1376"
      Splits(1)._ColumnProps(116)=   "Column(14).DividerColor=0"
      Splits(1)._ColumnProps(117)=   "Column(14)._WidthInPix=1296"
      Splits(1)._ColumnProps(118)=   "Column(14)._EditAlways=0"
      Splits(1)._ColumnProps(119)=   "Column(14).AllowSizing=0"
      Splits(1)._ColumnProps(120)=   "Column(14)._ColStyle=530"
      Splits(1)._ColumnProps(121)=   "Column(14).WrapText=1"
      Splits(1)._ColumnProps(122)=   "Column(14).Order=15"
      Splits(1)._ColumnProps(123)=   "Column(15).Width=1244"
      Splits(1)._ColumnProps(124)=   "Column(15).DividerColor=0"
      Splits(1)._ColumnProps(125)=   "Column(15)._WidthInPix=1164"
      Splits(1)._ColumnProps(126)=   "Column(15)._EditAlways=0"
      Splits(1)._ColumnProps(127)=   "Column(15).AllowSizing=0"
      Splits(1)._ColumnProps(128)=   "Column(15)._ColStyle=530"
      Splits(1)._ColumnProps(129)=   "Column(15).WrapText=1"
      Splits(1)._ColumnProps(130)=   "Column(15).Order=16"
      Splits(1)._ColumnProps(131)=   "Column(16).Width=979"
      Splits(1)._ColumnProps(132)=   "Column(16).DividerColor=0"
      Splits(1)._ColumnProps(133)=   "Column(16)._WidthInPix=900"
      Splits(1)._ColumnProps(134)=   "Column(16)._EditAlways=0"
      Splits(1)._ColumnProps(135)=   "Column(16).AllowSizing=0"
      Splits(1)._ColumnProps(136)=   "Column(16)._ColStyle=530"
      Splits(1)._ColumnProps(137)=   "Column(16).WrapText=1"
      Splits(1)._ColumnProps(138)=   "Column(16).Order=17"
      Splits(1)._ColumnProps(139)=   "Column(17).Width=2725"
      Splits(1)._ColumnProps(140)=   "Column(17).DividerColor=0"
      Splits(1)._ColumnProps(141)=   "Column(17)._WidthInPix=2646"
      Splits(1)._ColumnProps(142)=   "Column(17)._EditAlways=0"
      Splits(1)._ColumnProps(143)=   "Column(17).AllowSizing=0"
      Splits(1)._ColumnProps(144)=   "Column(17)._ColStyle=20"
      Splits(1)._ColumnProps(145)=   "Column(17).Visible=0"
      Splits(1)._ColumnProps(146)=   "Column(17).WrapText=1"
      Splits(1)._ColumnProps(147)=   "Column(17).Order=18"
      Splits(1)._ColumnProps(148)=   "Column(18).Width=2725"
      Splits(1)._ColumnProps(149)=   "Column(18).DividerColor=0"
      Splits(1)._ColumnProps(150)=   "Column(18)._WidthInPix=2646"
      Splits(1)._ColumnProps(151)=   "Column(18)._EditAlways=0"
      Splits(1)._ColumnProps(152)=   "Column(18).AllowSizing=0"
      Splits(1)._ColumnProps(153)=   "Column(18)._ColStyle=20"
      Splits(1)._ColumnProps(154)=   "Column(18).Visible=0"
      Splits(1)._ColumnProps(155)=   "Column(18).WrapText=1"
      Splits(1)._ColumnProps(156)=   "Column(18).Order=19"
      Splits(1)._ColumnProps(157)=   "Column(19).Width=2725"
      Splits(1)._ColumnProps(158)=   "Column(19).DividerColor=0"
      Splits(1)._ColumnProps(159)=   "Column(19)._WidthInPix=2646"
      Splits(1)._ColumnProps(160)=   "Column(19)._EditAlways=0"
      Splits(1)._ColumnProps(161)=   "Column(19).AllowSizing=0"
      Splits(1)._ColumnProps(162)=   "Column(19)._ColStyle=20"
      Splits(1)._ColumnProps(163)=   "Column(19).Visible=0"
      Splits(1)._ColumnProps(164)=   "Column(19).WrapText=1"
      Splits(1)._ColumnProps(165)=   "Column(19).Order=20"
      Splits(1)._ColumnProps(166)=   "Column(20).Width=2725"
      Splits(1)._ColumnProps(167)=   "Column(20).DividerColor=0"
      Splits(1)._ColumnProps(168)=   "Column(20)._WidthInPix=2646"
      Splits(1)._ColumnProps(169)=   "Column(20)._EditAlways=0"
      Splits(1)._ColumnProps(170)=   "Column(20)._ColStyle=20"
      Splits(1)._ColumnProps(171)=   "Column(20).Visible=0"
      Splits(1)._ColumnProps(172)=   "Column(20).WrapText=1"
      Splits(1)._ColumnProps(173)=   "Column(20).Order=21"
      Splits(1)._ColumnProps(174)=   "Column(21).Width=1402"
      Splits(1)._ColumnProps(175)=   "Column(21).DividerColor=0"
      Splits(1)._ColumnProps(176)=   "Column(21)._WidthInPix=1323"
      Splits(1)._ColumnProps(177)=   "Column(21)._EditAlways=0"
      Splits(1)._ColumnProps(178)=   "Column(21)._ColStyle=532"
      Splits(1)._ColumnProps(179)=   "Column(21).WrapText=1"
      Splits(1)._ColumnProps(180)=   "Column(21).Order=22"
      Splits(1)._ColumnProps(181)=   "Column(22).Width=2725"
      Splits(1)._ColumnProps(182)=   "Column(22).DividerColor=0"
      Splits(1)._ColumnProps(183)=   "Column(22)._WidthInPix=2646"
      Splits(1)._ColumnProps(184)=   "Column(22)._EditAlways=0"
      Splits(1)._ColumnProps(185)=   "Column(22)._ColStyle=20"
      Splits(1)._ColumnProps(186)=   "Column(22).WrapText=1"
      Splits(1)._ColumnProps(187)=   "Column(22).Order=23"
      Splits(1)._ColumnProps(188)=   "Column(23).Width=1773"
      Splits(1)._ColumnProps(189)=   "Column(23).DividerColor=0"
      Splits(1)._ColumnProps(190)=   "Column(23)._WidthInPix=1693"
      Splits(1)._ColumnProps(191)=   "Column(23)._EditAlways=0"
      Splits(1)._ColumnProps(192)=   "Column(23)._ColStyle=20"
      Splits(1)._ColumnProps(193)=   "Column(23).WrapText=1"
      Splits(1)._ColumnProps(194)=   "Column(23).Order=24"
      Splits(1)._ColumnProps(195)=   "Column(24).Width=1773"
      Splits(1)._ColumnProps(196)=   "Column(24).DividerColor=0"
      Splits(1)._ColumnProps(197)=   "Column(24)._WidthInPix=1693"
      Splits(1)._ColumnProps(198)=   "Column(24)._EditAlways=0"
      Splits(1)._ColumnProps(199)=   "Column(24)._ColStyle=20"
      Splits(1)._ColumnProps(200)=   "Column(24).WrapText=1"
      Splits(1)._ColumnProps(201)=   "Column(24).Order=25"
      Splits(1)._ColumnProps(202)=   "Column(25).Width=1773"
      Splits(1)._ColumnProps(203)=   "Column(25).DividerColor=0"
      Splits(1)._ColumnProps(204)=   "Column(25)._WidthInPix=1693"
      Splits(1)._ColumnProps(205)=   "Column(25)._EditAlways=0"
      Splits(1)._ColumnProps(206)=   "Column(25)._ColStyle=530"
      Splits(1)._ColumnProps(207)=   "Column(25).WrapText=1"
      Splits(1)._ColumnProps(208)=   "Column(25).Order=26"
      Splits(1)._ColumnProps(209)=   "Column(26).Width=1773"
      Splits(1)._ColumnProps(210)=   "Column(26).DividerColor=0"
      Splits(1)._ColumnProps(211)=   "Column(26)._WidthInPix=1693"
      Splits(1)._ColumnProps(212)=   "Column(26)._EditAlways=0"
      Splits(1)._ColumnProps(213)=   "Column(26)._ColStyle=530"
      Splits(1)._ColumnProps(214)=   "Column(26).WrapText=1"
      Splits(1)._ColumnProps(215)=   "Column(26).Order=27"
      Splits(1)._ColumnProps(216)=   "Column(27).Width=1773"
      Splits(1)._ColumnProps(217)=   "Column(27).DividerColor=0"
      Splits(1)._ColumnProps(218)=   "Column(27)._WidthInPix=1693"
      Splits(1)._ColumnProps(219)=   "Column(27)._EditAlways=0"
      Splits(1)._ColumnProps(220)=   "Column(27)._ColStyle=530"
      Splits(1)._ColumnProps(221)=   "Column(27).WrapText=1"
      Splits(1)._ColumnProps(222)=   "Column(27).Order=28"
      Splits(1)._ColumnProps(223)=   "Column(28).Width=1323"
      Splits(1)._ColumnProps(224)=   "Column(28).DividerColor=0"
      Splits(1)._ColumnProps(225)=   "Column(28)._WidthInPix=1244"
      Splits(1)._ColumnProps(226)=   "Column(28)._EditAlways=0"
      Splits(1)._ColumnProps(227)=   "Column(28)._ColStyle=530"
      Splits(1)._ColumnProps(228)=   "Column(28).WrapText=1"
      Splits(1)._ColumnProps(229)=   "Column(28).Order=29"
      Splits(1)._ColumnProps(230)=   "Column(29).Width=2646"
      Splits(1)._ColumnProps(231)=   "Column(29).DividerColor=0"
      Splits(1)._ColumnProps(232)=   "Column(29)._WidthInPix=2566"
      Splits(1)._ColumnProps(233)=   "Column(29)._EditAlways=0"
      Splits(1)._ColumnProps(234)=   "Column(29)._ColStyle=532"
      Splits(1)._ColumnProps(235)=   "Column(29).WrapText=1"
      Splits(1)._ColumnProps(236)=   "Column(29).Order=30"
      Splits(1)._ColumnProps(237)=   "Column(30).Width=2725"
      Splits(1)._ColumnProps(238)=   "Column(30).DividerColor=0"
      Splits(1)._ColumnProps(239)=   "Column(30)._WidthInPix=2646"
      Splits(1)._ColumnProps(240)=   "Column(30)._EditAlways=0"
      Splits(1)._ColumnProps(241)=   "Column(30)._ColStyle=20"
      Splits(1)._ColumnProps(242)=   "Column(30).WrapText=1"
      Splits(1)._ColumnProps(243)=   "Column(30).Button=1"
      Splits(1)._ColumnProps(244)=   "Column(30).Order=31"
      Splits(1)._ColumnProps(245)=   "Column(31).Width=2725"
      Splits(1)._ColumnProps(246)=   "Column(31).DividerColor=0"
      Splits(1)._ColumnProps(247)=   "Column(31)._WidthInPix=2646"
      Splits(1)._ColumnProps(248)=   "Column(31)._EditAlways=0"
      Splits(1)._ColumnProps(249)=   "Column(31)._ColStyle=20"
      Splits(1)._ColumnProps(250)=   "Column(31).WrapText=1"
      Splits(1)._ColumnProps(251)=   "Column(31).Order=32"
      Splits.Count    =   2
      PrintInfos(0)._StateFlags=   3
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      DataMode        =   4
      DefColWidth     =   0
      HeadLines       =   2
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   12632256
      RowDividerColor =   12632256
      RowSubDividerColor=   12632256
      DirectionAfterEnter=   1
      MaxRows         =   250000
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
      _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
      _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(14)  =   ":id=3,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(15)  =   ":id=3,.fontname=MS Sans Serif"
      _StyleDefs(16)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(17)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
      _StyleDefs(18)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(19)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(20)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(21)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(22)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
      _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
      _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
      _StyleDefs(27)  =   "Splits(0).FooterStyle:id=15,.parent=3"
      _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
      _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
      _StyleDefs(30)  =   "Splits(0).EditorStyle:id=17,.parent=7"
      _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8,.bgcolor=&H0&"
      _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
      _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
      _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
      _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.alignment=2"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14,.alignment=2"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=46,.parent=13,.alignment=2"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=43,.parent=14,.alignment=2"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=44,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=45,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=50,.parent=13,.alignment=2,.locked=-1"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=47,.parent=14,.alignment=2"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=48,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=49,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=58,.parent=13,.alignment=0,.locked=-1"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=55,.parent=14,.alignment=2"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=56,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=57,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=62,.parent=13,.alignment=1,.locked=-1"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=59,.parent=14,.alignment=2"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=60,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=61,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=66,.parent=13,.alignment=1,.locked=-1"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=63,.parent=14,.alignment=2,.valignment=2"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=64,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=65,.parent=17"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=70,.parent=13,.alignment=0,.locked=0"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=67,.parent=14,.alignment=2"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=68,.parent=15"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=69,.parent=17"
      _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=110,.parent=13"
      _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=107,.parent=14"
      _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=108,.parent=15"
      _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=109,.parent=17"
      _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=114,.parent=13"
      _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=111,.parent=14"
      _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=112,.parent=15"
      _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=113,.parent=17"
      _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=74,.parent=13,.alignment=0,.locked=0"
      _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=71,.parent=14,.alignment=2"
      _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=72,.parent=15"
      _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=73,.parent=17"
      _StyleDefs(76)  =   "Splits(0).Columns(10).Style:id=78,.parent=13,.alignment=0,.locked=0"
      _StyleDefs(77)  =   "Splits(0).Columns(10).HeadingStyle:id=75,.parent=14,.alignment=2"
      _StyleDefs(78)  =   "Splits(0).Columns(10).FooterStyle:id=76,.parent=15"
      _StyleDefs(79)  =   "Splits(0).Columns(10).EditorStyle:id=77,.parent=17"
      _StyleDefs(80)  =   "Splits(0).Columns(11).Style:id=82,.parent=13,.alignment=0,.locked=-1"
      _StyleDefs(81)  =   "Splits(0).Columns(11).HeadingStyle:id=79,.parent=14,.alignment=2"
      _StyleDefs(82)  =   "Splits(0).Columns(11).FooterStyle:id=80,.parent=15"
      _StyleDefs(83)  =   "Splits(0).Columns(11).EditorStyle:id=81,.parent=17"
      _StyleDefs(84)  =   "Splits(0).Columns(12).Style:id=86,.parent=13"
      _StyleDefs(85)  =   "Splits(0).Columns(12).HeadingStyle:id=83,.parent=14"
      _StyleDefs(86)  =   "Splits(0).Columns(12).FooterStyle:id=84,.parent=15"
      _StyleDefs(87)  =   "Splits(0).Columns(12).EditorStyle:id=85,.parent=17"
      _StyleDefs(88)  =   "Splits(0).Columns(13).Style:id=32,.parent=13,.alignment=1"
      _StyleDefs(89)  =   "Splits(0).Columns(13).HeadingStyle:id=29,.parent=14,.alignment=2"
      _StyleDefs(90)  =   "Splits(0).Columns(13).FooterStyle:id=30,.parent=15"
      _StyleDefs(91)  =   "Splits(0).Columns(13).EditorStyle:id=31,.parent=17"
      _StyleDefs(92)  =   "Splits(0).Columns(14).Style:id=54,.parent=13,.alignment=1"
      _StyleDefs(93)  =   "Splits(0).Columns(14).HeadingStyle:id=51,.parent=14,.alignment=2"
      _StyleDefs(94)  =   "Splits(0).Columns(14).FooterStyle:id=52,.parent=15"
      _StyleDefs(95)  =   "Splits(0).Columns(14).EditorStyle:id=53,.parent=17"
      _StyleDefs(96)  =   "Splits(0).Columns(15).Style:id=90,.parent=13,.alignment=1"
      _StyleDefs(97)  =   "Splits(0).Columns(15).HeadingStyle:id=87,.parent=14,.alignment=2"
      _StyleDefs(98)  =   "Splits(0).Columns(15).FooterStyle:id=88,.parent=15"
      _StyleDefs(99)  =   "Splits(0).Columns(15).EditorStyle:id=89,.parent=17"
      _StyleDefs(100) =   "Splits(0).Columns(16).Style:id=94,.parent=13,.alignment=1"
      _StyleDefs(101) =   "Splits(0).Columns(16).HeadingStyle:id=91,.parent=14,.alignment=2"
      _StyleDefs(102) =   "Splits(0).Columns(16).FooterStyle:id=92,.parent=15"
      _StyleDefs(103) =   "Splits(0).Columns(16).EditorStyle:id=93,.parent=17"
      _StyleDefs(104) =   "Splits(0).Columns(17).Style:id=98,.parent=13"
      _StyleDefs(105) =   "Splits(0).Columns(17).HeadingStyle:id=95,.parent=14"
      _StyleDefs(106) =   "Splits(0).Columns(17).FooterStyle:id=96,.parent=15"
      _StyleDefs(107) =   "Splits(0).Columns(17).EditorStyle:id=97,.parent=17"
      _StyleDefs(108) =   "Splits(0).Columns(18).Style:id=102,.parent=13"
      _StyleDefs(109) =   "Splits(0).Columns(18).HeadingStyle:id=99,.parent=14"
      _StyleDefs(110) =   "Splits(0).Columns(18).FooterStyle:id=100,.parent=15"
      _StyleDefs(111) =   "Splits(0).Columns(18).EditorStyle:id=101,.parent=17"
      _StyleDefs(112) =   "Splits(0).Columns(19).Style:id=106,.parent=13"
      _StyleDefs(113) =   "Splits(0).Columns(19).HeadingStyle:id=103,.parent=14"
      _StyleDefs(114) =   "Splits(0).Columns(19).FooterStyle:id=104,.parent=15"
      _StyleDefs(115) =   "Splits(0).Columns(19).EditorStyle:id=105,.parent=17"
      _StyleDefs(116) =   "Splits(0).Columns(20).Style:id=118,.parent=13"
      _StyleDefs(117) =   "Splits(0).Columns(20).HeadingStyle:id=115,.parent=14"
      _StyleDefs(118) =   "Splits(0).Columns(20).FooterStyle:id=116,.parent=15"
      _StyleDefs(119) =   "Splits(0).Columns(20).EditorStyle:id=117,.parent=17"
      _StyleDefs(120) =   "Splits(0).Columns(21).Style:id=122,.parent=13"
      _StyleDefs(121) =   "Splits(0).Columns(21).HeadingStyle:id=119,.parent=14,.alignment=2"
      _StyleDefs(122) =   "Splits(0).Columns(21).FooterStyle:id=120,.parent=15"
      _StyleDefs(123) =   "Splits(0).Columns(21).EditorStyle:id=121,.parent=17"
      _StyleDefs(124) =   "Splits(0).Columns(22).Style:id=126,.parent=13"
      _StyleDefs(125) =   "Splits(0).Columns(22).HeadingStyle:id=123,.parent=14"
      _StyleDefs(126) =   "Splits(0).Columns(22).FooterStyle:id=124,.parent=15"
      _StyleDefs(127) =   "Splits(0).Columns(22).EditorStyle:id=125,.parent=17"
      _StyleDefs(128) =   "Splits(0).Columns(23).Style:id=274,.parent=13"
      _StyleDefs(129) =   "Splits(0).Columns(23).HeadingStyle:id=271,.parent=14"
      _StyleDefs(130) =   "Splits(0).Columns(23).FooterStyle:id=272,.parent=15"
      _StyleDefs(131) =   "Splits(0).Columns(23).EditorStyle:id=273,.parent=17"
      _StyleDefs(132) =   "Splits(0).Columns(24).Style:id=282,.parent=13"
      _StyleDefs(133) =   "Splits(0).Columns(24).HeadingStyle:id=279,.parent=14"
      _StyleDefs(134) =   "Splits(0).Columns(24).FooterStyle:id=280,.parent=15"
      _StyleDefs(135) =   "Splits(0).Columns(24).EditorStyle:id=281,.parent=17"
      _StyleDefs(136) =   "Splits(0).Columns(25).Style:id=130,.parent=13,.alignment=1"
      _StyleDefs(137) =   "Splits(0).Columns(25).HeadingStyle:id=127,.parent=14,.alignment=2"
      _StyleDefs(138) =   "Splits(0).Columns(25).FooterStyle:id=128,.parent=15"
      _StyleDefs(139) =   "Splits(0).Columns(25).EditorStyle:id=129,.parent=17"
      _StyleDefs(140) =   "Splits(0).Columns(26).Style:id=134,.parent=13,.alignment=1"
      _StyleDefs(141) =   "Splits(0).Columns(26).HeadingStyle:id=131,.parent=14,.alignment=2"
      _StyleDefs(142) =   "Splits(0).Columns(26).FooterStyle:id=132,.parent=15"
      _StyleDefs(143) =   "Splits(0).Columns(26).EditorStyle:id=133,.parent=17"
      _StyleDefs(144) =   "Splits(0).Columns(27).Style:id=138,.parent=13,.alignment=1"
      _StyleDefs(145) =   "Splits(0).Columns(27).HeadingStyle:id=135,.parent=14,.alignment=2"
      _StyleDefs(146) =   "Splits(0).Columns(27).FooterStyle:id=136,.parent=15"
      _StyleDefs(147) =   "Splits(0).Columns(27).EditorStyle:id=137,.parent=17"
      _StyleDefs(148) =   "Splits(0).Columns(28).Style:id=142,.parent=13,.alignment=1"
      _StyleDefs(149) =   "Splits(0).Columns(28).HeadingStyle:id=139,.parent=14,.alignment=2"
      _StyleDefs(150) =   "Splits(0).Columns(28).FooterStyle:id=140,.parent=15"
      _StyleDefs(151) =   "Splits(0).Columns(28).EditorStyle:id=141,.parent=17"
      _StyleDefs(152) =   "Splits(0).Columns(29).Style:id=146,.parent=13"
      _StyleDefs(153) =   "Splits(0).Columns(29).HeadingStyle:id=143,.parent=14,.alignment=2"
      _StyleDefs(154) =   "Splits(0).Columns(29).FooterStyle:id=144,.parent=15"
      _StyleDefs(155) =   "Splits(0).Columns(29).EditorStyle:id=145,.parent=17"
      _StyleDefs(156) =   "Splits(0).Columns(30).Style:id=290,.parent=13"
      _StyleDefs(157) =   "Splits(0).Columns(30).HeadingStyle:id=287,.parent=14"
      _StyleDefs(158) =   "Splits(0).Columns(30).FooterStyle:id=288,.parent=15"
      _StyleDefs(159) =   "Splits(0).Columns(30).EditorStyle:id=289,.parent=17"
      _StyleDefs(160) =   "Splits(0).Columns(31).Style:id=298,.parent=13"
      _StyleDefs(161) =   "Splits(0).Columns(31).HeadingStyle:id=295,.parent=14"
      _StyleDefs(162) =   "Splits(0).Columns(31).FooterStyle:id=296,.parent=15"
      _StyleDefs(163) =   "Splits(0).Columns(31).EditorStyle:id=297,.parent=17"
      _StyleDefs(164) =   "Splits(1).Style:id=147,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(165) =   "Splits(1).CaptionStyle:id=156,.parent=4"
      _StyleDefs(166) =   "Splits(1).HeadingStyle:id=148,.parent=2"
      _StyleDefs(167) =   "Splits(1).FooterStyle:id=149,.parent=3"
      _StyleDefs(168) =   "Splits(1).InactiveStyle:id=150,.parent=5"
      _StyleDefs(169) =   "Splits(1).SelectedStyle:id=152,.parent=6"
      _StyleDefs(170) =   "Splits(1).EditorStyle:id=151,.parent=7"
      _StyleDefs(171) =   "Splits(1).HighlightRowStyle:id=153,.parent=8,.bgcolor=&H0&"
      _StyleDefs(172) =   "Splits(1).EvenRowStyle:id=154,.parent=9"
      _StyleDefs(173) =   "Splits(1).OddRowStyle:id=155,.parent=10"
      _StyleDefs(174) =   "Splits(1).RecordSelectorStyle:id=157,.parent=11"
      _StyleDefs(175) =   "Splits(1).FilterBarStyle:id=158,.parent=12"
      _StyleDefs(176) =   "Splits(1).Columns(0).Style:id=162,.parent=147,.alignment=2"
      _StyleDefs(177) =   "Splits(1).Columns(0).HeadingStyle:id=159,.parent=148,.alignment=2"
      _StyleDefs(178) =   "Splits(1).Columns(0).FooterStyle:id=160,.parent=149"
      _StyleDefs(179) =   "Splits(1).Columns(0).EditorStyle:id=161,.parent=151"
      _StyleDefs(180) =   "Splits(1).Columns(1).Style:id=166,.parent=147,.alignment=2"
      _StyleDefs(181) =   "Splits(1).Columns(1).HeadingStyle:id=163,.parent=148,.alignment=2"
      _StyleDefs(182) =   "Splits(1).Columns(1).FooterStyle:id=164,.parent=149"
      _StyleDefs(183) =   "Splits(1).Columns(1).EditorStyle:id=165,.parent=151"
      _StyleDefs(184) =   "Splits(1).Columns(2).Style:id=170,.parent=147,.alignment=2,.locked=-1"
      _StyleDefs(185) =   "Splits(1).Columns(2).HeadingStyle:id=167,.parent=148,.alignment=2"
      _StyleDefs(186) =   "Splits(1).Columns(2).FooterStyle:id=168,.parent=149"
      _StyleDefs(187) =   "Splits(1).Columns(2).EditorStyle:id=169,.parent=151"
      _StyleDefs(188) =   "Splits(1).Columns(3).Style:id=174,.parent=147,.alignment=0,.locked=-1"
      _StyleDefs(189) =   "Splits(1).Columns(3).HeadingStyle:id=171,.parent=148,.alignment=2"
      _StyleDefs(190) =   "Splits(1).Columns(3).FooterStyle:id=172,.parent=149"
      _StyleDefs(191) =   "Splits(1).Columns(3).EditorStyle:id=173,.parent=151"
      _StyleDefs(192) =   "Splits(1).Columns(4).Style:id=178,.parent=147,.alignment=1,.locked=-1"
      _StyleDefs(193) =   "Splits(1).Columns(4).HeadingStyle:id=175,.parent=148,.alignment=1"
      _StyleDefs(194) =   "Splits(1).Columns(4).FooterStyle:id=176,.parent=149"
      _StyleDefs(195) =   "Splits(1).Columns(4).EditorStyle:id=177,.parent=151"
      _StyleDefs(196) =   "Splits(1).Columns(5).Style:id=182,.parent=147,.alignment=1,.locked=-1"
      _StyleDefs(197) =   "Splits(1).Columns(5).HeadingStyle:id=179,.parent=148,.alignment=1"
      _StyleDefs(198) =   "Splits(1).Columns(5).FooterStyle:id=180,.parent=149"
      _StyleDefs(199) =   "Splits(1).Columns(5).EditorStyle:id=181,.parent=151"
      _StyleDefs(200) =   "Splits(1).Columns(6).Style:id=186,.parent=147,.alignment=0,.locked=0"
      _StyleDefs(201) =   "Splits(1).Columns(6).HeadingStyle:id=183,.parent=148,.alignment=2"
      _StyleDefs(202) =   "Splits(1).Columns(6).FooterStyle:id=184,.parent=149"
      _StyleDefs(203) =   "Splits(1).Columns(6).EditorStyle:id=185,.parent=151"
      _StyleDefs(204) =   "Splits(1).Columns(7).Style:id=190,.parent=147"
      _StyleDefs(205) =   "Splits(1).Columns(7).HeadingStyle:id=187,.parent=148"
      _StyleDefs(206) =   "Splits(1).Columns(7).FooterStyle:id=188,.parent=149,.alignment=2"
      _StyleDefs(207) =   "Splits(1).Columns(7).EditorStyle:id=189,.parent=151"
      _StyleDefs(208) =   "Splits(1).Columns(8).Style:id=194,.parent=147"
      _StyleDefs(209) =   "Splits(1).Columns(8).HeadingStyle:id=191,.parent=148,.alignment=2"
      _StyleDefs(210) =   "Splits(1).Columns(8).FooterStyle:id=192,.parent=149"
      _StyleDefs(211) =   "Splits(1).Columns(8).EditorStyle:id=193,.parent=151"
      _StyleDefs(212) =   "Splits(1).Columns(9).Style:id=198,.parent=147,.alignment=0,.locked=0"
      _StyleDefs(213) =   "Splits(1).Columns(9).HeadingStyle:id=195,.parent=148,.alignment=2"
      _StyleDefs(214) =   "Splits(1).Columns(9).FooterStyle:id=196,.parent=149"
      _StyleDefs(215) =   "Splits(1).Columns(9).EditorStyle:id=197,.parent=151"
      _StyleDefs(216) =   "Splits(1).Columns(10).Style:id=202,.parent=147,.alignment=0,.locked=0"
      _StyleDefs(217) =   "Splits(1).Columns(10).HeadingStyle:id=199,.parent=148,.alignment=2"
      _StyleDefs(218) =   "Splits(1).Columns(10).FooterStyle:id=200,.parent=149"
      _StyleDefs(219) =   "Splits(1).Columns(10).EditorStyle:id=201,.parent=151"
      _StyleDefs(220) =   "Splits(1).Columns(11).Style:id=206,.parent=147,.alignment=0,.locked=-1"
      _StyleDefs(221) =   "Splits(1).Columns(11).HeadingStyle:id=203,.parent=148,.alignment=2"
      _StyleDefs(222) =   "Splits(1).Columns(11).FooterStyle:id=204,.parent=149"
      _StyleDefs(223) =   "Splits(1).Columns(11).EditorStyle:id=205,.parent=151"
      _StyleDefs(224) =   "Splits(1).Columns(12).Style:id=210,.parent=147"
      _StyleDefs(225) =   "Splits(1).Columns(12).HeadingStyle:id=207,.parent=148"
      _StyleDefs(226) =   "Splits(1).Columns(12).FooterStyle:id=208,.parent=149"
      _StyleDefs(227) =   "Splits(1).Columns(12).EditorStyle:id=209,.parent=151"
      _StyleDefs(228) =   "Splits(1).Columns(13).Style:id=214,.parent=147,.alignment=1"
      _StyleDefs(229) =   "Splits(1).Columns(13).HeadingStyle:id=211,.parent=148,.alignment=2"
      _StyleDefs(230) =   "Splits(1).Columns(13).FooterStyle:id=212,.parent=149"
      _StyleDefs(231) =   "Splits(1).Columns(13).EditorStyle:id=213,.parent=151"
      _StyleDefs(232) =   "Splits(1).Columns(14).Style:id=218,.parent=147,.alignment=1"
      _StyleDefs(233) =   "Splits(1).Columns(14).HeadingStyle:id=215,.parent=148,.alignment=2"
      _StyleDefs(234) =   "Splits(1).Columns(14).FooterStyle:id=216,.parent=149"
      _StyleDefs(235) =   "Splits(1).Columns(14).EditorStyle:id=217,.parent=151"
      _StyleDefs(236) =   "Splits(1).Columns(15).Style:id=222,.parent=147,.alignment=1"
      _StyleDefs(237) =   "Splits(1).Columns(15).HeadingStyle:id=219,.parent=148,.alignment=2"
      _StyleDefs(238) =   "Splits(1).Columns(15).FooterStyle:id=220,.parent=149"
      _StyleDefs(239) =   "Splits(1).Columns(15).EditorStyle:id=221,.parent=151"
      _StyleDefs(240) =   "Splits(1).Columns(16).Style:id=226,.parent=147,.alignment=1"
      _StyleDefs(241) =   "Splits(1).Columns(16).HeadingStyle:id=223,.parent=148,.alignment=2"
      _StyleDefs(242) =   "Splits(1).Columns(16).FooterStyle:id=224,.parent=149"
      _StyleDefs(243) =   "Splits(1).Columns(16).EditorStyle:id=225,.parent=151"
      _StyleDefs(244) =   "Splits(1).Columns(17).Style:id=230,.parent=147"
      _StyleDefs(245) =   "Splits(1).Columns(17).HeadingStyle:id=227,.parent=148"
      _StyleDefs(246) =   "Splits(1).Columns(17).FooterStyle:id=228,.parent=149"
      _StyleDefs(247) =   "Splits(1).Columns(17).EditorStyle:id=229,.parent=151"
      _StyleDefs(248) =   "Splits(1).Columns(18).Style:id=234,.parent=147"
      _StyleDefs(249) =   "Splits(1).Columns(18).HeadingStyle:id=231,.parent=148"
      _StyleDefs(250) =   "Splits(1).Columns(18).FooterStyle:id=232,.parent=149"
      _StyleDefs(251) =   "Splits(1).Columns(18).EditorStyle:id=233,.parent=151"
      _StyleDefs(252) =   "Splits(1).Columns(19).Style:id=238,.parent=147"
      _StyleDefs(253) =   "Splits(1).Columns(19).HeadingStyle:id=235,.parent=148"
      _StyleDefs(254) =   "Splits(1).Columns(19).FooterStyle:id=236,.parent=149"
      _StyleDefs(255) =   "Splits(1).Columns(19).EditorStyle:id=237,.parent=151"
      _StyleDefs(256) =   "Splits(1).Columns(20).Style:id=242,.parent=147"
      _StyleDefs(257) =   "Splits(1).Columns(20).HeadingStyle:id=239,.parent=148"
      _StyleDefs(258) =   "Splits(1).Columns(20).FooterStyle:id=240,.parent=149"
      _StyleDefs(259) =   "Splits(1).Columns(20).EditorStyle:id=241,.parent=151"
      _StyleDefs(260) =   "Splits(1).Columns(21).Style:id=246,.parent=147"
      _StyleDefs(261) =   "Splits(1).Columns(21).HeadingStyle:id=243,.parent=148,.alignment=2"
      _StyleDefs(262) =   "Splits(1).Columns(21).FooterStyle:id=244,.parent=149"
      _StyleDefs(263) =   "Splits(1).Columns(21).EditorStyle:id=245,.parent=151"
      _StyleDefs(264) =   "Splits(1).Columns(22).Style:id=250,.parent=147"
      _StyleDefs(265) =   "Splits(1).Columns(22).HeadingStyle:id=247,.parent=148"
      _StyleDefs(266) =   "Splits(1).Columns(22).FooterStyle:id=248,.parent=149"
      _StyleDefs(267) =   "Splits(1).Columns(22).EditorStyle:id=249,.parent=151"
      _StyleDefs(268) =   "Splits(1).Columns(23).Style:id=278,.parent=147"
      _StyleDefs(269) =   "Splits(1).Columns(23).HeadingStyle:id=275,.parent=148"
      _StyleDefs(270) =   "Splits(1).Columns(23).FooterStyle:id=276,.parent=149"
      _StyleDefs(271) =   "Splits(1).Columns(23).EditorStyle:id=277,.parent=151"
      _StyleDefs(272) =   "Splits(1).Columns(24).Style:id=286,.parent=147"
      _StyleDefs(273) =   "Splits(1).Columns(24).HeadingStyle:id=283,.parent=148"
      _StyleDefs(274) =   "Splits(1).Columns(24).FooterStyle:id=284,.parent=149"
      _StyleDefs(275) =   "Splits(1).Columns(24).EditorStyle:id=285,.parent=151"
      _StyleDefs(276) =   "Splits(1).Columns(25).Style:id=254,.parent=147,.alignment=1"
      _StyleDefs(277) =   "Splits(1).Columns(25).HeadingStyle:id=251,.parent=148,.alignment=2"
      _StyleDefs(278) =   "Splits(1).Columns(25).FooterStyle:id=252,.parent=149"
      _StyleDefs(279) =   "Splits(1).Columns(25).EditorStyle:id=253,.parent=151"
      _StyleDefs(280) =   "Splits(1).Columns(26).Style:id=258,.parent=147,.alignment=1"
      _StyleDefs(281) =   "Splits(1).Columns(26).HeadingStyle:id=255,.parent=148,.alignment=2"
      _StyleDefs(282) =   "Splits(1).Columns(26).FooterStyle:id=256,.parent=149"
      _StyleDefs(283) =   "Splits(1).Columns(26).EditorStyle:id=257,.parent=151"
      _StyleDefs(284) =   "Splits(1).Columns(27).Style:id=262,.parent=147,.alignment=1"
      _StyleDefs(285) =   "Splits(1).Columns(27).HeadingStyle:id=259,.parent=148,.alignment=2"
      _StyleDefs(286) =   "Splits(1).Columns(27).FooterStyle:id=260,.parent=149"
      _StyleDefs(287) =   "Splits(1).Columns(27).EditorStyle:id=261,.parent=151"
      _StyleDefs(288) =   "Splits(1).Columns(28).Style:id=266,.parent=147,.alignment=1"
      _StyleDefs(289) =   "Splits(1).Columns(28).HeadingStyle:id=263,.parent=148,.alignment=2"
      _StyleDefs(290) =   "Splits(1).Columns(28).FooterStyle:id=264,.parent=149"
      _StyleDefs(291) =   "Splits(1).Columns(28).EditorStyle:id=265,.parent=151"
      _StyleDefs(292) =   "Splits(1).Columns(29).Style:id=270,.parent=147"
      _StyleDefs(293) =   "Splits(1).Columns(29).HeadingStyle:id=267,.parent=148,.alignment=2"
      _StyleDefs(294) =   "Splits(1).Columns(29).FooterStyle:id=268,.parent=149"
      _StyleDefs(295) =   "Splits(1).Columns(29).EditorStyle:id=269,.parent=151"
      _StyleDefs(296) =   "Splits(1).Columns(30).Style:id=294,.parent=147"
      _StyleDefs(297) =   "Splits(1).Columns(30).HeadingStyle:id=291,.parent=148"
      _StyleDefs(298) =   "Splits(1).Columns(30).FooterStyle:id=292,.parent=149"
      _StyleDefs(299) =   "Splits(1).Columns(30).EditorStyle:id=293,.parent=151"
      _StyleDefs(300) =   "Splits(1).Columns(31).Style:id=302,.parent=147"
      _StyleDefs(301) =   "Splits(1).Columns(31).HeadingStyle:id=299,.parent=148"
      _StyleDefs(302) =   "Splits(1).Columns(31).FooterStyle:id=300,.parent=149"
      _StyleDefs(303) =   "Splits(1).Columns(31).EditorStyle:id=301,.parent=151"
      _StyleDefs(304) =   "Named:id=33:Normal"
      _StyleDefs(305) =   ":id=33,.parent=0"
      _StyleDefs(306) =   "Named:id=34:Heading"
      _StyleDefs(307) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(308) =   ":id=34,.wraptext=-1"
      _StyleDefs(309) =   "Named:id=35:Footing"
      _StyleDefs(310) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(311) =   "Named:id=36:Selected"
      _StyleDefs(312) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(313) =   "Named:id=37:Caption"
      _StyleDefs(314) =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(315) =   "Named:id=38:HighlightRow"
      _StyleDefs(316) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(317) =   "Named:id=39:EvenRow"
      _StyleDefs(318) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(319) =   "Named:id=40:OddRow"
      _StyleDefs(320) =   ":id=40,.parent=33"
      _StyleDefs(321) =   "Named:id=41:RecordSelector"
      _StyleDefs(322) =   ":id=41,.parent=34"
      _StyleDefs(323) =   "Named:id=42:FilterBar"
      _StyleDefs(324) =   ":id=42,.parent=33"
   End
End
Attribute VB_Name = "TelaExpBancaria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Dim Vetor1 As New XArray
Dim CarregouGrid As Boolean 'Indica se o grid já foi carregado ou não
'*****************************************************************************************
'Variaveis que guardarão valores específicos de cada formulário
Dim PrimeiraVez As Boolean

Dim FRM_ContFil As Integer ' Contador que armazena o número de filtros ativos
Dim FRM_Ordem As String ' Nome do Campo que tem a chave da Tabela ativa
Dim FRM_Campos_Obrig As String ' Lista dos campos que são obrigatórios na tabela
Dim FRM_TipoVar As String ' Tipo do campo a ser filtrado
Dim FRM_FiltroOrig As String ' Indica os filtros determinados pelo próprio sistema
Dim FRM_FiltroAtual As String ' Indica o filtro atual da tabela corrente
Dim FRM_filtra_especial As Integer ' Indica se a tabela utilizada possui filtros pré-definidos pelo sistema em FiltroOrig
Dim FRM_Tem_Filtro As Boolean ' Informa se já foi relizado um filtro na tabela pelo usuário
Dim FRM_ConTelaOrdem As Integer ' Indica o número de chaves utilizados para ordenação
Dim FRM_Quantid As Long  ' Quantidade de registros da tabela
Dim FRM_Filtrou As Boolean ' Informa se Algum campo foi filtrado
Dim FRM_Ordens() As Integer    ' Vetor que mantem a ordem dos campos
Dim FRM_Filtros() As String ' Array para armazenar os Filtros da Tabela

Dim FRM_XInserir As String        'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XOrigem As String         'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLAtivo As String        'Atualizar o SQL Ativo após modificações de filtro e ordem


Dim XFT_SQL As String       'Prepara Select



Private Enum COLUNASGRID
    VENCIMENTO = 0
    EXPORTADO = 1
    PROCESSO_PAGTO = 2
    FORNECEDOR = 3
    Valor = 4
    DESCONTO_ACRESCIMO = 5
    FORMA_PAGTO = 6
    FINALIDADE_DOC = 7
    FINALIDADE_TED = 8
    AVISO = 9
    NUMERO_BLOQUETO = 10
    MARCA = 11
    CÓDIGO = 12
    Banco = 13
    AGÊNCIA = 14
    CONTA = 15
    dac = 16
    TIPOFORN = 17
    CGC_CPF = 18
    CODFORN = 19
End Enum
      
      

Sub AjustaTela()
    Formulario.Top = 0
    Formulario.Height = Resolucaoy - 500
    Formulario.Width = ResolucaoX - 60
    Formulario.Left = 5
    Formulario.PanPeriodo.Top = 100 '45
    Formulario.PanPeriodo.Left = 75
    Formulario.TDBGrid1.Top = Formulario.PanPeriodo.Top + Formulario.PanPeriodo.Height + 100 '45
    Formulario.TDBGrid1.Left = 75
    Formulario.TDBGrid1.Width = Formulario.Width - 150
    Formulario.TDBGrid1.Height = Formulario.Height - Formulario.TDBGrid1.Top - Formulario.PanBotoes.Height - 50
    Formulario.PanBotoes.Top = Formulario.TDBGrid1.Top + Formulario.TDBGrid1.Height + 50
    Formulario.PanBotoes.Left = 75 + (Formulario.TDBGrid1.Width - Formulario.PanBotoes.Width) / 2
    Formulario.PanPeriodo.Width = Formulario.Width - 150

End Sub

Sub subTelaValoresGlobais(GuardaOUPegaValores As String)
    Dim Count As Integer, Count2 As Integer
    
    If GuardaOUPegaValores = "G" Then 'Guardando variáveis de definição da tela
        FRM_ContFil = ContFil
        FRM_Ordem = Ordem
        FRM_Campos_Obrig = Campos_Obrig
        FRM_TipoVar = XGT_CAMPOFILTRO
        FRM_FiltroOrig = FiltroOrig
        FRM_FiltroAtual = FiltroAtual
        FRM_filtra_especial = filtra_especial
        FRM_Tem_Filtro = Tem_Filtro
        FRM_ConTelaOrdem = ConTelaOrdem
        FRM_Quantid = Quantid
        FRM_Filtrou = Filtrou
        FRM_XInserir = XInserir
        FRM_XOrigem = XOrigem
        FRM_SQLAtivo = SQLAtivo
        
        ReDim FRM_Filtros(UBound(Filtros, 1), UBound(Filtros, 2))
        ReDim FRM_Ordens(UBound(Ordens, 1)) As Integer
        
        For Count = LBound(Filtros, 1) To UBound(Filtros, 1)
            For Count2 = LBound(Filtros, 2) To UBound(Filtros, 2)
                FRM_Filtros(Count, Count2) = Filtros(Count, Count2)
            Next Count2
        Next Count
        
        For Count = LBound(Ordens) To UBound(Ordens)
            FRM_Ordens(Count) = Ordens(Count)
        Next Count
    ElseIf GuardaOUPegaValores = "P" Then  'Regravando os valores relativos a tela atual variáveis de definição da tela
        ContFil = FRM_ContFil
        Ordem = FRM_Ordem
        Campos_Obrig = FRM_Campos_Obrig
        XGT_CAMPOFILTRO = FRM_TipoVar
        FiltroOrig = FRM_FiltroOrig
        FiltroAtual = FRM_FiltroAtual
        filtra_especial = FRM_filtra_especial
        Tem_Filtro = FRM_Tem_Filtro
        ConTelaOrdem = FRM_ConTelaOrdem
        Quantid = FRM_Quantid
        Filtrou = FRM_Filtrou
        XInserir = FRM_XInserir
        XOrigem = FRM_XOrigem
        SQLAtivo = FRM_SQLAtivo

        ReDim Filtros(UBound(FRM_Filtros, 1), UBound(FRM_Filtros, 2))
        ReDim Ordens(UBound(FRM_Ordens, 1))

        For Count = LBound(FRM_Filtros, 1) To UBound(FRM_Filtros, 1)
            For Count2 = LBound(FRM_Filtros, 2) To UBound(FRM_Filtros, 2)
                Filtros(Count, Count2) = FRM_Filtros(Count, Count2)
            Next Count2
        Next Count
        
        For Count = LBound(FRM_Ordens) To UBound(FRM_Ordens)
            Ordens(Count) = FRM_Ordens(Count)
        Next Count
    End If
End Sub

Private Sub subHabilitaBotoes()
    CmdDesmarcar.Enabled = True
    CmdMarcar.Enabled = True
    CmdExportacao.Enabled = True
    CmdImprimir.Enabled = True
    
    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       CmdFiltro.Enabled = False
    Else
       CmdFiltro.Enabled = True
    End If
End Sub

Private Sub subDesabilitaBotoes()
    CmdDesmarcar.Enabled = False
    CmdMarcar.Enabled = False
    CmdExportacao.Enabled = False
    CmdImprimir.Enabled = False
    CmdFiltro.Enabled = False
End Sub

Private Sub CboCCorrente_Change()
    If CboCCorrente.Text <> "" Then
        DatContaCorrente.Recordset.Bookmark = CboCCorrente.SelectedItem
        TxtCCorrente2.Text = CboCCorrente.BoundText
    End If
End Sub

'Pré-selecionar os registros
Private Sub CmdMarcar_Click()
    
    Dim XLT_CONT As Integer
    
    XLT_CONT = 0
    
    TDBGrid1.MoveFirst
    
    While (XLT_CONT < TDBGrid1.ApproxCount)
      Vetor1(XLT_CONT, 1) = "-1"
      XLT_CONT = XLT_CONT + 1
    Wend
    
    TDBGrid1.Refresh
    TDBGrid1.MoveFirst
    
End Sub

'Desmarcar os registros
Private Sub CmdDesmarcar_Click()

    Dim XLT_CONT As Integer
    
    XLT_CONT = 0
    
    TDBGrid1.MoveFirst
    
    While (XLT_CONT < TDBGrid1.ApproxCount)
      Vetor1(XLT_CONT, 1) = "0"
      XLT_CONT = XLT_CONT + 1
    Wend
    
    TDBGrid1.Refresh
    TDBGrid1.MoveFirst
End Sub

Private Sub CmdExportacao_Click()
    Dim XFT_SQL As String           'Prepara Select
    Dim XLT_TEXTO As String         'Prepara Texto para gerar o arquivo
    Dim XLT_CGC As String           'CGC sem máscara
    Dim XLT_CODEMPRESA As String    'Código da empresa - 21/10/09
    Dim XLV_POSICAO As Variant      'Posição do grid
    Dim XLI_QTDREGARQ As Integer    'Qtd. de registros do arquivo
    Dim XLI_QTDREGLOTE As Integer   'Qtd. de registros do Lote
    Dim XLI_NUMREG As Integer       'Nº do registro
    Dim XLI_LOTE As Integer         'Nº do lote
    Dim XLT_FORMAPAGTO As String    'Forma de Pagto. P/ garantir que os lotes serão por Forma de pagto
    Dim XLT_TIPOPAGTO As Integer    'Tipo de Pagto.
    Dim XLT_CEP As String           'Cep sem máscara
    Dim XLF_TOTALLOTE As Double     'Valor total dos registros por lote
    Dim xlf_valor As Double         'Valor do registro + Descontos/Acréscimos
    Dim XLF_VALORLIQUIDO As Double  'Valor da duplicata
    Dim XLT_TIPOFORN As String      'Tipo do Fornecedor (Jurídica/Física)
    Dim XLT_CONTCPFCGC As String
    Dim XLT_AGENCONTA As String
    Dim XLB_SELECIONADO As Boolean  'Indica se foi ou não selecionado algum registro
    Dim XLD_TOTTRANSFERENCIAINTERNA As Double
    Dim XLD_TOTDOC As Double
    Dim XLF_MULTA As Double
    Dim XLF_DESCONTOACRESCIMO As Double
    Dim XLD_RECEITAACUMULADA As Double 'Darf Simples
    Dim XLD_PERCENTUALACUMULADO As Double 'Darf Simples
    Dim XLF_VALTOTLOTE As Double 'Valor total do lote
    Dim XLF_VALPRINCIPAL As Double 'Valor principal - apenas segmento N
    Dim XLF_VALTOTPRINCIPAL As Double 'Valor total do valor principal - apenas segmento N
    Dim XLF_VALOUTRASENTIDADES As Double 'Valor Outras Entidades - apenas segmento N
    Dim XLF_VALTOTOUTRASENTIDADES As Double 'Valor total outras entidades - apenas GPS
    Dim XLF_VALTOTACRESCIMOS As Double 'Valor total atualização monetária/multa/mora - apenas segmento N
    Dim XLT_CPFCNPJCONTRIBUINTE As String 'CPF/CNPJ Contribuinte impostos
    Dim XLO_BANCOS As New ADODB.Recordset
    Dim XLT_CGC_SACADA As String
    Dim XLT_CGC_CEDENTE As String
    Dim XLT_TIPO_CHAVE_PIX As String
    Dim XLT_CHAVE_PIX As String
    
    
    If FunObrigatorioCBO(CboCCorrente, "Selecione uma Conta Corrente.") Then Exit Sub
    If FunObrigatorioCBO(CboEscolheEmpresa, "Selecione uma Empresa.") Then Exit Sub
    
    DatContaCorrente.Recordset.Bookmark = CboCCorrente.SelectedItem
    DatEscolheEmpresa.Recordset.Bookmark = CboEscolheEmpresa.SelectedItem
    
    'Relação de bancos para a validação de bloquetos e forma de pagamento. Evitar que o usuário informe a forma de pagamento errada para o bloqueto.
    SubQOpenRecordset XLO_BANCOS, "SELECT banc_cd_codigo, banc_tx_descricao FROM Bancos ORDER BY banc_cd_codigo", Estatico
    
    XLB_SELECIONADO = False
    TDBGrid1.MoveFirst
       
    While Not TDBGrid1.EOF
        If TDBGrid1.Columns("Exp.").Value <> "0" _
            And (Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) < 10 _
            Or Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = 41 _
            Or Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = 43) Then
            'Verificar se os dados bancários dos fornecedores estão completos
            If TDBGrid1.Columns("Banco").Value = "" _
                Or TDBGrid1.Columns("Agência").Value = "" _
                Or TDBGrid1.Columns("Conta").Value = "" _
                Or TDBGrid1.Columns("Dac").Value = "" Then
                MsgBox "Dados Bancários incompletos para o fornecedor: " + TDBGrid1.Columns("Fornecedor").Value, vbInformation + vbOKOnly, "ATENÇÃO"
                TDBGrid1.SetFocus
                Exit Sub
            End If
            XLB_SELECIONADO = True
        ElseIf TDBGrid1.Columns("Exp.").Value <> "0" _
            And (Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "30" Or Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "31" _
            Or Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "13" Or Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "91" _
            Or Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "19") Then
            If TDBGrid1.Columns("Nº Bloqueto").Value = "" Then
                MsgBox "Nº Bloqueto não definido p/ Proc. Pagto.: " + TDBGrid1.Columns("Proc. Pagto.").Value, vbInformation + vbOKOnly, "ATENÇÃO"
                TDBGrid1.SetFocus
                Exit Sub
            End If
            If (Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "30" Or Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "31") Then
                If Not ValidaBancoBloqueto(XLO_BANCOS, CInt(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 1, 3))) Then
                    MsgBox "O código do banco no bloqueto não é válido. Certifique de que você selecionou a forma de pagamento adequada para o bloqueto no Proc. Pagto.: " + TDBGrid1.Columns("Proc. Pagto.").Value, vbInformation + vbOKOnly, "ATENÇÃO"
                    TDBGrid1.SetFocus
                    Exit Sub
                End If
            End If
            XLB_SELECIONADO = True
        ElseIf TDBGrid1.Columns("Exp.").Value <> "0" And Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "10" Then
            XLB_SELECIONADO = True
        
        ElseIf TDBGrid1.Columns("Exp.").Value <> "0" And Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "17" Then
            If TDBGrid1.Columns("Cod GPS/Receita").Value = "" _
                Or TDBGrid1.Columns("CPF/CNPJ Contribuinte").Value = "" _
                Or TDBGrid1.Columns("Competência").Value = "" _
                Or TDBGrid1.Columns("Vlr Principal").Value = "" _
                Or TDBGrid1.Columns("Vlr Outras Entidades").Value = "" Then
                MsgBox "Verifique se os campos Cód. GPS/Receita, CPF/CNPJ Contribuinte, Competência, Vlr Principal ou Vlr Outras Entidades foram informados para o Proc. Pagto.: " + TDBGrid1.Columns("Proc. Pagto.").Value, vbInformation + vbOKOnly, "ATENÇÃO"
                TDBGrid1.SetFocus
                Exit Sub
            ElseIf (CDbl(FunNuloVal(TDBGrid1.Columns("Vlr Principal").Value)) + CDbl(FunNuloVal(TDBGrid1.Columns("Vlr Outras Entidades").Value))) > CDbl(FunNuloVal(TDBGrid1.Columns("Valor").Value)) Then
                MsgBox "A soma do Vlr Principal e Vlr Outras Entidades é diferente do valor da duplicata para o Proc. Pagto.: " + TDBGrid1.Columns("Proc. Pagto.").Value, vbInformation + vbOKOnly, "ATENÇÃO"
                TDBGrid1.SetFocus
                Exit Sub
            End If
            XLB_SELECIONADO = True
        ElseIf TDBGrid1.Columns("Exp.").Value <> "0" And Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "16" Then
            If TDBGrid1.Columns("Cod GPS/Receita").Value = "" Or TDBGrid1.Columns("CPF/CNPJ Contribuinte").Value = "" Or TDBGrid1.Columns("Competência").Value = "" Then
                MsgBox "Verifique se o campo Cód. GPS/Receita, CPF/CNPJ Contribuinte ou Competência foram informados para o Proc. Pagto.: " + TDBGrid1.Columns("Proc. Pagto.").Value, vbInformation + vbOKOnly, "ATENÇÃO"
                TDBGrid1.SetFocus
                Exit Sub
            End If
            XLB_SELECIONADO = True
        ElseIf TDBGrid1.Columns("Exp.").Value <> "0" And Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "18" Then
            If TDBGrid1.Columns("Cod GPS/Receita").Value = "" _
                Or TDBGrid1.Columns("CPF/CNPJ Contribuinte").Value = "" _
                Or TDBGrid1.Columns("Competência").Value = "" _
                Or TDBGrid1.Columns("Vlr Receita Acumulada (DAS)").Value = "" _
                Or TDBGrid1.Columns("Vlr Perc Acum (DAS)").Value = "" Then
                MsgBox "Verifique se os campos Cód. GPS/Receita, CPF/CNPJ Contribuinte, Competência, Vlr Receita Acumulada (DAS) ou Vlr Perc Acum (DAS) foram informados para o Proc. Pagto.: " + TDBGrid1.Columns("Proc. Pagto.").Value, vbInformation + vbOKOnly, "ATENÇÃO"
                TDBGrid1.SetFocus
                Exit Sub
            End If
            XLB_SELECIONADO = True
        ElseIf TDBGrid1.Columns("Exp.").Value <> "0" And Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "35" Then
             If TDBGrid1.Columns("CPF/CNPJ Contribuinte").Value = "" _
                Or TDBGrid1.Columns("Nº Bloqueto").Value = "" _
                Or Len(TDBGrid1.Columns("Nº Bloqueto").Value) < 48 _
                Or TDBGrid1.Columns("Cod GPS/Receita").Value = "" _
                Or TDBGrid1.Columns("Ident. FGTS").Value = "" Then
                MsgBox "Verifique se os campos CPF/CNPJ Contribuinte, Nº Bloqueto ou Ident. FGTS foram informados para o Proc. Pagto.: " + TDBGrid1.Columns("Proc. Pagto.").Value & ". O campo Nº Bloqueto deve conter 48 caracteres.", vbInformation + vbOKOnly, "ATENÇÃO"
                TDBGrid1.SetFocus
                Exit Sub
            End If
            XLB_SELECIONADO = True
        ElseIf TDBGrid1.Columns("Exp.").Value <> "0" And Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "21" Then
            If TDBGrid1.Columns("Cod GPS/Receita").Value = "" _
                Or TDBGrid1.Columns("CPF/CNPJ Contribuinte").Value = "" _
                Or TDBGrid1.Columns("Vlr Mora").Value = "" Then
                MsgBox "Verifique se os campos Cód. GPS/Receita, CPF/CNPJ Contribuinte ou Vlr Mora foram informados para o Proc. Pagto.: " + TDBGrid1.Columns("Proc. Pagto.").Value, vbInformation + vbOKOnly, "ATENÇÃO"
                TDBGrid1.SetFocus
                Exit Sub
            End If
            XLB_SELECIONADO = True
        ElseIf TDBGrid1.Columns("Exp.").Value <> "0" And Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "45" Then
            If TDBGrid1.Columns("focl_tx_tipochavepix").Value = "" _
                Or TDBGrid1.Columns("focl_tx_chavepix").Value = "" Then
                MsgBox "Verifique se os campos tipo chave pix e chave pix foram informados para o Proc. Pagto.: " + TDBGrid1.Columns("Proc. Pagto.").Value, vbInformation + vbOKOnly, "ATENÇÃO"
                TDBGrid1.SetFocus
                Exit Sub
            End If
            XLB_SELECIONADO = True
        End If
        TDBGrid1.MoveNext
    Wend
    XLO_BANCOS.Close
    
    If Not XLB_SELECIONADO Then
        MsgBox "Não existem pagamentos selecionados.", vbCritical, "ATENÇÃO"
        Exit Sub
    End If
    
    DlgSalvar.DialogTitle = "Arquivo de Exportação do ITAÚ"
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
    
    Conexao.BeginTrans
    
    
    '**********HEADER DE ARQUIVO**********
    XLT_CGC = Mid(CboEscolheEmpresa.BoundText, 1, 2) + Mid(CboEscolheEmpresa.BoundText, 4, 3) + Mid(CboEscolheEmpresa.BoundText, 8, 3) + Mid(CboEscolheEmpresa.BoundText, 12, 4) + Mid(CboEscolheEmpresa.BoundText, 17, 2)
    XLT_CGC_SACADA = Mid(CboEscolheEmpresa.BoundText, 1, 2) + Mid(CboEscolheEmpresa.BoundText, 4, 3) + Mid(CboEscolheEmpresa.BoundText, 8, 3) + Mid(CboEscolheEmpresa.BoundText, 12, 4) + Mid(CboEscolheEmpresa.BoundText, 17, 2)
    If PCodEmpresa < 10 Then
        XLT_CODEMPRESA = "0" & PCodEmpresa
    Else
        XLT_CODEMPRESA = PCodEmpresa
    End If
    
    XLT_TEXTO = Format(DatContaCorrente.Recordset.Fields!banc_cd_codigo, "000") & _
                  "0000" & _
                  "0" & _
                  Space(6) & _
                  "080" & _
                  "2" & _
                  XLT_CGC & _
                  Space(20) & _
                  Format(DatContaCorrente.Recordset.Fields!coco_cd_agencia, "00000") & _
                  Space(1) & _
                  Format(DatContaCorrente.Recordset.Fields!coco_tx_conta, "000000000000") & _
                  Space(1) & _
                  Format(Right(FunNuloVal(DatContaCorrente.Recordset.Fields!coco_nr_Dac), 1), "0") & _
                  Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30) & Space(30 - Len(Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30))) & _
                  "BANCO ITAU S.A." & Space(30 - Len("BANCO ITAU S.A.")) & _
                  Space(10) & _
                  "1" & _
                  Format(Now, "ddMMyyyy") & _
                  Format(Time, "HHMMSS") & _
                  "000000000" & _
                  "00000" & _
                  Space(69)
                  
    
    Print #1, funTiraAcento(XLT_TEXTO, True)
    
    XLI_QTDREGARQ = 1
    XLI_LOTE = 0
    TDBGrid1.MoveFirst

    XLV_POSICAO = TDBGrid1.Bookmark
    
    While Not TDBGrid1.EOF
    
        XLF_VALTOTLOTE = 0
        XLF_VALTOTPRINCIPAL = 0
        XLF_VALTOTOUTRASENTIDADES = 0
        XLF_VALTOTACRESCIMOS = 0
        
        XLT_CGC = Mid(CboEscolheEmpresa.BoundText, 1, 2) + Mid(CboEscolheEmpresa.BoundText, 4, 3) + Mid(CboEscolheEmpresa.BoundText, 8, 3) + Mid(CboEscolheEmpresa.BoundText, 12, 4) + Mid(CboEscolheEmpresa.BoundText, 17, 2)
        
        If TDBGrid1.Columns("Exp.").Value <> "0" And TDBGrid1.Columns("Marca").Value = "N" Then
            XLT_FORMAPAGTO = Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2)
            XLI_QTDREGARQ = XLI_QTDREGARQ + 1
            XLI_LOTE = XLI_LOTE + 1
            
            If XGT_CEP <> "" Then
                XLT_CEP = Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_Cep, 1, 2) + Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_Cep, 4, 3) + Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_Cep, 8, 3)
            Else
                XLT_CEP = "0"
            End If
            
            Dim XGT_NUMPORTAFORMAT As String
            
            'Formatar o número da porta caso venha em branco ou com caracteres
            If Not IsNumeric(XGT_NUMPORTA) Then
                XGT_NUMPORTAFORMAT = "00000"
            Else
                XGT_NUMPORTAFORMAT = Format(FunNuloVal(XGT_NUMPORTA), "00000")
            End If
            
            '*****************HEADER DE LOTE*****************
            XLT_TEXTO = Format(DatContaCorrente.Recordset.Fields!banc_cd_codigo, "000") & _
                        Format(XLI_LOTE, "0000") & _
                        "1" & "C"
                        
            'Tipo de pagamento
            If XLT_FORMAPAGTO <= 13 Or XLT_FORMAPAGTO = 30 Or XLT_FORMAPAGTO = 31 Or XLT_FORMAPAGTO = 41 Or XLT_FORMAPAGTO = 43 Then
            
                If PCliente = "FRANISA" Then
                  XLT_TIPOPAGTO = 20
                Else
                    XLT_TIPOPAGTO = 98
                End If
              
            Else
                XLT_TIPOPAGTO = 22
            End If
            
            If XLT_FORMAPAGTO = 45 Then
                XLT_TIPOPAGTO = 20
            End If
            
            'Forma de pagamento
            XLT_TEXTO = XLT_TEXTO & XLT_TIPOPAGTO & XLT_FORMAPAGTO
             
            'VERSÃO DO LAYOUT
             If XLT_FORMAPAGTO = "13" Or XLT_FORMAPAGTO = "16" Or XLT_FORMAPAGTO = "17" Or XLT_FORMAPAGTO = "91" _
               Or XLT_FORMAPAGTO = "18" Or XLT_FORMAPAGTO = "19" Or XLT_FORMAPAGTO = "21" Or XLT_FORMAPAGTO = "22" _
               Or XLT_FORMAPAGTO = "25" Or XLT_FORMAPAGTO = "35" Or XLT_FORMAPAGTO = "30" Or XLT_FORMAPAGTO = "31" _
               Or XLT_FORMAPAGTO = "45" Then
                XLT_TEXTO = XLT_TEXTO & "030"
             Else
                XLT_TEXTO = XLT_TEXTO & "040"
             End If
             
             XLT_TEXTO = XLT_TEXTO & Space(1) & _
                        "2" & _
                        XLT_CGC & _
                        Space(20) & _
                        Format(DatContaCorrente.Recordset.Fields!coco_cd_agencia, "00000") & _
                        Space(1) & _
                        Format(DatContaCorrente.Recordset.Fields!coco_tx_conta, "000000000000") & _
                        Space(1) & _
                        Format(Right(FunNuloVal(DatContaCorrente.Recordset.Fields!coco_nr_Dac), 1), "0") & _
                        Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30) & Space(30 - Len(Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30))) & _
                        Space(30) & _
                        Space(10) & _
                        Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_Endereco, 1, 30) & Space(30 - Len(Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_Endereco, 1, 30))) & _
                        XGT_NUMPORTAFORMAT & _
                        Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_Bairro, 1, 15) & Space(15 - Len(Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_Bairro, 1, 15))) & _
                        DatEscolheEmpresa.Recordset.Fields!empr_tx_Cidade & Space(20 - Len(DatEscolheEmpresa.Recordset.Fields!empr_tx_Cidade)) & _
                        Format(XLT_CEP, "00000000") & _
                        Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_Estado, 1, 2) & Space(2 - Len(Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_Estado, 1, 2))) & _
                        Space(8) & _
                        Space(10)

            Print #1, funTiraAcento(XLT_TEXTO, True)
            
            XLI_QTDREGLOTE = 1
            XLI_NUMREG = 0
            XLF_TOTALLOTE = 0
            
            While Not TDBGrid1.EOF
                If TDBGrid1.Columns("Exp.").Value <> "0" And Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = XLT_FORMAPAGTO Then
                    TDBGrid1.Columns("Marca").Value = "S"
                    
                     If Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) <= 10 Or _
                        Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = 41 Or _
                        Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = 43 Or _
                        Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = 45 Then
                    
                        If TDBGrid1.Columns("TipoForn").Value = "J" _
                            Or TDBGrid1.Columns("TipoForn").Value = "3" _
                            Or TDBGrid1.Columns("TipoForn").Value = "4" Then
                            
                            XLT_TIPOFORN = "2"
                            
                            If Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "01" Or Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "03" Then
                                XLT_CONTCPFCGC = "002"
                            Else
                                XLT_CONTCPFCGC = "000"
                            End If
                        Else
                            XLT_TIPOFORN = "1"
                            
                            If Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "01" Or Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "03" Or Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "41" Then
                                XLT_CONTCPFCGC = "001"
                            Else
                                XLT_CONTCPFCGC = "000"
                            End If
                        End If
                    
                        xlf_valor = (CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("DA").Value))
                        
                        If TDBGrid1.Columns("Banco").Value = DatContaCorrente.Recordset.Fields!banc_cd_codigo Then
                            If XLT_FORMAPAGTO <> "02" And XLT_FORMAPAGTO <> "10" Then
                                XLT_AGENCONTA = "0" & _
                                                Mid(TDBGrid1.Columns("Agência").Value, 1, 4) & _
                                                Space(1) & _
                                                "0000000" & _
                                                Mid(TDBGrid1.Columns("Conta").Value, 1, 5) & _
                                                Space(1) & _
                                                Mid(TDBGrid1.Columns("Dac").Value, 1, 1)
                            Else
                                XLT_AGENCONTA = "0" & _
                                                Mid(TDBGrid1.Columns("Agência").Value, 1, 4) & _
                                                Space(1) & _
                                                "0000000" & _
                                                "00000" & _
                                                Space(1) & _
                                                "0"
                            End If
                        Else
                            If Len(TDBGrid1.Columns("Dac").Value) = 1 Then
                                XLT_AGENCONTA = Format(TDBGrid1.Columns("Agência").Value, "00000") & _
                                                Space(1) & _
                                                Format(TDBGrid1.Columns("Conta").Value, "000000000000") & _
                                                Space(1) & _
                                                Mid(TDBGrid1.Columns("Dac").Value, 1, 1)
                            Else
                                XLT_AGENCONTA = Format(TDBGrid1.Columns("Agência").Value, "00000") & _
                                                Space(1) & _
                                                Format(TDBGrid1.Columns("Conta").Value, "000000000000") & _
                                                Mid(TDBGrid1.Columns("Dac").Value, 1, 2)
                            End If
                        End If
                        
                        XLI_NUMREG = XLI_NUMREG + 1
                        XLI_QTDREGLOTE = XLI_QTDREGLOTE + 1
                        XLI_QTDREGARQ = XLI_QTDREGARQ + 1
                        XLF_VALTOTLOTE = XLF_VALTOTLOTE + xlf_valor
                        
                        If TDBGrid1.Columns("TipoForn").Value = "F" Then
                            XLT_CGC = Format(Mid(TDBGrid1.Columns("CGC_CPF").Value, 1, 3) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 5, 3) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 9, 3) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 13, 2), "00000000000000")
                        Else
                            XLT_CGC = Mid(TDBGrid1.Columns("CGC_CPF").Value, 1, 2) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 4, 3) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 8, 3) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 12, 4) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 17, 2)
                        End If
                    
                        'Se for ordem de pagamento ou cheque administrativo o campo de conta corrente deve estar zerado
                        If Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "10" Or Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "02" Then
                            XLT_AGENCONTA = String(20, "0")
                        End If
                        
                        Dim XLT_BANCO As String
                        
                        If TDBGrid1.Columns("Banco").Value <> "" Then
                            XLT_BANCO = Format(TDBGrid1.Columns("Banco").Value, "000")
                        Else
                            XLT_BANCO = "000"
                        End If
                        
                        '******DETALHE SEGMENTO A OBRIGATORIO - Pagamentos através de cheque, OP, DOC, TED e crédito em conta corrente*******
                        XLT_TEXTO = Format(DatContaCorrente.Recordset.Fields!banc_cd_codigo, "000") & _
                                    Format(XLI_LOTE, "0000") & _
                                    "3" & _
                                    Format(XLI_NUMREG, "00000") & _
                                    "A" & _
                                    "000" & _
                                    "009" & _
                                    XLT_BANCO & _
                                    XLT_AGENCONTA & Space(20 - Len(XLT_AGENCONTA)) & _
                                    Mid(TDBGrid1.Columns("Fornecedor").Value, 1, 30) & _
                                    Space(30 - Len(Mid(TDBGrid1.Columns("Fornecedor").Value, 1, 30))) & _
                                    TDBGrid1.Columns("Proc. Pagto.").Value & _
                                    Space(20 - Len(TDBGrid1.Columns("Proc. Pagto.").Value)) & _
                                    Format(TDBGrid1.Columns("Venc."), "ddMMyyyy") & _
                                    "REA"
                        XLT_TEXTO = XLT_TEXTO & _
                                    "00000000" & _
                                    "04" & _
                                    "00000" & _
                                    Format((xlf_valor * 100), "000000000000000") & _
                                    Space(15) & Space(5) & _
                                    Format(TDBGrid1.Columns("Venc."), "ddMMyyyy") & _
                                    Format((xlf_valor * 100), "000000000000000") & _
                                    Space(18) & Space(2) & "000000" & _
                                    Format(XLT_CGC, "00000000000000") & _
                                    IIf(Len(Mid(TDBGrid1.Columns("Finalidade DOC").Value, 1, 2)) > 0, Mid(TDBGrid1.Columns("Finalidade DOC").Value, 1, 2), Space(2)) & _
                                    IIf(Len(Mid(TDBGrid1.Columns("Finalidade TED").Value, 1, 5)) > 0, Mid(TDBGrid1.Columns("Finalidade TED").Value, 1, 5), Space(5)) & Space(5) & _
                                    Mid(TDBGrid1.Columns("Aviso").Value, 1, 1) + Space(10)
                        Print #1, funTiraAcento(XLT_TEXTO, True)
                        
                        'TIPO CHAVE PIX
                        '01 - Telefone
                        '02 - E-mail
                        '03 - CPF/CNPJ
                        '04 - Chave Aleatoria
                        'REGISTRO DETALHE B PARA TRANSFERÊNCIA VIA PIX
                        If Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "45" Then
                            XLT_TIPO_CHAVE_PIX = Mid(TDBGrid1.Columns("focl_tx_tipochavepix").Value, 1, 2)
                            XLT_CHAVE_PIX = TDBGrid1.Columns("focl_tx_chavepix").Value
                            XLI_QTDREGLOTE = XLI_QTDREGLOTE + 1
                            XLI_QTDREGARQ = XLI_QTDREGARQ + 1
                            'XLT_CGC_CEDENTE = TDBGrid1.Columns("CGC_CPF").Value
                            
                            If TDBGrid1.Columns("TipoForn").Value = "F" Then
                                XLT_CGC_CEDENTE = Format(Mid(TDBGrid1.Columns("CGC_CPF").Value, 1, 3) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 5, 3) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 9, 3) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 13, 2), "00000000000000")
                            Else
                                XLT_CGC_CEDENTE = Mid(TDBGrid1.Columns("CGC_CPF").Value, 1, 2) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 4, 3) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 8, 3) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 12, 4) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 17, 2)
                            End If
                            
                            XLT_TEXTO = Format(DatContaCorrente.Recordset.Fields!banc_cd_codigo, "000") & _
                            Format(XLI_LOTE, "0000") & _
                            "3" & _
                            Format(XLI_NUMREG, "00000") & _
                            "B" & _
                            XLT_TIPO_CHAVE_PIX & _
                            Space(1) & _
                            XLT_TIPOFORN & _
                            Format(XLT_CGC_CEDENTE, "00000000000000") & _
                            Space(30) & _
                            Space(65) & _
                            Mid(XLT_CHAVE_PIX, 1, 100) & Space(100 - Len(Mid(XLT_CHAVE_PIX, 1, 100))) & _
                            Space(3) & _
                            Space(10)
                            
                            ' Alterado em 17/05/2022 p/Paulo Garcia
                            ' Removida a função funTiraAcento - estava substituindo caracteres especiais (@, +, ...) nas chaves PIX
                            'Print #1, funTiraAcento(XLT_TEXTO, True)
                            
                            Print #1, XLT_TEXTO
                            
                        End If
                        '********************************************************************************************************************
                        
                        If Mid(TDBGrid1.Columns("Aviso").Value, 1, 1) <> 0 Then
                            '******DETALHE SEGMENTO B - (OPCIONAL) - Pagamentos através de cheque, OP, DOC, TED e crédito em conta corrente *******
                            'Já que esse if é opcional,
                            'os dados do fornecedor serão buscados nesse momento para não sobrecarregar o vetor
                            Dim XLO_DADOSFORN As Object 'Recordset com os dados do forncedore
                            Dim XLT_ENDERECO As String  'Endereco do Fornecedor
                            Dim XLT_BAIRRO As String    'Bairro do Fornecedor
                            Dim XLT_CIDADE As String    'Cidade do Fornecedor
                            Dim XLT_ESTADO As String    'Estado do Fornecedor
                            Dim XLT_PORTA As String     'Nº da porta - end. fornecedor
                            
                            XLI_QTDREGLOTE = XLI_QTDREGLOTE + 1
                            XLI_QTDREGARQ = XLI_QTDREGARQ + 1
                            
                            SubQOpenRecordset XLO_DADOSFORN, "SELECT * FROM FornClientes " & _
                                "WHERE focl_cd_forncli = " & TDBGrid1.Columns("CodForn").Value & "", Estatico
                                
                            If Not XLO_DADOSFORN.EOF Then
                                XLT_ENDERECO = XLO_DADOSFORN!focl_tx_Endereco
                                XLT_BAIRRO = XLO_DADOSFORN!focl_tx_Bairro
                                XLT_CIDADE = XLO_DADOSFORN!focl_tx_Cidade
                                XLT_CEP = XLO_DADOSFORN!focl_tx_Cep
                                XLT_ESTADO = XLO_DADOSFORN!focl_tx_Estado
                                XLT_PORTA = XLO_DADOSFORN!focl_nr_Porta
                            End If
                            
                            XLO_DADOSFORN.Close
                            
                            Dim XLT_PORTAFORMAT As String
                            
                            'Formatar o número da porta caso venha em branco ou com caracteres
                            If Not IsNumeric(XLT_PORTA) Then
                                XLT_PORTAFORMAT = "00000"
                            Else
                                XLT_PORTAFORMAT = Format(XLT_PORTA, "00000")
                            End If
                                                        
                            XLT_TEXTO = Format(DatContaCorrente.Recordset.Fields!banc_cd_codigo, "000") & _
                                        Format(XLI_LOTE, "0000") & _
                                        "3" & _
                                        Format(XLI_NUMREG, "00000") & _
                                        "B" & _
                                        Space(3) & _
                                        XLT_TIPOFORN & _
                                        XLT_CGC & _
                                        Mid(XLT_ENDERECO, 1, 30) & _
                                        Space(30 - Len(Mid(XLT_ENDERECO, 1, 30))) & _
                                        XLT_PORTAFORMAT & _
                                        Space(15) & _
                                        Mid(XLT_BAIRRO, 1, 15) & _
                                        Space(15 - Len(Mid(XLT_BAIRRO, 1, 15))) & _
                                        Mid(XLT_CIDADE, 1, 20) & _
                                        Space(20 - Len(XLT_CIDADE)) & _
                                        Mid(XLT_CEP, 1, 5) & Mid(XLT_CEP, 7, 3) & _
                                        Mid(XLT_ESTADO, 1, 2) & _
                                        Space(2 - Len(XLT_ESTADO)) & _
                                        Space(113)
                            Print #1, funTiraAcento(XLT_TEXTO, True)
                        End If
                        '*********************************************************************************************************************
                    
                    ElseIf Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = 13 And XLT_TIPOPAGTO = 98 Then
                    'PAGAMENTO DE CONCESSIONÁRIAS
                    '******DETALHE SEGMENTO O - Pagamentos de Contas de Concessionárias e Tributos com Código de Barra *******
                        
                        xlf_valor = (CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("DA").Value))
                        
                        XLI_NUMREG = XLI_NUMREG + 1
                        XLI_QTDREGLOTE = XLI_QTDREGLOTE + 1
                        XLI_QTDREGARQ = XLI_QTDREGARQ + 1
                        XLF_VALTOTLOTE = XLF_VALTOTLOTE + xlf_valor
                        
                        XLT_TEXTO = DatContaCorrente.Recordset.Fields!banc_cd_codigo
                        
                        'XLT_TEXTO = Format(DatContaCorrente.Recordset.Fields!banc_cd_codigo, "000") & _
                                    Format(XLI_LOTE, "0000") & _
                                    "3" & _
                                    Format(XLI_NUMREG, "00000") & _
                                    "O" & _
                                    "000" & _
                                    ValidaBloquetoSegmentoO(RTrim(LTrim(TDBGrid1.Columns("Nº Bloqueto").Value))) & _
                                    Mid(TDBGrid1.Columns("Fornecedor").Value, 1, 30) & _
                                    Space(30 - Len(Mid(TDBGrid1.Columns("Fornecedor").Value, 1, 30))) & _
                                    Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & _
                                    "REA" & _
                                    Format((xlf_valor * 100), "000000000000000") & _
                                    Format((xlf_valor * 100), "000000000000000") & _
                                    Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & _
                                    Space(30) & _
                                    TDBGrid1.Columns("Parcela").Value & _
                                    Space(20 - Len(TDBGrid1.Columns("Parcela").Value)) & _
                                    Space(46)
                                    
                        'FORMATO ALTERADO POR JEFERSON
                        XLT_TEXTO = Format(DatContaCorrente.Recordset.Fields!banc_cd_codigo, "000") & _
                                    Format(XLI_LOTE, "0000") & _
                                    "3" & _
                                    Format(XLI_NUMREG, "00000") & _
                                    "O" & _
                                    "000" & _
                                    ValidaBloquetoSegmentoO(TDBGrid1.Columns("Nº Bloqueto").Value) & _
                                    Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30) & Space(30 - Len(Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30))) & _
                                    Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & _
                                    "REA" & _
                                    "000000000000000" & _
                                    Format((xlf_valor * 100), "000000000000000") & _
                                    Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & _
                                    "000000000000000" & _
                                    Space(3) & _
                                    "000000000" & _
                                    Space(3) & _
                                    Space(20) & _
                                    Space(21) & _
                                    Space(15) & _
                                    Space(10)
                                    
                        Print #1, funTiraAcento(XLT_TEXTO, True)
                        
                     ElseIf Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "19" And XLT_TIPOPAGTO = 22 Then
                     'IPTU/ISS/OUTROS TRIBUTOS MUNICIPAIS
                     '******DETALHE SEGMENTO O - Pagamentos de Contas de Concessionárias e Tributos com Código de Barra *******
                        
                        xlf_valor = (CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("DA").Value))
                        
                        XLI_NUMREG = XLI_NUMREG + 1
                        XLI_QTDREGLOTE = XLI_QTDREGLOTE + 1
                        XLI_QTDREGARQ = XLI_QTDREGARQ + 1
                        XLF_VALTOTLOTE = XLF_VALTOTLOTE + xlf_valor
                        
                        XLT_TEXTO = DatContaCorrente.Recordset.Fields!banc_cd_codigo
                        
                        'XLT_TEXTO = Format(DatContaCorrente.Recordset.Fields!banc_cd_codigo, "000") & _
                                    Format(XLI_LOTE, "0000") & _
                                    "3" & _
                                    Format(XLI_NUMREG, "00000") & _
                                    "O" & _
                                    "000" & _
                                    ValidaBloquetoSegmentoO(TDBGrid1.Columns("Nº Bloqueto").Value) & _
                                    Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30) & Space(30 - Len(Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30))) & _
                                    Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & _
                                    "REA" & _
                                    "000000000000000" & _
                                    Format((xlf_valor * 100), "000000000000000") & _
                                    Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & _
                                    Space(30) & _
                                    TDBGrid1.Columns("Parcela").Value & _
                                    Space(20 - Len(TDBGrid1.Columns("Parcela").Value)) & _
                                    Space(46)
                        
                        'FORMATO ALTERADO POR JEFERSON
                        XLT_TEXTO = Format(DatContaCorrente.Recordset.Fields!banc_cd_codigo, "000") & _
                                    Format(XLI_LOTE, "0000") & _
                                    "3" & _
                                    Format(XLI_NUMREG, "00000") & _
                                    "O" & _
                                    "000" & _
                                    ValidaBloquetoSegmentoO(TDBGrid1.Columns("Nº Bloqueto").Value) & _
                                    Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30) & Space(30 - Len(Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30))) & _
                                    Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & _
                                    "REA" & _
                                    "000000000000000" & _
                                    Format((xlf_valor * 100), "000000000000000") & _
                                    Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & _
                                    "000000000000000" & _
                                    Space(3) & _
                                    "000000000" & _
                                    Space(3) & _
                                    Space(20) & _
                                    Space(21) & _
                                    Space(15) & _
                                    Space(10)
                                    
                                    
                        Print #1, funTiraAcento(XLT_TEXTO, True)
                    
                     ElseIf Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "91" And XLT_TIPOPAGTO = 22 Then
                     'GNRE E TRIBUTOS COM CÓDIGO DE BARRAS
                     '******DETALHE SEGMENTO O - Pagamentos de Contas de Concessionárias e Tributos com Código de Barra *******
                        
                        xlf_valor = (CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("DA").Value))
                        
                        XLI_NUMREG = XLI_NUMREG + 1
                        XLI_QTDREGLOTE = XLI_QTDREGLOTE + 1
                        XLI_QTDREGARQ = XLI_QTDREGARQ + 1
                        XLF_VALTOTLOTE = XLF_VALTOTLOTE + xlf_valor
                        
                        XLT_TEXTO = DatContaCorrente.Recordset.Fields!banc_cd_codigo
                        
                        'XLT_TEXTO = Format(DatContaCorrente.Recordset.Fields!banc_cd_codigo, "000") & _
                                    Format(XLI_LOTE, "0000") & _
                                    "3" & _
                                    Format(XLI_NUMREG, "00000") & _
                                    "O" & _
                                    "000" & _
                                    ValidaBloquetoSegmentoO(TDBGrid1.Columns("Nº Bloqueto").Value) & _
                                    Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30) & Space(30 - Len(Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30))) & _
                                    Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & _
                                    "REA" & _
                                    Format((xlf_valor * 100), "000000000000000") & _
                                    Format((xlf_valor * 100), "000000000000000") & _
                                    Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & _
                                    Space(30) & _
                                    TDBGrid1.Columns("Parcela").Value & _
                                    Space(20 - Len(TDBGrid1.Columns("Parcela").Value)) & _
                                    Space(46)
                                    
                        'FORMATO ALTERADO POR JEFERSON
                        XLT_TEXTO = Format(DatContaCorrente.Recordset.Fields!banc_cd_codigo, "000") & _
                                    Format(XLI_LOTE, "0000") & _
                                    "3" & _
                                    Format(XLI_NUMREG, "00000") & _
                                    "O" & _
                                    "000" & _
                                    ValidaBloquetoSegmentoO(TDBGrid1.Columns("Nº Bloqueto").Value) & _
                                    Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30) & Space(30 - Len(Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30))) & _
                                    Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & _
                                    "REA" & _
                                    "000000000000000" & _
                                    Format((xlf_valor * 100), "000000000000000") & _
                                    Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & _
                                    "000000000000000" & _
                                    Space(3) & _
                                    "000000000" & _
                                    Space(3) & _
                                    Space(20) & _
                                    Space(21) & _
                                    Space(15) & _
                                    Space(10)
                                                                    
                                    
                        Print #1, funTiraAcento(XLT_TEXTO, True)
                        
                    ElseIf XLT_FORMAPAGTO = 16 Or XLT_FORMAPAGTO = 17 Or XLT_FORMAPAGTO = 18 _
                        Or XLT_FORMAPAGTO = 21 Or XLT_FORMAPAGTO = 35 Then
                        
                        XLI_NUMREG = XLI_NUMREG + 1
                        XLI_QTDREGLOTE = XLI_QTDREGLOTE + 1
                        XLI_QTDREGARQ = XLI_QTDREGARQ + 1
                        XLF_VALOUTRASENTIDADES = 0
                        
                        xlf_valor = (CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("DA").Value))
                                                
                        If XLT_FORMAPAGTO = 17 Then
                            XLF_VALORLIQUIDO = CDbl(TDBGrid1.Columns("Vlr Principal").Value)
                            XLF_VALOUTRASENTIDADES = CDbl(FunNuloVal(TDBGrid1.Columns("Vlr Outras Entidades").Value))
                        Else
                            XLF_VALORLIQUIDO = CDbl(TDBGrid1.Columns("Valor").Value)
                        End If
                        
                        XLF_MULTA = CDbl(FunNuloVal(TDBGrid1.Columns("Vlr Multa").Value))
                        XLF_DESCONTOACRESCIMO = CDbl(FunNuloVal(TDBGrid1.Columns("Desc./Acrésc.").Value))

                        XLF_VALTOTLOTE = XLF_VALTOTLOTE + XLF_VALORLIQUIDO + XLF_DESCONTOACRESCIMO + XLF_MULTA + XLF_VALOUTRASENTIDADES
                        XLF_VALTOTACRESCIMOS = XLF_VALTOTACRESCIMOS + XLF_MULTA + XLF_DESCONTOACRESCIMO
                        XLF_VALTOTPRINCIPAL = XLF_VALTOTPRINCIPAL + XLF_VALORLIQUIDO
                        
                        XLT_CPFCNPJCONTRIBUINTE = Format(TDBGrid1.Columns("CPF/CNPJ Contribuinte").Value, "00000000000000")
                        
                        '01 - 03 Código do banco
                        '04 - 07 Lote do Serviço
                        '08 - 08 Tipo de registro
                        '09 - 13 Número sequencial registro no lote
                        '14 - 14 Segmento
                        '15 - 17 Tipo de movimento
                        XLT_TEXTO = DatContaCorrente.Recordset.Fields!banc_cd_codigo & _
                                    Format(XLI_LOTE, "0000") & _
                                    "3" & _
                                    Format(XLI_NUMREG, "00000") & _
                                    "N" & _
                                    "000"
                                    
                        '18 - 195 Dados do tributo
                        'DARF NORMAL
                        If XLT_FORMAPAGTO = "16" Then
                            
                            
                                '18 - 19 Tributo
                                '20 - 23 Código da receita
                                '24 - 24 Tipo de inscrição 1= CPF 2 = CNPJ
                                '25 - 38 CPF ou CNPJ do contribuinte
                                '39 - 46 Período de apuração
                                XLT_TEXTO = XLT_TEXTO & _
                                            "02" & _
                                            TDBGrid1.Columns("Cod GPS/Receita").Value & _
                                            "2" & _
                                            Format(XLT_CPFCNPJCONTRIBUINTE, "00000000000000") & _
                                            Format(TDBGrid1.Columns("Competência").Value, "ddMMyyyy")
                                
                                '047 - 063 Número de referência
                                '064 - 077 Valor principal
                                '078 - 091 Valor da multa
                                '092 - 105 Valor dos juros/encargos
                                '106 - 119 Valor total a ser pago
                                '120 - 127 Data de vencimento
                                '128 - 135 Data do pagamento
                                '136 - 165 Complemento de registro
                                '166 - 195 Nome do contribuinte
                                XLT_TEXTO = XLT_TEXTO & _
                                            "00000000000000000" & _
                                            Format((XLF_VALORLIQUIDO * 100), "00000000000000") & _
                                            Format((XLF_MULTA * 100), "00000000000000") & _
                                            Format((XLF_DESCONTOACRESCIMO * 100), "00000000000000") & _
                                            Format(((XLF_VALORLIQUIDO + XLF_DESCONTOACRESCIMO + XLF_MULTA) * 100), "00000000000000") & _
                                            Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & _
                                            Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & _
                                            Space(30) & _
                                            Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30) & Space(30 - Len(Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30)))
                                         
                        'GPS - GUIA DA PREVIDÊNCIA SOCIAL
                        ElseIf XLT_FORMAPAGTO = "17" Then
                                
                            '18 - 19 Tributo
                            '20 - 23 Código de pagamento
                            '24 - 29 Mês da competência
                            '30 - 43 Identificador (CNPJ/CEI/NIT/PIS contribuinte
                            XLT_TEXTO = XLT_TEXTO & _
                                        "01" & _
                                        TDBGrid1.Columns("Cod GPS/Receita").Value & _
                                        Format(TDBGrid1.Columns("Competência").Value, "MMyyyy") & _
                                        XLT_CPFCNPJCONTRIBUINTE
                            
                            '044 - 057 Valor previsto do pagamento do INSS
                            '058 - 071 Valor de outras entidades
                            '072 - 085 Valor atualização monetária
                            '086 - 099 Valor arrecadado
                            '100 - 107 Data da arrecadação
                            '108 - 115 Brancos
                            '116 - 165 Informações complementares
                            '166 - 195 Nome do contribuinte
                            
                            XLT_TEXTO = XLT_TEXTO & _
                                        Format((XLF_VALORLIQUIDO * 100), "00000000000000") & _
                                        Format((XLF_VALOUTRASENTIDADES * 100), "00000000000000") & _
                                        Format((XLF_DESCONTOACRESCIMO * 100), "00000000000000") & _
                                        Format((xlf_valor * 100), "00000000000000") & _
                                        Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & _
                                        Space(8) & _
                                        Space(50) & _
                                        Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30) & Space(30 - Len(Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30)))
                        
                        XLF_VALTOTOUTRASENTIDADES = XLF_VALTOTOUTRASENTIDADES + CDbl(FunNuloVal(TDBGrid1.Columns("Vlr Outras Entidades").Value))
                        
                        'DARF SIMPLES
                        ElseIf XLT_FORMAPAGTO = "18" Then
                            

                            XLD_RECEITAACUMULADA = CDbl(FunNuloVal(TDBGrid1.Columns("Vlr Receita Acumulada (DAS)").Value))
                            XLD_PERCENTUALACUMULADO = CDbl(FunNuloVal(TDBGrid1.Columns("Vlr Perc Acum (DAS)").Value))
                            
                            '18 - 19 Tributo
                            '20 - 23 Código da receita
                            '24 - 24 Tipo de inscrição 1= CPF 2 = CNPJ
                            '25 - 38 CPF ou CNPJ do contribuinte
                            '39 - 46 Período de apuração
                            XLT_TEXTO = XLT_TEXTO & _
                                        "03" & _
                                        "6106" & _
                                        "2" & _
                                        Format(XLT_CPFCNPJCONTRIBUINTE, "00000000000000") & _
                                        Format(TDBGrid1.Columns("Competência").Value, "ddMMyyyy")
                            
                            '047 - 055 Valor da receita bruta acumulada
                            '056 - 059 Percentual sobre a receita bruta acumulada
                            '060 - 063 Complemento de registro
                            '064 - 077 Valor Principal
                            '078 - 091 Valor da multa
                            '092 - 105 Valor dos juros/encargos
                            '106 - 119 Valor total a ser pago
                            '120 - 127 Data de vencimento
                            '128 - 135 Data do pagamento
                            '136 - 165 Complemento de registro
                            '166 - 195 Nome do contribuinte
                            XLT_TEXTO = XLT_TEXTO & _
                                        Format((XLD_RECEITAACUMULADA * 100), "000000000") & _
                                        Format((XLD_PERCENTUALACUMULADO * 100), "0000") & _
                                        Space(4) & _
                                        Format((XLF_VALORLIQUIDO * 100), "00000000000000") & _
                                        Format((XLD_MULTA * 100), "00000000000000") & _
                                        Format((XLD_DESCONTOACRESCIMO * 100), "00000000000000") & _
                                        Format(((XLF_VALORLIQUIDO + XLD_MULTA + XLD_DESCONTOACRESCIMO) * 100), "00000000000000") & _
                                        Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & _
                                        Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & _
                                        Space(30) & _
                                        Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30) & Space(30 - Len(Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30)))
                        'DARJ
                        ElseIf XLT_FORMAPAGTO = "21" Then
                               
                            '18 - 19 Tributo
                            '20 - 23 Código da receita
                            '24 - 24 Tipo de inscrição 1= CPF 2 = CNPJ
                            '25 - 38 CPF ou CNPJ do contribuinte
                            XLT_TEXTO = XLT_TEXTO & _
                                        TDBGrid1.Columns("Cod Receita").Value & _
                                        "1" & _
                                        XLT_CPFCNPJCONTRIBUINTE
                            
                            '39 - 46 Inscrição estadual
                             XLT_TEXTO = XLT_TEXTO & Space(8)
                             
                             '47 - 62 Número do documento de origem
                             XLT_TEXTO = XLT_TEXTO & Space(16)
                            
                            '063 - 063 Complemento de registro
                            '064 - 077 Valor principal
                            '078 - 091 Valor da atualização monetária
                            '092 - 105 Valor da mora
                            '106 - 119 Valor da multa
                            '120 - 133 Total a recolher
                            '134 - 141 Data de vencimento
                            '142 - 149 Data do pagamento
                            '150 - 155 Período de referência ou número da parcela
                            '156 - 165 Complemento de registro
                            '166 - 195 Nome do contribuinte
                            XLT_TEXTO = XLT_TEXTO & _
                                        Space(1) & _
                                        Format((XLF_VALORLIQUIDO * 100), "000000000000000") & _
                                        Format((XLF_DESCONTOACRESCIMO * 100), "000000000000000") & _
                                        Format((CDbl(FunNuloVal(TDBGrid1.Columns("Vlr Mora").Value)) * 100), "000000000000000") & _
                                        Format((XLF_MULTA * 100), "000000000000000") & _
                                        Format(((XLF_VALORLIQUIDO + XLF_DESCONTOACRESCIMO + CDbl(FunNuloVal(TDBGrid1.Columns("Vlr Mora").Value)) + XLF_MULTA) * 100), "000000000000000") & _
                                        Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & _
                                        Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & _
                                        Format(TDBGrid1.Columns("Venc.").Value, "MMyyyy") & _
                                        Space(10) & _
                                        Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30) & Space(30 - Len(Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30)))
                        'FGTS - GFIP
                        ElseIf XLT_FORMAPAGTO = "35" Then
                            
                            '018 - 019 Identificação do Tributo
                            '020 - 023 Código da Receita
                            '024 - 024 Tipo de Inscrição do Contribuinte 1 = cnpj | 2 = cei
                            '039 - 086 Código de Barras
                            '087 - 102 Identificador do FGTS
                            '103 - 111 Lacre de Conectividade Social
                            '112 - 113 Digito do Lacre de Conectividade Social
                            '114 - 143 Nome do Contribuinte
                            '144 - 151 Data do Pagamento
                            '152 - 165 Valor do Pagamento
                            '166 - 195 Complemneto do Registro
                            XLT_TEXTO = XLT_TEXTO & _
                                        "11" & _
                                        Format(TDBGrid1.Columns("Cod GPS/Receita").Value, "0000") & _
                                        "1" & _
                                        Format(XLT_CPFCNPJCONTRIBUINTE, "00000000000000") & _
                                        TDBGrid1.Columns("Nº Bloqueto").Value & _
                                        Format(TDBGrid1.Columns("Ident. FGTS").Value, "0000000000000000") & _
                                        "00000000000" & _
                                        Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30) & Space(30 - Len(Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 30))) & _
                                        Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & _
                                        Format((xlf_valor * 100), "00000000000000") & _
                                        Space(30)
                   
                        End If
                        

                        '196 - 215 Nº docto atribuído pela empresa
                        '216 - 230 Nº atribuído pelo banco - arquivo retorno
                        '231 - 240 Ocorrencias p/ retorno
                        XLT_TEXTO = XLT_TEXTO & TDBGrid1.Columns("Parcela").Value & Space(20 - Len(TDBGrid1.Columns("Parcela").Value)) & _
                                    Space(15) & _
                                    Space(10)
                        
                        Print #1, funTiraAcento(XLT_TEXTO, True)
                    
                    Else
                        
                        xlf_valor = (CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("DA").Value))
                        
                        XLI_NUMREG = XLI_NUMREG + 1
                        XLI_QTDREGLOTE = XLI_QTDREGLOTE + 1
                        XLI_QTDREGARQ = XLI_QTDREGARQ + 1
                        XLF_VALTOTLOTE = XLF_VALTOTLOTE + xlf_valor
                        
                        XLT_TEXTO = DatContaCorrente.Recordset.Fields!banc_cd_codigo
                        
                        '******DETALHE SEGMENTO J - Liquidação de títulos (bloquetos) em cobrança no Itaú e em outros Bancos *******
                        'Banco fornecedor = Mid(TDBGrid1.Columns("Bloqueto").Value, 1, 3)
                        'Moeda = Mid(TDBGrid1.Columns("Bloqueto").Value, 4, 1)
                        'Dígito Verificador = Mid(TDBGrid1.Columns("Bloqueto").Value, 5, 1)
                        'Valor Bloqueto = Mid(TDBGrid1.Columns("Bloqueto").Value, 6, 14)
                        'Campo Livre = Mid(TDBGrid1.Columns("Bloqueto").Value, 20, 25)
                        XLT_TEXTO = Format(DatContaCorrente.Recordset.Fields!banc_cd_codigo, "000") & _
                                    Format(XLI_LOTE, "0000") & _
                                    "3" & _
                                    Format(XLI_NUMREG, "00000") & _
                                    "J" & _
                                    "000"
                        
                        'Leitura ótica
                        If Len(TDBGrid1.Columns("Nº Bloqueto").Value) = 44 Then
                            
                            XLT_TEXTO = XLT_TEXTO & _
                                        Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 1, 3), "000") & _
                                        Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 4, 1), "0") & _
                                        Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 5, 1), "0") & _
                                        Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 6, 14), "00000000000000") & _
                                        Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 20, 25), "0000000000000000000000000")
                        
                        'Linha digitável
                        Else
                            
                            XLT_TEXTO = XLT_TEXTO & _
                            ValidaBloquetoSegmentoJ(Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 1, 3), "000") & _
                                        Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 4, 1), "0") & _
                                        Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 35, 1), "0") & _
                                        Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 34, 14), "00000000000000") & _
                                        Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 5, 5), "00000") & _
                                        Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 11, 10), "0000000000") & _
                                        Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 22, 10), "0000000000"))
                                        
                        End If
                        
                        XLT_TEXTO = XLT_TEXTO & _
                                    Mid(TDBGrid1.Columns("Fornecedor").Value, 1, 30) & _
                                    Space(30 - Len(Mid(TDBGrid1.Columns("Fornecedor").Value, 1, 30))) & _
                                    Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & _
                                    Format((xlf_valor * 100), "000000000000000") & _
                                    "000000000000000" & _
                                    "000000000000000" & _
                                    Format(TDBGrid1.Columns("Venc.").Value, "ddMMyyyy") & _
                                    Format((xlf_valor * 100), "000000000000000") & _
                                    "000000000000000" & _
                                    TDBGrid1.Columns("Parcela").Value & _
                                    Space(20 - Len(TDBGrid1.Columns("Parcela").Value)) & _
                                    Space(13) & _
                                    Space(15) & _
                                    Space(10)
                        
                        Print #1, funTiraAcento(XLT_TEXTO, True)
                        
                        'DETALHE SEGMENTO J52 OBRIGATORIO PARA BOLETO E OUTROS BANCOS
                        
                        If TDBGrid1.Columns("TipoForn").Value = "J" _
                            Or TDBGrid1.Columns("TipoForn").Value = "3" _
                            Or TDBGrid1.Columns("TipoForn").Value = "4" Then
                                XLT_TIPOFORN = "2"
                        Else
                            XLT_TIPOFORN = "1"
                        End If
                        
                        If TDBGrid1.Columns("TipoForn").Value = "F" Then
                            XLT_CGC_CEDENTE = Format(Mid(TDBGrid1.Columns("CGC_CPF").Value, 1, 3) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 5, 3) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 9, 3) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 13, 2), "00000000000000")
                        Else
                            XLT_CGC_CEDENTE = Mid(TDBGrid1.Columns("CGC_CPF").Value, 1, 2) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 4, 3) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 8, 3) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 12, 4) + _
                                    Mid(TDBGrid1.Columns("CGC_CPF").Value, 17, 2)
                        End If
                        
                        
                        XLT_TEXTO = Format(DatContaCorrente.Recordset.Fields!banc_cd_codigo, "000") & _
                                    Format(XLI_LOTE, "0000") & _
                                    "3" & _
                                    Format(XLI_NUMREG, "00000") & _
                                    "J" & _
                                    "000" & _
                                    "52" & _
                                    "2" & _
                                    Format(XLT_CGC_SACADA, "000000000000000") & _
                                    Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 40) & Space(40 - Len(Mid(DatEscolheEmpresa.Recordset.Fields!empr_tx_RazaoSocial, 1, 40))) & _
                                    XLT_TIPOFORN & _
                                    Format(XLT_CGC_CEDENTE, "000000000000000") & _
                                    Mid(TDBGrid1.Columns("Fornecedor").Value, 1, 40) & Space(40 - Len(Mid(TDBGrid1.Columns("Fornecedor").Value, 1, 40))) & _
                                    Space(1) & _
                                    Space(15) & _
                                    Space(40) & _
                                    Space(53)
                        Print #1, funTiraAcento(XLT_TEXTO, True)
                        
                        'INCREMENTO NO NUMERO DE REGISTRO APOS ENTRAR NO SEGMENTO J52
                        XLI_QTDREGLOTE = XLI_QTDREGLOTE + 1
                        XLI_QTDREGARQ = XLI_QTDREGARQ + 1
                                    
                    End If
                
                    '******DUPLICATA*******
                    XFT_SQL = "UPDATE Duplicatas " & _
                                    " SET dupl_tx_expBanco = 'S', " & _
                                    " coco_cd_Codigo = " & CboCCorrente.BoundText & ", " & _
                                    " dupl_tx_TipoPagRec = '4'" & _
                                "WHERE dupl_cd_duplicata = " & TDBGrid1.Columns("Código").Value
                    Conexao.Execute XFT_SQL
                    '**********************
                    
                    '******************REGISTRA LOG DA OPERAÇÃO**************************
                    ReDim XGM_MATRIZLOG(3, 2) As Variant
                    
                    XGM_MATRIZLOG(0, 0) = "Duplicata"
                    XGM_MATRIZLOG(1, 0) = "Valor"
                    XGM_MATRIZLOG(2, 0) = "Conta"
                                        
                    XGM_MATRIZLOG(0, 1) = TDBGrid1.Columns("Parcela").Value
                    XGM_MATRIZLOG(1, 1) = TDBGrid1.Columns("Valor").Value
                    XGM_MATRIZLOG(2, 1) = CboCCorrente.Text
                                        
                    'Call subRegistraLog("TelaExpBancaria", "1", funCriaDescricaoLog(XGM_MATRIZLOG, EXPORTACAO_FIN, PAGAMENTO_ELETRONICO_ITAU))
                    '*******************************************************************
                    
                    
                End If
                TDBGrid1.MoveNext
            Wend
                
            TDBGrid1.Bookmark = XLV_POSICAO '+ 1
            
            XLI_QTDREGARQ = XLI_QTDREGARQ + 1
            XLI_QTDREGLOTE = XLI_QTDREGLOTE + 1

            
            '**************TRAILER DE LOTE*****************
            
            If XLT_FORMAPAGTO = 16 Or XLT_FORMAPAGTO = 17 Or XLT_FORMAPAGTO = 18 Or XLT_FORMAPAGTO = 21 Or XLT_FORMAPAGTO = 35 Then
                
                XLF_SOMALOTE = Format(XLF_VALTOTLOTE * 100, "00000000000000")
                
                XLT_TEXTO = Format(DatContaCorrente.Recordset.Fields!banc_cd_codigo, "000") & _
                            Format(XLI_LOTE, "0000") & _
                            "5" & _
                            Space(9) & _
                            Format(XLI_QTDREGLOTE, "000000") & _
                            Format(XLF_VALTOTPRINCIPAL * 100, "00000000000000") & _
                            Format(XLF_VALTOTOUTRASENTIDADES * 100, "00000000000000") & _
                            Format(XLF_VALTOTACRESCIMOS * 100, "00000000000000") & _
                            XLF_SOMALOTE & _
                            Space(151) & _
                            Space(10)
            Else
                
                XLF_SOMALOTE = Format(XLF_VALTOTLOTE * 100, "000000000000000000")
                
                XLT_TEXTO = Format(DatContaCorrente.Recordset.Fields!banc_cd_codigo, "000") & _
                        Format(XLI_LOTE, "0000") & _
                        "5" & _
                        Space(9) & _
                        Format(XLI_QTDREGLOTE, "000000") & _
                        XLF_SOMALOTE & _
                        "000000000000000000" & _
                        Space(171) & _
                        Space(10)
            
            End If
            
            Print #1, funTiraAcento(XLT_TEXTO, True)
            
            
            '**********************************************
        End If
        
        TDBGrid1.MoveNext
        XLV_POSICAO = TDBGrid1.Bookmark
    Wend
    
    '******TRAILER DE ARQUIVO*******
    XLI_QTDREGARQ = XLI_QTDREGARQ + 1
    
    XLT_TEXTO = Format(DatContaCorrente.Recordset.Fields!banc_cd_codigo, "000") & _
                "9999" & _
                "9" & _
                Space(9) & _
                Format(XLI_LOTE, "000000") & _
                Format(XLI_QTDREGARQ, "000000") & _
                Space(211)
    Print #1, funTiraAcento(XLT_TEXTO, True)
    '**********************************************
    Close #1
           
    MsgBox "Exportação realizada com sucesso!", vbInformation + vbOKOnly, "ATENÇÃO"
    
    If MsgBox("Deseja imprimir a relação de lançamentos exportados?", vbYesNo + vbInformation, "Informação") = vbYes Then
        
        subImprimeListagem
        
    End If
    
    Conexao.CommitTrans
    subDesabilitaBotoes
    Exit Sub
End Sub

'Essa função imprime um Borderô para os registros selecionados
Sub subImprimeListagem()

    On Error GoTo TrataErro:
    
    Printer.TrackDefault = True
    
    Dim GuardaY As Single
    Dim LargPapel As Single, AltPapel As Single, AreaImpressao As Single
    Dim TitRel As String
    Dim RecebeCampo As Variant
    Dim GuardaX As Single, GuardaYInicial As Single
    Dim QuebraY As Single
    Dim ImprimirLinha As Boolean
    Dim xValor As Currency
    Dim xvalorTotal As Currency
    Dim XLI_TOTTITULO As Integer
    Dim XLV_POSICAO As Variant      'Posição do grid
    Dim XLT_FORMAPAGTO As String
    Dim XLT_FORMAPAGTOANTERIOR As String
    Dim Vetor(1 To 18) As String
    Dim indice As Integer
    Dim existe As Boolean
        
    TitRel = "Listagem dos Pagamentos a serem transmitidos"
    
    FrmImpressora.Show vbModal
    
    Printer.ScaleMode = 7  'vbCentimeters
    
    Printer.Orientation = 1  'Portrait
    LargPapel = Printer.Width / 567   'Convertendo Twips para Cms
    AltPapel = Printer.Height / 567   'Convertendo Twips para Cms
    
    subRodape 2, AltPapel, TitRel
    subCabecalho_Listagem_Relatorio TitRel
    GuardaY = Printer.CurrentY
    GuardaYInicial = Printer.CurrentY
    
    AreaImpressao = AltPapel - AltRodape      ' Variável setada em Rodape()
    
    GuardaY = Printer.CurrentY - 2
'    subImprimeTexto "VENC.", 2, GuardaY, 8, "Arial", True, False
'    subImprimeTexto "TÍTULO", 3.5, GuardaY, 8, "Arial", True, False
'    subImprimeTexto "FORNECEDOR", 5.2, GuardaY, 8, "Arial", True, False
'    subImprimeTexto "VALOR", 9.5, GuardaY, 8, "Arial", True, False
'    subImprimeTexto "PAGTO", 11.2, GuardaY, 8, "Arial", True, False
'    subImprimeTexto "FORMA PAGTO", 12.5, GuardaY, 8, "Arial", True, False
'    subImprimeTexto "AVISO", 16.7, GuardaY, 8, "Arial", True, False
'    subImprimeTexto "APROVA S/N", 17.8, GuardaY, 8, "Arial", True, False
'
'
'    subImprimeLinha 11.6, 15.7, 1
'    subImprimeLinha 15.9, 20, 1
'    GuardaY = Printer.CurrentY + 0.2
'    subImprimeLinha 2, 20, 3
'    Printer.Print ""
   
    
    XLI_TOTTITULO = 0
    TDBGrid1.MoveFirst
    XLV_POSICAO = TDBGrid1.Bookmark
    
    XLT_FORMAPAGTO = ""
    XLT_FORMAPAGTOANTERIOR = "A"
    xvalorTotal = 0
    
    If Not (TDBGrid1.EOF And TDBGrid1.BOF) Then
        While Not (TDBGrid1.EOF)
           
           XLT_FORMAPAGTO = Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2)
           
           existe = False
           For indice = 1 To 18
                If Vetor(indice) = XLT_FORMAPAGTO Then
                    existe = True
                Exit For
                End If
            Next indice
           
           If (TDBGrid1.Columns("Exp.").Value = "-1") And XLT_FORMAPAGTO <> XLT_FORMAPAGTOANTERIOR And Not existe Then
                
                XLT_FORMAPAGTOANTERIOR = XLT_FORMAPAGTO
                
                For indice = 1 To 18
                    If Vetor(indice) = "" Then
                        Vetor(indice) = XLT_FORMAPAGTO
                    Exit For
                    End If
                Next indice
                
                If Printer.CurrentY >= (AreaImpressao - 2) Then
                    Printer.NewPage
                    subRodape 2, AltPapel, TitRel
                    subCabecalho_Listagem (TitRel)
                    GuardaY = Printer.CurrentY - 2
                End If
                
                'GuardaY = Printer.CurrentY + 0.2
                subImprimeTexto TDBGrid1.Columns("Forma Pagto.").Value, 2, GuardaY + 1, 8, "Arial", True, False
                GuardaY = Printer.CurrentY + 0.2
                
                subImprimeTexto "VENC.", 2, GuardaY, 8, "Arial", True, False
                subImprimeTexto "TÍTULO", 3.5, GuardaY, 8, "Arial", True, False
                subImprimeTexto "FORNECEDOR", 5.2, GuardaY, 8, "Arial", True, False
                subImprimeTexto "VALOR", 9.5, GuardaY, 8, "Arial", True, False
                subImprimeTexto "PAGTO", 11.2, GuardaY, 8, "Arial", True, False
                subImprimeTexto "FORMA PAGTO", 12.5, GuardaY, 8, "Arial", True, False
                subImprimeTexto "AVISO", 16.7, GuardaY, 8, "Arial", True, False
                subImprimeTexto "APROVA S/N", 17.8, GuardaY, 8, "Arial", True, False
                
                
                subImprimeLinha 11.6, 15.7, 1
                subImprimeLinha 15.9, 20, 1
                GuardaY = Printer.CurrentY + 0.2
                subImprimeLinha 2, 20, 3
                Printer.Print ""
                
                xValor = 0
                TDBGrid1.MoveFirst
                While Not (TDBGrid1.EOF)
                    If (TDBGrid1.Columns("Exp.").Value = "-1") And XLT_FORMAPAGTO = Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) Then
                        If Printer.CurrentY >= (AreaImpressao - 0.35) Then
                            Printer.NewPage
                            subRodape 2, AltPapel, TitRel
                            subCabecalho_Listagem (TitRel)
                            
                            'subImprimeLinha 2, 20, 3
                            
                            GuardaY = Printer.CurrentY + 0.1
                            subImprimeTexto "VENC.", 2, GuardaY, 8, "Arial", True, False
                            subImprimeTexto "TÍTULO", 3.5, GuardaY, 8, "Arial", True, False
                            subImprimeTexto "FORNECEDOR", 5.2, GuardaY, 8, "Arial", True, False
                            subImprimeTexto "VALOR", 9.5, GuardaY, 8, "Arial", True, False
                            subImprimeTexto "PAGTO", 11.2, GuardaY, 8, "Arial", True, False
                            subImprimeTexto "FORMA PAGTO", 12.5, GuardaY, 8, "Arial", True, False
                            subImprimeTexto "AVISO", 16.7, GuardaY, 8, "Arial", True, False
                            subImprimeTexto "APROVA S/N", 17.8, GuardaY, 8, "Arial", True, False
                            
                            subImprimeLinha 11.6, 15.7, 1
                            subImprimeLinha 15.9, 20, 1
                            GuardaY = Printer.CurrentY + 0.1
                            subImprimeLinha 2, 20, 3
                            Printer.Print ""
                        End If
                        
                        GuardaY = Printer.CurrentY
                        RecebeCampo = TDBGrid1.Columns("Venc.")
                        subQuebraTexto FunNulo(RecebeCampo), 2, 1.3, 7.5, "Arial", False, False
                        QuebraY = Printer.CurrentY
            
                        Printer.CurrentY = GuardaY
                        RecebeCampo = TDBGrid1.Columns("Proc. Pagto.")
                        subQuebraTexto FunNulo(RecebeCampo), 3.5, 1.5, 7.5, "Arial", False, False
                        
                        Printer.CurrentY = GuardaY
                        RecebeCampo = TDBGrid1.Columns("Fornecedor")
                        subQuebraTexto FunNulo(RecebeCampo), 5.2, 4, 7.5, "Arial", False, False
                        If QuebraY < Printer.CurrentY Then
                            QuebraY = Printer.CurrentY
                        End If
                        
                        Printer.CurrentY = GuardaY
                        RecebeCampo = TDBGrid1.Columns("Valor")
                        subQuebraTexto FunNulo(RecebeCampo), 9.5, 1.5, 7.5, "Arial", False, False
                        xValor = xValor + CCur(TDBGrid1.Columns("Valor"))
                        
                        Printer.CurrentY = GuardaY
                        RecebeCampo = TDBGrid1.Columns("Venc.")
                        subQuebraTexto FunNulo(RecebeCampo), 11.2, 1.5, 7.5, "Arial", False, False
                        
                        Printer.CurrentY = GuardaY
                        RecebeCampo = TDBGrid1.Columns("Forma Pagto.")
                        subQuebraTexto FunNulo(RecebeCampo), 12.5, 4, 7.5, "Arial", False, False
                        If QuebraY < Printer.CurrentY Then
                            QuebraY = Printer.CurrentY
                        End If
                        
                        Printer.CurrentY = GuardaY
                        RecebeCampo = Mid(TDBGrid1.Columns("Aviso"), 1, 1)
                        subQuebraTexto FunNulo(RecebeCampo), 17, 1, 7.5, "Arial", False, False
                        
                        Printer.CurrentY = GuardaY
                        RecebeCampo = "___"
                        subQuebraTexto FunNulo(RecebeCampo), 18.5, 1, 7.5, "Arial", False, False
                        
                        Printer.CurrentY = QuebraY + 0.2
                        
                        XLI_TOTTITULO = XLI_TOTTITULO + 1
                    End If
                    TDBGrid1.MoveNext
                Wend
                
                TDBGrid1.Bookmark = XLV_POSICAO
                
                'TOTAL DOS TÍTULOS (R$)
                GuardaY = Printer.CurrentY + 0.4
                subImprimeLinha 2, 20, 3
                GuardaY = Printer.CurrentY + 0.2
                Printer.CurrentY = GuardaY
                RecebeCampo = "TOTAL: "
                subQuebraTexto FunNulo(RecebeCampo), 2, 1.6, 9, "Arial", True, False
                QuebraY = Printer.CurrentY
        
                Printer.CurrentY = GuardaY
                RecebeCampo = Format(xValor, "standard")
                xvalorTotal = xvalorTotal + xValor
                subQuebraTexto FunNulo(RecebeCampo), 9.5, 4, 8, "Arial", True, False
                If QuebraY < Printer.CurrentY Then
                    QuebraY = Printer.CurrentY
                End If
                'GuardaY = Printer.CurrentY + 1#
                'Printer.CurrentY = GuardaY
                GuardaY = Printer.CurrentY
            
'                'TOTAL DA QTD DE TÍTULOS
'                GuardaY = Printer.CurrentY + 0.2
'                Printer.CurrentY = GuardaY
'                RecebeCampo = "TOTAL DE TÍTULOS: "
'                subQuebraTexto FunNulo(RecebeCampo), 2, 3.5, 9, "Arial", True, False
'                QuebraY = Printer.CurrentY
'
'                Printer.CurrentY = GuardaY
'                RecebeCampo = XLI_TOTTITULO
'                subQuebraTexto FunNulo(RecebeCampo), 6, 4, 8, "Arial", True, False
'                If QuebraY < Printer.CurrentY Then
'                    QuebraY = Printer.CurrentY
'                End If
'                GuardaY = Printer.CurrentY + 1#
'                Printer.CurrentY = GuardaY
            
                'TDBGrid1.MoveFirst
'            Else
'                Printer.Print ""
            End If
        
        TDBGrid1.MoveNext
        XLV_POSICAO = TDBGrid1.Bookmark
        
        Wend
        
        If Printer.CurrentY >= (AreaImpressao - 0.35) Then
            Printer.NewPage
            subRodape 2, AltPapel, TitRel
            subCabecalho_Listagem (TitRel)
            
        End If
        
        'TOTAL DOS TÍTULOS (R$) GERAL
        GuardaY = Printer.CurrentY + 0.5
        Printer.CurrentY = GuardaY
        subImprimeLinha 2, 20, 3
        GuardaY = Printer.CurrentY + 0.2
        Printer.CurrentY = GuardaY
        RecebeCampo = "TOTAL GERAL: "
        subQuebraTexto FunNulo(RecebeCampo), 2, 10, 9, "Arial", True, False
        QuebraY = Printer.CurrentY

        Printer.CurrentY = GuardaY
        RecebeCampo = Format(xvalorTotal, "standard")
        subQuebraTexto FunNulo(RecebeCampo), 9.5, 4, 8, "Arial", True, False
        If QuebraY < Printer.CurrentY Then
            QuebraY = Printer.CurrentY
        End If
        'GuardaY = Printer.CurrentY + 1#
        'Printer.CurrentY = GuardaY
        
        'TOTAL DA QTD DE TÍTULOS
        GuardaY = Printer.CurrentY + 0.2
        Printer.CurrentY = GuardaY
        RecebeCampo = "TOTAL DE TÍTULOS: "
        subQuebraTexto FunNulo(RecebeCampo), 2, 3.5, 9, "Arial", True, False
        QuebraY = Printer.CurrentY

        Printer.CurrentY = GuardaY
        RecebeCampo = XLI_TOTTITULO
        subQuebraTexto FunNulo(RecebeCampo), 6, 4, 8, "Arial", True, False
        If QuebraY < Printer.CurrentY Then
            QuebraY = Printer.CurrentY
        End If
        GuardaY = Printer.CurrentY + 1#
        Printer.CurrentY = GuardaY
    
    End If
    
    Printer.EndDoc

Exit Sub

TrataErro:
    
    If (Err.Number = 482) Then
        MsgBox "Sua impressora padrão não está funcionando corretamente", vbExclamation
    Else
        funTrataErros (ComMensagem)
    End If
    Exit Sub
End Sub


Private Sub CmdFiltro_Click()
    Set Formulario = TelaExpBancaria
    
    subTelaValoresGlobais "P"
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    subTelaValoresGlobais "G"

    If Filtrou = True Then
        subCarregaVetor FRM_FiltroAtual, Array("dupl_dt_vencimento", "dupl_tx_ExpBanco", "Parcela", _
                    "focl_tx_RazaoSocial", "dupl_vl_valor", "DA", "FORMAPAGTO", "FinalidadeDOC", "FinalidadeTED", "AVISO", _
                    "dupl_tx_DocPagRec", "dupl_tx_ExpBanco", "dupl_cd_Duplicata", _
                    "banc_cd_Codigo", "bafo_cd_Agencia", "bafo_nr_Conta", "bafo_nr_Dac", _
                    "focl_tx_Tipo", "focl_tx_CGCCPF", "focl_cd_FornCli"), Vetor1, TDBGrid1
    End If
    
    subHabilitaBotoes
    TDBGrid1.SetFocus
End Sub

Private Sub CmdImprimir_Click()
    Call subImprimeListagemGRIDUnBound(2, TDBGrid1.PrintInfo, "Listagem de Contas a Pagar")
End Sub

Private Sub CmdPesquisar_Click()
    Dim XLT_CONDICAO As String  'Armazena condiçõe para o filtro

    XLT_CONDICAO = " WHERE empr_cd_empresa = " & PCodEmpresa & ""

    If IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
        XLT_CONDICAO = XLT_CONDICAO + " AND (dupl_dt_vencimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ""
        XLT_CONDICAO = XLT_CONDICAO + " AND dupl_dt_vencimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
    ElseIf IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
        XLT_CONDICAO = XLT_CONDICAO + " AND (dupl_dt_vencimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ")"
    ElseIf Not IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
        XLT_CONDICAO = XLT_CONDICAO + " AND (dupl_dt_vencimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
    End If

    XFT_SQL = _
            "SELECT *, " & _
            "       (Acrescimo+Desconto) as DA , " & _
            "       '-1' as EXP , " & _
            "       'N' as MARCA , " & _
            "       (CASE focl_tx_Tipo " & _
            "           WHEN 'F' THEN " & _
            "               CASE " & _
            "                   WHEN dupl_vl_valor <= 4999.99 THEN " & _
            "                       CASE " & _
            "                           WHEN banc_cd_codigo = 341 or banc_cd_codigo = 409 THEN " & _
            "                               '01 - CRÉDITO EM CONTA CORRENTE NO ITAÚ' " & _
            "                           ELSE " & _
            "                               '03 - DOC ""C"" - OUTRO TITULAR' " & _
            "                       END "
XFT_SQL = XFT_SQL & _
            "                   ELSE " & _
            "                       CASE " & _
            "                           WHEN banc_cd_codigo = 341 or banc_cd_codigo = 409 THEN " & _
            "                               '01 - CRÉDITO EM CONTA' " & _
            "                           ELSE " & _
            "                               '41 - TED ""C"" - OUTRO TITULAR' " & _
            "                       END " & _
            "               END "
XFT_SQL = XFT_SQL & _
            "           ELSE " & _
            "               CASE " & _
            "                   WHEN focl_tx_cgccpf = '" & XGT_CGC & "' THEN " & _
            "                       CASE " & _
            "                           WHEN dupl_vl_valor <= 4999.99 THEN " & _
            "                               '07 - DOC ""D"" - MESMO TITULAR' " & _
            "                           ELSE  " & _
            "                               '43 - TED ""D"" - MESMO TITULAR' " & _
            "                       END " & _
            "                   ELSE " & _
            "                       '31 - PAGTO DE TÍTULOS EM COBRANCA EM OUTROS BANCOS' " & _
            "               END " & _
            "       END) AS FORMAPAGTO, "
XFT_SQL = XFT_SQL & _
            "       (CASE focl_tx_Tipo " & _
            "           WHEN 'F' THEN " & _
            "               CASE " & _
            "                   WHEN dupl_vl_valor <= 4999.99 THEN " & _
            "                       CASE " & _
            "                           WHEN banc_cd_codigo = 341 or banc_cd_codigo = 409 THEN " & _
            "                               '' " & _
            "                           ELSE " & _
            "                               '01 - CRÉDITO EM CONTA' " & _
            "                       END "
XFT_SQL = XFT_SQL & _
            "                   ELSE " & _
            "                       '' " & _
            "               END "
XFT_SQL = XFT_SQL & _
            "           ELSE " & _
            "               CASE " & _
            "                   WHEN focl_tx_cgccpf = '" & XGT_CGC & "' THEN " & _
            "                       CASE " & _
            "                           WHEN dupl_vl_valor <= 4999.99 THEN " & _
            "                               '01 - CRÉDITO EM CONTA' " & _
            "                           ELSE  " & _
            "                               '' " & _
            "                       END " & _
            "                   ELSE " & _
            "                       '' " & _
            "               END " & _
            "       END) AS FinalidadeDOC, " & _
            "       (CASE focl_tx_Tipo " & _
            "           WHEN 'F' THEN " & _
            "               CASE " & _
            "                   WHEN dupl_vl_valor <= 4999.99 THEN " & _
            "                       CASE " & _
            "                           WHEN banc_cd_codigo = 341 or banc_cd_codigo = 409 THEN " & _
            "                               '' " & _
            "                           ELSE " & _
            "                               '' " & _
            "                       END "
XFT_SQL = XFT_SQL & _
            "                   ELSE " & _
            "                       CASE " & _
            "                           WHEN banc_cd_codigo = 341 or banc_cd_codigo = 409 THEN " & _
            "                               '' " & _
            "                           ELSE " & _
            "                               '00010 - CRÉDITO EM CONTA' " & _
            "                       END " & _
            "               END "
XFT_SQL = XFT_SQL & _
            "           ELSE " & _
            "               CASE " & _
            "                   WHEN focl_tx_cgccpf = '" & XGT_CGC & "' THEN " & _
            "                       CASE " & _
            "                           WHEN dupl_vl_valor <= 4999.99 THEN " & _
            "                               '' " & _
            "                           ELSE  " & _
            "                               '00010 - CRÉDITO EM CONTA' " & _
            "                       END " & _
            "                   ELSE " & _
            "                       '' " & _
            "               END " & _
            "       END) AS FinalidadeTED, " & _
            "       '0 - NÃO EMITE AVISO' AS AVISO, " & _
            "       '' as BLOQUETO, " & _
            "       '' as CODRECEITA, " & _
            "       '' as CPFCNPJCONTRIBUINTE,  " & _
            "       '' as VALOROUTRASENTIDADES, " & _
            "       '' as VALORRECEITAACUMULADA_DAS, " & _
            "       '' as VALORPERCACUMULADO_DAS, " & _
            "       '' as VALORMULTA, " & _
            "       '' as IDENTFGTS, "
XFT_SQL = XFT_SQL & _
            "       focl_tx_tipochavepix , " & _
            "       focl_tx_chavepix  " & _
            "FROM ConsFINExpBanco " & XLT_CONDICAO & " ORDER BY dupl_dt_vencimento, focl_tx_RazaoSocial"
                
    subCarregaVetor XFT_SQL, Array("dupl_dt_vencimento", "EXP", "Parcela", _
                    "focl_tx_RazaoSocial", "dupl_vl_valor", "DA", "FORMAPAGTO", "FinalidadeDOC", "FinalidadeTED", "AVISO", _
                    "BLOQUETO", "MARCA", "dupl_cd_Duplicata", _
                    "banc_cd_Codigo", "bafo_cd_Agencia", "bafo_nr_Conta", "bafo_nr_Dac", _
                    "focl_tx_Tipo", "focl_tx_CGCCPF", "focl_cd_FornCli", "nofi_tx_historico", _
                    "CODRECEITA", "CPFCNPJCONTRIBUINTE", "nofi_dt_entrada", "dupl_vl_valor", "VALOROUTRASENTIDADES", _
                    "VALORRECEITAACUMULADA_DAS", "VALORPERCACUMULADO_DAS", "VALORMULTA", "IDENTFGTS", "focl_tx_tipochavepix", "focl_tx_chavepix"), Vetor1, TDBGrid1
    
    subCarregaVariaveis XFT_SQL
    
    TDBGrid1.Refresh
    
    If Vetor1(0, 0) <> Empty Then
        subHabilitaBotoes
        TDBGrid1.Enabled = True
        TDBGrid1.MoveFirst
    Else
        MsgBox "Não existem pagamentos pendentes para este período!", vbInformation + vbOKOnly, "ATENÇÃO"
        subDesabilitaBotoes
        TDBGrid1.Enabled = False
        Exit Sub
    End If

    CmdExportacao.Enabled = True
    filtra_especial = True
    subTelaValoresGlobais "G"
    
    CmdPesquisar.Enabled = False
End Sub

Private Sub CmdSair_Click()
    Unload Me
End Sub

Private Sub Combo1_Change()

End Sub

Private Sub dtpFim_Change()
    CmdPesquisar.Enabled = True
End Sub

Private Sub dtpInicio_Change()
    CmdPesquisar.Enabled = True
End Sub

Private Sub TDBGrid1_AfterColEdit(ByVal ColIndex As Integer)
    If ColIndex = COLUNASGRID.NUMERO_BLOQUETO And (Mid(TDBGrid1.Columns("Nº Bloqueto"), 1, 3) = "341" Or Mid(TDBGrid1.Columns("Nº Bloqueto"), 1, 3) = "409") Then
        TDBGrid1.Columns("Forma Pagto.") = "30 - PAGTO DE TÍTULOS EM COBRANCA NO ITAÚ"
    ElseIf ColIndex = COLUNASGRID.NUMERO_BLOQUETO And (Mid(TDBGrid1.Columns("Nº Bloqueto"), 1, 3) <> "341" Or Mid(TDBGrid1.Columns("Nº Bloqueto"), 1, 3) <> "409") Then
        TDBGrid1.Columns("Forma Pagto.") = "31 - PAGTO DE TÍTULOS EM COBRANÇA EM OUTROS BRANCOS"
    End If
    
        
    If ColIndex = COLUNASGRID.FORMA_PAGTO And Mid(TDBGrid1.Columns("Forma Pagto."), 1, 2) <> "03" And Mid(TDBGrid1.Columns("Forma Pagto."), 1, 2) <> "07" Then
        TDBGrid1.Columns("Finalidade DOC") = ""
    End If
    
    If ColIndex = COLUNASGRID.FORMA_PAGTO And Mid(TDBGrid1.Columns("Forma Pagto."), 1, 2) <> "41" And Mid(TDBGrid1.Columns("Forma Pagto."), 1, 2) <> "43" Then
        TDBGrid1.Columns("Finalidade TED") = ""
    End If
    
    
    If ColIndex = COLUNASGRID.FINALIDADE_DOC And Mid(TDBGrid1.Columns("Forma Pagto."), 1, 2) <> "03" And Mid(TDBGrid1.Columns("Forma Pagto."), 1, 2) <> "07" Then
        TDBGrid1.Columns("Finalidade DOC") = ""
    End If
    
    
    If ColIndex = COLUNASGRID.FINALIDADE_TED And Mid(TDBGrid1.Columns("Forma Pagto."), 1, 2) <> "41" And Mid(TDBGrid1.Columns("Forma Pagto."), 1, 2) <> "43" Then
        TDBGrid1.Columns("Finalidade TED") = ""
    End If
    
    If ColIndex = COLUNASGRID.FORMA_PAGTO And (Mid(TDBGrid1.Columns("Forma Pagto."), 1, 2) = "03" Or Mid(TDBGrid1.Columns("Forma Pagto."), 1, 2) = "07") And TDBGrid1.Columns("Finalidade DOC") = "" Then
        TDBGrid1.Columns("Finalidade DOC") = "01 - CRÉDITO EM CONTA "
    End If
    
    If ColIndex = COLUNASGRID.FORMA_PAGTO And (Mid(TDBGrid1.Columns("Forma Pagto."), 1, 2) = "41" Or Mid(TDBGrid1.Columns("Forma Pagto."), 1, 2) = "43") And TDBGrid1.Columns("Finalidade TED") = "" Then
        TDBGrid1.Columns("Finalidade TED") = "00010 - CRÉDITO EM CONTA "
    End If
    
End Sub

Private Sub TDBGrid1_ComboSelect(ByVal ColIndex As Integer)
    TDBGrid1.EditActive = False
End Sub

Private Sub TDBGrid1_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueDBGrid70.StyleDisp)
    If TDBGrid1.Columns("Tipo").CellText(Bookmark) = "A Pagar" Then
        RowStyle.ForeColor = &HFF&
    ElseIf TDBGrid1.Columns("Forma Pagto.").CellText(Bookmark) = "16 - DARF NORMAL" Then
        RowStyle.ForeColor = &HFF&
    End If
    
End Sub

'Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
'    If Button = 2 Then   'Verifica se o botão da direita foi pressionado
'        If TDBGrid1.ColContaining(x) = 1 Or TDBGrid1.ColContaining(x) = 6 Or TDBGrid1.ColContaining(x) = 7 Or TDBGrid1.ColContaining(x) = 8 Then
'            MsgBox "Esta coluna não pode ser filtrada."
'        Else
'            Set Formulario = TelaExpBancaria
'            subTelaValoresGlobais "P"
'
'            FunExecutaFiltroUnbound Array("dupl_dt_vencimento", "dupl_tx_ExpBanco", "Parcela", _
'                    "focl_tx_RazaoSocial", "dupl_vl_valor", "DA", "FORMAPAGTO", "FinalidadeDOC", "FinalidadeTED", "AVISO", _
'                    "dupl_tx_DocPagRec", "dupl_tx_ExpBanco", "dupl_cd_Duplicata", _
'                    "banc_cd_Codigo", "bafo_cd_Agencia", "bafo_nr_Conta", "bafo_nr_Dac", _
'                    "focl_tx_Tipo", "focl_tx_CGCCPF", "focl_cd_FornCli"), Vetor1, TDBGrid1, Formulario, x, XFT_SQL
'            subTelaValoresGlobais "G"
'        End If
'    End If
'    subHabilitaBotoes
'End Sub


Private Sub Form_Activate()
    Set Formulario = TelaExpBancaria

    If CarregouGrid Then
        If Not PrimeiraVez Then
            subTelaValoresGlobais "P"
        End If

        PrimeiraVez = False
    End If
    
    dtpInicio.SetFocus
End Sub

Private Sub Form_Load()
    
    Set Formulario = TelaExpBancaria
    
    Call AjustaTela
             
    subConectarControleDadosNV DatContaCorrente, "SELECT * FROM ConsGENCCcombo where coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' AND banc_cd_codigo=341 ORDER BY coco_tx_Descricao", Estatico
    subConectarControleDadosNV DatEscolheEmpresa, "SELECT * FROM Empresas ORDER BY empr_tx_Fantasia", Estatico
        
    subDesabilitaBotoes
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Unload Me
End Sub


Private Sub TxtCCorrente2_LostFocus()
    If TxtCCorrente2.Text <> "" Then
        CboCCorrente.BoundText = TxtCCorrente2.Text
        If CboCCorrente.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            TxtCCorrente2.SetFocus
        End If
    End If
End Sub


Private Function ValidaBloquetoSegmentoO(bloqueto As String) As String

    Dim referencia As String
    Dim total As Integer
    Dim dac As Integer
    Dim dv1 As Integer
    Dim dv2 As Integer
    Dim dv3 As Integer
    Dim dv4 As Integer
    Dim identValorReal As String
    
    total = 0
    dac = 0
    dv1 = 0
    dv2 = 0
    dv3 = 0
    dv4 = 0
    identValorReal = ""
    referencia = ""
    
    If Len(bloqueto) = 44 Then
    
        identValorReal = Mid(bloqueto, 3, 1)
    
        If identValorReal = "6" Or identValorReal = "7" Then
        
            'Tomando-se  os  43  algarismos  que  compõem  o  Código  de  Barras  (sem  considerar  a  4ª  posição),
            'multiplique-os, iniciando-se da direita para a esquerda, pela sequência numérica de 2 1 2 1....
            referencia = Mid(bloqueto, 1, 3) & Mid(bloqueto, 5, 40)
           
            'total da soma dos dígitos da multiplicação
            total = Acumulador(referencia, 10)
            
            'dígito verificador geral
            dac = CalculaDV(total, 10)
            
            'inclui o dígito verificador geral
            referencia = Mid(referencia, 1, 3) & dac & Mid(referencia, 4, 40)
        
        ElseIf identValorReal = "8" Or identValorReal = "9" Then
            
           'Tomando-se  os  43  algarismos  que  compõem  o  Código  de  Barras  (sem  considerar  a  5ª  posição),
           'multiplique-os,  iniciando-se da direita para a esquerda, pela sequência  numérica de 2 a 9 ( 2, 3, 4, 5, 6,
           '7, 8, 9, 2, 3, 4... e assim por diante);
                       
            'referencia = Mid(bloqueto, 1, 4) & Mid(bloqueto, 6, 39)
            
            'total da multiplicação do campo
            'total = Acumulador(referencia, 11)
            
            'dígito verificador geral
            'dac = CalculaDV(total, 11)
                        
            'inclui o dígito verificador geral
            'referencia = Mid(referencia, 1, 3) & dac & Mid(referencia, 4, 40)
            
            referencia = bloqueto

        End If
        
        'inclui o dígito verificador geral
        'referencia = Mid(referencia, 1, 3) & dac & Mid(referencia, 4, 40)
        
        'Cálcula dos DV
        If identValorReal = "6" Or identValorReal = "7" Then
            
            dv1 = CalculaDV(Acumulador(Mid(referencia, 1, 11), 10), 10)
            dv2 = CalculaDV(Acumulador(Mid(referencia, 12, 11), 10), 10)
            dv3 = CalculaDV(Acumulador(Mid(referencia, 23, 11), 10), 10)
            dv4 = CalculaDV(Acumulador(Mid(referencia, 34, 11), 10), 10)
            
        Else
        
            dv1 = CalculaDV(Acumulador(Mid(referencia, 1, 11), 11), 11)
            dv2 = CalculaDV(Acumulador(Mid(referencia, 12, 11), 11), 11)
            dv3 = CalculaDV(Acumulador(Mid(referencia, 23, 11), 11), 11)
            dv4 = CalculaDV(Acumulador(Mid(referencia, 34, 11), 11), 11)

        End If
        
        ValidaBloquetoSegmentoO = Mid(referencia, 1, 11) & dv1 & Mid(referencia, 12, 11) & dv2 & Mid(referencia, 23, 11) & dv3 & Mid(referencia, 34, 11) & dv4
        
    Else
    
        ValidaBloquetoSegmentoO = bloqueto
        
    End If
    
End Function

Private Function ValidaBloquetoSegmentoJ(bloqueto As String) As String

    Dim referencia As String
    Dim total As Integer
    Dim dac As Integer
    
    total = 0
    dac = 0
 
    'Tomando-se  os  43  algarismos  que  compõem  o  Código  de  Barras  (sem  considerar  a  5ª  posição),
    'multiplique-os, iniciando-se da direita para a esquerda, pela sequência numérica de 2 1 2 1....
    referencia = Mid(bloqueto, 1, 4) & Mid(bloqueto, 6, 39)
   
    'total da soma dos dígitos da multiplicação
    total = Acumulador(referencia, 11)
    
    'dígito verificador geral
    dac = CalculaDV(total, 11)
    
    'inclui o dígito verificador geral
    referencia = Mid(referencia, 1, 4) & dac & Mid(referencia, 5, 39)
        
    ValidaBloquetoSegmentoJ = referencia
    
End Function



Private Function Acumulador(Campo As String, modulo As Integer) As Integer

    Dim total As Integer
    Dim Posicao As Integer
    Dim digitoMultiplicador As Integer
    
    total = 0
    Posicao = Len(Campo)
    digitoMultiplicador = 2
    
    'Acumula a soma dos dígitos da multiplicação para as posições
    If modulo = 10 Then
    
        For Posicao = Len(Campo) To 1 Step -1
            
            total = total + SomaDigitos((digitoMultiplicador * Mid(Campo, Posicao, 1)))
            
            If digitoMultiplicador = 2 Then
                digitoMultiplicador = 1
            Else
                digitoMultiplicador = 2
            End If
            
        Next
    
    'Acumula a soma da multiplicação para as posições
    ElseIf modulo = 11 Then
    
        For Posicao = Len(Campo) To 1 Step -1
            
            If digitoMultiplicador = 10 Then
                digitoMultiplicador = 2
            End If
            
            total = total + (digitoMultiplicador * Mid(Campo, Posicao, 1))
            
            digitoMultiplicador = digitoMultiplicador + 1
            
        Next
        
    End If
    
    Acumulador = total
    
End Function


Private Function CalculaDV(valorAcumulado As Integer, modulo As Integer) As Integer

    Dim dv As Integer
    Dim Resto As Integer
    
    Resto = 0
    
    Select Case modulo
    
        Case 11
        
            Resto = valorAcumulado Mod 11
            
            If Resto > 0 Then
                dv = 11 - Resto
            End If
            
            If Resto = 0 Then
                dv = 0
            ElseIf dv = 0 Or dv = 1 Or dv = 10 Or dv = 11 Then
                dv = 1
            End If
            
        Case 10
        
            Resto = valorAcumulado Mod 10
            
            dv = 10 - Resto
            
            If dv = 10 Then
                dv = 0
            End If
    
    End Select
    
    CalculaDV = dv

End Function


Private Function SomaDigitos(Valor As Integer) As Integer
    
    Dim Posicao As Integer
    Dim total As Integer
    Dim digitos As String
    
    total = 0
    Posicao = 0
    digitos = Valor
    
    If Len(digitos) > 1 Then
    
        For Posicao = 1 To Len(digitos) Step 1
        
            total = total + CInt(Mid(digitos, Posicao, 1))
        
        Next
        
        SomaDigitos = total
    
    Else
        
        SomaDigitos = Valor
    
    End If
    
End Function


Private Function ValidaBancoBloqueto(dados As ADODB.Recordset, Banco As Integer) As Boolean
    
    Dim bancoValido As Boolean
    bancoValido = False

    If Not dados.EOF Or Not dados.BOF Then
        dados.MoveFirst
    
        While Not dados.EOF
        
            If dados.Fields("banc_cd_codigo") = Banco Then
                bancoValido = True
            End If
        
            dados.MoveNext
        Wend
        
    End If
    
    ValidaBancoBloqueto = bancoValido

End Function


Private Function DataFatorVencimento(fator As Integer) As Date

    Dim dataBase As Date
    'A data 07/10/1997 foi instituída pelo BACEN (Banco Central do Brasil) como a data base para a contagem de dias que correspondem ao vencimento do boleto bancário
    '(data 07/10/1997 = vencimento 0001 no boleto bancário)
    
    dataBase = "07/10/1997"
    
    ValidaDataFatorVencimento = DateAdd("D", fator, dataBase)

End Function






