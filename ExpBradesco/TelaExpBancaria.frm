VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form TelaExpBancaria 
   Caption         =   "Exportação Bancária - BRADESCO"
   ClientHeight    =   4560
   ClientLeft      =   840
   ClientTop       =   300
   ClientWidth     =   8895
   Icon            =   "TelaExpBancaria.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   4560
   ScaleWidth      =   8895
   WindowState     =   2  'Maximized
   Begin TrueDBGrid70.TDBGrid TDBGrid1 
      Height          =   3090
      Left            =   30
      TabIndex        =   18
      Top             =   975
      Width           =   8835
      _ExtentX        =   15584
      _ExtentY        =   5450
      _LayoutType     =   4
      _RowHeight      =   42
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Venc."
      Columns(0).FooterText=   "D"
      Columns(0).DataField=   "dupl_dt_Vencimento"
      Columns(0).NumberFormat=   "dd/MM/yy"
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
      Columns(6)._MaxComboItems=   20
      Columns(6).ValueItems(0)._DefaultItem=   0
      Columns(6).ValueItems(0).Value=   "01 - CRÉDITO EM CONTA CORRENTE OU POUPANÇA"
      Columns(6).ValueItems(0).Value.vt=   8
      Columns(6).ValueItems(0).DisplayValue=   "01 - CRÉDITO EM CONTA CORRENTE NO ITAÚ"
      Columns(6).ValueItems(0).DisplayValue.vt=   8
      Columns(6).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(1)._DefaultItem=   0
      Columns(6).ValueItems(1).Value=   "02 - CHEQUE OP (ORDEM DE PAGAMENTO)"
      Columns(6).ValueItems(1).Value.vt=   8
      Columns(6).ValueItems(1).DisplayValue=   "03 - DOC C"
      Columns(6).ValueItems(1).DisplayValue.vt=   8
      Columns(6).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(2)._DefaultItem=   0
      Columns(6).ValueItems(2).Value=   "03 - DOC C"
      Columns(6).ValueItems(2).Value.vt=   8
      Columns(6).ValueItems(2).DisplayValue=   "05 - CRÉDITO EM CONTA POUPANÇA"
      Columns(6).ValueItems(2).DisplayValue.vt=   8
      Columns(6).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(3)._DefaultItem=   0
      Columns(6).ValueItems(3).Value=   "3D - DOC D"
      Columns(6).ValueItems(3).Value.vt=   8
      Columns(6).ValueItems(3).DisplayValue=   "3D - DOC D"
      Columns(6).ValueItems(3).DisplayValue.vt=   8
      Columns(6).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(4)._DefaultItem=   0
      Columns(6).ValueItems(4).Value=   "05 - CRÉDITO EM CONTA REAL TIME"
      Columns(6).ValueItems(4).Value.vt=   8
      Columns(6).ValueItems(4).DisplayValue=   "10 - ORDEM DE PAGAMENTO"
      Columns(6).ValueItems(4).DisplayValue.vt=   8
      Columns(6).ValueItems(4)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(5)._DefaultItem=   0
      Columns(6).ValueItems(5).Value=   "07 - TED CIP C"
      Columns(6).ValueItems(5).Value.vt=   8
      Columns(6).ValueItems(5).DisplayValue=   "30 - PAGTO DE TÍTULOS EM COBRANÇA NO ITAÚ"
      Columns(6).ValueItems(5).DisplayValue.vt=   8
      Columns(6).ValueItems(5)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(6)._DefaultItem=   0
      Columns(6).ValueItems(6).Value=   "7D - TED CIP D"
      Columns(6).ValueItems(6).Value.vt=   8
      Columns(6).ValueItems(6).DisplayValue=   "7D - TED CIP D"
      Columns(6).ValueItems(6).DisplayValue.vt=   8
      Columns(6).ValueItems(6)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(7)._DefaultItem=   0
      Columns(6).ValueItems(7).Value=   "08 - TED STR C"
      Columns(6).ValueItems(7).Value.vt=   8
      Columns(6).ValueItems(7).DisplayValue=   "31 - PAGTO DE TÍTULOS EM COBRANÇA EM OUTROS "
      Columns(6).ValueItems(7).DisplayValue.vt=   8
      Columns(6).ValueItems(7)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(8)._DefaultItem=   0
      Columns(6).ValueItems(8).Value=   "8D - TED STR D"
      Columns(6).ValueItems(8).Value.vt=   8
      Columns(6).ValueItems(8).DisplayValue=   "8D - TED STR D"
      Columns(6).ValueItems(8).DisplayValue.vt=   8
      Columns(6).ValueItems(8)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(9)._DefaultItem=   0
      Columns(6).ValueItems(9).Value=   "30 - TÍTULO ELETRÔNICO BRADESCO"
      Columns(6).ValueItems(9).Value.vt=   8
      Columns(6).ValueItems(9).DisplayValue=   "41 - t"
      Columns(6).ValueItems(9).DisplayValue.vt=   8
      Columns(6).ValueItems(9)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(10)._DefaultItem=   0
      Columns(6).ValueItems(10).Value=   "31 - TÍTULO C\ COD. BARRAS"
      Columns(6).ValueItems(10).Value.vt=   8
      Columns(6).ValueItems(10).DisplayValue=   "43 - TED - MESMA TITULARIDADE"
      Columns(6).ValueItems(10).DisplayValue.vt=   8
      Columns(6).ValueItems(10)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems.Count=   11
      Columns(6).Caption=   "Forma Pagto."
      Columns(6).FooterText=   "T"
      Columns(6).DataField=   "FORMAPAGTO"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   1
      Columns(7)._MaxComboItems=   5
      Columns(7).ValueItems(0)._DefaultItem=   0
      Columns(7).ValueItems(0).Value=   "01 - Nota Fiscal/ Fatura"
      Columns(7).ValueItems(0).Value.vt=   8
      Columns(7).ValueItems(0).DisplayValue=   "01 - Nota Fiscal/ Fatura"
      Columns(7).ValueItems(0).DisplayValue.vt=   8
      Columns(7).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(1)._DefaultItem=   0
      Columns(7).ValueItems(1).Value=   "02 - Fatura"
      Columns(7).ValueItems(1).Value.vt=   8
      Columns(7).ValueItems(1).DisplayValue=   "02 - Fatura"
      Columns(7).ValueItems(1).DisplayValue.vt=   8
      Columns(7).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(2)._DefaultItem=   0
      Columns(7).ValueItems(2).Value=   "03 - Nota Fiscal"
      Columns(7).ValueItems(2).Value.vt=   8
      Columns(7).ValueItems(2).DisplayValue=   "03 - Nota Fiscal"
      Columns(7).ValueItems(2).DisplayValue.vt=   8
      Columns(7).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(3)._DefaultItem=   0
      Columns(7).ValueItems(3).Value=   "04 Duplicata"
      Columns(7).ValueItems(3).Value.vt=   8
      Columns(7).ValueItems(3).DisplayValue=   "04 Duplicata"
      Columns(7).ValueItems(3).DisplayValue.vt=   8
      Columns(7).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(4)._DefaultItem=   0
      Columns(7).ValueItems(4).Value=   "05 - Outros"
      Columns(7).ValueItems(4).Value.vt=   8
      Columns(7).ValueItems(4).DisplayValue=   "05 - Outros"
      Columns(7).ValueItems(4).DisplayValue.vt=   8
      Columns(7).ValueItems(4)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems.Count=   5
      Columns(7).Caption=   "Tipo Doc."
      Columns(7).DataField=   "TIPODOC"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   1
      Columns(8)._MaxComboItems=   5
      Columns(8).ValueItems(0)._DefaultItem=   0
      Columns(8).ValueItems(0).Value=   "0 - NÃO EMITE AVISO"
      Columns(8).ValueItems(0).Value.vt=   8
      Columns(8).ValueItems(0).DisplayValue=   "0 - TESTE1"
      Columns(8).ValueItems(0).DisplayValue.vt=   8
      Columns(8).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems(1)._DefaultItem=   0
      Columns(8).ValueItems(1).Value=   "2 - EMITE AVISO SOMENTE PARA O REMETENTE"
      Columns(8).ValueItems(1).Value.vt=   8
      Columns(8).ValueItems(1).DisplayValue=   "1 - TESTE2"
      Columns(8).ValueItems(1).DisplayValue.vt=   8
      Columns(8).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems(2)._DefaultItem=   0
      Columns(8).ValueItems(2).Value=   "5 - EMITE AVISO SOMENTE PARA O FAVORECIDO"
      Columns(8).ValueItems(2).Value.vt=   8
      Columns(8).ValueItems(2).DisplayValue=   "5 - EMITE AVISO AO FAVORECIDO APÓS PAGAMENTO"
      Columns(8).ValueItems(2).DisplayValue.vt=   8
      Columns(8).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems(3)._DefaultItem=   0
      Columns(8).ValueItems(3).Value=   "6 - EMITE AVISO PARA O REMETENTE E FAVORECIDO"
      Columns(8).ValueItems(3).Value.vt=   8
      Columns(8).ValueItems(3).DisplayValue=   "9 - EMITE AVISO AO FAVORECIDO NO AGENDAMENTO E PAGAMENTO"
      Columns(8).ValueItems(3).DisplayValue.vt=   8
      Columns(8).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems.Count=   4
      Columns(8).Caption=   "Aviso"
      Columns(8).FooterText=   "T"
      Columns(8).DataField=   "AVISO"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "Nº Bloqueto"
      Columns(9).DataField=   ""
      Columns(9).DataWidth=   47
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "Data Pagamento"
      Columns(10).DataField=   "DTPAGAMENTO"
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
      Columns(15).Caption=   "DAG"
      Columns(15).DataField=   ""
      Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(16)._VlistStyle=   0
      Columns(16)._MaxComboItems=   5
      Columns(16).Caption=   "Conta"
      Columns(16).DataField=   ""
      Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(17)._VlistStyle=   0
      Columns(17)._MaxComboItems=   5
      Columns(17).Caption=   "DAC"
      Columns(17).DataField=   ""
      Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(18)._VlistStyle=   0
      Columns(18)._MaxComboItems=   5
      Columns(18).Caption=   "Competência"
      Columns(18).DataField=   ""
      Columns(18).NumberFormat=   "MM/yyyy"
      Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(19)._VlistStyle=   0
      Columns(19)._MaxComboItems=   5
      Columns(19).Caption=   "TipoForn"
      Columns(19).DataField=   ""
      Columns(19)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(20)._VlistStyle=   0
      Columns(20)._MaxComboItems=   5
      Columns(20).Caption=   "CGC_CPF"
      Columns(20).DataField=   ""
      Columns(20)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(21)._VlistStyle=   0
      Columns(21)._MaxComboItems=   5
      Columns(21).Caption=   "CodForn"
      Columns(21).DataField=   ""
      Columns(21)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(22)._VlistStyle=   0
      Columns(22)._MaxComboItems=   5
      Columns(22).Caption=   "nofi_nr_documento"
      Columns(22).DataField=   ""
      Columns(22)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(23)._VlistStyle=   0
      Columns(23)._MaxComboItems=   5
      Columns(23).Caption=   "Código do Pagamento - GPS"
      Columns(23).DataField=   ""
      Columns(23)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   24
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   4
      Splits(0).RecordSelectorWidth=   503
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=24"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1482"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1402"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=8721"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=847"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=767"
      Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=529"
      Splits(0)._ColumnProps(13)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(14)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(15)=   "Column(2).Width=1138"
      Splits(0)._ColumnProps(16)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(17)=   "Column(2)._WidthInPix=1058"
      Splits(0)._ColumnProps(18)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._ColStyle=8721"
      Splits(0)._ColumnProps(20)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(21)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(22)=   "Column(3).Width=3704"
      Splits(0)._ColumnProps(23)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(24)=   "Column(3)._WidthInPix=3625"
      Splits(0)._ColumnProps(25)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(26)=   "Column(3)._ColStyle=8720"
      Splits(0)._ColumnProps(27)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(28)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(29)=   "Column(4).Width=1720"
      Splits(0)._ColumnProps(30)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(31)=   "Column(4)._WidthInPix=1640"
      Splits(0)._ColumnProps(32)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(33)=   "Column(4)._ColStyle=8978"
      Splits(0)._ColumnProps(34)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(35)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(36)=   "Column(5).Width=1455"
      Splits(0)._ColumnProps(37)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(38)=   "Column(5)._WidthInPix=1376"
      Splits(0)._ColumnProps(39)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(40)=   "Column(5)._ColStyle=8978"
      Splits(0)._ColumnProps(41)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(42)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(43)=   "Column(6).Width=3096"
      Splits(0)._ColumnProps(44)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(45)=   "Column(6)._WidthInPix=3016"
      Splits(0)._ColumnProps(46)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(47)=   "Column(6)._ColStyle=528"
      Splits(0)._ColumnProps(48)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(49)=   "Column(6).Button=1"
      Splits(0)._ColumnProps(50)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(51)=   "Column(7).Width=2725"
      Splits(0)._ColumnProps(52)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(53)=   "Column(7)._WidthInPix=2646"
      Splits(0)._ColumnProps(54)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(55)=   "Column(7)._ColStyle=20"
      Splits(0)._ColumnProps(56)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(57)=   "Column(7).Button=1"
      Splits(0)._ColumnProps(58)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(59)=   "Column(8).Width=2593"
      Splits(0)._ColumnProps(60)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(61)=   "Column(8)._WidthInPix=2514"
      Splits(0)._ColumnProps(62)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(63)=   "Column(8)._ColStyle=528"
      Splits(0)._ColumnProps(64)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(65)=   "Column(8).Button=1"
      Splits(0)._ColumnProps(66)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(67)=   "Column(9).Width=3307"
      Splits(0)._ColumnProps(68)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(69)=   "Column(9)._WidthInPix=3228"
      Splits(0)._ColumnProps(70)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(71)=   "Column(9)._ColStyle=528"
      Splits(0)._ColumnProps(72)=   "Column(9).WrapText=1"
      Splits(0)._ColumnProps(73)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(74)=   "Column(10).Width=2725"
      Splits(0)._ColumnProps(75)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(76)=   "Column(10)._WidthInPix=2646"
      Splits(0)._ColumnProps(77)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(78)=   "Column(10)._ColStyle=20"
      Splits(0)._ColumnProps(79)=   "Column(10).WrapText=1"
      Splits(0)._ColumnProps(80)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(81)=   "Column(11).Width=714"
      Splits(0)._ColumnProps(82)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(83)=   "Column(11)._WidthInPix=635"
      Splits(0)._ColumnProps(84)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(85)=   "Column(11).AllowSizing=0"
      Splits(0)._ColumnProps(86)=   "Column(11)._ColStyle=8720"
      Splits(0)._ColumnProps(87)=   "Column(11).Visible=0"
      Splits(0)._ColumnProps(88)=   "Column(11).WrapText=1"
      Splits(0)._ColumnProps(89)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(90)=   "Column(12).Width=3254"
      Splits(0)._ColumnProps(91)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(92)=   "Column(12)._WidthInPix=3175"
      Splits(0)._ColumnProps(93)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(94)=   "Column(12).AllowSizing=0"
      Splits(0)._ColumnProps(95)=   "Column(12)._ColStyle=20"
      Splits(0)._ColumnProps(96)=   "Column(12).Visible=0"
      Splits(0)._ColumnProps(97)=   "Column(12).WrapText=1"
      Splits(0)._ColumnProps(98)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(99)=   "Column(13).Width=2037"
      Splits(0)._ColumnProps(100)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(101)=   "Column(13)._WidthInPix=1958"
      Splits(0)._ColumnProps(102)=   "Column(13)._EditAlways=0"
      Splits(0)._ColumnProps(103)=   "Column(13).AllowSizing=0"
      Splits(0)._ColumnProps(104)=   "Column(13)._ColStyle=530"
      Splits(0)._ColumnProps(105)=   "Column(13).WrapText=1"
      Splits(0)._ColumnProps(106)=   "Column(13).Order=14"
      Splits(0)._ColumnProps(107)=   "Column(14).Width=1746"
      Splits(0)._ColumnProps(108)=   "Column(14).DividerColor=0"
      Splits(0)._ColumnProps(109)=   "Column(14)._WidthInPix=1667"
      Splits(0)._ColumnProps(110)=   "Column(14)._EditAlways=0"
      Splits(0)._ColumnProps(111)=   "Column(14).AllowSizing=0"
      Splits(0)._ColumnProps(112)=   "Column(14)._ColStyle=530"
      Splits(0)._ColumnProps(113)=   "Column(14).WrapText=1"
      Splits(0)._ColumnProps(114)=   "Column(14).Order=15"
      Splits(0)._ColumnProps(115)=   "Column(15).Width=1032"
      Splits(0)._ColumnProps(116)=   "Column(15).DividerColor=0"
      Splits(0)._ColumnProps(117)=   "Column(15)._WidthInPix=953"
      Splits(0)._ColumnProps(118)=   "Column(15)._EditAlways=0"
      Splits(0)._ColumnProps(119)=   "Column(15)._ColStyle=20"
      Splits(0)._ColumnProps(120)=   "Column(15).WrapText=1"
      Splits(0)._ColumnProps(121)=   "Column(15).Order=16"
      Splits(0)._ColumnProps(122)=   "Column(16).Width=3096"
      Splits(0)._ColumnProps(123)=   "Column(16).DividerColor=0"
      Splits(0)._ColumnProps(124)=   "Column(16)._WidthInPix=3016"
      Splits(0)._ColumnProps(125)=   "Column(16)._EditAlways=0"
      Splits(0)._ColumnProps(126)=   "Column(16).AllowSizing=0"
      Splits(0)._ColumnProps(127)=   "Column(16)._ColStyle=530"
      Splits(0)._ColumnProps(128)=   "Column(16).WrapText=1"
      Splits(0)._ColumnProps(129)=   "Column(16).Order=17"
      Splits(0)._ColumnProps(130)=   "Column(17).Width=979"
      Splits(0)._ColumnProps(131)=   "Column(17).DividerColor=0"
      Splits(0)._ColumnProps(132)=   "Column(17)._WidthInPix=900"
      Splits(0)._ColumnProps(133)=   "Column(17)._EditAlways=0"
      Splits(0)._ColumnProps(134)=   "Column(17).AllowSizing=0"
      Splits(0)._ColumnProps(135)=   "Column(17)._ColStyle=530"
      Splits(0)._ColumnProps(136)=   "Column(17).WrapText=1"
      Splits(0)._ColumnProps(137)=   "Column(17).Order=18"
      Splits(0)._ColumnProps(138)=   "Column(18).Width=2725"
      Splits(0)._ColumnProps(139)=   "Column(18).DividerColor=0"
      Splits(0)._ColumnProps(140)=   "Column(18)._WidthInPix=2646"
      Splits(0)._ColumnProps(141)=   "Column(18)._EditAlways=0"
      Splits(0)._ColumnProps(142)=   "Column(18)._ColStyle=17"
      Splits(0)._ColumnProps(143)=   "Column(18).WrapText=1"
      Splits(0)._ColumnProps(144)=   "Column(18).Order=19"
      Splits(0)._ColumnProps(145)=   "Column(19).Width=2725"
      Splits(0)._ColumnProps(146)=   "Column(19).DividerColor=0"
      Splits(0)._ColumnProps(147)=   "Column(19)._WidthInPix=2646"
      Splits(0)._ColumnProps(148)=   "Column(19)._EditAlways=0"
      Splits(0)._ColumnProps(149)=   "Column(19).AllowSizing=0"
      Splits(0)._ColumnProps(150)=   "Column(19)._ColStyle=20"
      Splits(0)._ColumnProps(151)=   "Column(19).Visible=0"
      Splits(0)._ColumnProps(152)=   "Column(19).WrapText=1"
      Splits(0)._ColumnProps(153)=   "Column(19).Order=20"
      Splits(0)._ColumnProps(154)=   "Column(20).Width=2725"
      Splits(0)._ColumnProps(155)=   "Column(20).DividerColor=0"
      Splits(0)._ColumnProps(156)=   "Column(20)._WidthInPix=2646"
      Splits(0)._ColumnProps(157)=   "Column(20)._EditAlways=0"
      Splits(0)._ColumnProps(158)=   "Column(20).AllowSizing=0"
      Splits(0)._ColumnProps(159)=   "Column(20)._ColStyle=20"
      Splits(0)._ColumnProps(160)=   "Column(20).Visible=0"
      Splits(0)._ColumnProps(161)=   "Column(20).WrapText=1"
      Splits(0)._ColumnProps(162)=   "Column(20).Order=21"
      Splits(0)._ColumnProps(163)=   "Column(21).Width=2725"
      Splits(0)._ColumnProps(164)=   "Column(21).DividerColor=0"
      Splits(0)._ColumnProps(165)=   "Column(21)._WidthInPix=2646"
      Splits(0)._ColumnProps(166)=   "Column(21)._EditAlways=0"
      Splits(0)._ColumnProps(167)=   "Column(21).AllowSizing=0"
      Splits(0)._ColumnProps(168)=   "Column(21)._ColStyle=20"
      Splits(0)._ColumnProps(169)=   "Column(21).Visible=0"
      Splits(0)._ColumnProps(170)=   "Column(21).WrapText=1"
      Splits(0)._ColumnProps(171)=   "Column(21).Order=22"
      Splits(0)._ColumnProps(172)=   "Column(22).Width=2725"
      Splits(0)._ColumnProps(173)=   "Column(22).DividerColor=0"
      Splits(0)._ColumnProps(174)=   "Column(22)._WidthInPix=2646"
      Splits(0)._ColumnProps(175)=   "Column(22)._EditAlways=0"
      Splits(0)._ColumnProps(176)=   "Column(22)._ColStyle=20"
      Splits(0)._ColumnProps(177)=   "Column(22).WrapText=1"
      Splits(0)._ColumnProps(178)=   "Column(22).Order=23"
      Splits(0)._ColumnProps(179)=   "Column(23).Width=2725"
      Splits(0)._ColumnProps(180)=   "Column(23).DividerColor=0"
      Splits(0)._ColumnProps(181)=   "Column(23)._WidthInPix=2646"
      Splits(0)._ColumnProps(182)=   "Column(23)._EditAlways=0"
      Splits(0)._ColumnProps(183)=   "Column(23)._ColStyle=20"
      Splits(0)._ColumnProps(184)=   "Column(23).WrapText=1"
      Splits(0)._ColumnProps(185)=   "Column(23).Order=24"
      Splits.Count    =   1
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
      _StyleDefs(24)  =   "Splits(0).Style:id=123,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=132,.parent=4"
      _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=124,.parent=2,.bold=-1,.fontsize=825,.italic=0"
      _StyleDefs(27)  =   ":id=124,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(28)  =   ":id=124,.fontname=MS Sans Serif"
      _StyleDefs(29)  =   "Splits(0).FooterStyle:id=125,.parent=3"
      _StyleDefs(30)  =   "Splits(0).InactiveStyle:id=126,.parent=5"
      _StyleDefs(31)  =   "Splits(0).SelectedStyle:id=128,.parent=6"
      _StyleDefs(32)  =   "Splits(0).EditorStyle:id=127,.parent=7"
      _StyleDefs(33)  =   "Splits(0).HighlightRowStyle:id=129,.parent=8,.bgcolor=&H0&"
      _StyleDefs(34)  =   "Splits(0).EvenRowStyle:id=130,.parent=9"
      _StyleDefs(35)  =   "Splits(0).OddRowStyle:id=131,.parent=10"
      _StyleDefs(36)  =   "Splits(0).RecordSelectorStyle:id=133,.parent=11"
      _StyleDefs(37)  =   "Splits(0).FilterBarStyle:id=134,.parent=12"
      _StyleDefs(38)  =   "Splits(0).Columns(0).Style:id=138,.parent=123,.alignment=2,.locked=-1"
      _StyleDefs(39)  =   "Splits(0).Columns(0).HeadingStyle:id=135,.parent=124,.alignment=2"
      _StyleDefs(40)  =   "Splits(0).Columns(0).FooterStyle:id=136,.parent=125"
      _StyleDefs(41)  =   "Splits(0).Columns(0).EditorStyle:id=137,.parent=127"
      _StyleDefs(42)  =   "Splits(0).Columns(1).Style:id=142,.parent=123,.alignment=2"
      _StyleDefs(43)  =   "Splits(0).Columns(1).HeadingStyle:id=139,.parent=124,.alignment=2"
      _StyleDefs(44)  =   "Splits(0).Columns(1).FooterStyle:id=140,.parent=125"
      _StyleDefs(45)  =   "Splits(0).Columns(1).EditorStyle:id=141,.parent=127"
      _StyleDefs(46)  =   "Splits(0).Columns(2).Style:id=146,.parent=123,.alignment=2,.locked=-1"
      _StyleDefs(47)  =   "Splits(0).Columns(2).HeadingStyle:id=143,.parent=124,.alignment=2"
      _StyleDefs(48)  =   "Splits(0).Columns(2).FooterStyle:id=144,.parent=125"
      _StyleDefs(49)  =   "Splits(0).Columns(2).EditorStyle:id=145,.parent=127"
      _StyleDefs(50)  =   "Splits(0).Columns(3).Style:id=150,.parent=123,.alignment=0,.locked=-1"
      _StyleDefs(51)  =   "Splits(0).Columns(3).HeadingStyle:id=147,.parent=124,.alignment=2"
      _StyleDefs(52)  =   "Splits(0).Columns(3).FooterStyle:id=148,.parent=125"
      _StyleDefs(53)  =   "Splits(0).Columns(3).EditorStyle:id=149,.parent=127"
      _StyleDefs(54)  =   "Splits(0).Columns(4).Style:id=154,.parent=123,.alignment=1,.locked=-1"
      _StyleDefs(55)  =   "Splits(0).Columns(4).HeadingStyle:id=151,.parent=124,.alignment=1"
      _StyleDefs(56)  =   "Splits(0).Columns(4).FooterStyle:id=152,.parent=125"
      _StyleDefs(57)  =   "Splits(0).Columns(4).EditorStyle:id=153,.parent=127"
      _StyleDefs(58)  =   "Splits(0).Columns(5).Style:id=158,.parent=123,.alignment=1,.locked=-1"
      _StyleDefs(59)  =   "Splits(0).Columns(5).HeadingStyle:id=155,.parent=124,.alignment=1"
      _StyleDefs(60)  =   "Splits(0).Columns(5).FooterStyle:id=156,.parent=125"
      _StyleDefs(61)  =   "Splits(0).Columns(5).EditorStyle:id=157,.parent=127"
      _StyleDefs(62)  =   "Splits(0).Columns(6).Style:id=162,.parent=123,.alignment=0,.locked=0"
      _StyleDefs(63)  =   "Splits(0).Columns(6).HeadingStyle:id=159,.parent=124,.alignment=2"
      _StyleDefs(64)  =   "Splits(0).Columns(6).FooterStyle:id=160,.parent=125"
      _StyleDefs(65)  =   "Splits(0).Columns(6).EditorStyle:id=161,.parent=127"
      _StyleDefs(66)  =   "Splits(0).Columns(7).Style:id=16,.parent=123"
      _StyleDefs(67)  =   "Splits(0).Columns(7).HeadingStyle:id=13,.parent=124"
      _StyleDefs(68)  =   "Splits(0).Columns(7).FooterStyle:id=14,.parent=125"
      _StyleDefs(69)  =   "Splits(0).Columns(7).EditorStyle:id=15,.parent=127"
      _StyleDefs(70)  =   "Splits(0).Columns(8).Style:id=166,.parent=123,.alignment=0,.locked=0"
      _StyleDefs(71)  =   "Splits(0).Columns(8).HeadingStyle:id=163,.parent=124,.alignment=2"
      _StyleDefs(72)  =   "Splits(0).Columns(8).FooterStyle:id=164,.parent=125"
      _StyleDefs(73)  =   "Splits(0).Columns(8).EditorStyle:id=165,.parent=127"
      _StyleDefs(74)  =   "Splits(0).Columns(9).Style:id=170,.parent=123,.alignment=0,.locked=0"
      _StyleDefs(75)  =   "Splits(0).Columns(9).HeadingStyle:id=167,.parent=124,.alignment=2"
      _StyleDefs(76)  =   "Splits(0).Columns(9).FooterStyle:id=168,.parent=125"
      _StyleDefs(77)  =   "Splits(0).Columns(9).EditorStyle:id=169,.parent=127"
      _StyleDefs(78)  =   "Splits(0).Columns(10).Style:id=20,.parent=123"
      _StyleDefs(79)  =   "Splits(0).Columns(10).HeadingStyle:id=17,.parent=124"
      _StyleDefs(80)  =   "Splits(0).Columns(10).FooterStyle:id=18,.parent=125"
      _StyleDefs(81)  =   "Splits(0).Columns(10).EditorStyle:id=19,.parent=127"
      _StyleDefs(82)  =   "Splits(0).Columns(11).Style:id=174,.parent=123,.alignment=0,.locked=-1"
      _StyleDefs(83)  =   "Splits(0).Columns(11).HeadingStyle:id=171,.parent=124,.alignment=2"
      _StyleDefs(84)  =   "Splits(0).Columns(11).FooterStyle:id=172,.parent=125"
      _StyleDefs(85)  =   "Splits(0).Columns(11).EditorStyle:id=173,.parent=127"
      _StyleDefs(86)  =   "Splits(0).Columns(12).Style:id=178,.parent=123"
      _StyleDefs(87)  =   "Splits(0).Columns(12).HeadingStyle:id=175,.parent=124"
      _StyleDefs(88)  =   "Splits(0).Columns(12).FooterStyle:id=176,.parent=125"
      _StyleDefs(89)  =   "Splits(0).Columns(12).EditorStyle:id=177,.parent=127"
      _StyleDefs(90)  =   "Splits(0).Columns(13).Style:id=182,.parent=123,.alignment=1"
      _StyleDefs(91)  =   "Splits(0).Columns(13).HeadingStyle:id=179,.parent=124,.alignment=2"
      _StyleDefs(92)  =   "Splits(0).Columns(13).FooterStyle:id=180,.parent=125"
      _StyleDefs(93)  =   "Splits(0).Columns(13).EditorStyle:id=181,.parent=127"
      _StyleDefs(94)  =   "Splits(0).Columns(14).Style:id=186,.parent=123,.alignment=1"
      _StyleDefs(95)  =   "Splits(0).Columns(14).HeadingStyle:id=183,.parent=124,.alignment=2"
      _StyleDefs(96)  =   "Splits(0).Columns(14).FooterStyle:id=184,.parent=125"
      _StyleDefs(97)  =   "Splits(0).Columns(14).EditorStyle:id=185,.parent=127"
      _StyleDefs(98)  =   "Splits(0).Columns(15).Style:id=190,.parent=123,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(99)  =   ":id=190,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(100) =   ":id=190,.fontname=MS Sans Serif"
      _StyleDefs(101) =   "Splits(0).Columns(15).HeadingStyle:id=187,.parent=124,.bold=-1,.fontsize=825"
      _StyleDefs(102) =   ":id=187,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(103) =   ":id=187,.fontname=MS Sans Serif"
      _StyleDefs(104) =   "Splits(0).Columns(15).FooterStyle:id=188,.parent=125,.bold=0,.fontsize=825"
      _StyleDefs(105) =   ":id=188,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(106) =   ":id=188,.fontname=MS Sans Serif"
      _StyleDefs(107) =   "Splits(0).Columns(15).EditorStyle:id=189,.parent=127"
      _StyleDefs(108) =   "Splits(0).Columns(16).Style:id=194,.parent=123,.alignment=1"
      _StyleDefs(109) =   "Splits(0).Columns(16).HeadingStyle:id=191,.parent=124,.alignment=2"
      _StyleDefs(110) =   "Splits(0).Columns(16).FooterStyle:id=192,.parent=125"
      _StyleDefs(111) =   "Splits(0).Columns(16).EditorStyle:id=193,.parent=127"
      _StyleDefs(112) =   "Splits(0).Columns(17).Style:id=198,.parent=123,.alignment=1"
      _StyleDefs(113) =   "Splits(0).Columns(17).HeadingStyle:id=195,.parent=124,.alignment=2"
      _StyleDefs(114) =   "Splits(0).Columns(17).FooterStyle:id=196,.parent=125"
      _StyleDefs(115) =   "Splits(0).Columns(17).EditorStyle:id=197,.parent=127"
      _StyleDefs(116) =   "Splits(0).Columns(18).Style:id=202,.parent=123,.alignment=2"
      _StyleDefs(117) =   "Splits(0).Columns(18).HeadingStyle:id=199,.parent=124"
      _StyleDefs(118) =   "Splits(0).Columns(18).FooterStyle:id=200,.parent=125"
      _StyleDefs(119) =   "Splits(0).Columns(18).EditorStyle:id=201,.parent=127"
      _StyleDefs(120) =   "Splits(0).Columns(19).Style:id=206,.parent=123"
      _StyleDefs(121) =   "Splits(0).Columns(19).HeadingStyle:id=203,.parent=124"
      _StyleDefs(122) =   "Splits(0).Columns(19).FooterStyle:id=204,.parent=125"
      _StyleDefs(123) =   "Splits(0).Columns(19).EditorStyle:id=205,.parent=127"
      _StyleDefs(124) =   "Splits(0).Columns(20).Style:id=210,.parent=123"
      _StyleDefs(125) =   "Splits(0).Columns(20).HeadingStyle:id=207,.parent=124"
      _StyleDefs(126) =   "Splits(0).Columns(20).FooterStyle:id=208,.parent=125"
      _StyleDefs(127) =   "Splits(0).Columns(20).EditorStyle:id=209,.parent=127"
      _StyleDefs(128) =   "Splits(0).Columns(21).Style:id=214,.parent=123"
      _StyleDefs(129) =   "Splits(0).Columns(21).HeadingStyle:id=211,.parent=124"
      _StyleDefs(130) =   "Splits(0).Columns(21).FooterStyle:id=212,.parent=125"
      _StyleDefs(131) =   "Splits(0).Columns(21).EditorStyle:id=213,.parent=127"
      _StyleDefs(132) =   "Splits(0).Columns(22).Style:id=218,.parent=123"
      _StyleDefs(133) =   "Splits(0).Columns(22).HeadingStyle:id=215,.parent=124"
      _StyleDefs(134) =   "Splits(0).Columns(22).FooterStyle:id=216,.parent=125"
      _StyleDefs(135) =   "Splits(0).Columns(22).EditorStyle:id=217,.parent=127"
      _StyleDefs(136) =   "Splits(0).Columns(23).Style:id=222,.parent=123"
      _StyleDefs(137) =   "Splits(0).Columns(23).HeadingStyle:id=219,.parent=124"
      _StyleDefs(138) =   "Splits(0).Columns(23).FooterStyle:id=220,.parent=125"
      _StyleDefs(139) =   "Splits(0).Columns(23).EditorStyle:id=221,.parent=127"
      _StyleDefs(140) =   "Named:id=33:Normal"
      _StyleDefs(141) =   ":id=33,.parent=0"
      _StyleDefs(142) =   "Named:id=34:Heading"
      _StyleDefs(143) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(144) =   ":id=34,.wraptext=-1"
      _StyleDefs(145) =   "Named:id=35:Footing"
      _StyleDefs(146) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(147) =   "Named:id=36:Selected"
      _StyleDefs(148) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(149) =   "Named:id=37:Caption"
      _StyleDefs(150) =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(151) =   "Named:id=38:HighlightRow"
      _StyleDefs(152) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(153) =   "Named:id=39:EvenRow"
      _StyleDefs(154) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(155) =   "Named:id=40:OddRow"
      _StyleDefs(156) =   ":id=40,.parent=33"
      _StyleDefs(157) =   "Named:id=41:RecordSelector"
      _StyleDefs(158) =   ":id=41,.parent=34"
      _StyleDefs(159) =   "Named:id=42:FilterBar"
      _StyleDefs(160) =   ":id=42,.parent=33"
   End
   Begin Threed.SSPanel PanPeriodo 
      Height          =   915
      Left            =   45
      TabIndex        =   12
      Top             =   30
      Width           =   8820
      _Version        =   65536
      _ExtentX        =   15557
      _ExtentY        =   1614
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
         Top             =   480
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
         Top             =   450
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
            Format          =   66584577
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
            Format          =   66584577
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
      Begin VB.Label Label1 
         Alignment       =   2  'Center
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
         Left            =   330
         TabIndex        =   17
         Top             =   525
         Width           =   1125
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
      Top             =   4080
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
   End
   Begin MSComDlg.CommonDialog CdbImpressora 
      Left            =   0
      Top             =   1320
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

Sub AjustaTela()
    'Ajustar a Tela à resolução do monitor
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
        CmdPesquisar.Enabled = True
    End If
End Sub

Private Sub CmdMarcar_Click()
    'Pré-selecionar os registros
    TDBGrid1.MoveFirst
    While (XLT_CONT < TDBGrid1.ApproxCount)
      Vetor1(XLT_CONT, 1) = "-1"
      XLT_CONT = XLT_CONT + 1
    Wend
    TDBGrid1.Refresh
    TDBGrid1.MoveFirst
    
End Sub

Private Sub CmdDesmarcar_Click()
    'Desmarcar os registros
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
    Dim XLV_POSICAO As Variant      'Posição do grid
    Dim XLI_QTDREGARQ As Integer    'Qtd. de registros do arquivo
    Dim XLI_QTDREGLOTE As Integer   'Item do Lote
    Dim XLI_LOTE As Integer         'Qtd. de registros do Lote
    Dim XLT_FORMAPAGTO As String    'Forma de Pagto. P/ garantir que os lotes serão por Forma de pagto
    Dim XLT_CEP As String           'Cep sem máscara
    Dim XLF_TOTALLOTE As Double     'Valor total dos registros por lote
    Dim XLF_VALOR As Double         'Valor do registro
    Dim XLT_TIPOFORN As String      'Tipo do Fornecedor (Jurídica/Física)
    Dim XLT_CONTCPFCGC As String
    Dim XLT_AGENCONTA As String
    Dim XLB_SELECIONADO As Boolean  'Indica se foi ou não selecionado algum registro
    Dim XLO_ARQUIVO As Object       'Objeto para selecionar o último número do arquivo de fornecedores
    Dim XLT_SQL As String
    Dim XLI_ARQUIVO As Integer      'Selecionando o último número do arquivo de fornecedores
        
    Dim XLO_DADOSFORN As Object     'Recordset com os dados do forncedore
    Dim XLT_ENDERECO_F As String    'Endereco do Fornecedor
    Dim XLT_BAIRRO_F As String      'Bairro do Fornecedor
    Dim XLT_CIDADE_F As String      'Cidade do Fornecedor
    Dim XLT_ESTADO_F As String      'Estado do Fornecedor
    Dim XLT_PORTA_F As String       'Número do Fornecedor
    Dim XLT_CEP_F As String         'CEP do Fornecedor
    Dim XLT_BANCO_F As String       'BANCO do Fornecedor
    Dim XLT_AGENCIA_F As String     'COD. AGÊNCIA do Fornecedor
    Dim XLT_DIGAGENCIA_F As String  'DIG. AGENCIA do Fornecedor
    Dim XLT_CONTA_F As String       'CONTA do Fornecedor
    Dim XLT_DIGCONTA_F As String    'DIG. CONTA do Fornecedor
    Dim XLT_CARTEIRA_F As String    'CARTEIRA DO BANCO do Fornecedor
    Dim XLT_NOSSONUMERO_F As String 'NÚMRO DO DOC. ATRIBUIDO PELO BANCO (APENAS PARA PAGAMENTOS DO BRADESCO)
    Dim XLI_VALPGTO_F As Double     'VALOR DO PAGAMENTO - DESCONTO + ACRESCIMO
    Dim XLI_VALDESC_F As Double     'VALOR DO DESCONTO
    Dim XLI_VALACRESC_F As Double   'VALOR DO ACRESCIMO
    Dim XLT_NUMDOC_F As String      'VALOR DO ACRESCIMO

    
    
    If FunObrigatorioCBO(CboCCorrente, "Selecione uma Conta Corrente.") Then Exit Sub
    
    DatContaCorrente.Recordset.Bookmark = CboCCorrente.SelectedItem
    
    XLB_SELECIONADO = False
    TDBGrid1.MoveFirst
    While Not TDBGrid1.EOF
        If TDBGrid1.Columns("Exp.").Value <> "0" _
            And Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) <> 30 And Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) <> 31 And Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) <> 50 Then 'Se não for título de cobrança os dados bancários são obrigatórios
                'Verificar se os dados bancários dos fornecedores estão completos
                'CodBancoForn/CodAgBancoForn/CodCCBancoForn/CodDacBancoForn
                If Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) <> "00" Then
                    If TDBGrid1.Columns("Banco").Value = "" _
                        Or TDBGrid1.Columns("Agência").Value = "" _
                        Or TDBGrid1.Columns("Conta").Value = "" _
                        Or TDBGrid1.Columns("Dac").Value = "" Then
                        MsgBox "Dados Bancários incompletos para o fornecedor: " + TDBGrid1.Columns("Fornecedor").Value, vbInformation + vbOKOnly, "ATENÇÃO"
                        Exit Sub
                    End If
                End If
                XLB_SELECIONADO = True

        ElseIf TDBGrid1.Columns("Exp.").Value <> "0" Then
            If Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "30" Or Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "31" Then
                
                If TDBGrid1.Columns("Nº Bloqueto").Value = "" Then
                    MsgBox "Nº Bloqueto não definido p/ Proc. Pagto.: " + TDBGrid1.Columns("Proc. Pagto.").Value, vbInformation + vbOKOnly, "ATENÇÃO"
                    Exit Sub
                End If
                XLB_SELECIONADO = True
            ElseIf Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "50" Then
                If TDBGrid1.Columns("Competência").Value = "" Or TDBGrid1.Columns("Código do Pagamento - GPS").Value = "" Then
                    MsgBox "Competência ou código do pagamento não definido!", vbInformation + vbOKOnly, "ATENÇÃO"
                    Exit Sub
                End If
                XLB_SELECIONADO = True
            End If
        End If
        TDBGrid1.MoveNext
    Wend
    
    If Not XLB_SELECIONADO Then
        MsgBox "Não existem pagamentos selecionados.", vbCritical, "ATENÇÃO"
        Exit Sub
    End If
    
    DlgSalvar.DialogTitle = "Arquivo de Exportação do BRADESCO"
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
    
    'Selecionando o último número de arquivo
    XLT_SQL = "SELECT coco_nr_arqforn FROM ContasCorrente WHERE coco_cd_codigo = " & DatContaCorrente.Recordset.Fields!coco_cd_codigo & " AND empr_cd_empresa = " & PCodEmpresa & " ORDER BY coco_cd_codigo DESC"
    SubQOpenRecordset XLO_ARQUIVO, XLT_SQL, Dinamico
    If XLO_ARQUIVO!coco_nr_arqforn <> "" Then
        XLI_ARQUIVO = CInt(XLO_ARQUIVO!coco_nr_arqforn) + 1
    Else
        XLI_ARQUIVO = 1
    End If
  
    XLO_ARQUIVO.Close
   
    Conexao.BeginTrans
  
    Conexao.Execute "UPDATE ContasCorrente SET coco_nr_arqforn = " & XLI_ARQUIVO & " WHERE coco_cd_codigo = " & DatContaCorrente.Recordset.Fields!coco_cd_codigo & " AND empr_cd_empresa = " & PCodEmpresa
    
    '**********HEADER DE ARQUIVO**********
    XLT_CGC = Mid(XGT_CGC, 1, 2) + Mid(XGT_CGC, 4, 3) + Mid(XGT_CGC, 8, 3) + Mid(XGT_CGC, 12, 4) + Mid(XGT_CGC, 17, 2)
    XLI_QTDREGARQ = 0
    XLI_QTDREGARQ = XLI_QTDREGARQ + 1
    
    XLT_TEXTO = "0" & _
                Format(DatContaCorrente.Recordset.Fields("coco_nr_ConvenioFinanceiro"), "00000000") & _
                "1" & _
                Format(XLT_CGC, "000000000000000") & _
                Trim(Mid(UCase(PEmpresa), 1, 40)) & _
                Space(40 - Len(Trim(Mid(PEmpresa, 1, 40)))) & _
                "20" & _
                "1" & _
                Format(XLI_ARQUIVO, "00000") & _
                "00000" & _
                Format(Now, "yyyyMMddHHMMSS") & _
                Space(13) & _
                "0" & _
                Space(74) & _
                Space(314) & _
                Format(XLI_QTDREGARQ, "000000")

    
    Print #1, funTiraAcento(XLT_TEXTO, True)
    
    TDBGrid1.MoveFirst
    
    XLV_POSICAO = TDBGrid1.Bookmark
    
'************'REGISTRO DE TRANSAÇÃO**************
    While Not TDBGrid1.EOF
            
        If TDBGrid1.Columns("Exp.").Value Then
                    TDBGrid1.Columns("Marca").Value = "S"
                    XLF_VALOR = (CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("DA").Value))
                   
                    If Mid(TDBGrid1.Columns("nofi_nr_documento").Value, 1, 1) = "A" Then
                        XLT_NUMDOC_F = Mid(TDBGrid1.Columns("nofi_nr_documento").Value, 2, Len(TDBGrid1.Columns("nofi_nr_documento").Value))
                    Else
                        XLT_NUMDOC_F = TDBGrid1.Columns("nofi_nr_documento").Value
                    End If
                    '01- CPF 02 - CNPJ
                    If TDBGrid1.Columns("TipoForn").Value = "F" Then
                        XLT_TIPOFORN = "1"
                        XLT_CGC = Format(Mid(TDBGrid1.Columns("CGC_CPF").Value, 1, 3) + _
                                Mid(TDBGrid1.Columns("CGC_CPF").Value, 5, 3) + _
                                Mid(TDBGrid1.Columns("CGC_CPF").Value, 9, 3) + _
                                Mid(TDBGrid1.Columns("CGC_CPF").Value, 13, 2), "000000000000000")
                    ElseIf TDBGrid1.Columns("TipoForn").Value = "J" Then
                        XLT_TIPOFORN = "2"
                        XLT_CGC = Format(Mid(TDBGrid1.Columns("CGC_CPF").Value, 1, 2) + _
                                Mid(TDBGrid1.Columns("CGC_CPF").Value, 4, 3) + _
                                Mid(TDBGrid1.Columns("CGC_CPF").Value, 8, 3) + _
                                Mid(TDBGrid1.Columns("CGC_CPF").Value, 12, 4) + _
                                Mid(TDBGrid1.Columns("CGC_CPF").Value, 17, 2), "000000000000000")
                    Else
                        XLT_TIPOFORN = "3"
                        
                        If FunConfereCGC(funTrataCGC_CPF(TDBGrid1.Columns("CGC_CPF").Value)) = True Then
                                XLT_CGC = Format(Mid(TDBGrid1.Columns("CGC_CPF").Value, 1, 2) + _
                                Mid(TDBGrid1.Columns("CGC_CPF").Value, 4, 3) + _
                                Mid(TDBGrid1.Columns("CGC_CPF").Value, 8, 3) + _
                                Mid(TDBGrid1.Columns("CGC_CPF").Value, 12, 4) + _
                                Mid(TDBGrid1.Columns("CGC_CPF").Value, 17, 2), "000000000000000")
                        ElseIf FunConfereCPF(funTrataCGC_CPF(TDBGrid1.Columns("CGC_CPF").Value)) = True Then
                                XLT_CGC = Format(Mid(TDBGrid1.Columns("CGC_CPF").Value, 1, 3) + _
                                Mid(TDBGrid1.Columns("CGC_CPF").Value, 5, 3) + _
                                Mid(TDBGrid1.Columns("CGC_CPF").Value, 9, 3) + _
                                Mid(TDBGrid1.Columns("CGC_CPF").Value, 13, 2), "000000000000000")
                                
                        Else
                                XLT_CGC = Format(Mid(TDBGrid1.Columns("CGC_CPF").Value, 1, 15), "000000000000000")
                        End If
                        
                    End If
                    'Dados Cadastrais e Bancários
                    SubQOpenRecordset XLO_DADOSFORN, "SELECT * FROM FornClientes left join BancoFornecedor on (FornClientes.focl_cd_FornCli = BancoFornecedor.focl_cd_FornCli) " & _
                        "WHERE FornClientes.focl_cd_forncli = " & TDBGrid1.Columns("CodForn").Value & "", Estatico
                    If Not XLO_DADOSFORN.EOF Then
                        XLT_ENDERECO_F = FunNulo(XLO_DADOSFORN!focl_tx_Endereco)
                        XLT_BAIRRO_F = FunNulo(XLO_DADOSFORN!focl_tx_Bairro)
                        XLT_CIDADE = FunNulo(XLO_DADOSFORN!focl_tx_Cidade)
                        XLT_CEP_F = Replace(Replace(FunNulo(XLO_DADOSFORN!focl_tx_Cep), ".", ""), "-", "")
                        XLT_ESTADO_F = FunNulo(XLO_DADOSFORN!focl_tx_Estado)
                        XLT_PORTA_F = FunNulo(XLO_DADOSFORN!focl_nr_Porta)
                        
                        If Trim(XLT_CEP_F) <> "" Then
                            XLT_CEP_F = Mid(XLT_CEP_F, 1, 2) & Mid(XLT_CEP_F, 4, 3) & Mid(XLT_CEP_F, 8, 3)
                        ElseIf Trim(XLT_CEP_F) = "" Or IsNull(XLT_CEP_F) Then
                            XLT_CEP_F = "00000000"
                        End If
        
        
                        If Trim(XLT_PORTA_F) = "" Then
                            XLT_PORTA_F = Space(1)
                        End If
                        
                        XLT_BANCO_F = FunNulo(XLO_DADOSFORN!banc_cd_codigo)
                        XLT_AGENCIA_F = FunNulo(XLO_DADOSFORN!bafo_cd_agencia)
                        XLT_DIGAGENCIA_F = FunNulo(XLO_DADOSFORN!bafo_nr_Dag)
                        XLT_CONTA_F = FunNulo(XLO_DADOSFORN!bafo_nr_conta)
                        XLT_DIGCONTA_F = FunNulo(XLO_DADOSFORN!bafo_nr_Dac)
                    End If
                    XLO_DADOSFORN.Close
        
                    'VALOR A PAGAR, DESCONTOS E ACRÉSCIMOS
                    SubQOpenRecordset XLO_DADOSFORN, "SELECT Duplicatas.dupl_vl_valor,DescontosAcrescimos.deac_tx_tipo,DuplDescAcresc.dupl_cd_duplicata,DuplDescAcresc.deac_cd_descacresc,DuplDescAcresc.dude_vl_descacresc " & _
                    "FROM Duplicatas LEFT JOIN DuplDescAcresc ON (Duplicatas.dupl_cd_duplicata = DuplDescAcresc.dupl_cd_duplicata) " & _
                    "LEFT JOIN  DescontosAcrescimos ON (DuplDescAcresc.deac_cd_descacresc = DescontosAcrescimos.deac_cd_descacresc) " & _
                    "WHERE Duplicatas.dupl_cd_duplicata = " & TDBGrid1.Columns("Código").Value, Estatico

                    While Not (XLO_DADOSFORN.EOF)
                        XLI_VALPGTO_F = FunNulo(XLO_DADOSFORN!dupl_vl_valor)
                        If FunNulo(XLO_DADOSFORN!deac_tx_tipo) = "A" Then
                            XLI_VALACRESC_F = (XLI_VALACRESC_F) + FunNuloVal(XLO_DADOSFORN!dude_vl_descacresc)
                        Else
                            XLI_VALDESC_F = XLI_VALDESC_F + FunNuloVal(XLO_DADOSFORN!dude_vl_descacresc)
                        End If
                        XLO_DADOSFORN.MoveNext
                    Wend
                    XLO_DADOSFORN.Close
                    XLI_VALPGTO_F = (XLI_VALPGTO_F - XLI_VALDESC_F) + XLI_VALACRESC_F
                        
                    If Mid(TDBGrid1.Columns("Forma Pagto.").Value, 3, 1) <> "-" And Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) <> "30" And Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) <> "31" Then
                                'Contagem do número de linhas do arquivo
                                XLI_QTDREGARQ = XLI_QTDREGARQ + 1
                                'Somatório dos valores a pagar para obter o valor do lote
                                XLF_VALTOTLOTE = XLF_VALTOTLOTE + XLF_VALOR

                                '******** REGISTRO DE TRANSAÇÃO *********
                                '001 - IDENTIFICAÇÃO/ 002 - TIPO DE INSCRIÇÃO DO FORNECEDOR/003 A 017 - CNPJ BASE DO FORNECEDOR/
                                '018 A 047 - NOME DO FORNECEDOR/ 048 A 087- ENDEREÇO DO FORNECEDOR/ 088 A 092 - CEP DO FORNECEDOR
                                '093 A 095 - CEP COMPLEMENTO
                                XLT_TEXTO = "1" & _
                                            XLT_TIPOFORN
                                If XLT_TIPOFORN <> "1" Then
                                    XLT_TEXTO = XLT_TEXTO & Format(XLT_CGC, "000000000000000")
                                Else
                                    XLT_TEXTO = XLT_TEXTO & Mid(XLT_CGC, 5, 9) & "000000"
                                End If
                                XLT_TEXTO = XLT_TEXTO & Mid(TDBGrid1.Columns("Fornecedor").Value, 1, 30) & Space(30 - Len(Mid((TDBGrid1.Columns("Fornecedor").Value), 1, 30)))
                                XLT_TEXTO = XLT_TEXTO & UCase(Mid(XLT_ENDERECO_F, 1, 35) & "-" & XLT_PORTA_F) & Space(40 - Len(Mid(XLT_ENDERECO_F, 1, 35) & "-" & XLT_PORTA_F))
                                XLT_TEXTO = XLT_TEXTO & Format(Mid(XLT_CEP_F, 1, 5), "00000") & _
                                            Format(Mid(XLT_CEP_F, 6, 3), "000")
                                '096 A 098 - CÓDIGO DO BANCO DO FORNECEDOR
                                XLT_TEXTO = XLT_TEXTO & Format(XLT_BANCO_F, "000")
                                '099 A 103 - CODIGO DA AGENCIA DO FORNECEDOR
                                XLT_TEXTO = XLT_TEXTO & Format(XLT_AGENCIA_F, "00000")
                                '104 - DIGITO AGENCIA FORNECEDOR
                                XLT_TEXTO = XLT_TEXTO & XLT_DIGAGENCIA_F & Space(1 - Len(Trim(XLT_DIGAGENCIA_F)))
                                '105 A 117 - CONTA CORRENTE DO FORNECEDOR
                                XLT_TEXTO = XLT_TEXTO & Format(XLT_CONTA_F, "0000000000000")
                                '118 A 119 - DÍGITO DA C/C DO FORNECEDOR
                                XLT_TEXTO = XLT_TEXTO & XLT_DIGCONTA_F & Space(2 - Len(XLT_DIGCONTA_F))
                                '120 A 135 - NÚMERO DO PAGAMENTO
                                XLT_TEXTO = XLT_TEXTO & TDBGrid1.Columns("Proc. Pagto.").Value & Space(16 - Len(TDBGrid1.Columns("Proc. Pagto.").Value))
                                '136 A 138 - CARTEIRA
                                XLT_TEXTO = XLT_TEXTO & "000"
                                '239 A 150 - NOSSO NÚMERO
                                XLT_TEXTO = XLT_TEXTO & "000000000000"
                                '151 A 165 - SEU NÚMERO
                                XLT_TEXTO = XLT_TEXTO & "000000000000000"
                                '166 A 173 - DATA DE VENCIMENTO
                                XLT_TEXTO = XLT_TEXTO & Format(TDBGrid1.Columns("Venc.").Value, "yyyymmdd")
                                '174 A 181 - DATA DE EMISSÃO DO DOCUMENTO
                                XLT_TEXTO = XLT_TEXTO & "00000000"
                                '182 A 189 - DATA LIMITE PARA DESCONTO
                                XLT_TEXTO = XLT_TEXTO & Format(TDBGrid1.Columns("Venc.").Value, "yyyymmdd")
                                '190 - ZERO
                                XLT_TEXTO = XLT_TEXTO & "0"
                                '191 A 194 - FATOR DE VENCIMENTO
                                XLT_TEXTO = XLT_TEXTO & "0000"
                                '195 A 204 - VALOR DO DOCUMENTO
                                XLT_TEXTO = XLT_TEXTO & Format(Str(((XLI_VALPGTO_F + XLI_VALDESC_F) - XLI_VALACRESC_F) * 100), "0000000000")
                                '205 A 219 - VALOR DO PAGAMENTO
                                XLT_TEXTO = XLT_TEXTO & Format(Str(XLI_VALPGTO_F * 100), "000000000000000")
                                '220 A 234 - VALOR DO DESCONTO
                                XLT_TEXTO = XLT_TEXTO & Format(Str(XLI_VALDESC_F * 100), "000000000000000")
                                '235 A 246 - VALOR DO ACRÉSCIMO
                                XLT_TEXTO = XLT_TEXTO & Format(Str(XLI_VALACRESC_F * 100), "000000000000000")
                                '250 A 251 - TIPO DE DOCUMENTO
                                XLT_TEXTO = XLT_TEXTO & Mid(TDBGrid1.Columns("Tipo Doc.").Value, 1, 2)
                                ''252 A 261 NÚMERO NOTA FISCAL/ FATURA DUPLICATA
                                XLT_TEXTO = XLT_TEXTO & Format(XLT_NUMDOC_F, "0000000000")
                                '262 A 263 - SÉRIE DOCUMENTO
                                XLT_TEXTO = XLT_TEXTO & Space(2)
                                
                                '264 A 265 MODALIDADE DE PAGAMENTO
                                Select Case Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2)
                                Case "3D"
                                    XLT_TEXTO = XLT_TEXTO & "03"
                                Case "7D"
                                    XLT_TEXTO = XLT_TEXTO & "07"
                                Case "8D"
                                    XLT_TEXTO = XLT_TEXTO & "08"
                                Case Else
                                    XLT_TEXTO = XLT_TEXTO & Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2)
                                End Select
                                            
                                '266 A 273 - DATA PARA EFETIVAÇÃO DO PAGAMENTO
                                XLT_TEXTO = XLT_TEXTO & Format(TDBGrid1.Columns("Data Pagamento").Value, "yyyymmdd")
                                '274 A 276 - MOEDA
                                XLT_TEXTO = XLT_TEXTO & Space(3)
                                '277 A 278 - SITUAÇÃO DO AGENDAMENTO
                                XLT_TEXTO = XLT_TEXTO & "01"
                                '279 A 288 - INFORMAÇÃO DE RETORNO
                                XLT_TEXTO = XLT_TEXTO & Space(10)
                                '289 = TIPO DE MOVIMENTO
                                XLT_TEXTO = XLT_TEXTO & "0"
                                '290 A 291 - CÓDIGO DO MOVIMENTO
                                XLT_TEXTO = XLT_TEXTO & "00"
                                'HORÁRIO PARA CONSULTA DE SALDO PARA AS MODALIDADES REAL TIME:
                                XLT_TEXTO = XLT_TEXTO & Space(4)
                                '296 A 310 - SALDO DISPONÍVEL NO MOMENTO DA CONSULTA
                                XLT_TEXTO = XLT_TEXTO & Space(15)
                                '311 A 325 - VALOR DA TAXA PRÉ FUNDING
                                XLT_TEXTO = XLT_TEXTO & Space(15)
                                '326 A 331 - RESERVA
                                XLT_TEXTO = XLT_TEXTO & Space(6)
                                '332 A 371 - SACADOR/AVALISTA
                                XLT_TEXTO = XLT_TEXTO & Space(40)
                                '372 - RESERVA
                                XLT_TEXTO = XLT_TEXTO & Space(1)
                                '373 - NÍVEL DA INFORMAÇÃO DE RETORNO
                                XLT_TEXTO = XLT_TEXTO & Space(1)
                                                        
                                '374 a 413 - INFORMAÇÕES COMPLEMENTARES
                                If (Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "01") Or (Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "02" Or (Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "05")) Then
                                    XLT_TEXTO = XLT_TEXTO & Space(40)
                                ElseIf (Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "03") Or (Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "07") Or (Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "08") Or (Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "3D") Or (Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "7D") Or (Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "8D") Then
                                    If (Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "3D") Or (Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "7D") Or (Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "8D") Then
                                        XLT_TEXTO = XLT_TEXTO & "D"
                                    Else
                                        XLT_TEXTO = XLT_TEXTO & "C"
                                    End If
                                    XLT_TEXTO = XLT_TEXTO & "000000"
                                    XLT_TEXTO = XLT_TEXTO & "01"    'CÓDIGO DA FINALIDADE DO DOC/TED será sempre 01 - Crédito em Conta Corrente para todos os tipos (C e D)
                                    XLT_TEXTO = XLT_TEXTO & "01"    'Tipo de Conta - Modalidade DOC/TED. Será sempre 01 - Conta corrente individual.
                                    XLT_TEXTO = XLT_TEXTO & Space(29)
            
                                End If
                                                   
                                '414 A 415 - CÓDIGO DE ÁREA NA EMPRESA
                                XLT_TEXTO = XLT_TEXTO & "00"
                                'CAMPO PARA USO DA EMPRESA
                                XLT_TEXTO = XLT_TEXTO & Space(35)
                                '451 A 472 - RESERVA
                                XLT_TEXTO = XLT_TEXTO & Space(22)
                                '473 A 477 - CÓDIGO DE LANÇAMENTO
                                XLT_TEXTO = XLT_TEXTO & "00000"
                                '478 - RESERVA
                                XLT_TEXTO = XLT_TEXTO & Space(1)
                                '479 - TIPO DE CONTA DO FORNECEDOR
                                XLT_TEXTO = XLT_TEXTO & "1"
                                '480 A 486 - CONTA COMPLEMENTAR (Conta corrente convênio sem o dígito)
                                XLT_TEXTO = XLT_TEXTO & Format(DatContaCorrente.Recordset.Fields!coco_tx_conta, "0000000")
                                '487 A 494 - RESERVA
                                XLT_TEXTO = XLT_TEXTO & Space(8)
                                '495 A 500 - NÚMERO SEQUENCIAL DO REGISTRO
                                XLT_TEXTO = XLT_TEXTO & Format(XLI_QTDREGARQ, "000000")
                                
                                Print #1, funTiraAcento(XLT_TEXTO, True)
                
                                '******DUPLICATA*******
                                'ERRO INSERIDO AQUI - CORRETO -> ****SET dupl_tx_expBanco = 'S'****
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
                                                    
                                Call subRegistraLog("TelaExpBancaria", "1", funCriaDescricaoLog(XGM_MATRIZLOG, EXPORTACAO_FIN, PAGAMENTO_ELETRONICO_BRADESCO))
                                '*******************************************************************
                                            
                ElseIf Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "30" Then 'TÍTULO ELETRÔNICO DO BRADESCO - DDA
                                'Contagem do número de linhas do arquivo
                                XLI_QTDREGARQ = XLI_QTDREGARQ + 1
                                'Somatório dos valores a pagar para obter o valor do lote
                                XLF_VALTOTLOTE = XLF_VALTOTLOTE + XLF_VALOR
                    
                                '001 - IDENTIFICAÇÃO/ 002 - TIPO DE INSCRIÇÃO DO FORNECEDOR/003 A 017 - CNPJ BASE DO FORNECEDOR/
                                '018 A 047 - NOME DO FORNECEDOR/ 048 A 087- ENDEREÇO DO FORNECEDOR/ 088 A 092 - CEP DO FORNECEDOR
                                '093 A 095 - CEP COMPLEMENTO
                                XLT_TEXTO = "1" & _
                                            XLT_TIPOFORN & _
                                            Format(XLT_CGC, "000000000000000") & _
                                            Mid(TDBGrid1.Columns("Fornecedor").Value, 1, 30) & Space(30 - Len(Mid((TDBGrid1.Columns("Fornecedor").Value), 1, 30))) & _
                                            UCase(Mid(XLT_ENDERECO_F, 1, 35) & "-" & XLT_PORTA_F) & Space(40 - Len(Mid(XLT_ENDERECO_F, 1, 35) & "-" & XLT_PORTA_F)) & _
                                            Format(Mid(XLT_CEP_F, 1, 5), "00000") & _
                                            Format(Mid(XLT_CEP_F, 6, 3), "000")
                                '096 A 098 - COD BANCO DO FORNCEDOR
                                XLT_TEXTO = XLT_TEXTO & "237" 'Banco = 237. Específico para títulos do Bradesco.
                                'Os campos (Agencia, Dig. Ag., Conta, Dig. Conta, N. Pagamento, Carteira, Seu Número, Valor do Documento) deverão ser obtidos a partir do arquivo de rastremento
                                '099 A 103 - COD AGENCIA DO FORNECEDOR
                                XLT_TEXTO = XLT_TEXTO & "00000"
                                '104 - DIG AGENCIA FORNECEDOR
                                XLT_TEXTO = XLT_TEXTO & Space(1)
                                '105 A 117 - CONTA CORRENTE DO FORNECEDOR
                                XLT_TEXTO = XLT_TEXTO & "0000000000000"
                                '118 A 119 - DIG. C/C DO FORNECEDOR
                                XLT_TEXTO = XLT_TEXTO & Space(2)
                                ' 120 A 135 - NÚMERO DO PAGAMENTO
                                XLT_TEXTO = XLT_TEXTO & "0000000000000000"
                                '136 a 138 - CARTEIRA
                                XLT_TEXTO = XLT_TEXTO & "000"
                                '139 A 150 - NOSSO NUMERO/ 151 A 165 SEU NUMERO
                                XLT_TEXTO = XLT_TEXTO & "000000000000" & _
                                            Space(15)
                                XLT_TEXTO = XLT_TEXTO & Format(TDBGrid1.Columns("Venc.").Value, "yyyymmdd") & _
                                            "00000000" & _
                                            Format(TDBGrid1.Columns("Venc.").Value, "yyyymmdd") & _
                                            "0"
                                 '191 A 194 FATOR DE VENCIMENTO
                                 XLT_TEXTO = XLT_TEXTO & "0000"
                                 ' 195 A 204 - VALOR DO DOCUMENTO
                                 XLT_TEXTO = XLT_TEXTO & "0000000000"
                                '205 A 219 - VALOR DO DOCUMENTO/ 220 A 234 - VALOR DO DESCONTO/ 235 A 249 - VALOR DO ACRÉSCIMO/ 250 A 251 - TIPO DE DOCUMENTO
                                XLT_TEXTO = XLT_TEXTO & Format(Str(XLI_VALPGTO_F * 100), "000000000000000") & _
                                            Format(Str(XLI_VALDESC_F * 100), "000000000000000") & _
                                            Format(Str(XLI_VALACRESC_F * 100), "000000000000000") & _
                                            Mid(TDBGrid1.Columns("Tipo Doc.").Value, 1, 2)
                                'CAMPO 252 A 261 - NÚMERO NOTA FISCAL/ FATURA DUPLICATA
                                XLT_TEXTO = XLT_TEXTO & Format(XLT_NUMDOC_F, "0000000000")
                                'CAMPO 262 A 263 - SÉRIE DO DOCUMENTO
                                XLT_TEXTO = XLT_TEXTO & Space(2)
                                'CAMPO 264 A 265 - MODALIDADE DE PAGAMENTO
                                XLT_TEXTO = XLT_TEXTO & "30"
                                'CAMPO 266 A 273- DATA PARA EFETIVAÇÃO DO PAGAMENTO E 274 A 276 MOEDA
                                XLT_TEXTO = XLT_TEXTO & Format(TDBGrid1.Columns("Data Pagamento").Value, "yyyymmdd") & _
                                            Space(3) & _
                                            "01"
                                'CAMPOS DE 279 A 288 - INFORMAÇÃO DE RETORNO
                                XLT_TEXTO = XLT_TEXTO & Space(10)
                                'CAMPO 289 - TIPO DE MOVIMENTO, 290 A 291 - CÓDIGO DO MOVIMENTO, 292 A 295- HORÁRIO PARA CONSULTA DE SALDO, 296 A 310 - SALDO DISPONÍVEL NO MOMENTO DA CONSULTA, 311 A 325 - VALOR DA TAXA PRÉ FUNDING, 326 A 331 - RESERVA
                                XLT_TEXTO = XLT_TEXTO & "0" & _
                                            "00" & _
                                            Space(4) & _
                                            Space(15) & _
                                            Space(15) & _
                                            Space(6)
                                'CAMPO 332 A 371 - SACADOR/ AVALISTA
                                XLT_TEXTO = XLT_TEXTO & (Mid(UCase(PEmpresa), 1, 24)) & "-" & XLT_CGC & Space(40 - Len((Mid(UCase(PEmpresa), 1, 24)) & "-" & XLT_CGC))
                                'CAMPO 372 A 372 - RESERVA, 373 - NÍVEL DA INFORMAÇÃO DE RETORNO
                                XLT_TEXTO = XLT_TEXTO & Space(2)
                                'CAMPO 374 A 413 - INFORMAÇÕES COMPLEMENTARES
                                XLT_TEXTO = XLT_TEXTO & Space(40)
                                'CAMPO 414 a 415 - CÓDIGO DE ÁREA NA EMPRESA
                                XLT_TEXTO = XLT_TEXTO & "00"
                                'CAMPO 414 A 415 - CAMPO PARA USO DA EMPRESA
                                XLT_TEXTO = XLT_TEXTO & Space(35)
                                'CAMPO 451 A 472 - RESERVA
                                XLT_TEXTO = XLT_TEXTO & Space(22)
                                'CAMPO 473 A 477 - CÓDIGO DE LANÇAMENTO
                                XLT_TEXTO = XLT_TEXTO & "00000"
                                'CAMPO 478 - RESERVA
                                XLT_TEXTO = XLT_TEXTO & Space(1)
                                'CAMPO 479 - TIPO DE CONTA DO FORNECEDOR
                                XLT_TEXTO = XLT_TEXTO & "0"
                                'CAMPO 480 A 486 - CONTA COMPLEMENTAR
                                XLT_TEXTO = XLT_TEXTO & "0000000"
                                'CAMPO 487 A 494 - RESERVA
                                XLT_TEXTO = XLT_TEXTO & Space(8)
                                XLT_TEXTO = XLT_TEXTO & Format(XLI_QTDREGARQ, "000000")
                                
                                Print #1, funTiraAcento(XLT_TEXTO, True)
                            
                                '******DUPLICATA*******
                                'ERRO INSERIDO AQUI - CORRETO -> ****SET dupl_tx_expBanco = 'S'****
                                XFT_SQL = "UPDATE Duplicatas " & _
                                                " SET dupl_tx_expBanco = 'N', " & _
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
                                Call subRegistraLog("TelaExpBancaria", "1", funCriaDescricaoLog(XGM_MATRIZLOG, EXPORTACAO_FIN, PAGAMENTO_ELETRONICO_BRADESCO))
                                
                ElseIf Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) = "31" Then 'TÍTULOS COM CÓDIGO DE BARRAS
                                'Contagem do número de linhas do arquivo
                                XLI_QTDREGARQ = XLI_QTDREGARQ + 1
                                'Somatório dos valores a pagar para obter o valor do lote
                                XLF_VALTOTLOTE = XLF_VALTOTLOTE + XLF_VALOR
                                
                                '001 - IDENTIFICAÇÃO/ 002 - TIPO DE INSCRIÇÃO DO FORNECEDOR/003 A 017 - CNPJ BASE DO FORNECEDOR/
                                '018 A 047 - NOME DO FORNECEDOR/ 048 A 087- ENDEREÇO DO FORNECEDOR/ 088 A 092 - CEP DO FORNECEDOR
                                '093 A 095 - CEP COMPLEMENTO
                                XLT_TEXTO = "1" & _
                                XLT_TIPOFORN & _
                                Format(XLT_CGC, "000000000000000") & _
                                Mid(TDBGrid1.Columns("Fornecedor").Value, 1, 30) & Space(30 - Len(Mid((TDBGrid1.Columns("Fornecedor").Value), 1, 30)))
                                '048 A 087 - ENDEREÇO DO FORNECEDOR
                                XLT_TEXTO = XLT_TEXTO & UCase(Mid(XLT_ENDERECO_F, 1, 35) & "-" & XLT_PORTA_F) & Space(40 - Len(Mid(XLT_ENDERECO_F, 1, 35) & "-" & XLT_PORTA_F))
                                '088 A 092 - CEP DO FORNECEDOR\ 093 A 095 - CEP COMPLEMENTO
                                XLT_TEXTO = XLT_TEXTO & Format(Mid(XLT_CEP_F, 1, 5), "00000") & _
                                            Format(Mid(XLT_CEP_F, 6, 3), "000")
                                            
                                '096 A 098 - CÓDIGO DO BANCO DO FORNECEDOR
                                XLT_TEXTO = XLT_TEXTO & Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 1, 3), "000")
                                
                                '099 A 103- CÓDIGO DA AGENCIA DO FORNECEDOR/104 A 104- DÍGITO DA AGENCIA DO FORNECEDOR/105 A 117- CONTA CORRENTE DO FORNECEDOR
                                '/118 A 119- DIGITO DA C\C DO FORNECEDOR
                                If Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 1, 3), "000") = "237" Then
                                        XLT_TEXTO = XLT_TEXTO & Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 20, 4), "00000")
                                        'XLT_TEXTO = XLT_TEXTO & Str(funCalculaDigAgConta(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 20, 4), 0))
                                        XLT_TEXTO = XLT_TEXTO & funCalculaDigAgConta(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 20, 4), 0)
                                        XLT_TEXTO = XLT_TEXTO & Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 37, 7), "0000000000000")
                                        'XLT_TEXTO = XLT_TEXTO & Str(funCalculaDigAgConta(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 37, 7), 1)) & Space(2 - Len(Str(funCalculaDigAgConta(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 37, 7), 1))))
                                        XLT_TEXTO = XLT_TEXTO & funCalculaDigAgConta(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 37, 7), 1) & Space(2 - Len(Str(funCalculaDigAgConta(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 37, 7), 1))) + 1)
                                Else
                                    XLT_TEXTO = XLT_TEXTO & "00000"
                                    XLT_TEXTO = XLT_TEXTO & Space(1)
                                    XLT_TEXTO = XLT_TEXTO & "0000000000000"
                                    XLT_TEXTO = XLT_TEXTO & Space(2)
                                End If
                                '120 A 135 - NÚMERO DO PAGAMENTO
                                XLT_TEXTO = XLT_TEXTO & TDBGrid1.Columns("Proc. Pagto.").Value & Space(16 - Len(TDBGrid1.Columns("Proc. Pagto.").Value))
                                '136 a 138 - CARTEIRA\139 a 150 - NOSSO NÚMERO
                                If Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 1, 3), "000") = "237" Then
                                    XLT_TEXTO = XLT_TEXTO & Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 24, 2), "000")
                                    XLT_TEXTO = XLT_TEXTO & Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 26, 11), "000000000000")
                                Else
                                    XLT_TEXTO = XLT_TEXTO & "000"
                                    XLT_TEXTO = XLT_TEXTO & "000000000000"
                                End If
                                '151 a 165 - SEU NÚMERO
                                XLT_TEXTO = XLT_TEXTO & Space(15)
                                '166 A 173 - DATA DE VENCIMENTO/ 174 A 181 - DATA DE EMISSÃO DO DOCUMENTO
                                '182 A 189 - DATA LIMITE PARA DESCONTO/ 190 - ZERO
                                XLT_TEXTO = XLT_TEXTO & Format(TDBGrid1.Columns("Venc.").Value, "yyyymmdd") & "00000000"
                                'DEVE SER INFORMADA QUANDO HAVER DESCONTO
                                If (XLI_VALDESC_F > 0) Then
                                    XLT_TEXTO = XLT_TEXTO & Format(TDBGrid1.Columns("Venc.").Value, "yyyymmdd")
                                Else
                                    XLT_TEXTO = XLT_TEXTO & "00000000"
                                End If
                                XLT_TEXTO = XLT_TEXTO & "0"
                                '191 A 194 - FATOR DE VENCIMENTO
                                XLT_TEXTO = XLT_TEXTO & Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 6, 4), "0000")
                                '195 A 204 - VALOR DO DOCUMENTO
                                XLT_TEXTO = XLT_TEXTO & Format(Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 10, 10), "0000000000")
                                '205 A 219 - VALOR DO PAGAMENTO/ 220 A 234 - VALOR DO DESCONTO/ 235 A 249 - VALOR DO ACRÉSCIMO/ 250 A 251 - TIPO DE DOCUMENTO
                                XLT_TEXTO = XLT_TEXTO & Format(Str(XLI_VALPGTO_F * 100), "000000000000000") & _
                                Format(Str(XLI_VALDESC_F * 100), "000000000000000") & _
                                Format(Str(XLI_VALACRESC_F * 100), "000000000000000") & _
                                Mid(TDBGrid1.Columns("Tipo Doc.").Value, 1, 2)
                                'CAMPO 252 A 261 - NÚMERO NOTA FISCAL/ FATURA DUPLICATA
                                XLT_TEXTO = XLT_TEXTO & Format(XLT_NUMDOC_F, "0000000000")
                                'CAMPO 262 A 263 - SÉRIE DO DOCUMENTO
                                XLT_TEXTO = XLT_TEXTO & Space(2)
                                'CAMPO 264 A 265 - MODALIDADE DE PAGAMENTO
                                XLT_TEXTO = XLT_TEXTO & "31"
                                'CAMPO 266 A 273- DATA PARA EFETIVAÇÃO DO PAGAMENTO E 274 A 276 MOEDA
                                XLT_TEXTO = XLT_TEXTO & Format(TDBGrid1.Columns("Data Pagamento").Value, "yyyymmdd") & _
                                            Space(3) & _
                                            "01"
                                'CAMPOS DE 279 A 288 - INFORMAÇÃO DE RETORNO
                                XLT_TEXTO = XLT_TEXTO & Space(10)
                                'CAMPO 289 - TIPO DE MOVIMENTO, 290 A 291 - CÓDIGO DO MOVIMENTO, 292 A 295- HORÁRIO PARA CONSULTA DE SALDO, 296 A 310 - SALDO DISPONÍVEL NO MOMENTO DA CONSULTA, 311 A 325 - VALOR DA TAXA PRÉ FUNDING, 326 A 331 - RESERVA
                                XLT_TEXTO = XLT_TEXTO & "0" & _
                                            "00" & _
                                            Space(4) & _
                                            Space(15) & _
                                            Space(15) & _
                                            Space(6)
                                'CAMPO 332 A 371 - SACADOR/ AVALISTA
                                XLT_TEXTO = XLT_TEXTO & (Mid(UCase(PEmpresa), 1, 24)) & "-" & XLT_CGC & Space(40 - Len((Mid(UCase(PEmpresa), 1, 24)) & "-" & XLT_CGC))
                                'CAMPO 372 A 372 - RESERVA, 373 - NÍVEL DA INFORMAÇÃO DE RETORNO
                                XLT_TEXTO = XLT_TEXTO & Space(2)
                                'CAMPO 374 A 413 - INFORMAÇÕES COMPLEMENTARES  - CAMPO LIVRE DO CÓDIGO DE BARRAS (linha digitável), DÍGITO DO CÓDIGO DE BARRAS,  CÓDIGO DA MOEDA, BRANCOS)
                                XLT_TEXTO = XLT_TEXTO & Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 20, 25)
                                XLT_TEXTO = XLT_TEXTO & Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 5, 1)
                                XLT_TEXTO = XLT_TEXTO & Mid(TDBGrid1.Columns("Nº Bloqueto").Value, 4, 1)
                                XLT_TEXTO = XLT_TEXTO & Space(13)
                                'CAMPO 414 a 415 - CÓDIGO DE ÁREA NA EMPRESA
                                XLT_TEXTO = XLT_TEXTO & "00"
                                'CAMPO 414 A 415 - CAMPO PARA USO DA EMPRESA
                                XLT_TEXTO = XLT_TEXTO & Space(35)
                                'CAMPO 451 A 472 - RESERVA
                                XLT_TEXTO = XLT_TEXTO & Space(22)
                                'CAMPO 473 A 477 - CÓDIGO DE LANÇAMENTO
                                XLT_TEXTO = XLT_TEXTO & "00000"
                                'CAMPO 478 - RESERVA
                                XLT_TEXTO = XLT_TEXTO & Space(1)
                                'CAMPO 479 - TIPO DE CONTA DO FORNECEDOR
                                XLT_TEXTO = XLT_TEXTO & "0"
                                'CAMPO 480 A 486 - CONTA COMPLEMENTAR
                                XLT_TEXTO = XLT_TEXTO & Format(DatContaCorrente.Recordset.Fields!coco_tx_conta, "0000000")
                                'XLT_TEXTO = XLT_TEXTO & "0000000"
                                'CAMPO 487 A 494 - RESERVA
                                XLT_TEXTO = XLT_TEXTO & Space(8)
                                XLT_TEXTO = XLT_TEXTO & Format(XLI_QTDREGARQ, "000000")
                                
                                Print #1, funTiraAcento(XLT_TEXTO, True)
                    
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
                                                    
                                Call subRegistraLog("TelaExpBancaria", "1", funCriaDescricaoLog(XGM_MATRIZLOG, EXPORTACAO_FIN, PAGAMENTO_ELETRONICO_BRADESCO))
                End If
                TDBGrid1.MoveNext
        Else
                TDBGrid1.MoveNext
        End If
    Wend
        
    XLI_QTDREGARQ = XLI_QTDREGARQ + 1

'******TRAILER DE ARQUIVO*******
XLT_TEXTO = "9" & _
            Format(XLI_QTDREGARQ, "000000") & _
            Format(Str(XLF_VALTOTLOTE * 100), "00000000000000000") & _
            Space(470) & _
            Format(XLI_QTDREGARQ, "000000")
Print #1, funTiraAcento(XLT_TEXTO, True)
'**********************************************
Close #1
       
MsgBox "Exportação realizada com sucesso!", vbInformation + vbOKOnly, "ATENÇÃO"

'subImprimeListagem

Conexao.CommitTrans
subDesabilitaBotoes
Exit Sub
End Sub

'Essa função imprime um Borderô para os registros selecionados
Sub subImprimeListagem()

    On Error GoTo TrataErro:
    Dim GuardaY As Single
    Dim LargPapel As Single, AltPapel As Single, AreaImpressao As Single
    Dim TitRel As String
    Dim RecebeCampo As Variant
    Dim GuardaX As Single, GuardaYInicial As Single
    Dim QuebraY As Single
    Dim ImprimirLinha As Boolean
    Dim xValor As Currency
    Dim XLI_TOTTITULO As Integer
        
    TitRel = "Listagem dos Pagamentos a serem transmitidos"
    
    Printer.ScaleMode = 7  'vbCentimeters
    
    Printer.Orientation = 1  'Portrait
    LargPapel = Printer.Width / 567   'Convertendo Twips para Cms
    AltPapel = Printer.Height / 567   'Convertendo Twips para Cms
    
    subRodape 2, AltPapel, TitRel
    subCabecalho_Listagem_Relatorio TitRel
    GuardaY = Printer.CurrentY
    GuardaYInicial = Printer.CurrentY
    
    AreaImpressao = AltPapel - AltRodape      ' Variável setada em Rodape()
    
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
    GuardaY = Printer.CurrentY + 0.2
    subImprimeLinha 2, 20, 3
    Printer.Print ""
    
    XLI_TOTTITULO = 0
    TDBGrid1.MoveFirst
    If Not (TDBGrid1.EOF And TDBGrid1.BOF) Then
        While Not (TDBGrid1.EOF)
            If (TDBGrid1.Columns("Exp.").Value = "-1") Then
                If Printer.CurrentY >= (AreaImpressao - 0.35) Then
                    Printer.NewPage
                    subRodape 2, AltPapel, TitRel
                    subCabecalho_Listagem (TitRel)
                    
                    subImprimeLinha 2, 20, 3
                    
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
                RecebeCampo = TDBGrid1.Columns("Forma Pagto.").Value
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
        subQuebraTexto FunNulo(RecebeCampo), 9.5, 4, 8, "Arial", True, False
        If QuebraY < Printer.CurrentY Then
            QuebraY = Printer.CurrentY
        End If
        GuardaY = Printer.CurrentY + 1#
        Printer.CurrentY = GuardaY
    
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
    
        TDBGrid1.MoveFirst
    Else
        Printer.Print ""
    End If
    Printer.EndDoc

Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Exit Sub
End Sub

Private Sub CmdFiltro_Click()
    Set Formulario = TelaExpBancaria
    
    subTelaValoresGlobais "P"
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    subTelaValoresGlobais "G"

    '22/02/10
    If Filtrou = True Then
        subCarregaVetor FRM_FiltroAtual, Array("dupl_dt_vencimento", "dupl_tx_ExpBanco", "Parcela", _
                    "focl_tx_RazaoSocial", "dupl_vl_valor", "DA", "FORMAPAGTO", "TIPODOC", "AVISO", _
                    "dupl_tx_DocPagRec", "dupl_dt_vencimento", "dupl_tx_ExpBanco", "dupl_cd_Duplicata", _
                    "banc_cd_Codigo", "bafo_cd_Agencia", "bafo_nr_Dag", "bafo_nr_Conta", "bafo_nr_Dac", _
                    "focl_tx_Tipo", "focl_tx_CGCCPF", "focl_cd_FornCli", "CodigoPagamento"), Vetor1, TDBGrid1
    End If
    
    subHabilitaBotoes
    TDBGrid1.SetFocus
End Sub

Private Sub CmdImprimir_Click()
    Call subImprimeListagemGRIDUnBound(2, TDBGrid1.PrintInfo, "Listagem de Contas a Pagar")
End Sub

Private Sub CmdPesquisar_Click()
    Dim XLT_CONDICAO As String  'Armazena condiçõe para o filtro
    
    If CboCCorrente.Text = "" Then
        MsgBox "Escolha a Conta Corrente!", vbInformation + vbOKOnly, "ATENÇÃO"
        Exit Sub
    End If
    
    XLT_CONDICAO = " where focl_cd_FornCli IS NOT NULL and empr_cd_empresa = " & PCodEmpresa & ""

    If IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
        XLT_CONDICAO = XLT_CONDICAO + " AND (dupl_dt_vencimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ""
        XLT_CONDICAO = XLT_CONDICAO + " AND dupl_dt_vencimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
    ElseIf IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
        XLT_CONDICAO = XLT_CONDICAO + " AND (dupl_dt_vencimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ")"
    ElseIf Not IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
        XLT_CONDICAO = XLT_CONDICAO + " AND (dupl_dt_vencimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
    End If

    '22/02/10
    XFT_SQL = "SELECT *, " & _
                    "(Acrescimo + Desconto) as DA , " & _
                    "'-1' as EXP , " & _
                    "'N' as MARCA , " & _
                    "'04 - Duplicata' as TIPODOC, " & _
                    "(CASE focl_tx_Tipo WHEN 'F' THEN '03 - DOC C' ELSE '31 - TÍTULO C\ COD. BARRAS' END) AS FORMAPAGTO, " & _
                    " '0 - NÃO EMITE AVISO' AS AVISO, " & _
                    "'' AS BLOQUETO, '' AS COMPETENCIA, '' AS CodigoPagamento " & _
                " FROM ConsFINExpBanco " & XLT_CONDICAO & " ORDER BY dupl_dt_vencimento"
                
                'Solicitado pela C. Andrade. Devem ser apresentados todos os compromissos independente da conta corrente
                '"WHERE coco_cd_codigo = " & CboCCorrente.BoundText & " " & _

        subCarregaVetor XFT_SQL, Array("dupl_dt_vencimento", "EXP", "Parcela", _
                    "focl_tx_RazaoSocial", "dupl_vl_valor", "DA", "FORMAPAGTO", "TIPODOC", "AVISO", _
                    "BLOQUETO", "dupl_dt_vencimento", "MARCA", "dupl_cd_Duplicata", _
                    "banc_cd_Codigo", "bafo_cd_Agencia", "bafo_nr_Dag", "bafo_nr_Conta", "bafo_nr_Dac", _
                    "COMPETENCIA", "focl_tx_Tipo", "focl_tx_CGCCPF", "focl_cd_FornCli", "nofi_nr_documento", "CodigoPagamento"), Vetor1, TDBGrid1
    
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
    
    'CmdPesquisar.Enabled = False
End Sub

Private Sub CmdSair_Click()
    Unload Me
End Sub

Private Sub dtpFim_Change()
    CmdPesquisar.Enabled = True
End Sub

Private Sub dtpInicio_Change()
    CmdPesquisar.Enabled = True
End Sub

Private Sub TDBGrid1_AfterColEdit(ByVal ColIndex As Integer)
    If ColIndex = 8 And Mid(TDBGrid1.Columns("Nº Bloqueto"), 1, 3) = "353" Then
        TDBGrid1.Columns("Forma Pagto.") = "30/000 - PAGTO DE TÍTULOS EM COBRANCA NO BRADESCO"
    End If
End Sub

Private Sub TDBGrid1_ComboSelect(ByVal ColIndex As Integer)
    TDBGrid1.EditActive = False
End Sub

Private Sub TDBGrid1_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueDBGrid70.StyleDisp)
    If TDBGrid1.Columns("Tipo").CellText(Bookmark) = "A Pagar" Then
        RowStyle.ForeColor = &HFF&
    End If
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = 2 Then   'Verifica se o botão da direita foi pressionado
        MsgBox "Esta coluna não pode ser filtrada.", vbInformation, "Exportação Bancária - BRADESCO"
    End If
    subHabilitaBotoes
End Sub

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
             
    subConectarControleDadosNV DatContaCorrente, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & Int(PCodEmpresa) & " AND banc_cd_codigo = 237 ORDER BY coco_tx_Descricao", Estatico
        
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
Function funCalculaDigAgConta(xCodAgencia As String, xTipo As Byte) As Integer '26/02/10
'Objetivo da função: Calcular o dígito verificador da agência/conta do fornecedor (a partir do código de barras), utilizando o Layout Padrão Bradesco.
'xTipo: Se = 0 -> Digito da Agência, Se = 1 -> Digito da Conta
Dim PosicaoDig, Contador, Dig As Integer


Contador = Len(xCodAgencia) + 1
Dig = 0

For PosicaoDig = 1 To Len(xCodAgencia)
    Dig = Dig + (Contador * Val(Mid(xCodAgencia, PosicaoDig, 1)))
    Contador = Contador - 1
Next


Dig = Dig Mod 11

If Dig > 1 Then
    Dig = 11 - Dig
Else
    Dig = 0
End If

'Se for Agência, o dígito deverá ter apenas um algarismo
'If xTipo = 0 Then
'    'Se o resto da divísão possuir mais de um algarismo então, faz o somatório dos algarismos
'    'If Len(Dig) > 1 Then
'        For PosicaoDig = 1 To Len(Dig)
'            Contador = Contador + Val(Mid(Trim(Str(Dig)), PosicaoDig, 1))
'        Next
'    Dig = Contador
'    End If
'End If


'If Dig = 1 Then
'    Dig = 0
'End If

funCalculaDigAgConta = Dig
End Function


Function funTrataCGC_CPF(CGC_CPF As String) As String
Dim cont As Integer
Dim Resultado As String

cont = 1
Resultado = ""

While (cont <= Len(Trim$(CGC_CPF)))
    If (Mid(CGC_CPF, cont, 1) = ".") Or (Mid(CGC_CPF, cont, 1) = "-") Or (Mid(CGC_CPF, cont, 1) = "/") Then
        Resultado = Resultado & Mid(CGC_CPF, cont + 1, 1)
        cont = cont + 1
    Else
        Resultado = Resultado + Mid$(CGC_CPF, cont, 1)
    End If
    cont = cont + 1
Wend

funTrataCGC_CPF = Resultado
End Function
