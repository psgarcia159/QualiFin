VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form TelaExpBancaria 
   Caption         =   "Exportação Bancária - UNIBANCO"
   ClientHeight    =   4560
   ClientLeft      =   75
   ClientTop       =   1470
   ClientWidth     =   8910
   Icon            =   "TelaExpBancaria.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   4560
   ScaleWidth      =   8910
   WindowState     =   2  'Maximized
   Begin TrueDBGrid70.TDBGrid TDBGrid1 
      Height          =   3090
      Left            =   30
      TabIndex        =   14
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
      Columns(6)._VlistStyle=   17
      Columns(6)._MaxComboItems=   5
      Columns(6).ValueItems(0)._DefaultItem=   0
      Columns(6).ValueItems(0).Value=   "1 - CRÉDITO EM CONTA CORRENTE NO UNIBANCO"
      Columns(6).ValueItems(0).Value.vt=   8
      Columns(6).ValueItems(0).DisplayValue=   "1 - CRÉDITO EM CONTA CORRENTE NO UNIBANCO"
      Columns(6).ValueItems(0).DisplayValue.vt=   8
      Columns(6).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(1)._DefaultItem=   0
      Columns(6).ValueItems(1).Value=   "2 - DOC (CRÉDITO EM CONTA CORRENTE DE OUTROS BANCOS)"
      Columns(6).ValueItems(1).Value.vt=   8
      Columns(6).ValueItems(1).DisplayValue=   "2 - DOC (CRÉDITO EM CONTA CORRENTE DE OUTROS BANCOS)"
      Columns(6).ValueItems(1).DisplayValue.vt=   8
      Columns(6).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(2)._DefaultItem=   0
      Columns(6).ValueItems(2).Value=   "3 - OCT (ORDEM DE CRÉDITO POR TELEPROCESSAMENTO) / COBRANÇA ESPECIAL"
      Columns(6).ValueItems(2).Value.vt=   8
      Columns(6).ValueItems(2).DisplayValue=   "3 - OCT (ORDEM DE CRÉDITO POR TELEPROCESSAMENTO) / COBRANÇA ESPECIAL"
      Columns(6).ValueItems(2).DisplayValue.vt=   8
      Columns(6).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(3)._DefaultItem=   0
      Columns(6).ValueItems(3).Value=   "4 - TÍTULOS REGISTRADOS NO UNIBANCO (UNICOBRANÇA)"
      Columns(6).ValueItems(3).Value.vt=   8
      Columns(6).ValueItems(3).DisplayValue=   "4 - TÍTULOS REGISTRADOS NO UNIBANCO (UNICOBRANÇA)"
      Columns(6).ValueItems(3).DisplayValue.vt=   8
      Columns(6).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(4)._DefaultItem=   0
      Columns(6).ValueItems(4).Value=   "5 - TÍTULOS DE OUTROS BANCOS"
      Columns(6).ValueItems(4).Value.vt=   8
      Columns(6).ValueItems(4).DisplayValue=   "5 - TÍTULOS DE OUTROS BANCOS"
      Columns(6).ValueItems(4).DisplayValue.vt=   8
      Columns(6).ValueItems(4)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(5)._DefaultItem=   0
      Columns(6).ValueItems(5).Value=   "8 - GPS"
      Columns(6).ValueItems(5).Value.vt=   8
      Columns(6).ValueItems(5).DisplayValue=   "8 - GPS"
      Columns(6).ValueItems(5).DisplayValue.vt=   8
      Columns(6).ValueItems(5)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems.Count=   6
      Columns(6).Caption=   "Forma Pagto."
      Columns(6).FooterText=   "T"
      Columns(6).DataField=   "FORMAPAGTO"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   1
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Tipo Operação"
      Columns(7).FooterText=   "T"
      Columns(7).DataField=   "OPERACAO"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   1
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Tipo Serviço"
      Columns(8).FooterText=   "T"
      Columns(8).DataField=   "SERVICO"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   17
      Columns(9)._MaxComboItems=   5
      Columns(9).ValueItems(0)._DefaultItem=   0
      Columns(9).ValueItems(0).Value=   "0 - Sem Aviso"
      Columns(9).ValueItems(0).Value.vt=   8
      Columns(9).ValueItems(0).DisplayValue=   "0 - Sem Aviso"
      Columns(9).ValueItems(0).DisplayValue.vt=   8
      Columns(9).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(9).ValueItems(1)._DefaultItem=   0
      Columns(9).ValueItems(1).Value=   "1 - Aviso Unitário"
      Columns(9).ValueItems(1).Value.vt=   8
      Columns(9).ValueItems(1).DisplayValue=   "1 - Aviso Unitário"
      Columns(9).ValueItems(1).DisplayValue.vt=   8
      Columns(9).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(9).ValueItems(2)._DefaultItem=   0
      Columns(9).ValueItems(2).Value=   "2 - Extrato"
      Columns(9).ValueItems(2).Value.vt=   8
      Columns(9).ValueItems(2).DisplayValue=   "2 - Extrato"
      Columns(9).ValueItems(2).DisplayValue.vt=   8
      Columns(9).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(9).ValueItems.Count=   3
      Columns(9).Caption=   "Aviso"
      Columns(9).FooterText=   "T"
      Columns(9).DataField=   "AVISO"
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "Nº Bloqueto / OCT / IPTE"
      Columns(10).DataField=   ""
      Columns(10).DataWidth=   47
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "CVT / Cedente"
      Columns(11).DataField=   ""
      Columns(11).DataWidth=   5
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "Nosso Número"
      Columns(12).DataField=   ""
      Columns(12).DataWidth=   20
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "Marca"
      Columns(13).DataField=   ""
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(14)._VlistStyle=   0
      Columns(14)._MaxComboItems=   5
      Columns(14).Caption=   "Código"
      Columns(14).DataField=   ""
      Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(15)._VlistStyle=   0
      Columns(15)._MaxComboItems=   5
      Columns(15).Caption=   "CodBancoForn"
      Columns(15).DataField=   ""
      Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(16)._VlistStyle=   0
      Columns(16)._MaxComboItems=   5
      Columns(16).Caption=   "CodAgBancoForn"
      Columns(16).DataField=   ""
      Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(17)._VlistStyle=   0
      Columns(17)._MaxComboItems=   5
      Columns(17).Caption=   "CodDagBancoForn"
      Columns(17).DataField=   ""
      Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(18)._VlistStyle=   0
      Columns(18)._MaxComboItems=   5
      Columns(18).Caption=   "NomeAgBancoForn"
      Columns(18).DataField=   ""
      Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(19)._VlistStyle=   0
      Columns(19)._MaxComboItems=   5
      Columns(19).Caption=   "CodCCBancoForn"
      Columns(19).DataField=   ""
      Columns(19)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(20)._VlistStyle=   0
      Columns(20)._MaxComboItems=   5
      Columns(20).Caption=   "CodDacBancoForn"
      Columns(20).DataField=   ""
      Columns(20)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(21)._VlistStyle=   0
      Columns(21)._MaxComboItems=   5
      Columns(21).Caption=   "TipoForn"
      Columns(21).DataField=   ""
      Columns(21)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(22)._VlistStyle=   0
      Columns(22)._MaxComboItems=   5
      Columns(22).Caption=   "CGC_CPF"
      Columns(22).DataField=   ""
      Columns(22)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(23)._VlistStyle=   0
      Columns(23)._MaxComboItems=   5
      Columns(23).Caption=   "CodForn"
      Columns(23).DataField=   ""
      Columns(23)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(24)._VlistStyle=   0
      Columns(24)._MaxComboItems=   5
      Columns(24).Caption=   "Valor INSS"
      Columns(24).DataField=   ""
      Columns(24).NumberFormat=   "Standard"
      Columns(24)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   25
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   4
      Splits(0).RecordSelectorWidth=   503
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=25"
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
      Splits(0)._ColumnProps(22)=   "Column(3).Width=2170"
      Splits(0)._ColumnProps(23)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(24)=   "Column(3)._WidthInPix=2090"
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
      Splits(0)._ColumnProps(52)=   "Column(7).Width=1931"
      Splits(0)._ColumnProps(53)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(54)=   "Column(7)._WidthInPix=1852"
      Splits(0)._ColumnProps(55)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(56)=   "Column(7)._ColStyle=528"
      Splits(0)._ColumnProps(57)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(58)=   "Column(7).Button=1"
      Splits(0)._ColumnProps(59)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(60)=   "Column(8).Width=1958"
      Splits(0)._ColumnProps(61)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(62)=   "Column(8)._WidthInPix=1879"
      Splits(0)._ColumnProps(63)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(64)=   "Column(8)._ColStyle=528"
      Splits(0)._ColumnProps(65)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(66)=   "Column(8).Button=1"
      Splits(0)._ColumnProps(67)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(68)=   "Column(9).Width=1588"
      Splits(0)._ColumnProps(69)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(70)=   "Column(9)._WidthInPix=1508"
      Splits(0)._ColumnProps(71)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(72)=   "Column(9)._ColStyle=528"
      Splits(0)._ColumnProps(73)=   "Column(9).WrapText=1"
      Splits(0)._ColumnProps(74)=   "Column(9).Button=1"
      Splits(0)._ColumnProps(75)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(76)=   "Column(10).Width=2884"
      Splits(0)._ColumnProps(77)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(78)=   "Column(10)._WidthInPix=2805"
      Splits(0)._ColumnProps(79)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(80)=   "Column(10)._ColStyle=8720"
      Splits(0)._ColumnProps(81)=   "Column(10).WrapText=1"
      Splits(0)._ColumnProps(82)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(83)=   "Column(11).Width=1931"
      Splits(0)._ColumnProps(84)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(85)=   "Column(11)._WidthInPix=1852"
      Splits(0)._ColumnProps(86)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(87)=   "Column(11)._ColStyle=8720"
      Splits(0)._ColumnProps(88)=   "Column(11).WrapText=1"
      Splits(0)._ColumnProps(89)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(90)=   "Column(12).Width=4366"
      Splits(0)._ColumnProps(91)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(92)=   "Column(12)._WidthInPix=4286"
      Splits(0)._ColumnProps(93)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(94)=   "Column(12)._ColStyle=8720"
      Splits(0)._ColumnProps(95)=   "Column(12).WrapText=1"
      Splits(0)._ColumnProps(96)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(97)=   "Column(13).Width=3254"
      Splits(0)._ColumnProps(98)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(99)=   "Column(13)._WidthInPix=3175"
      Splits(0)._ColumnProps(100)=   "Column(13)._EditAlways=0"
      Splits(0)._ColumnProps(101)=   "Column(13).AllowSizing=0"
      Splits(0)._ColumnProps(102)=   "Column(13)._ColStyle=8720"
      Splits(0)._ColumnProps(103)=   "Column(13).Visible=0"
      Splits(0)._ColumnProps(104)=   "Column(13).WrapText=1"
      Splits(0)._ColumnProps(105)=   "Column(13).Order=14"
      Splits(0)._ColumnProps(106)=   "Column(14).Width=3254"
      Splits(0)._ColumnProps(107)=   "Column(14).DividerColor=0"
      Splits(0)._ColumnProps(108)=   "Column(14)._WidthInPix=3175"
      Splits(0)._ColumnProps(109)=   "Column(14)._EditAlways=0"
      Splits(0)._ColumnProps(110)=   "Column(14).AllowSizing=0"
      Splits(0)._ColumnProps(111)=   "Column(14)._ColStyle=20"
      Splits(0)._ColumnProps(112)=   "Column(14).Visible=0"
      Splits(0)._ColumnProps(113)=   "Column(14).WrapText=1"
      Splits(0)._ColumnProps(114)=   "Column(14).Order=15"
      Splits(0)._ColumnProps(115)=   "Column(15).Width=2725"
      Splits(0)._ColumnProps(116)=   "Column(15).DividerColor=0"
      Splits(0)._ColumnProps(117)=   "Column(15)._WidthInPix=2646"
      Splits(0)._ColumnProps(118)=   "Column(15)._EditAlways=0"
      Splits(0)._ColumnProps(119)=   "Column(15).AllowSizing=0"
      Splits(0)._ColumnProps(120)=   "Column(15)._ColStyle=20"
      Splits(0)._ColumnProps(121)=   "Column(15).Visible=0"
      Splits(0)._ColumnProps(122)=   "Column(15).WrapText=1"
      Splits(0)._ColumnProps(123)=   "Column(15).Order=16"
      Splits(0)._ColumnProps(124)=   "Column(16).Width=2725"
      Splits(0)._ColumnProps(125)=   "Column(16).DividerColor=0"
      Splits(0)._ColumnProps(126)=   "Column(16)._WidthInPix=2646"
      Splits(0)._ColumnProps(127)=   "Column(16)._EditAlways=0"
      Splits(0)._ColumnProps(128)=   "Column(16).AllowSizing=0"
      Splits(0)._ColumnProps(129)=   "Column(16)._ColStyle=20"
      Splits(0)._ColumnProps(130)=   "Column(16).Visible=0"
      Splits(0)._ColumnProps(131)=   "Column(16).WrapText=1"
      Splits(0)._ColumnProps(132)=   "Column(16).Order=17"
      Splits(0)._ColumnProps(133)=   "Column(17).Width=2725"
      Splits(0)._ColumnProps(134)=   "Column(17).DividerColor=0"
      Splits(0)._ColumnProps(135)=   "Column(17)._WidthInPix=2646"
      Splits(0)._ColumnProps(136)=   "Column(17)._EditAlways=0"
      Splits(0)._ColumnProps(137)=   "Column(17)._ColStyle=20"
      Splits(0)._ColumnProps(138)=   "Column(17).Visible=0"
      Splits(0)._ColumnProps(139)=   "Column(17).WrapText=1"
      Splits(0)._ColumnProps(140)=   "Column(17).Order=18"
      Splits(0)._ColumnProps(141)=   "Column(18).Width=2725"
      Splits(0)._ColumnProps(142)=   "Column(18).DividerColor=0"
      Splits(0)._ColumnProps(143)=   "Column(18)._WidthInPix=2646"
      Splits(0)._ColumnProps(144)=   "Column(18)._EditAlways=0"
      Splits(0)._ColumnProps(145)=   "Column(18)._ColStyle=20"
      Splits(0)._ColumnProps(146)=   "Column(18).Visible=0"
      Splits(0)._ColumnProps(147)=   "Column(18).WrapText=1"
      Splits(0)._ColumnProps(148)=   "Column(18).Order=19"
      Splits(0)._ColumnProps(149)=   "Column(19).Width=2725"
      Splits(0)._ColumnProps(150)=   "Column(19).DividerColor=0"
      Splits(0)._ColumnProps(151)=   "Column(19)._WidthInPix=2646"
      Splits(0)._ColumnProps(152)=   "Column(19)._EditAlways=0"
      Splits(0)._ColumnProps(153)=   "Column(19).AllowSizing=0"
      Splits(0)._ColumnProps(154)=   "Column(19)._ColStyle=20"
      Splits(0)._ColumnProps(155)=   "Column(19).Visible=0"
      Splits(0)._ColumnProps(156)=   "Column(19).WrapText=1"
      Splits(0)._ColumnProps(157)=   "Column(19).Order=20"
      Splits(0)._ColumnProps(158)=   "Column(20).Width=2725"
      Splits(0)._ColumnProps(159)=   "Column(20).DividerColor=0"
      Splits(0)._ColumnProps(160)=   "Column(20)._WidthInPix=2646"
      Splits(0)._ColumnProps(161)=   "Column(20)._EditAlways=0"
      Splits(0)._ColumnProps(162)=   "Column(20).AllowSizing=0"
      Splits(0)._ColumnProps(163)=   "Column(20)._ColStyle=20"
      Splits(0)._ColumnProps(164)=   "Column(20).Visible=0"
      Splits(0)._ColumnProps(165)=   "Column(20).WrapText=1"
      Splits(0)._ColumnProps(166)=   "Column(20).Order=21"
      Splits(0)._ColumnProps(167)=   "Column(21).Width=2725"
      Splits(0)._ColumnProps(168)=   "Column(21).DividerColor=0"
      Splits(0)._ColumnProps(169)=   "Column(21)._WidthInPix=2646"
      Splits(0)._ColumnProps(170)=   "Column(21)._EditAlways=0"
      Splits(0)._ColumnProps(171)=   "Column(21).AllowSizing=0"
      Splits(0)._ColumnProps(172)=   "Column(21)._ColStyle=20"
      Splits(0)._ColumnProps(173)=   "Column(21).Visible=0"
      Splits(0)._ColumnProps(174)=   "Column(21).WrapText=1"
      Splits(0)._ColumnProps(175)=   "Column(21).Order=22"
      Splits(0)._ColumnProps(176)=   "Column(21)._MinWidth=79406448"
      Splits(0)._ColumnProps(177)=   "Column(22).Width=2725"
      Splits(0)._ColumnProps(178)=   "Column(22).DividerColor=0"
      Splits(0)._ColumnProps(179)=   "Column(22)._WidthInPix=2646"
      Splits(0)._ColumnProps(180)=   "Column(22)._EditAlways=0"
      Splits(0)._ColumnProps(181)=   "Column(22).AllowSizing=0"
      Splits(0)._ColumnProps(182)=   "Column(22)._ColStyle=20"
      Splits(0)._ColumnProps(183)=   "Column(22).Visible=0"
      Splits(0)._ColumnProps(184)=   "Column(22).WrapText=1"
      Splits(0)._ColumnProps(185)=   "Column(22).Order=23"
      Splits(0)._ColumnProps(186)=   "Column(23).Width=2725"
      Splits(0)._ColumnProps(187)=   "Column(23).DividerColor=0"
      Splits(0)._ColumnProps(188)=   "Column(23)._WidthInPix=2646"
      Splits(0)._ColumnProps(189)=   "Column(23)._EditAlways=0"
      Splits(0)._ColumnProps(190)=   "Column(23).AllowSizing=0"
      Splits(0)._ColumnProps(191)=   "Column(23)._ColStyle=20"
      Splits(0)._ColumnProps(192)=   "Column(23).Visible=0"
      Splits(0)._ColumnProps(193)=   "Column(23).WrapText=1"
      Splits(0)._ColumnProps(194)=   "Column(23).Order=24"
      Splits(0)._ColumnProps(195)=   "Column(24).Width=2725"
      Splits(0)._ColumnProps(196)=   "Column(24).DividerColor=0"
      Splits(0)._ColumnProps(197)=   "Column(24)._WidthInPix=2646"
      Splits(0)._ColumnProps(198)=   "Column(24)._EditAlways=0"
      Splits(0)._ColumnProps(199)=   "Column(24)._ColStyle=8722"
      Splits(0)._ColumnProps(200)=   "Column(24).WrapText=1"
      Splits(0)._ColumnProps(201)=   "Column(24).Order=25"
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
      _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=-1,.fontsize=825,.italic=0"
      _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
      _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35"
      _StyleDefs(14)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(15)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
      _StyleDefs(16)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(17)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(18)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(19)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(20)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(21)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
      _StyleDefs(22)  =   "Splits(0).Style:id=13,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(23)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
      _StyleDefs(24)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
      _StyleDefs(25)  =   "Splits(0).FooterStyle:id=15,.parent=3"
      _StyleDefs(26)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
      _StyleDefs(27)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
      _StyleDefs(28)  =   "Splits(0).EditorStyle:id=17,.parent=7"
      _StyleDefs(29)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8,.bgcolor=&H0&"
      _StyleDefs(30)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
      _StyleDefs(31)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
      _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
      _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
      _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.alignment=2,.locked=-1"
      _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14,.alignment=2"
      _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=46,.parent=13,.alignment=2"
      _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=43,.parent=14,.alignment=2"
      _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=44,.parent=15"
      _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=45,.parent=17"
      _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=50,.parent=13,.alignment=2,.locked=-1"
      _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=47,.parent=14,.alignment=2"
      _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=48,.parent=15"
      _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=49,.parent=17"
      _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=58,.parent=13,.alignment=0,.locked=-1"
      _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=55,.parent=14,.alignment=2"
      _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=56,.parent=15"
      _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=57,.parent=17"
      _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=62,.parent=13,.alignment=1,.locked=-1"
      _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=59,.parent=14,.alignment=1"
      _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=60,.parent=15"
      _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=61,.parent=17"
      _StyleDefs(54)  =   "Splits(0).Columns(5).Style:id=66,.parent=13,.alignment=1,.locked=-1"
      _StyleDefs(55)  =   "Splits(0).Columns(5).HeadingStyle:id=63,.parent=14,.alignment=1"
      _StyleDefs(56)  =   "Splits(0).Columns(5).FooterStyle:id=64,.parent=15"
      _StyleDefs(57)  =   "Splits(0).Columns(5).EditorStyle:id=65,.parent=17"
      _StyleDefs(58)  =   "Splits(0).Columns(6).Style:id=70,.parent=13,.alignment=0,.locked=0"
      _StyleDefs(59)  =   "Splits(0).Columns(6).HeadingStyle:id=67,.parent=14,.alignment=2"
      _StyleDefs(60)  =   "Splits(0).Columns(6).FooterStyle:id=68,.parent=15"
      _StyleDefs(61)  =   "Splits(0).Columns(6).EditorStyle:id=69,.parent=17"
      _StyleDefs(62)  =   "Splits(0).Columns(7).Style:id=114,.parent=13,.alignment=0"
      _StyleDefs(63)  =   "Splits(0).Columns(7).HeadingStyle:id=111,.parent=14,.alignment=2"
      _StyleDefs(64)  =   "Splits(0).Columns(7).FooterStyle:id=112,.parent=15"
      _StyleDefs(65)  =   "Splits(0).Columns(7).EditorStyle:id=113,.parent=17"
      _StyleDefs(66)  =   "Splits(0).Columns(8).Style:id=110,.parent=13,.alignment=0"
      _StyleDefs(67)  =   "Splits(0).Columns(8).HeadingStyle:id=107,.parent=14,.alignment=2"
      _StyleDefs(68)  =   "Splits(0).Columns(8).FooterStyle:id=108,.parent=15"
      _StyleDefs(69)  =   "Splits(0).Columns(8).EditorStyle:id=109,.parent=17"
      _StyleDefs(70)  =   "Splits(0).Columns(9).Style:id=74,.parent=13,.alignment=0,.locked=0"
      _StyleDefs(71)  =   "Splits(0).Columns(9).HeadingStyle:id=71,.parent=14,.alignment=2"
      _StyleDefs(72)  =   "Splits(0).Columns(9).FooterStyle:id=72,.parent=15"
      _StyleDefs(73)  =   "Splits(0).Columns(9).EditorStyle:id=73,.parent=17"
      _StyleDefs(74)  =   "Splits(0).Columns(10).Style:id=78,.parent=13,.alignment=0,.locked=-1"
      _StyleDefs(75)  =   "Splits(0).Columns(10).HeadingStyle:id=75,.parent=14,.alignment=2"
      _StyleDefs(76)  =   "Splits(0).Columns(10).FooterStyle:id=76,.parent=15"
      _StyleDefs(77)  =   "Splits(0).Columns(10).EditorStyle:id=77,.parent=17"
      _StyleDefs(78)  =   "Splits(0).Columns(11).Style:id=126,.parent=13,.alignment=0,.locked=-1"
      _StyleDefs(79)  =   "Splits(0).Columns(11).HeadingStyle:id=123,.parent=14,.alignment=2"
      _StyleDefs(80)  =   "Splits(0).Columns(11).FooterStyle:id=124,.parent=15"
      _StyleDefs(81)  =   "Splits(0).Columns(11).EditorStyle:id=125,.parent=17"
      _StyleDefs(82)  =   "Splits(0).Columns(12).Style:id=130,.parent=13,.alignment=0,.locked=-1"
      _StyleDefs(83)  =   "Splits(0).Columns(12).HeadingStyle:id=127,.parent=14,.alignment=2"
      _StyleDefs(84)  =   "Splits(0).Columns(12).FooterStyle:id=128,.parent=15"
      _StyleDefs(85)  =   "Splits(0).Columns(12).EditorStyle:id=129,.parent=17"
      _StyleDefs(86)  =   "Splits(0).Columns(13).Style:id=82,.parent=13,.alignment=0,.locked=-1"
      _StyleDefs(87)  =   "Splits(0).Columns(13).HeadingStyle:id=79,.parent=14,.alignment=2"
      _StyleDefs(88)  =   "Splits(0).Columns(13).FooterStyle:id=80,.parent=15"
      _StyleDefs(89)  =   "Splits(0).Columns(13).EditorStyle:id=81,.parent=17"
      _StyleDefs(90)  =   "Splits(0).Columns(14).Style:id=86,.parent=13"
      _StyleDefs(91)  =   "Splits(0).Columns(14).HeadingStyle:id=83,.parent=14"
      _StyleDefs(92)  =   "Splits(0).Columns(14).FooterStyle:id=84,.parent=15"
      _StyleDefs(93)  =   "Splits(0).Columns(14).EditorStyle:id=85,.parent=17"
      _StyleDefs(94)  =   "Splits(0).Columns(15).Style:id=32,.parent=13"
      _StyleDefs(95)  =   "Splits(0).Columns(15).HeadingStyle:id=29,.parent=14"
      _StyleDefs(96)  =   "Splits(0).Columns(15).FooterStyle:id=30,.parent=15"
      _StyleDefs(97)  =   "Splits(0).Columns(15).EditorStyle:id=31,.parent=17"
      _StyleDefs(98)  =   "Splits(0).Columns(16).Style:id=54,.parent=13"
      _StyleDefs(99)  =   "Splits(0).Columns(16).HeadingStyle:id=51,.parent=14"
      _StyleDefs(100) =   "Splits(0).Columns(16).FooterStyle:id=52,.parent=15"
      _StyleDefs(101) =   "Splits(0).Columns(16).EditorStyle:id=53,.parent=17"
      _StyleDefs(102) =   "Splits(0).Columns(17).Style:id=122,.parent=13"
      _StyleDefs(103) =   "Splits(0).Columns(17).HeadingStyle:id=119,.parent=14"
      _StyleDefs(104) =   "Splits(0).Columns(17).FooterStyle:id=120,.parent=15"
      _StyleDefs(105) =   "Splits(0).Columns(17).EditorStyle:id=121,.parent=17"
      _StyleDefs(106) =   "Splits(0).Columns(18).Style:id=118,.parent=13"
      _StyleDefs(107) =   "Splits(0).Columns(18).HeadingStyle:id=115,.parent=14"
      _StyleDefs(108) =   "Splits(0).Columns(18).FooterStyle:id=116,.parent=15"
      _StyleDefs(109) =   "Splits(0).Columns(18).EditorStyle:id=117,.parent=17"
      _StyleDefs(110) =   "Splits(0).Columns(19).Style:id=90,.parent=13"
      _StyleDefs(111) =   "Splits(0).Columns(19).HeadingStyle:id=87,.parent=14"
      _StyleDefs(112) =   "Splits(0).Columns(19).FooterStyle:id=88,.parent=15"
      _StyleDefs(113) =   "Splits(0).Columns(19).EditorStyle:id=89,.parent=17"
      _StyleDefs(114) =   "Splits(0).Columns(20).Style:id=94,.parent=13"
      _StyleDefs(115) =   "Splits(0).Columns(20).HeadingStyle:id=91,.parent=14"
      _StyleDefs(116) =   "Splits(0).Columns(20).FooterStyle:id=92,.parent=15"
      _StyleDefs(117) =   "Splits(0).Columns(20).EditorStyle:id=93,.parent=17"
      _StyleDefs(118) =   "Splits(0).Columns(21).Style:id=98,.parent=13"
      _StyleDefs(119) =   "Splits(0).Columns(21).HeadingStyle:id=95,.parent=14"
      _StyleDefs(120) =   "Splits(0).Columns(21).FooterStyle:id=96,.parent=15"
      _StyleDefs(121) =   "Splits(0).Columns(21).EditorStyle:id=97,.parent=17"
      _StyleDefs(122) =   "Splits(0).Columns(22).Style:id=102,.parent=13"
      _StyleDefs(123) =   "Splits(0).Columns(22).HeadingStyle:id=99,.parent=14"
      _StyleDefs(124) =   "Splits(0).Columns(22).FooterStyle:id=100,.parent=15"
      _StyleDefs(125) =   "Splits(0).Columns(22).EditorStyle:id=101,.parent=17"
      _StyleDefs(126) =   "Splits(0).Columns(23).Style:id=106,.parent=13"
      _StyleDefs(127) =   "Splits(0).Columns(23).HeadingStyle:id=103,.parent=14"
      _StyleDefs(128) =   "Splits(0).Columns(23).FooterStyle:id=104,.parent=15"
      _StyleDefs(129) =   "Splits(0).Columns(23).EditorStyle:id=105,.parent=17"
      _StyleDefs(130) =   "Splits(0).Columns(24).Style:id=134,.parent=13,.alignment=1,.locked=-1"
      _StyleDefs(131) =   "Splits(0).Columns(24).HeadingStyle:id=131,.parent=14,.alignment=2"
      _StyleDefs(132) =   "Splits(0).Columns(24).FooterStyle:id=132,.parent=15"
      _StyleDefs(133) =   "Splits(0).Columns(24).EditorStyle:id=133,.parent=17"
      _StyleDefs(134) =   "Named:id=33:Normal"
      _StyleDefs(135) =   ":id=33,.parent=0"
      _StyleDefs(136) =   "Named:id=34:Heading"
      _StyleDefs(137) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(138) =   ":id=34,.wraptext=-1"
      _StyleDefs(139) =   "Named:id=35:Footing"
      _StyleDefs(140) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(141) =   "Named:id=36:Selected"
      _StyleDefs(142) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(143) =   "Named:id=37:Caption"
      _StyleDefs(144) =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(145) =   "Named:id=38:HighlightRow"
      _StyleDefs(146) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(147) =   "Named:id=39:EvenRow"
      _StyleDefs(148) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(149) =   "Named:id=40:OddRow"
      _StyleDefs(150) =   ":id=40,.parent=33"
      _StyleDefs(151) =   "Named:id=41:RecordSelector"
      _StyleDefs(152) =   ":id=41,.parent=34"
      _StyleDefs(153) =   "Named:id=42:FilterBar"
      _StyleDefs(154) =   ":id=42,.parent=33"
   End
   Begin Threed.SSPanel PanPeriodo 
      Height          =   915
      Left            =   45
      TabIndex        =   3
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
      Begin VB.CommandButton CmdPesquisar 
         Caption         =   "&Pesquisar"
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
         Left            =   7560
         TabIndex        =   17
         Top             =   480
         Width           =   1155
      End
      Begin MSDataListLib.DataCombo CboCCorrente 
         Bindings        =   "TelaExpBancaria.frx":08CA
         Height          =   330
         Left            =   1470
         TabIndex        =   4
         Top             =   60
         Width           =   7260
         _ExtentX        =   12806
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
         TabIndex        =   6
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
            TabIndex        =   7
            Top             =   45
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   529
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   15597569
            CurrentDate     =   37455
         End
         Begin MSComCtl2.DTPicker dtpFim 
            Height          =   300
            Left            =   3000
            TabIndex        =   8
            Top             =   45
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   529
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   15597569
            CurrentDate     =   37455
         End
         Begin VB.Label Lblinicio 
            Alignment       =   2  'Center
            Caption         =   "Início:"
            Height          =   255
            Left            =   210
            TabIndex        =   10
            Top             =   75
            Width           =   735
         End
         Begin VB.Label Lblfim 
            Alignment       =   2  'Center
            Caption         =   "Fim:"
            Height          =   255
            Left            =   2610
            TabIndex        =   9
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
         TabIndex        =   11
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
         TabIndex        =   5
         Top             =   105
         Width           =   1365
      End
   End
   Begin Threed.SSPanel PanBotoes 
      Height          =   450
      Left            =   30
      TabIndex        =   1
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
         TabIndex        =   16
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
         TabIndex        =   15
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
         TabIndex        =   13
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
         TabIndex        =   12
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
         TabIndex        =   2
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
         TabIndex        =   0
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


Dim XFT_SQL As String           'Prepara Select
Dim VFV_VETSQL() As Variant      'Vetor para formação do GRID


Sub AjustaTela()
    'Ajustar a Tela à resolução do monitor
    'Formulario.Top = 1020
    Formulario.Top = 0
    Formulario.Height = Resolucaoy - 500
    'Formulario.Height = TelaExpBancaria.SysInfo1.WorkAreaHeight - 1380
    Formulario.Width = ResolucaoX - 60
    'Formulario.Width = TelaExpBancaria.SysInfo1.WorkAreaWidth - 60
    'Formulario.Left = 10
    Formulario.Left = 5
    Formulario.PanPeriodo.Top = 100 '45
    Formulario.PanPeriodo.Left = 75
    Formulario.TDBGrid1.Top = Formulario.PanPeriodo.Top + Formulario.PanPeriodo.Height + 100 '45
    Formulario.TDBGrid1.Left = 75
    Formulario.TDBGrid1.Width = Formulario.Width - 150
    'Formulario.TDBGrid1.Height = Formulario.Height - Formulario.TDBGrid1.Top - Formulario.PanBotoes.Height - 500
    Formulario.TDBGrid1.Height = Formulario.Height - Formulario.TDBGrid1.Top - Formulario.PanBotoes.Height - 50
    Formulario.PanBotoes.Top = Formulario.TDBGrid1.Top + Formulario.TDBGrid1.Height + 50
    Formulario.PanBotoes.Left = 75 + (Formulario.TDBGrid1.Width - Formulario.PanBotoes.Width) / 2
    Formulario.PanPeriodo.Width = Formulario.Width - 150
End Sub

Function funTrataCEP(XLT_CEP As String, XLI_OPCAO As Integer) As String
    Dim XLI_X As Integer
    Dim XLT_CARACTER As String
    Dim XLT_NUMERO As String
    
    XLT_NUMERO = ""
    For XLI_X = 1 To Len(XLT_CEP)
        XLT_CARACTER = Mid(XLT_CEP, XLI_X, 1)
        If IsNumeric(XLT_CARACTER) Then
            XLT_NUMERO = XLT_NUMERO & XLT_CARACTER
        End If
    Next
    XLT_NUMERO = XLT_NUMERO & "        "
    If XLI_OPCAO = 2 Then
        funTrataCEP = Left(XLT_NUMERO, 5)
    ElseIf XLI_OPCAO = 3 Then
        funTrataCEP = Right(XLT_NUMERO, 3)
    Else
        funTrataCEP = XLT_NUMERO
    End If
End Function

Private Sub subPreparaCombos()
    Dim Item As New TrueDBGrid70.ValueItem
    
    TDBGrid1.Splits(0).Columns("Nº Bloqueto / OCT / IPTE").Locked = True
    TDBGrid1.Splits(0).Columns("CVT / Cedente").Locked = True
    TDBGrid1.Splits(0).Columns("Nosso Número").Locked = True
    TDBGrid1.Splits(0).Columns("Valor INSS").Locked = True
    TDBGrid1.Columns(7).ValueItems.Clear
    TDBGrid1.Columns(8).ValueItems.Clear
    If Left(TDBGrid1.Columns(6).Text, 1) = "1" Then  '1 - CRÉDITO EM CONTA CORRENTE DO UNIBANCO
        'OPERAÇÃO
        With TDBGrid1.Columns(7).ValueItems
            Item.Value = "5 - Credito em Conta"
            Item.DisplayValue = "5 - Credito em Conta"
            .Add Item
            Item.Value = "7 - TIR (Transferênica Imediata de Recusos)"
            Item.DisplayValue = "7 - TIR (Transferênica Imediata de Recusos)"
            .Add Item
            .Translate = True
        End With
    
        'SERVIÇO
        With TDBGrid1.Columns(8).ValueItems
            Item.Value = "1 - Salários"
            Item.DisplayValue = "1 - Salários"
            .Add Item
            Item.Value = "2 - Fornecedores"
            Item.DisplayValue = "2 - Fornecedores"
            .Add Item
            Item.Value = "3 - Terceiros"
            Item.DisplayValue = "3 - Terceiros"
            .Add Item
            Item.Value = "4 - Serviços"
            Item.DisplayValue = "4 - Serviços"
            .Add Item
            .Translate = True
        End With
    ElseIf Left(TDBGrid1.Columns(6).Text, 1) = "2" Then   '2 - DOC (CRÉDITO EM CONTA CORRENTE DE OUTROS BANCOS)
        'OPERAÇÃO
        With TDBGrid1.Columns(7).ValueItems
            Item.Value = "5 - DOC"
            Item.DisplayValue = "5 - DOC"
            .Add Item
            Item.Value = "7 - TED (Transferência Eletrônica Disponível)"
            Item.DisplayValue = "7 - TED (Transferência Eletrônica Disponível)"
            .Add Item
            .Translate = True
        End With
    
        'SERVIÇO
        With TDBGrid1.Columns(8).ValueItems
            Item.Value = "1 - Salários"
            Item.DisplayValue = "1 - Salários"
            .Add Item
            Item.Value = "2 - Fornecedores"
            Item.DisplayValue = "2 - Fornecedores"
            .Add Item
            Item.Value = "3 - Terceiros"
            Item.DisplayValue = "3 - Terceiros"
            .Add Item
            Item.Value = "4 - Serviços"
            Item.DisplayValue = "4 - Serviços"
            .Add Item
            .Translate = True
        End With
    ElseIf Left(TDBGrid1.Columns(6).Text, 1) = "3" Then   '3 - OCT (ORDEM DE CRÉDITO POR TELEPROCESSAMENTO) / COBRANÇA ESPECIAL
        TDBGrid1.Splits(0).Columns("Nº Bloqueto / OCT / IPTE").Locked = False
        TDBGrid1.Splits(0).Columns("CVT / Cedente").Locked = False
        TDBGrid1.Splits(0).Columns("Nosso Número").Locked = False
        'OPERAÇÃO
        With TDBGrid1.Columns(7).ValueItems
            Item.Value = "5 - Crédito"
            Item.DisplayValue = "5 - Crédito"
            .Add Item
            .Translate = True
        End With
    
        'SERVIÇO
        With TDBGrid1.Columns(8).ValueItems
            Item.Value = "0"
            Item.DisplayValue = "0"
            .Add Item
            .Translate = True
        End With
    ElseIf Left(TDBGrid1.Columns(6).Text, 1) = "4" Then   '4 - TÍTULOS REGISTRADOS NO UNIBANCO (UNICOBRANÇA)
        TDBGrid1.Splits(0).Columns("Nosso Número").Locked = False
        'OPERAÇÃO
        With TDBGrid1.Columns(7).ValueItems
            Item.Value = "0"
            Item.DisplayValue = "0"
            .Add Item
            .Translate = True
        End With
    
        'SERVIÇO
        With TDBGrid1.Columns(8).ValueItems
            Item.Value = "0"
            Item.DisplayValue = "0"
            .Add Item
            .Translate = True
        End With
    ElseIf Left(TDBGrid1.Columns(6).Text, 1) = "5" Then   '5 - TÍTULOS DE OUTROS BANCOS
        TDBGrid1.Splits(0).Columns("Nº Bloqueto / OCT / IPTE").Locked = False
        TDBGrid1.Splits(0).Columns("CVT / Cedente").Locked = False
        TDBGrid1.Splits(0).Columns("Nosso Número").Locked = False
        'OPERAÇÃO
        With TDBGrid1.Columns(7).ValueItems
            Item.Value = "5 - Crédito"
            Item.DisplayValue = "5 - Crédito"
            .Add Item
            .Translate = True
        End With
    
        'SERVIÇO
        With TDBGrid1.Columns(8).ValueItems
            Item.Value = "9"
            Item.DisplayValue = "9"
            .Add Item
            .Translate = True
        End With
    ElseIf Left(TDBGrid1.Columns(6).Text, 1) = "6" Or _
           Left(TDBGrid1.Columns(6).Text, 1) = "7" Or _
           Left(TDBGrid1.Columns(6).Text, 1) = "8" Then
           '6 - DARF SIMPLES
           '7 - DARF
           '8 - GPS
        If Left(TDBGrid1.Columns(6).Text, 1) = "8" Then
            TDBGrid1.Splits(0).Columns("Valor INSS").Locked = False
        End If
        'OPERAÇÃO
        With TDBGrid1.Columns(7).ValueItems
            Item.Value = "5 - Crédito"
            Item.DisplayValue = "5 - Crédito"
            .Add Item
            .Translate = True
        End With
    
        'SERVIÇO
        With TDBGrid1.Columns(8).ValueItems
            Item.Value = "6 - Tributos"
            Item.DisplayValue = "6 - Tributos"
            .Add Item
            .Translate = True
        End With
    End If
End Sub

Sub subTelaValoresGlobais(GuardaOUPegaValores As String)
    Dim Count As Integer, Count2 As Integer
    If GuardaOUPegaValores = "G" Then 'Guardando variáveis de definição da tela
        FRM_ContFil = ContFil
        FRM_Ordem = Ordem
        FRM_Campos_Obrig = Campos_Obrig
        'FRM_TipoVar = TipoVar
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
        'TipoVar = FRM_TipoVar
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
    CmdPesquisar.Enabled = True
End Sub

Private Sub CmdMarcar_Click()
    'Pré-selecionar os registros
    TDBGrid1.MoveFirst
'    If Not TDBGrid1.EOF And Not TDBGrid1.BOF Then
'        While Not TDBGrid1.EOF
'            TDBGrid1.Columns("Exp.").Value = "-1"
'            TDBGrid1.Refresh
'            TDBGrid1.MoveNext
'        Wend
'    End If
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
'    If Not TDBGrid1.EOF And Not TDBGrid1.BOF Then
'        While Not TDBGrid1.EOF
'            TDBGrid1.Columns("Exp.").Value = "0"
'            'TDBGrid1.Refresh
'            TDBGrid1.MoveNext
'        Wend
'    End If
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
    Dim XLI_QTDREGLOTE As Integer   'Qtd. de registros do Lote
    Dim XLI_NUMREG As Integer       'Nº do registro
    Dim XLI_LOTE As Integer         'Nº do lote
    Dim XLT_FORMAPAGTO As String    'Forma de Pagto. P/ garantir que os lotes serão por Forma de pagto
    Dim XLT_CEP As String           'Cep sem máscara
    Dim XLT_CEP1 As String           'Cep sem máscara 5 digitos
    Dim XLT_CEP2 As String           'Cep sem máscara 3 digitos
    Dim XLL_TOTALLOTE As Double     'Valor total dos registros por lote
    Dim XLF_VALOR As Double         'Valor do registro
    Dim XLT_TIPOFORN As String      'Tipo do Fornecedor (Jurídica/Física)
    Dim XLT_CONTCPFCGC As String
    Dim XLT_AGENCONTA As String
    Dim XLB_SELECIONADO As Boolean  'Indica se foi ou não selecionado algum registro
    Dim XLO_DADOSFORN As Object 'Recordset com os dados do forncedore
    Dim XLT_ENDERECO As String  'Endereco do Fornecedor
    Dim XLT_BAIRRO As String    'Bairro do Fornecedor
    Dim XLT_CIDADE As String    'Cidade do Fornecedor
    Dim XLT_ESTADO As String    'Estado do Fornecedor
    Dim XLT_PORTA As String    'Nº da porta - end. fornecedor
    Dim XLT_BANCOCLIENTE As String  'nUMERO DO BANCO DO CLIENTE
    Dim XLT_AGENCIACLIENTE As String    ' NUMERO DA AGENCIA DO CLIENTE
    Dim XLT_NOMEAGENCIACLIENTE As String    ' NOME DA AGENCIA DO CLIENTE
    Dim XLT_CONTACLIENTE    As String   'NUMERO DA CONTA DO CLIENTE
    Dim XLT_DVCONTACLIENTE    As String   'Digito verificador da Conta do cliente
    Dim XLT_DVAGENCIACLIENTE    As String   'Digito verificador da Agencia do cliente
    Dim XLT_PRACACOMPENSACAO As String
    Dim XLT_CHECKHORIZONTAL  As String   'CONSISTENCIA DO BANCO
    Dim XLF_VALORINSS As Double         'Valor do INSS (GPS)
    Dim XLF_VALOROUTROS As Double         'Valor do OUTROS (GPS)
    
    
    'PERGUNTAR AO BANCO
    XLT_PRACACOMPENSACAO = "000"
    
    XLB_SELECIONADO = False
    TDBGrid1.MoveFirst
    While Not TDBGrid1.EOF
        'os valores para o check no grid sao 0(desmarcado) e -1 (marcado)
        If TDBGrid1.Columns("Exp.").Value <> "0" Then
            XLB_SELECIONADO = True
        End If
        If TDBGrid1.Columns("Exp.").Value <> "0" _
            And (Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 1) = "1" Or _
                 Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 1) = "2" Or _
                 Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 1) = "3" Or _
                 Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 1) = "5") _
            Then
            'Verificar se os dados bancários dos fornecedores estão completos
            'CodBancoForn/CodAgBancoForn/CodCCBancoForn/CodDacBancoForn
            SubQOpenRecordset XLO_DADOSFORN, "SELECT * FROM FornClientes " & _
                "WHERE focl_cd_forncli = " & TDBGrid1.Columns("CodForn").Value & "", Estatico
            If Mid(TDBGrid1.Columns("Aviso").Value, 1, 1) <> "0 - Sem Aviso" Then
                XLT_ENDERECO = FunNulo(XLO_DADOSFORN!focl_tx_Endereco)
                'XLT_BAIRRO = FunNulo(XLO_DADOSFORN!focl_tx_Bairro)
                XLT_CIDADE = FunNulo(XLO_DADOSFORN!focl_tx_Cidade)
                XLT_CEP = funTrataCEP(FunNulo(XLO_DADOSFORN!focl_tx_Cep), 1)
                XLT_ESTADO = FunNulo(XLO_DADOSFORN!focl_tx_Estado)
                XLT_PORTA = FunNulo(XLO_DADOSFORN!focl_nr_Porta)
                If XLT_ENDERECO = "" Or XLT_CIDADE = "" _
                    Or XLT_ESTADO = "" Or XLT_CEP = "" Then
                    MsgBox "Dados de endereço incompletos para o fornecedor: " + TDBGrid1.Columns("Fornecedor").Value, vbInformation + vbOKOnly, "ATENÇÃO"
                    Exit Sub
                End If
            Else
                MsgBox "Fornecedor não cadastrado: " + TDBGrid1.Columns("Fornecedor").Value, vbInformation + vbOKOnly, "ATENÇÃO"
                Exit Sub
            End If
            XLO_DADOSFORN.Close
            If TDBGrid1.Columns("CodBancoForn").Value = "" _
                Or TDBGrid1.Columns("CodAgBancoForn").Value = "" _
                Or TDBGrid1.Columns("NomeAgBancoForn").Value = "" _
                Or TDBGrid1.Columns("CodDacBancoForn").Value = "" _
                Or TDBGrid1.Columns("CodCCBancoForn").Value = "" Then
                MsgBox "Dados Bancários incompletos para o fornecedor: " + TDBGrid1.Columns("Fornecedor").Value & " ou não foi informado na duplicata.", vbInformation + vbOKOnly, "ATENÇÃO"
                Exit Sub
            End If
        End If
        If TDBGrid1.Columns("Exp.").Value <> "0" _
            And Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 1) = "3" Then
            If TDBGrid1.Columns("Nº Bloqueto / OCT / IPTE").Value = "" Or _
               TDBGrid1.Columns("CVT / Cedente").Value = "" Or _
               TDBGrid1.Columns("Nosso Número").Value = "" Then
                MsgBox "Nº Bloqueto, CVT ou Nosso Número não definido para Processo de Pagamento: " + TDBGrid1.Columns("Proc. Pagto.").Value, vbInformation + vbOKOnly, "ATENÇÃO"
                Exit Sub
            End If
        End If
        If TDBGrid1.Columns("Exp.").Value <> "0" _
            And Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 1) = "5" Then
            If TDBGrid1.Columns("Nº Bloqueto / OCT / IPTE").Value = "" Or _
               TDBGrid1.Columns("CVT / Cedente").Value = "" Or _
               TDBGrid1.Columns("Nosso Número").Value = "" Then
                MsgBox "Nº Bloqueto, CVT ou Nosso Número não definido para Processo de Pagamento: " + TDBGrid1.Columns("Proc. Pagto.").Value, vbInformation + vbOKOnly, "ATENÇÃO"
                Exit Sub
            End If
            If CVDate(Format(TDBGrid1.Columns("Venc."), "ddMMyy")) < CVDate(Format(Now, "ddMMyy")) Then
                MsgBox "O Titulo está vencido para o Processo de Pagamento: " + TDBGrid1.Columns("Proc. Pagto.").Value, vbInformation + vbOKOnly, "ATENÇÃO"
                Exit Sub
            End If
        End If
        If TDBGrid1.Columns("Exp.").Value <> "0" _
            And Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 1) = "7" Then
            If TDBGrid1.Columns("Nosso Número").Value = "" Then
                MsgBox "Nosso Número não definido para Processo de Pagamento: " + TDBGrid1.Columns("Proc. Pagto.").Value, vbInformation + vbOKOnly, "ATENÇÃO"
                Exit Sub
            End If
        End If
        TDBGrid1.MoveNext
    Wend
    
    If Not XLB_SELECIONADO Then
        MsgBox "Não existem pagamentos selecionados.", vbCritical, "ATENÇÃO"
        Exit Sub
    End If
    
  
    XGT_ARQUIVO = ""
    FrmSelecionarPasta.Show 1
    
    If XGT_ARQUIVO = "" Then
      Exit Sub
    End If
    Conexao.BeginTrans
    Open XGT_LOCALARQ + XGT_ARQUIVO + ".txt" For Output As #1
    
    '**********HEADER DE ARQUIVO**********
    XLT_CGC = Mid(XGT_CGC, 1, 2) + Mid(XGT_CGC, 4, 3) + Mid(XGT_CGC, 8, 3) + Mid(XGT_CGC, 12, 4) + Mid(XGT_CGC, 17, 2)
    XLT_TEXTO = "0" & _
                "1" & _
                "REMESSA" & _
                "08" & _
                "CONTAS A PAGAR" & _
                Format(DatContaCorrente.Recordset.Fields!coco_cd_Agencia, "0000") & _
                Format(DatContaCorrente.Recordset.Fields!coco_tx_Conta, "000000") & _
                Format(Right(FunNuloVal(DatContaCorrente.Recordset.Fields!coco_nr_Dac), 1), "0") & _
                Mid(PEmpresa, 1, 30) & Space(30 - Len(Mid(PEmpresa, 1, 30))) & _
                "409" & _
                "UNIBANCO" & Space(7) & _
                Format(Now, "ddMMyy") & _
                Space(224) & _
                "000001"
    Print #1, XLT_TEXTO
    
    XLI_QTDREGARQ = 1
    XLI_NUMREG = 0
    TDBGrid1.MoveFirst

'------------
    While Not TDBGrid1.EOF
        If TDBGrid1.Columns("Exp.").Value <> "0" Then
            
            TDBGrid1.Columns("Marca").Value = "-1"
            
            XLI_QTDREGARQ = XLI_QTDREGARQ + 1
            XLI_NUMREG = XLI_NUMREG + 1
            XLF_VALOR = (CDbl(TDBGrid1.Columns("Valor").Value) + CDbl(TDBGrid1.Columns("DA").Value))
            XLL_TOTALLOTE = XLL_TOTALLOTE + CLng(Format((XLF_VALOR * 100), "0000000000000"))
            
            'Verificar aqui e checar obrigatoriedade no inicio da rotina
            If TDBGrid1.Columns("CodForn").Value > 0 Then
                SubQOpenRecordset XLO_DADOSFORN, "SELECT * FROM FornClientes " & _
                    "WHERE focl_cd_forncli = " & TDBGrid1.Columns("CodForn").Value & "", Estatico
                If Not XLO_DADOSFORN.EOF Then
                    XLT_ENDERECO = FunNulo(XLO_DADOSFORN!focl_tx_Endereco)
                    'XLT_BAIRRO = FunNulo(XLO_DADOSFORN!focl_tx_Bairro)
                    XLT_CIDADE = Left((Trim(FunNulo(XLO_DADOSFORN!focl_tx_Cidade)) & Space(15)), 15)
                    XLT_CEP = funTrataCEP(FunNulo(XLO_DADOSFORN!focl_tx_Cep), 1)
                    XLT_CEP1 = funTrataCEP(FunNulo(XLO_DADOSFORN!focl_tx_Cep), 2)
                    XLT_CEP2 = funTrataCEP(FunNulo(XLO_DADOSFORN!focl_tx_Cep), 3)
                    XLT_ESTADO = Left(Trim(FunNulo(XLO_DADOSFORN!focl_tx_Estado)) & "  ", 2)
                    XLT_PORTA = FunNulo(XLO_DADOSFORN!focl_nr_Porta)
                    XLT_ENDERECO = Left((Trim(XLT_ENDERECO) & Trim(CStr(XLT_PORTA)) & Space(30)), 30)
                End If
                XLO_DADOSFORN.Close
            End If
            XLT_BANCOCLIENTE = Trim(TDBGrid1.Columns("CodBancoForn").Value)
            XLT_AGENCIACLIENTE = Trim(TDBGrid1.Columns("CodAgBancoForn").Value)
            XLT_DVAGENCIACLIENTE = Left(Trim(TDBGrid1.Columns("CodDagBancoForn").Value), 1)
            XLT_CONTACLIENTE = Trim(TDBGrid1.Columns("CodCCBancoForn").Value)
            XLT_DVCONTACLIENTE = Trim(TDBGrid1.Columns("CodDacBancoForn").Value)
            XLT_NOMEAGENCIACLIENTE = Left(Trim(TDBGrid1.Columns("NomeAgBancoForn").Value) & Space(20), 20)
            'Caso a conta do favorecido possua 02 dígitos verificadores,
            'o primeiro dígito deverá ficar na última  posição do campo
            '"Conta do Favorecido" e o segundo dígito deverá ficar no campo
            '"DV do Favorecido".
            If Len(XLT_DVCONTACLIENTE) > 1 Then
                XLT_CONTACLIENTE = XLT_CONTACLIENTE & Left(XLT_DVCONTACLIENTE, 1)
                XLT_DVCONTACLIENTE = Right(XLT_DVCONTACLIENTE, 1)
            End If
            
'            If Mid(TDBGrid1.Columns("Forma Pagto.").Value, 1, 2) < 30 Then
            If TDBGrid1.Columns("TipoForn").Value = "J" _
                Or TDBGrid1.Columns("TipoForn").Value = "3" _
                Or TDBGrid1.Columns("TipoForn").Value = "4" Then

                XLT_TIPOFORN = "1"
                XLT_CONTCPFCGC = "02"
            Else
                XLT_TIPOFORN = "2"
                XLT_CONTCPFCGC = "01"
            End If
                
            XLT_CGC = Format(Trim(funTrataCEP(TDBGrid1.Columns("CGC_CPF").Value, 1)), "00000000000000")
                
            'CALCULO DO CHECK HORIZONTAL
            XLT_CHECKHORIZONTAL = Format(XLT_BANCOCLIENTE, "0000") & _
                        Format(XLT_AGENCIACLIENTE, "0000") & _
                        Format(XLT_CONTACLIENTE, "0000000000")
            XLT_CHECKHORIZONTAL = Format(CDbl(XLT_CHECKHORIZONTAL) + _
                                        (CDbl(Format((XLF_VALOR * 100), "0000000000000")) * _
                                         CDbl(Left(TDBGrid1.Columns("Tipo Operação").Value, 1))), "0000000000000000000000000")
            
            XLT_CHECKHORIZONTAL = Right(XLT_CHECKHORIZONTAL, 18)
            
            If TDBGrid1.Columns("Forma Pagto.").Value = "1 - CRÉDITO EM CONTA CORRENTE NO UNIBANCO" Then
                '******DETALHE PARA CRÉDITO EM CONTA CORRENTE NO UNIBANCO*******
                XLT_TEXTO = "2" & _
                            Format(DatContaCorrente.Recordset.Fields!coco_cd_Agencia, "0000") & _
                            Format(DatContaCorrente.Recordset.Fields!coco_tx_Conta, "000000") & _
                            Format(Right(FunNuloVal(DatContaCorrente.Recordset.Fields!coco_nr_Dac), 1), "0") & _
                            Space(20) & _
                            Format(XLT_BANCOCLIENTE, "0000") & _
                            Format(XLT_AGENCIACLIENTE, "0000") & _
                            Format(XLT_CONTACLIENTE, "0000000000") & _
                            "4" & _
                            Left(TDBGrid1.Columns("Aviso").Value, 1) & _
                            Left(TDBGrid1.Columns("Tipo Operação").Value, 1) & _
                            Left(TDBGrid1.Columns("Tipo Serviço").Value, 1) & _
                            Format((XLF_VALOR * 100), "0000000000000") & _
                            Format(CSng(TDBGrid1.Columns("Código").Value), "000000000000000") & _
                            Format(Now, "ddMMyy") & _
                            Format(TDBGrid1.Columns("Venc."), "ddMMyy") & _
                            Left((TDBGrid1.Columns("Fornecedor").Value & Space(30)), 30) & _
                            Space(95)
                XLT_TEXTO = XLT_TEXTO & _
                            Space(15) & _
                            "14" & _
                            Space(11) & _
                            Space(11) & _
                            "01" & _
                            "0" & _
                            " " & _
                            XLT_CHECKHORIZONTAL & _
                            XLT_CONTCPFCGC & _
                            XLT_CGC & _
                            Space(10) & _
                            "00000" & _
                            Space(2) & _
                            XLT_DVCONTACLIENTE & _
                            Format(XLI_QTDREGARQ, "000000")
                Print #1, XLT_TEXTO
                '**********************************************
            ElseIf TDBGrid1.Columns("Forma Pagto.").Value = "2 - DOC (CRÉDITO EM CONTA CORRENTE DE OUTROS BANCOS)" Then
                '******DETALHE PARA DOC (CREDITO DE CONTA CORRENTE EM OUTROS BANCOS)*******
                XLT_TEXTO = "2" & _
                            Format(DatContaCorrente.Recordset.Fields!coco_cd_Agencia, "0000") & _
                            Format(DatContaCorrente.Recordset.Fields!coco_tx_Conta, "000000") & _
                            Format(Right(FunNuloVal(DatContaCorrente.Recordset.Fields!coco_nr_Dac), 1), "0") & _
                            Space(17) & _
                            XLT_CEP2 & _
                            Format(XLT_BANCOCLIENTE, "0000") & _
                            Format(XLT_AGENCIACLIENTE, "0000") & _
                            Format(XLT_CONTACLIENTE, "0000000000") & _
                            "4" & _
                            Left(TDBGrid1.Columns("Aviso").Value, 1) & _
                            Left(TDBGrid1.Columns("Tipo Operação").Value, 1) & _
                            Left(TDBGrid1.Columns("Tipo Serviço").Value, 1) & _
                            Format((XLF_VALOR * 100), "0000000000000") & _
                            Format(CSng(TDBGrid1.Columns("Código").Value), "000000000000000") & _
                            Format(Now, "ddMMyy") & _
                            Format(TDBGrid1.Columns("Venc."), "ddMMyy") & _
                            Left((TDBGrid1.Columns("Fornecedor").Value & Space(30)), 30) & _
                            XLT_ENDERECO & _
                            XLT_CIDADE & _
                            XLT_ESTADO & _
                            XLT_CEP1 & _
                            Space(20) & _
                            XLT_NOMEAGENCIACLIENTE
                            
                XLT_TEXTO = XLT_TEXTO & _
                            XLT_PRACACOMPENSACAO & _
                            Space(15) & _
                            "14" & _
                            Space(11) & _
                            Space(11) & _
                            "01" & _
                            "0" & _
                            " " & _
                            XLT_CHECKHORIZONTAL & _
                            XLT_CONTCPFCGC & _
                            XLT_CGC & _
                            Space(10) & _
                            XLT_CEP1 & _
                            Space(1) & _
                            XLT_DVAGENCIACLIENTE & _
                            XLT_DVCONTACLIENTE & _
                            Format(XLI_QTDREGARQ, "000000")
                Print #1, XLT_TEXTO
                '**********************************************
            ElseIf TDBGrid1.Columns("Forma Pagto.").Value = "3 - OCT (ORDEM DE CRÉDITO POR TELEPROCESSAMENTO) / COBRANÇA ESPECIAL" Then
                '******DETALHE PARA OCT (ORDEM DE CRÉDITO POR TELEPROCESSAMENTO) / COBRANÇA ESPECIAL*******
                XLT_TEXTO = "2" & _
                            Format(DatContaCorrente.Recordset.Fields!coco_cd_Agencia, "0000") & _
                            Format(DatContaCorrente.Recordset.Fields!coco_tx_Conta, "000000") & _
                            Format(Right(FunNuloVal(DatContaCorrente.Recordset.Fields!coco_nr_Dac), 1), "0") & _
                            Space(20) & _
                            Format(XLT_BANCOCLIENTE, "0000") & _
                            Format(XLT_AGENCIACLIENTE, "0000") & _
                            Format(XLT_CONTACLIENTE, "0000000000") & _
                            "4" & _
                            Left(TDBGrid1.Columns("Aviso").Value, 1) & _
                            Left(TDBGrid1.Columns("Tipo Operação").Value, 1) & _
                            Left(TDBGrid1.Columns("Tipo Serviço").Value, 1) & _
                            Format((XLF_VALOR * 100), "0000000000000") & _
                            Format(CSng(TDBGrid1.Columns("Código").Value), "000000000000000") & _
                            Format(Now, "ddMMyy") & _
                            Format(TDBGrid1.Columns("Venc."), "ddMMyy") & _
                            Left((TDBGrid1.Columns("Fornecedor").Value & Space(30)), 30) & _
                            Space(95)
                            
                XLT_TEXTO = XLT_TEXTO & _
                            Left(Format(TDBGrid1.Columns("Nº Bloqueto / OCT / IPTE").Value, "000000000000000"), 15) & _
                            "14" & _
                            Format(TDBGrid1.Columns("CVT / Cedente").Value, "00000") & _
                            Format(TDBGrid1.Columns("Venc."), "ddMMyy") & _
                            Space(11) & _
                            "01" & _
                            Space(2) & _
                            XLT_CHECKHORIZONTAL & _
                            Left((TDBGrid1.Columns("Nosso Número").Value & Space(20)), 20) & _
                            Space(13) & _
                            XLT_DVCONTACLIENTE & _
                            Format(XLI_QTDREGARQ, "000000")
                Print #1, XLT_TEXTO
                '**********************************************
            ElseIf TDBGrid1.Columns("Forma Pagto.").Value = "4 - TÍTULOS REGISTRADOS NO UNIBANCO (UNICOBRANÇA)" Then
                '******DETALHE PARA TÍTULOS REGISTRADOS NO UNIBANCO (UNICOBRANÇA)*******
                XLT_TEXTO = "1" & _
                            Format(DatContaCorrente.Recordset.Fields!coco_cd_Agencia, "0000") & _
                            Format(DatContaCorrente.Recordset.Fields!coco_tx_Conta, "000000") & _
                            Format(Right(FunNuloVal(DatContaCorrente.Recordset.Fields!coco_nr_Dac), 1), "0") & _
                            Format(DatContaCorrente.Recordset.Fields!coco_cd_Agencia, "0000") & _
                            Format(DatContaCorrente.Recordset.Fields!coco_tx_Conta, "000000") & _
                            Format(Right(FunNuloVal(DatContaCorrente.Recordset.Fields!coco_nr_Dac), 1), "0") & _
                            Format(DatContaCorrente.Recordset.Fields!coco_cd_Agencia, "0000") & _
                            Format(DatContaCorrente.Recordset.Fields!coco_tx_Conta, "000000") & _
                            Format(Right(FunNuloVal(DatContaCorrente.Recordset.Fields!coco_nr_Dac), 1), "0") & _
                            "01" & _
                            Space(7) & _
                            Left(Trim(TDBGrid1.Columns("Código").Text) & Space(25), 25) & _
                            "14" & _
                            "01" & _
                            Left((TDBGrid1.Columns("Nosso Número").Value & Space(11)), 11) & _
                            Format(TDBGrid1.Columns("Venc."), "ddMMyy") & _
                            Format((XLF_VALOR * 100), "0000000000000") & _
                            "0000000000000" & _
                            "0000000000000" & _
                            "0000000000000" & _
                            "0000000000000" & _
                            "0000000000000" & _
                            Space(147) & _
                            Format(XLI_QTDREGARQ, "000000")
                Print #1, XLT_TEXTO
                '**********************************************
            ElseIf TDBGrid1.Columns("Forma Pagto.").Value = "5 - TÍTULOS DE OUTROS BANCOS" Then
                '******DETALHE PARA TÍTULOS DE OUTROS BANCOS*******
                XLT_TEXTO = "2" & _
                            Format(DatContaCorrente.Recordset.Fields!coco_cd_Agencia, "0000") & _
                            Format(DatContaCorrente.Recordset.Fields!coco_tx_Conta, "000000") & _
                            Format(Right(FunNuloVal(DatContaCorrente.Recordset.Fields!coco_nr_Dac), 1), "0") & _
                            Space(20) & _
                            Format(XLT_BANCOCLIENTE, "0000") & _
                            Space(14) & _
                            "4" & _
                            Left(TDBGrid1.Columns("Aviso").Value, 1) & _
                            Left(TDBGrid1.Columns("Tipo Operação").Value, 1) & _
                            Left(TDBGrid1.Columns("Tipo Serviço").Value, 1) & _
                            Format((XLF_VALOR * 100), "0000000000000") & _
                            Format(CSng(TDBGrid1.Columns("Código").Value), "000000000000000") & _
                            Format(Now, "ddMMyy") & _
                            Format(TDBGrid1.Columns("Venc."), "ddMMyy") & _
                            Left((TDBGrid1.Columns("Fornecedor").Value & Space(30)), 30) & _
                            Left(TDBGrid1.Columns("Nº Bloqueto / OCT / IPTE").Value & Space(47), 47) & _
                            Space(5) & _
                            Space(20)
                            
                XLT_TEXTO = XLT_TEXTO & _
                            Left((TDBGrid1.Columns("Nosso Número").Value & Space(20)), 20) & _
                            "000" & _
                            Left((TDBGrid1.Columns("CVT / Cedente").Value & Space(15)), 15) & _
                            "14" & _
                            Space(5) & _
                            Format(TDBGrid1.Columns("Venc."), "ddMMyy") & _
                            Space(11) & _
                            "01" & _
                            Space(2) & _
                            XLT_CHECKHORIZONTAL & _
                            Format(XLT_AGENCIACLIENTE, "0000") & Left((TDBGrid1.Columns("CVT / Cedente").Value & Space(15)), 15) & " " & _
                            Space(14) & _
                            Format(XLI_QTDREGARQ, "000000")
                Print #1, XLT_TEXTO
                '**********************************************
            ElseIf TDBGrid1.Columns("Forma Pagto.").Value = "6 - DARF SIMPLES" Then
'                'CALCULO DO CHECK HORIZONTAL
'                XLT_CHECKHORIZONTAL = Format((XLF_VALOR * 100), "0000000000000") & "10000"
'                XLT_CHECKHORIZONTAL = Format(CDbl(XLT_CHECKHORIZONTAL) + _
'                                            (CDbl(Format((XLF_VALOR * 100), "0000000000000")) * _
'                                             CDbl(Left(TDBGrid1.Columns("Tipo Operação").Value, 1))), "0000000000000000000000000")
'
'                XLT_CHECKHORIZONTAL = Right(XLT_CHECKHORIZONTAL, 18)
'                '******DETALHE PARA DARF SIMPLES*******
'                'Está pendente a definição do percentual da Receita e o Valor da Receita
'                'Está considerando o valor da receita igual ao valor do pagamento e o
'                'percentual = 100%
'                XLT_TEXTO = "2" & _
'                            Format(DatContaCorrente.Recordset.Fields!coco_cd_Agencia, "0000") & _
'                            Format(DatContaCorrente.Recordset.Fields!coco_tx_Conta, "000000") & _
'                            Format(Right(FunNuloVal(DatContaCorrente.Recordset.Fields!coco_nr_Dac), 1), "0") & _
'                            Space(20) & _
'                            Format((XLF_VALOR * 100), "0000000000000") & _
'                            "10000" & _
'                            "4" & _
'                            Left(TDBGrid1.Columns("Aviso").Value, 1) & _
'                            Left(TDBGrid1.Columns("Tipo Operação").Value, 1) & _
'                            Left(TDBGrid1.Columns("Tipo Serviço").Value, 1) & _
'                            Format((XLF_VALOR * 100), "0000000000000") & _
'                            "1" & _
'                            XLT_CGC & _
'                            Format(Now, "ddMMyy") & _
'                            Format(TDBGrid1.Columns("Venc."), "ddMMyy") & _
'                            Left((TDBGrid1.Columns("Fornecedor").Value & Space(30)), 30) & _
'                            "6106" & _
'                            Format(TDBGrid1.Columns("Venc."), "ddMMyyyy") & _
'                            Format((XLF_VALOR * 100), "0000000000000") & _
'                            "0000000000000" & _
'                            "0000000000000" & _
'                            Space(44) & _
'                            Format(CSng(TDBGrid1.Columns("Código").Value), "000000000000000")
'
'                XLT_TEXTO = XLT_TEXTO & _
'                            "14" & _
'                            "1" & _
'                            Space(10) & _
'                            Left((TDBGrid1.Columns("Nosso Número").Value & Space(11)), 11) & _
'                            "01" & _
'                            Space(2) & _
'                            XLT_CHECKHORIZONTAL & _
'                            Space(34) & _
'                            Format(XLI_QTDREGARQ, "000000")
'                Print #1, XLT_TEXTO
'                '**********************************************
'            ElseIf TDBGrid1.Columns("Forma Pagto.").Value = "7 - DARF" Then
'                'CALCULO DO CHECK HORIZONTAL
'                XLT_CHECKHORIZONTAL = Left((TDBGrid1.Columns("Nosso Número").Value & Space(17)), 17) & "0"
'                XLT_CHECKHORIZONTAL = Format(CDbl(XLT_CHECKHORIZONTAL) + _
'                                            (CDbl(Format((XLF_VALOR * 100), "0000000000000")) * _
'                                             CDbl(Left(TDBGrid1.Columns("Tipo Operação").Value, 1))), "0000000000000000000000000")
'
'                XLT_CHECKHORIZONTAL = Right(XLT_CHECKHORIZONTAL, 18)
'                '******DETALHE PARA DARF*******
'                XLT_TEXTO = "2" & _
'                            Format(DatContaCorrente.Recordset.Fields!coco_cd_Agencia, "0000") & _
'                            Format(DatContaCorrente.Recordset.Fields!coco_tx_Conta, "000000") & _
'                            Format(Right(FunNuloVal(DatContaCorrente.Recordset.Fields!coco_nr_Dac), 1), "0") & _
'                            Space(20) & _
'                            Left((TDBGrid1.Columns("Nosso Número").Value & Space(17)), 17) & _
'                            Space(1) & _
'                            "4" & _
'                            Left(TDBGrid1.Columns("Aviso").Value, 1) & _
'                            Left(TDBGrid1.Columns("Tipo Operação").Value, 1) & _
'                            Left(TDBGrid1.Columns("Tipo Serviço").Value, 1) & _
'                            Format((XLF_VALOR * 100), "0000000000000") & _
'                            XLT_TIPOFORN & _
'                            XLT_CGC & _
'                            Format(Now, "ddMMyy") & _
'                            Format(TDBGrid1.Columns("Venc."), "ddMMyy") & _
'                            Left((TDBGrid1.Columns("Fornecedor").Value & Space(30)), 30) & _
'                            "0000" & _
'                            Format(TDBGrid1.Columns("Venc."), "ddMMyyyy") & _
'                            Format((XLF_VALOR * 100), "0000000000000") & _
'                            "0000000000000" & _
'                            "0000000000000" & _
'                            Space(44) & _
'                            Format(CSng(TDBGrid1.Columns("Código").Value), "000000000000000")
'
'                XLT_TEXTO = XLT_TEXTO & _
'                            "14" & _
'                            "1" & _
'                            Space(2) & _
'                            Format(TDBGrid1.Columns("Venc."), "yyyyMMdd") & _
'                            Space(11) & _
'                            "01" & _
'                            Space(2) & _
'                            XLT_CHECKHORIZONTAL & _
'                            Space(34) & _
'                            Format(XLI_QTDREGARQ, "000000")
'                Print #1, XLT_TEXTO
                '**********************************************
             ElseIf TDBGrid1.Columns("Forma Pagto.").Value = "8 - GPS" Then
                'CALCULO DO CHECK HORIZONTAL
                XLT_CHECKHORIZONTAL = "000000000000000000"
                XLT_CHECKHORIZONTAL = Format(CDbl(XLT_CHECKHORIZONTAL) + _
                                            (CDbl(Format((XLF_VALOR * 100), "0000000000000")) * _
                                             CDbl(Left(TDBGrid1.Columns("Tipo Operação").Value, 1))), "0000000000000000000000000")
                
                XLT_CHECKHORIZONTAL = Right(XLT_CHECKHORIZONTAL, 18)
                XLF_VALORINSS = CSng(TDBGrid1.Columns("Valor INSS").Value)
                XLF_VALOROUTROS = XLF_VALOR - XLF_VALORINSS
                '******DETALHE PARA 8 - GPS*******
                XLT_TEXTO = "2" & _
                            Format(DatContaCorrente.Recordset.Fields!coco_cd_Agencia, "0000") & _
                            Format(DatContaCorrente.Recordset.Fields!coco_tx_Conta, "000000") & _
                            Format(Right(FunNuloVal(DatContaCorrente.Recordset.Fields!coco_nr_Dac), 1), "0") & _
                            Space(38) & _
                            "4" & _
                            Left(TDBGrid1.Columns("Aviso").Value, 1) & _
                            Left(TDBGrid1.Columns("Tipo Operação").Value, 1) & _
                            Left(TDBGrid1.Columns("Tipo Serviço").Value, 1) & _
                            Format((XLF_VALOR * 100), "0000000000000") & _
                            "3" & _
                            XLT_CGC & _
                            Format(Now, "ddMMyy") & _
                            Format(TDBGrid1.Columns("Venc."), "ddMMyy") & _
                            "Previdência Social" & Space(12) & _
                            "2100" & _
                            Format((CVDate(TDBGrid1.Columns("Venc.")) - 30), "yyyyMM") & _
                            Format((XLF_VALORINSS * 100), "0000000000000") & _
                            Format((XLF_VALOROUTROS * 100), "0000000000000") & _
                            "0000000000000" & _
                            Space(46) & _
                            Format(CSng(TDBGrid1.Columns("Código").Value), "000000000000000")

                XLT_TEXTO = XLT_TEXTO & _
                            "14" & _
                            "2" & _
                            Space(10) & _
                            Space(11) & _
                            "01" & _
                            Space(2) & _
                            XLT_CHECKHORIZONTAL & _
                            Space(34) & _
                            Format(XLI_QTDREGARQ, "000000")
                Print #1, XLT_TEXTO
                '**********************************************
           End If
            
            '******DUPLICATA*******
'            XFT_SQL = "UPDATE Duplicatas " & _
'                            "SET dupl_tx_expBanco = 'S' " & _
'                        "WHERE dupl_cd_duplicata = " & TDBGrid1.Columns("Código").Value
'            Conexao.Execute XFT_SQL
            '**********************
            
            '******************REGISTRA LOG DA OPERAÇÃO**************************
            ReDim XGM_MATRIZLOG(3, 2) As Variant
            
            XGM_MATRIZLOG(0, 0) = "Duplicata"
            XGM_MATRIZLOG(1, 0) = "Valor"
            XGM_MATRIZLOG(2, 0) = "Conta"
                                
            XGM_MATRIZLOG(0, 1) = TDBGrid1.Columns("Parcela").Value
            XGM_MATRIZLOG(1, 1) = TDBGrid1.Columns("Valor").Value
            XGM_MATRIZLOG(2, 1) = CboCCorrente.Text
                                
            Call subRegistraLog("TelaExpBancaria", "1", funCriaDescricaoLog(XGM_MATRIZLOG, EXPORTACAO_FIN, PAGAMENTO_ELETRONICO_UNIBANCO))
            '*******************************************************************
            
            
        End If
        TDBGrid1.MoveNext
    Wend
                
    '******TRAILER DE ARQUIVO*******
    XLI_QTDREGARQ = XLI_QTDREGARQ + 1
    
    XLT_TEXTO = "9" & _
                Format(XLI_NUMREG, "000000") & _
                Format(XLL_TOTALLOTE, "0000000000000") & _
                Format(XLI_QTDREGARQ, "000000") & _
                Space(288) & _
                Format(XLI_QTDREGARQ, "000000")
    Print #1, XLT_TEXTO
    '**********************************************
    Close #1
           
    MsgBox "Exportação realizada com sucesso!", vbInformation + vbOKOnly, "ATENÇÃO"
    
    Conexao.CommitTrans
    subDesabilitaBotoes
    Exit Sub
End Sub


Private Sub CmdFiltro_Click()
    '*subDesabilitaBotoes
    
    Set Formulario = TelaExpBancaria
    subTelaValoresGlobais "P"
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    subTelaValoresGlobais "G"

    If Filtrou = True Then
        subCarregaVetor FRM_FiltroAtual, VFV_VETSQL, Vetor1, TDBGrid1
    End If
    
    subHabilitaBotoes
    
    '*If FunTabelaVazia(Adodc1) Then
'       CmdAlterar.Enabled = False
'       CmdExcluir.Enabled = False
'       CmdOrdem.Enabled = False
'       CmdImprimir.Enabled = False
'    End If
    
    TDBGrid1.SetFocus
End Sub

Private Sub CmdImprimir_Click()
    Call subImprimeListagemGRIDUnBound(2, TDBGrid1.PrintInfo, "Listagem de Contas a Pagar")
End Sub

Private Sub CmdPesquisar_Click()
    Dim XLT_CONDICAO As String  'Armazena condiçõe para o filtro

    If FunObrigatorioCBO(CboCCorrente, "Selecione uma Conta Corrente.") Then Exit Sub

    If IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
        XLT_CONDICAO = " AND (dupl_dt_vencimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ""
        XLT_CONDICAO = XLT_CONDICAO + " AND dupl_dt_vencimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
    ElseIf IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
        XLT_CONDICAO = " AND (dupl_dt_vencimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ")"
    ElseIf Not IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
        XLT_CONDICAO = " AND (dupl_dt_vencimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ")"
    End If

    XFT_SQL = "SELECT *, " & _
                    "(Acrescimo+Desconto) as DA , " & _
                    "'-1' as EXP , " & _
                    "'0' as MARCA , " & _
                    "(CASE focl_tx_Tipo WHEN 'F' THEN '2 - DOC (CRÉDITO EM CONTA CORRENTE DE OUTROS BANCOS)' " & _
                                                "ELSE '5 - TÍTULOS DE OUTROS BANCOS' END) AS FORMAPAGTO, " & _
                    "(CASE focl_tx_Tipo WHEN 'F' THEN (CASE  WHEN dupl_vl_valor < 5000 THEN '5 - DOC' ELSE '7 - TED (Transferência Eletrônica Disponível)' END) " & _
                                                "ELSE '5 - Crédito' END) AS OPERACAO, " & _
                    "(CASE focl_tx_Tipo WHEN 'F' THEN '4 - Serviços' " & _
                                                "ELSE '9' END) AS SERVICO, " & _
                    " '0 - Sem Aviso' AS AVISO, " & _
                    "'' as BLOQUETO, " & _
                    "'' as CVT, " & _
                    "'' as REFERENCIA, " & _
                    "0 as ValorINSS " & _
                "FROM ConsFINExpBanco " & _
                "WHERE coco_cd_codigo = " & CboCCorrente.BoundText & " " & _
                "" & XLT_CONDICAO     '& " ORDER BY dupl_dt_vencimento"
    ReDim VFV_VETSQL(23) As Variant
    VFV_VETSQL = Array("dupl_dt_vencimento", "EXP", "Parcela", _
                    "focl_tx_fantasia", "dupl_vl_valor", "DA", "FORMAPAGTO", "OPERACAO", _
                    "SERVICO", "AVISO", "BLOQUETO", "CVT", "REFERENCIA", "MARCA", _
                    "dupl_cd_Duplicata", "banc_cd_Codigo", "bafo_cd_Agencia", _
                    "bafo_nr_Dag", "bafo_nm_Agencia", "bafo_nr_Conta", _
                    "bafo_nr_Dac", "focl_tx_Tipo", "focl_tx_CGCCPF", "focl_cd_FornCli", "ValorINSS")
    subCarregaVetor XFT_SQL, VFV_VETSQL, Vetor1, TDBGrid1
    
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
'    Unload MdiPrincipal
End Sub








Private Sub dtpFim_Change()
    CmdPesquisar.Enabled = True
End Sub


Private Sub dtpInicio_Change()
    CmdPesquisar.Enabled = True
End Sub


Private Sub TDBGrid1_AfterColUpdate(ByVal ColIndex As Integer)
    If ColIndex = 6 Then
        If Left(TDBGrid1.Columns(6).Text, 1) = "1" Then  '1 - CRÉDITO EM CONTA CORRENTE DO UNIBANCO
            TDBGrid1.Columns(7).Value = "5 - Credito em Conta"
            TDBGrid1.Columns(8).Value = "4 - Serviços"
        ElseIf Left(TDBGrid1.Columns(6).Text, 1) = "2" Then   '2 - DOC (CRÉDITO EM CONTA CORRENTE DE OUTROS BANCOS)
            TDBGrid1.Columns(7).Value = "5 - DOC"
            TDBGrid1.Columns(8).Value = "4 - Serviços"
        ElseIf Left(TDBGrid1.Columns(6).Text, 1) = "3" Then   '3 - OCT (ORDEM DE CRÉDITO POR TELEPROCESSAMENTO) / COBRANÇA ESPECIAL
            TDBGrid1.Columns(7).Value = "5 - Crédito"
            TDBGrid1.Columns(8).Value = "0"
        ElseIf Left(TDBGrid1.Columns(6).Text, 1) = "4" Then   '4 - TÍTULOS REGISTRADOS NO UNIBANCO (UNICOBRANÇA)
            TDBGrid1.Columns(7).Value = "0"
            TDBGrid1.Columns(8).Value = "0"
        ElseIf Left(TDBGrid1.Columns(6).Text, 1) = "5" Then   '5 - TÍTULOS DE OUTROS BANCOS
            TDBGrid1.Columns(7).Value = "5 - Crédito"
            TDBGrid1.Columns(8).Value = "9"
        ElseIf Left(TDBGrid1.Columns(6).Text, 1) = "6" Or _
               Left(TDBGrid1.Columns(6).Text, 1) = "7" Or _
               Left(TDBGrid1.Columns(6).Text, 1) = "8" Then
               '6 - DARF SIMPLES
               '7 - DARF
               '8 - GPS
            TDBGrid1.Columns(7).Value = "5 - Crédito"
            TDBGrid1.Columns(8).Value = "6 - Tributos"
        End If
    End If
End Sub

Private Sub TDBGrid1_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
    If ColIndex = 24 Then   'Valor do INSS
        If Not IsNumeric(TDBGrid1.Columns(24).Text) Then
            MsgBox "Este não é um valor numérico. Corrija.", vbCritical + vbOKOnly, "ATENÇÃO"
            Cancel = True
            Exit Sub
        End If
        If CSng(TDBGrid1.Columns("Valor INSS").Text) > CSng(TDBGrid1.Columns("Valor").Text) Then
            MsgBox "O valor do INSS não pode ser maior do que o valor total da GPS. Corrija.", vbCritical + vbOKOnly, "ATENÇÃO"
            Cancel = True
            Exit Sub
        End If
    End If
End Sub


Private Sub TDBGrid1_ComboSelect(ByVal ColIndex As Integer)
    TDBGrid1.EditActive = False
    
    If ColIndex = 6 Then
        Call subPreparaCombos
    End If
End Sub
Private Sub TDBGrid1_DblClick()
'  If Not TDBGrid1.EOF And Not TDBGrid1.BOF Then
'      If TDBGrid1.Columns("Exportar").Value = "N" Then
'         TDBGrid1.Columns("Exportar").Value = "S"
'      Else
'         TDBGrid1.Columns("Exportar").Value = "N"
'      End If
'      TDBGrid1.Refresh
'  End If
End Sub





Private Sub TDBGrid1_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueDBGrid70.StyleDisp)
    If TDBGrid1.Columns("Tipo").CellText(Bookmark) = "A Pagar" Then
        RowStyle.ForeColor = &HFF&
    End If
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = 2 Then   'Verifica se o botão da direita foi pressionado
        If TDBGrid1.ColContaining(x) = 1 Or _
           TDBGrid1.ColContaining(x) = 6 Or _
           TDBGrid1.ColContaining(x) = 7 Or _
           TDBGrid1.ColContaining(x) = 8 Or _
           TDBGrid1.ColContaining(x) = 9 Or _
           TDBGrid1.ColContaining(x) = 10 Then
            MsgBox "Esta coluna não pode ser filtrada."
        Else
            Set Formulario = TelaExpBancaria
            subTelaValoresGlobais "P"
            
            FunExecutaFiltroUnbound VFV_VETSQL, Vetor1, TDBGrid1, Formulario, x, XFT_SQL
            subTelaValoresGlobais "G"
        End If
    End If
    subHabilitaBotoes
End Sub


Private Sub Form_Activate()
    Set Formulario = TelaExpBancaria
    
    'Call AjustarTela
    
'    'TestaProtecao
'    XGT_NomeAplic = "ADMFIN"
'    XGT_IdAplic = "QUALIADMFIN-NIFMDAILAUQ"
'    subTestaProtecao XGT_NomeAplic, XGT_IdAplic, XGT_DirPadrao
'    XGT_NomeAplic = "QUALIFIN"
'    MdiPrincipal.BarraStatus.Panels(2).Text = PFantasia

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
    
    '*subManutencaoJanelasAtivas "I", "TelaExpBancaria"
             
    'Unibanco
    subConectarControleDadosNV DatContaCorrente, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & Int(PCodEmpresa) & " AND banc_cd_codigo=409 ORDER BY coco_tx_Descricao", Estatico
        
    subDesabilitaBotoes
End Sub

Private Sub Form_Unload(Cancel As Integer)
   '*subManutencaoJanelasAtivas "R", "TelaExpBancaria"
   Unload Me
End Sub



Private Sub TDBGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    Call subPreparaCombos
End Sub


