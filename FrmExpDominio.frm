VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmExpDominio 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Exportação para o Domínio"
   ClientHeight    =   2115
   ClientLeft      =   2520
   ClientTop       =   3435
   ClientWidth     =   5295
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmExpDominio.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2115
   ScaleWidth      =   5295
   StartUpPosition =   1  'CenterOwner
   Begin VB.OptionButton optLancamento 
      Caption         =   "Lançamentos Contábeis"
      Height          =   495
      Left            =   3480
      TabIndex        =   11
      Top             =   960
      Width           =   1575
   End
   Begin VB.OptionButton optNF 
      Caption         =   "NF's Entradas e Saídas"
      Height          =   495
      Left            =   1680
      TabIndex        =   10
      Top             =   960
      Width           =   1575
   End
   Begin VB.TextBox txtEmpresa 
      Height          =   315
      Left            =   1080
      MaxLength       =   3
      TabIndex        =   7
      Top             =   1680
      Width           =   1140
   End
   Begin VB.CommandButton CmdExportar 
      Caption         =   "&Exportar"
      Height          =   345
      Left            =   2880
      TabIndex        =   2
      Top             =   1680
      Width           =   1020
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   345
      Left            =   3960
      TabIndex        =   3
      Top             =   1680
      Width           =   1020
   End
   Begin VB.Frame FraPeriodo 
      Caption         =   " Período:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   75
      TabIndex        =   4
      Top             =   0
      Width           =   5160
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   765
         TabIndex        =   0
         Top             =   285
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "dd/MM/yyyy"
         Format          =   98697217
         CurrentDate     =   43101
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3120
         TabIndex        =   1
         Top             =   285
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "dd/MM/yyyy"
         Format          =   98697217
         CurrentDate     =   43101
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         Caption         =   "Fim:"
         Height          =   255
         Left            =   2640
         TabIndex        =   6
         Top             =   330
         Width           =   375
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         Caption         =   "Início:"
         Height          =   255
         Left            =   105
         TabIndex        =   5
         Top             =   330
         Width           =   735
      End
   End
   Begin MSComDlg.CommonDialog DlgSalvar 
      Left            =   2280
      Top             =   1680
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label lblEscolhaImportacao 
      Caption         =   "Tipo de Arquivo:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   120
      TabIndex        =   9
      Top             =   1080
      Width           =   1455
   End
   Begin VB.Label lblEmpresa 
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
      Height          =   225
      Left            =   120
      TabIndex        =   8
      Top             =   1680
      Width           =   855
   End
End
Attribute VB_Name = "FrmExpDominio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Function REGISTRO3300(XLO_EXPORTACAO As ADODB.Recordset)

    Dim XLT_TEXTO As String

    '
    ' Alterar o tratamento do valor para usar o VAL_RATEIO ou, se este for nulo, o VAL_CONTABIL ou, se este for nulo, zeros
    ' substituindo a seguinte linha:
    ' IIf(FunNulo(XLO_EXPORTACAO!VAL_CONTABIL) = "", FunZeros(7), (XLO_EXPORTACAO!VAL_CONTABIL)) & "|" & _
    ' por:
    ' IIf(FunNulo(XLO_EXPORTACAO!VAL_RATEIO) = "", IIf(FunNulo(XLO_EXPORTACAO!VAL_CONTABIL) = "", FunZeros(7), XLO_EXPORTACAO!VAL_CONTABIL), XLO_EXPORTACAO!VAL_RATEIO) & "|" & _
    ' -----------------------------------------------------------------------------------------------------------------------------------------------------------------------------

    '********** IDENTIFICADOR - RATEIO NF SERVIÇO **********
    XLT_TEXTO = "3300" & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!DAT_EMISSAO) = "", "", Format((XLO_EXPORTACAO!DAT_EMISSAO), "dd/MM/yyyy")) & "|" & _
        "13002" & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!CONTA_CREDITO) = "", "", (XLO_EXPORTACAO!CONTA_CREDITO)) & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!VAL_RATEIO) = "", IIf(FunNulo(XLO_EXPORTACAO!VAL_CONTABIL) = "", FunZeros(7), XLO_EXPORTACAO!VAL_CONTABIL), XLO_EXPORTACAO!VAL_RATEIO) & "|" & _
        "" & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!Historico) = "", "", (XLO_EXPORTACAO!Historico)) & "|" & _
        "" & "|" & _
        "" & "|"
        
    REGISTRO3300 = XLT_TEXTO
    
End Function

Public Function REGISTRO1300(XLO_EXPORTACAO As ADODB.Recordset)

    Dim XLT_TEXTO As String
    Dim XLT_CONTA_CREDITO As String

    If FunNulo(XLO_EXPORTACAO!CONTA_CREDITO_SAIDA) <> "" Then
        XLT_CONTA_CREDITO = XLO_EXPORTACAO!CONTA_CREDITO_SAIDA
    Else
        XLT_CONTA_CREDITO = "20004"
    End If
    
    '
    ' Alterar o tratamento do valor para usar o VAL_RATEIO ou, se este for nulo, o VAL_CONTABIL ou, se este for nulo, zeros
    ' substituindo a seguinte linha:
    ' IIf(FunNulo(XLO_EXPORTACAO!VAL_CONTABIL) = "", FunZeros(7), (XLO_EXPORTACAO!VAL_CONTABIL)) & "|" & _
    ' por:
    ' IIf(FunNulo(XLO_EXPORTACAO!VAL_RATEIO) = "", IIf(FunNulo(XLO_EXPORTACAO!VAL_CONTABIL) = "", FunZeros(7), XLO_EXPORTACAO!VAL_CONTABIL), XLO_EXPORTACAO!VAL_RATEIO) & "|" & _
    ' -----------------------------------------------------------------------------------------------------------------------------------------------------------------------------

    '********** IDENTIFICADOR - RATEIO NF ENTRADA **********
    XLT_TEXTO = "1300" & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!DAT_EMISSAO) = "", "", Format((XLO_EXPORTACAO!DAT_EMISSAO), "dd/MM/yyyy")) & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!CONTA_DEBITO) = "", "", (XLO_EXPORTACAO!CONTA_DEBITO)) & "|" & _
        XLT_CONTA_CREDITO & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!VAL_RATEIO) = "", IIf(FunNulo(XLO_EXPORTACAO!VAL_CONTABIL) = "", FunZeros(7), XLO_EXPORTACAO!VAL_CONTABIL), XLO_EXPORTACAO!VAL_RATEIO) & "|" & _
        "" & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!Historico) = "", "", (XLO_EXPORTACAO!Historico)) & "|" & _
        "" & "|" & _
        "" & "|"
        
    REGISTRO1300 = XLT_TEXTO
    
End Function

Public Function REGISTRO1310(XLO_RATEIO As ADODB.Recordset)

Dim XLT_TEXTO As String
Dim XLT_CONTA_CREDITO As String

    XLT_TEXTO = "1310" & "|" & _
        IIf(FunNulo(XLO_RATEIO!CR_DEBITO) = "", "", (XLO_RATEIO!CR_DEBITO)) & "|" & _
        IIf(FunNulo(XLO_RATEIO!CR_CREDITO) = "", "", (XLO_RATEIO!CR_CREDITO)) & "|" & _
        IIf(FunNulo(XLO_RATEIO!VALOR_RATEIO) = "", FunZeros(7), (XLO_RATEIO!VALOR_RATEIO)) & "|"
    REGISTRO1310 = XLT_TEXTO
End Function


Public Function REGISTRORATEIO(XLO_RATEIO As ADODB.Recordset, COD_RATEIO As String)

    Dim XLT_TEXTO As String

    '********** IDENTIFICADOR - NOTAS FISCAIS ENTRADA (1310) e SERVIÇO (3310) - DETALHE DO RATEIO **********
    XLT_TEXTO = IIf(FunNulo(COD_RATEIO) = "", "", (COD_RATEIO)) & "|" & _
        IIf(FunNulo(XLO_RATEIO!CR_DEBITO) = "", "", (XLO_RATEIO!CR_DEBITO)) & "|" & _
        IIf(FunNulo(XLO_RATEIO!CR_CREDITO) = "", "", (XLO_RATEIO!CR_CREDITO)) & "|" & _
        IIf(FunNulo(XLO_RATEIO!VALOR_RATEIO) = "", "", (XLO_RATEIO!VALOR_RATEIO)) & "|"
        
    REGISTRORATEIO = XLT_TEXTO
    
End Function

Public Function REGISTRO3000(XLO_EXPORTACAO As ADODB.Recordset, COD_EFDREINF As String, CLAS_EFDREINF As String) As String

    Dim XLT_TEXTO As String

    '********** IDENTIFICADOR - NOTAS FISCAIS DE SERVIÇO **********
    XLT_TEXTO = "3000" & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!COD_ESPECIE) = "", "", (XLO_EXPORTACAO!COD_ESPECIE)) & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!CGC_FORNECEDOR) = "", "", (XLO_EXPORTACAO!CGC_FORNECEDOR)) & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!EST_FORNECEDOR) = "", "", (XLO_EXPORTACAO!EST_FORNECEDOR)) & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!COD_ACUMULADOR) = "", "", (XLO_EXPORTACAO!COD_ACUMULADOR)) & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!SERIE) = "", "", (XLO_EXPORTACAO!SERIE)) & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!NUM_DOCUMENTO) = "", "", (XLO_EXPORTACAO!NUM_DOCUMENTO)) & "|" & _
        "" & "|" & _
        "" & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!DAT_EMISSAO) = "", "", Format((XLO_EXPORTACAO!DAT_EMISSAO), "dd/MM/yyyy")) & "|"
        XLT_TEXTO = XLT_TEXTO & _
        IIf(FunNulo(XLO_EXPORTACAO!DAT_EMISSAO) = "", "", Format((XLO_EXPORTACAO!DAT_EMISSAO), "dd/MM/yyyy")) & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!VAL_CONTABIL) = "", FunZeros(7), (XLO_EXPORTACAO!VAL_CONTABIL)) & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!OBS) = "", "", (XLO_EXPORTACAO!OBS)) & "|" & _
        "" & "|" & _
        "E" & "|" & _
        "E" & "|" & _
        "E" & "|" & _
        "E" & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!MUN_FORNECEDOR) = "", "", (XLO_EXPORTACAO!MUN_FORNECEDOR)) & "|" & _
        "" & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!COD_CFPS) = "", "", (XLO_EXPORTACAO!COD_CFPS)) & "|" & _
        "" & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!INS_ESTADUAL) = "", "", (XLO_EXPORTACAO!INS_ESTADUAL)) & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!INS_MUNICIPAL) = "", "", (XLO_EXPORTACAO!INS_MUNICIPAL)) & "|" & _
        "" & "|" & _
        "" & "|" & _
        IIf(FunNulo(COD_EFDREINF) = "", "", (COD_EFDREINF)) & "|" & _
        IIf(FunNulo(CLAS_EFDREINF) = "", "", (CLAS_EFDREINF)) & "|"
        
    REGISTRO3000 = XLT_TEXTO
    
End Function

Public Function REGISTRO1020(XLO_IMPOSTO As ADODB.Recordset, VAL_CONTABIL As String) As String

    Dim XLT_TEXTO As String

    '********** IDENTIFICADOR - IMPOSTOS - NF ENTRADA **********
    XLT_TEXTO = "1020" & "|" & _
        IIf(FunNulo(XLO_IMPOSTO!COD_IMPOSTO) = "", "", (XLO_IMPOSTO!COD_IMPOSTO)) & "|" & _
        "" & "|" & _
        IIf(FunNulo(XLO_IMPOSTO!BASE_CALCULO) = "", "", (XLO_IMPOSTO!BASE_CALCULO)) & "|" & _
        IIf(FunNulo(XLO_IMPOSTO!VAL_ALIQUOTA) = "", "", (XLO_IMPOSTO!VAL_ALIQUOTA)) & "|" & _
        IIf(FunNulo(XLO_IMPOSTO!VAL_IMPOSTO) = "", "", (XLO_IMPOSTO!VAL_IMPOSTO)) & "|" & _
        "" & "|" & _
        IIf(FunNulo(XLO_IMPOSTO!VAL_OUTRAS) = "", "", (XLO_IMPOSTO!VAL_OUTRAS)) & "|" & _
        "" & "|" & _
        "" & "|" & _
        IIf(FunNulo(VAL_CONTABIL) = "", "", (VAL_CONTABIL)) & "|" & _
        IIf(FunNulo(XLO_IMPOSTO!COD_RECOLHIMENTO) = "", "", (XLO_IMPOSTO!COD_RECOLHIMENTO)) & "|" & _
        "" & "|" & _
        "" & "|"
        
    REGISTRO1020 = XLT_TEXTO
    
End Function

Public Function REGISTRO1000(XLO_EXPORTACAO As ADODB.Recordset, COD_EFDREINF As String, CLAS_EFDREINF As String) As String

    Dim XLT_TEXTO As String

    '********** IDENTIFICADOR - NOTAS FISCAIS DE ENTRADA **********
    XLT_TEXTO = "1000" & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!COD_ESPECIE) = "", "", (XLO_EXPORTACAO!COD_ESPECIE)) & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!CGC_FORNECEDOR) = "", "", (XLO_EXPORTACAO!CGC_FORNECEDOR)) & "|" & _
        "" & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!COD_ACUMULADOR) = "", "", (XLO_EXPORTACAO!COD_ACUMULADOR)) & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!COD_CFOP) = "", "", (XLO_EXPORTACAO!COD_CFOP)) & "|" & _
        "" & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!NUM_DOCUMENTO) = "", "", (XLO_EXPORTACAO!NUM_DOCUMENTO)) & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!SERIE) = "", "", (XLO_EXPORTACAO!SERIE)) & "|" & _
        "" & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!DAT_ENTRADA) = "", "", Format((XLO_EXPORTACAO!DAT_ENTRADA), "dd/MM/yyyy")) & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!DAT_EMISSAO) = "", "", Format((XLO_EXPORTACAO!DAT_EMISSAO), "dd/MM/yyyy")) & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!VAL_CONTABIL) = "", "", (XLO_EXPORTACAO!VAL_CONTABIL)) & "|" & _
        "" & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!OBS) = "", "", (XLO_EXPORTACAO!OBS)) & "|" & _
        "C" & "|" & _
        "P" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|"
        
    XLT_TEXTO = XLT_TEXTO & _
        "" & "|" & _
        "E" & "|" & _
        "E" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!VAL_PIS) = "", "", (XLO_EXPORTACAO!VAL_PIS)) & "|" & _
        "" & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!VAL_COFINS) = "", "", (XLO_EXPORTACAO!VAL_COFINS)) & "|" & _
        "" & "|" & _
        "" & "|" & _
        "0" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!VAL_CONTABIL) = "", "", (XLO_EXPORTACAO!VAL_CONTABIL)) & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|"
        
    XLT_TEXTO = XLT_TEXTO & _
        IIf(FunNulo(XLO_EXPORTACAO!INS_ESTADUAL) = "", "", (XLO_EXPORTACAO!INS_ESTADUAL)) & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!INS_MUNICIPAL) = "", "", (XLO_EXPORTACAO!INS_MUNICIPAL)) & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!COD_CFPS) = "", "", (XLO_EXPORTACAO!COD_CFPS)) & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "N" & "|" & _
        "" & "|"
        
    XLT_TEXTO = XLT_TEXTO & _
        "" & "|" & _
        "E" & "|" & _
        IIf(FunNulo(XLO_EXPORTACAO!COD_CFOP) = "", "", (XLO_EXPORTACAO!COD_CFOP)) & "|" & _
        "0" & "|" & _
        "" & "|" & _
        "5" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|"
        
    XLT_TEXTO = XLT_TEXTO & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|" & _
        IIf(FunNulo(COD_EFDREINF) = "", "", (COD_EFDREINF)) & "|" & _
        IIf(FunNulo(CLAS_EFDREINF) = "", "", (CLAS_EFDREINF)) & "|" & _
        "" & "|"
        
    REGISTRO1000 = XLT_TEXTO
    
End Function

Public Function REGISTRO3020(XLO_IMPOSTO As ADODB.Recordset, VAL_CONTABIL As String) As String

    Dim XLT_TEXTO  As String

    '********** IDENTIFICADOR - IMPOSTOS - NF DE SERVIÇO **********
    XLT_TEXTO = "3020" & "|" & _
        IIf(FunNulo(XLO_IMPOSTO!COD_IMPOSTO) = "", "", (XLO_IMPOSTO!COD_IMPOSTO)) & "|" & _
        "" & "|" & _
        IIf(FunNulo(XLO_IMPOSTO!BASE_CALCULO) = "", "", (XLO_IMPOSTO!BASE_CALCULO)) & "|" & _
        IIf(FunNulo(XLO_IMPOSTO!VAL_ALIQUOTA) = "", "", (XLO_IMPOSTO!VAL_ALIQUOTA)) & "|" & _
        IIf(FunNulo(XLO_IMPOSTO!VAL_IMPOSTO) = "", "", (XLO_IMPOSTO!VAL_IMPOSTO)) & "|" & _
        "" & "|" & _
        IIf(FunNulo(XLO_IMPOSTO!VAL_OUTRAS) = "", "", (XLO_IMPOSTO!VAL_OUTRAS)) & "|" & _
        IIf(FunNulo(VAL_CONTABIL) = "", "", (VAL_CONTABIL)) & "|" & _
        IIf(FunNulo(XLO_IMPOSTO!COD_RECOLHIMENTO) = "", "", (XLO_IMPOSTO!COD_RECOLHIMENTO)) & "|"
        
    REGISTRO3020 = XLT_TEXTO
    
End Function

Public Function REGISTRO6000() As String

    Dim XLT_TEXTO As String

    '********** IDENTIFICADOR - LANÇAMENTOS CONTÁBEIS - LOTE **********
    XLT_TEXTO = "6000" & "|" & _
        "V" & "|" & _
        "" & "|" & _
        "" & "|" & _
        "" & "|"
        
    REGISTRO6000 = XLT_TEXTO
    
End Function

Public Function REGISTRO6100(XLO_LANCAMENTO As ADODB.Recordset) As String

    Dim XLT_TEXTO As String
    
    '********** IDENTIFICADOR - LANÇAMENTOS CONTÁBEIS **********
    XLT_TEXTO = "6100" & "|" & _
        IIf(FunNulo(XLO_LANCAMENTO!DAT_LANCAMENTO) = "", "", Format((XLO_LANCAMENTO!DAT_LANCAMENTO), "dd/MM/yyyy")) & "|" & _
        IIf(FunNulo(XLO_LANCAMENTO!CONTA_DEBITO) = "", "", (XLO_LANCAMENTO!CONTA_DEBITO)) & "|" & _
        IIf(FunNulo(XLO_LANCAMENTO!CONTA_CREDITO) = "", "", (XLO_LANCAMENTO!CONTA_CREDITO)) & "|" & _
        IIf(FunNulo(XLO_LANCAMENTO!VALOR_LANCAMENTO) = "", "", (XLO_LANCAMENTO!VALOR_LANCAMENTO)) & "|" & _
        "" & "|" & _
        IIf(FunNulo(XLO_LANCAMENTO!Historico) = "", "", (XLO_LANCAMENTO!Historico)) & "|" & _
        "" & "|" & _
        txtEmpresa.Text & "|" & _
        "" & "|"
        
    REGISTRO6100 = XLT_TEXTO
    
End Function

Public Function REGISTRO6110(XLO_LANCAMENTO As ADODB.Recordset) As String

    Dim XLT_TEXTO As String
    
    '********** IDENTIFICADOR - LANÇAMENTOS CONTÁBEIS **********
    XLT_TEXTO = "6110" & "|" & _
        IIf(FunNulo(XLO_LANCAMENTO!CR_DEBITO) = "", "", (XLO_LANCAMENTO!CR_DEBITO)) & "|" & _
        IIf(FunNulo(XLO_LANCAMENTO!CR_CREDITO) = "", "", (XLO_LANCAMENTO!CR_CREDITO)) & "|" & _
        IIf(FunNulo(XLO_LANCAMENTO!VALOR_LANCAMENTO) = "", "", (XLO_LANCAMENTO!VALOR_LANCAMENTO)) & "|"
        
    REGISTRO6110 = XLT_TEXTO
    
End Function

Private Sub CmdExportar_Click()
    On Error GoTo TrataErro

    Dim XLT_CGCEMP          As String               'CGC da empresa sem m?scara
    Dim DOCUMENTO           As String
    Dim VAL_CONTABIL        As String
    Dim XLT_CONTA           As String               'CONTA_DB para NF Entrada ou CONT_CR para NF Serviço
    Dim XLT_CONTA_ANT       As String               'Controle de geração dos rateios p/conta contábil
    Dim XLT_SQL             As String
    Dim XLO_EXPORTACAO      As ADODB.Recordset
    Dim XLO_IMPOSTO         As ADODB.Recordset
    Dim XLO_RATEIO          As ADODB.Recordset
    Dim XLO_VERIFICADATA    As ADODB.Recordset
    Dim XLB_ARQUIVOABERTO   As Boolean
    Dim XLB_EXPORTACAO      As Boolean
    Dim XLT_TIPO_EXPORTACAO As String
    Dim COD_EFDREINF        As String
    Dim CLAS_EFDREINF       As String
    Dim XLO_VL_DIFERENCA    As Double
    
    XLB_EXPORTACAO = False
    XLB_ARQUIVOABERTO = False
    
    '1.  No arquivo deve ser informado os dados conforme abaixo:
    '    1.1 Na coluna Campo, é informado o campo a ser alimentado no sistema;
    '    1.2 Na coluna Tipo, será informado uma das opções Caractere, Numérico ou Data;
    '    1.3 Na coluna Casas Decimais, é informado o número inteiro de casa decimal;
    '    1.4 Na coluna Formato, é informado o formato dd/mm/aaaa;
    '    1.5 Na coluna Valor, é informado o valor a ser importado;
    '    1.6 Na coluna Comentário, é informada uma observação ou uma condição para ser importado.
    '2.  Tipo de Dados:
    '    2.1 Tipo de Separador: Utilizar o caracter '|' pipe;
    '    2.2 Alfanumérico: Pode ser preenchido com letras e números;
    '    2.3 Numérico: Deve ser preenchido com apenas números inteiros;
    '        2.3.1 Ex.: 100,99 Como este campo não pode conter vírgula, simplesmente é recortado a vírgula e deixado o número desta maneira 10099;
    '    2.4 Data: Tipo de dado no formato (dd/mm/aaaa), onde dd = dia, mm = mês, aaaa = ano;
    '    2.5 Casas Decimais: Tipo de dado Numérico.
    '        2.5.1 Exemplo: Decimal (3) 150,895.

    If txtEmpresa.Text = "" Then
        MsgBox "A empresa é um campo obrigatório.", vbInformation + vbOKOnly, "ATENÇÃO"
        Exit Sub
    End If
    
    If optNF.Value = True Then
        XLT_TIPO_EXPORTACAO = "ENTRADA - SAIDA"
    Else
        XLT_TIPO_EXPORTACAO = "LANCAMENTO"
    End If
    
    SubQOpenRecordset XLO_VERIFICADATA, "SELECT COUNT(expf_cd_codigo) EXISTE FROM ExpFinDominio " & _
    " WHERE expf_dt_inicio >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & _
    " AND expf_dt_fim <= " & FunNuloData(dtpFim.Value, NomeSgbd) & "" & _
    " AND expf_tx_tipo = '" & XLT_TIPO_EXPORTACAO & "'", Estatico
    
    If XLO_VERIFICADATA!EXISTE > 0 Then
        If MsgBox("As datas já foram exportadas, deseja realmente continuar?", vbQuestion + vbYesNo, "ATENÇÃO") = vbYes Then
            XLB_EXPORTACAO = True
        Else
            XLB_EXPORTACAO = False
        End If
    Else
        XLB_EXPORTACAO = True
    End If
    
    XLO_VERIFICADATA.Close
    
    
    If XLB_EXPORTACAO Then
    
        If optNF.Value = True Then
            'CONTAS A PAGAR E RECEBER
            XLT_SQL = "SELECT DISTINCT " & _
                    " NF " & _
                    " ,COD_NF " & _
                    " ,COD_EMPRESA " & _
                    " ,CGC_FORNECEDOR " & _
                    " ,TIP_FORNECEDOR " & _
                    " ,COD_ESPECIE " & _
                    " ,NUM_DOCUMENTO " & _
                    " ,SERIE " & _
                    " ,DAT_ENTRADA " & _
                    " ,DAT_EMISSAO " & _
                    " ,VAL_CONTABIL " & _
                    " ,OBS " & _
                    " ,HISTORICO "
                     
                    XLT_SQL = XLT_SQL & _
                    " ,EST_FORNECEDOR " & _
                    " ,INS_ESTADUAL " & _
                    " ,INS_MUNICIPAL " & _
                    " ,COD_ACUMULADOR " & _
                    " ,COD_CFOP " & _
                    " ,COD_CFPS " & _
                    " ,MUN_FORNECEDOR " & _
                    " ,VAL_ITEM " & _
                    " ,CONTA_DEBITO " & _
                    " ,CONTA_CREDITO " & _
                    " ,CONTA_CREDITO_SAIDA " & _
                    " ,VAL_RATEIO "
                    
                    XLT_SQL = XLT_SQL & _
                    " ,SUM(ISNULL(VAL_PIS, 0.00)) VAL_PIS " & _
                    " ,SUM(ISNULL(VAL_COFINS, 0.00)) VAL_COFINS " & _
                    " ,SUM(ISNULL(VAL_CSOC, 0.00)) VAL_CSOC " & _
                    " ,SUM(ISNULL(VAL_IRRF, 0.00)) VAL_IRRF " & _
                    " ,SUM(ISNULL(VAL_CSRF, 0.00)) VAL_CSRF " & _
                    " ,SUM(ISNULL(VAL_ISS, 0.00)) VAL_ISS " & _
                    " ,SUM(ISNULL(VAL_IRPJ, 0.00)) VAL_IRPJ " & _
                    " ,SUM(ISNULL(VAL_INSS, 0.00)) VAL_INSS " & _
                    " FROM ConsFINExpFinDominio2 " & _
                    " WHERE DAT_EMISSAO >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & _
                    " AND DAT_EMISSAO <= " & FunNuloData(dtpFim.Value, NomeSgbd) & "" & _
                    " AND COD_EMPRESA = " & PCodEmpresa & ""
                
                 XLT_SQL = XLT_SQL & "GROUP BY " & _
                    " NF " & _
                    " ,COD_NF " & _
                    " ,COD_EMPRESA " & _
                    " ,CGC_FORNECEDOR " & _
                    " ,TIP_FORNECEDOR " & _
                    " ,COD_ESPECIE " & _
                    " ,NUM_DOCUMENTO " & _
                    " ,SERIE " & _
                    " ,DAT_ENTRADA " & _
                    " ,DAT_EMISSAO " & _
                    " ,VAL_CONTABIL " & _
                    " ,OBS " & _
                    " ,HISTORICO "
                     
                    XLT_SQL = XLT_SQL & _
                    " ,EST_FORNECEDOR " & _
                    " ,INS_ESTADUAL " & _
                    " ,INS_MUNICIPAL " & _
                    " ,COD_ACUMULADOR " & _
                    " ,COD_CFOP " & _
                    " ,COD_CFPS " & _
                    " ,MUN_FORNECEDOR " & _
                    " ,VAL_ITEM " & _
                    " ,CONTA_DEBITO " & _
                    " ,CONTA_CREDITO " & _
                    " ,CONTA_CREDITO_SAIDA " & _
                    " ,VAL_RATEIO " & _
                    " ORDER BY NF, NUM_DOCUMENTO"
        ElseIf optLancamento.Value = True Then
           'LANÇAMENTOS
'            XLT_SQL = "SELECT * FROM ConsFINExpFinDominioLancamento " & _
'                    "  WHERE DAT_LANCAMENTO >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & _
'                    "  AND DAT_LANCAMENTO <= " & FunNuloData(dtpFim.Value, NomeSgbd) & "" & _
'                    "  AND COD_EMPRESA = " & PCodEmpresa & "" & _
'                    "  ORDER BY DAT_LANCAMENTO"
        
            XLT_SQL = "pr_sel_FINExpFinDominioLancamento " & Format(FunNuloData(dtpInicio.Value, NomeSgbd), "MM/dd/yyyy") & ", " & Format(FunNuloData(dtpFim.Value, NomeSgbd), "MM/dd/yyy") & ", " & PCodEmpresa & ""
        End If
        
        SubQOpenRecordset XLO_EXPORTACAO, XLT_SQL, Estatico
        'Set XLO_EXPORTACAO = Conexao.Execute(XLT_SQL)
        
        If (XLO_EXPORTACAO.EOF) Then
            XLO_EXPORTACAO.Close
            MsgBox "Não há registros para serem exportador no período escolhido", vbInformation, "Período sem dados"
        Else
            DlgSalvar.Filter = "Text (*.txt)|*.txt"
            If optNF.Value = True Then
                DlgSalvar.FileName = "Exportação Domínio Notas Fiscais_" + Replace(dtpInicio.Value, "/", "-") + " à " + Replace(dtpFim.Value, "/", "-")
            Else
                DlgSalvar.FileName = "Exportação Domínio Lancamentos_" + Replace(dtpInicio.Value, "/", "-") + " à " + Replace(dtpFim.Value, "/", "-")
            End If
            
            DlgSalvar.DialogTitle = "Arquivo de Exportação para o Domínio"
            DlgSalvar.InitDir = XGT_LOCALARQ
            DlgSalvar.CancelError = True
            DlgSalvar.ShowSave
                        
            If DlgSalvar.FileName <> "" Then
                XGT_LOCALARQ = DlgSalvar.FileName
            Else
                If optNF.Value = True Then
                    XGT_LOCALARQ = "Exportação Domínio Notas Fiscais_" + Replace(dtpInicio.Value, "/", "-") + " à " + Replace(dtpFim.Value, "/", "-")
                Else
                    XGT_LOCALARQ = "Exportação Domínio Lancamentos_" + Replace(dtpInicio.Value, "/", "-") + " à " + Replace(dtpFim.Value, "/", "-")
                End If
            End If
            
            XGT_ARQUIVO = DlgSalvar.FileTitle
            
            Open XGT_LOCALARQ For Output As #1
            XLB_ARQUIVOABERTO = True
                    
            XLT_CGCEMP = Mid(XGT_CGC, 1, 2) + Mid(XGT_CGC, 4, 3) + Mid(XGT_CGC, 8, 3) + Mid(XGT_CGC, 12, 4) + Mid(XGT_CGC, 17, 2)
            
            
            '********** IDENTIFICADOR DA EMPRESA **********
            Print #1, "0000" & "|" & IIf(XLT_CGCEMP = "", Space(14), Right(XLT_CGCEMP, 14) & Space(14 - Len(Right(XLT_CGCEMP, 14)))) & "|"
            
            
            XLO_EXPORTACAO.MoveFirst
            
            If optNF.Value = True Then
            
                While Not XLO_EXPORTACAO.EOF
                                 
                    '
                    ' Bloco #1 - executa somente 1 vez para cada NF que retorne em XLO_EXPORTACAO
                    ' Cria as linhas 1000, 1020, ... e 3000, 3020, ...
                    ' -------------------------------------------------------------------------------------------------------------
                    
                    If XLO_EXPORTACAO!NUM_DOCUMENTO <> DOCUMENTO And XLO_EXPORTACAO!VAL_CONTABIL <> VAL_CONTABIL Then
                    
                        COD_EFDREINF = ""
                        CLAS_EFDREINF = ""

                        SubQOpenRecordset XLO_IMPOSTO, "SELECT * FROM ConsFINExpFinDominio2 WHERE COD_NF = " & XLO_EXPORTACAO!COD_NF, Estatico
                        
                        While Not XLO_IMPOSTO.EOF
                        
                            '********** COMPARAR IMPOSTOS **********
                            If Not IsNull(XLO_IMPOSTO!VAL_INSS) Then
                                COD_EFDREINF = "100000003"
                                CLAS_EFDREINF = "0"
                            End If
                            
                            XLO_IMPOSTO.MoveNext
                            
                        Wend
                        
                        XLO_IMPOSTO.Close
                        
                        '********** DETALHE **********
                        If ((XLO_EXPORTACAO!NF) = "ENTRADA") Then
                            Print #1, REGISTRO1000(XLO_EXPORTACAO, COD_EFDREINF, CLAS_EFDREINF)
                        Else
                            Print #1, REGISTRO3000(XLO_EXPORTACAO, COD_EFDREINF, CLAS_EFDREINF)
                        End If
                        
                        DOCUMENTO = XLO_EXPORTACAO!NUM_DOCUMENTO
                        VAL_CONTABIL = XLO_EXPORTACAO!VAL_CONTABIL
                        XLT_CONTA_ANT = ""   ' XLO_EXPORTACAO!CONTA_DEBITO
                        
                        'IMPOSTO
                        SubQOpenRecordset XLO_IMPOSTO, "SELECT * FROM ConsFINExpDominioImposto WHERE COD_NF = " & XLO_EXPORTACAO!COD_NF, Estatico
                        While Not XLO_IMPOSTO.EOF
                            '**********IMPOSTOS**********
                            If ((XLO_IMPOSTO!NF) = "ENTRADA") Then
                                Print #1, REGISTRO1020(XLO_IMPOSTO, VAL_CONTABIL)
                            Else
                                Print #1, REGISTRO3020(XLO_IMPOSTO, VAL_CONTABIL)
                            End If
                            
                            XLO_IMPOSTO.MoveNext
                        Wend
                        
                        XLO_IMPOSTO.Close
                                          
                    End If
                    '
                    ' Fim do Bloco #1
                    ' -------------------------------------------------------------------------------------------------------------
                    
                    
                    '
                    ' Bloco #2 (Rateio) - Deve rodar para todas as ocorrências de XLO_EXPORTACAO
                    ' pelo menos 1 vez para cada conta (débito para NF Entrada e crédito para NF Serviço)
                    ' Cria as linhas 1300, 1310, ... e 3300, 3310, ...
                    ' -------------------------------------------------------------------------------------------------------------
                    
                    ' Estabelece qual a conta a ser comparada
                    If ((XLO_EXPORTACAO!NF) = "ENTRADA") Then
                        XLT_CONTA = XLO_EXPORTACAO!CONTA_DEBITO
                    Else
                        XLT_CONTA = XLO_EXPORTACAO!CONTA_CREDITO
                    End If
                    
                    ' Compara a conta atual com a anterior
                    ' Se 2 ou mais contas repetidas para a mesma nota,
                    ' a partir da 2a. ocorrência, não serão consideradas, pois isso é um ERRO
                    If (XLT_CONTA <> XLT_CONTA_ANT) Then
                    
                        ' Armazena a conta para posterior comparação
                         XLT_CONTA_ANT = XLT_CONTA
                                             
                        'RATEIO
                        'ESSA INFORMAÇÃO DEVE SER ENVIADA CASO A NF SEJA DE SERVIÇO
                        If ((XLO_EXPORTACAO!NF) = "ENTRADA") Then
                            Print #1, REGISTRO1300(XLO_EXPORTACAO)
                            
                            '**********REATEIO DE VALORES********************************
                            '*** 15-12-2021 | Michel Souza                            ***
                            '*** Incluído para adicionar o rateio por centro de custo ***
                            '************************************************************
                        
                            
                            XLT_SQL = "SELECT DISTINCT NF, CR_DEBITO, CR_CREDITO, VALOR_RATEIO FROM ConsFINExpFinDominioRateio " & _
                                  " WHERE COD_NF = " & XLO_EXPORTACAO!COD_NF & "" & _
                                  " AND CONTA_DEBITO = " & XLO_EXPORTACAO!CONTA_DEBITO & "" & _
                                  " ORDER BY NF"
                       
                            SubQOpenRecordset XLO_RATEIO, XLT_SQL, Estatico
                            
                            While Not XLO_RATEIO.EOF
                                Print #1, REGISTRO1310(XLO_RATEIO)
                                XLO_RATEIO.MoveNext
                                
                            Wend
                            XLO_RATEIO.Close
                        Else
                            Print #1, REGISTRO3300(XLO_EXPORTACAO)
                        End If

                    Else
                    
                
                        If ((XLO_EXPORTACAO!NF) = "ENTRADA") Then
                           
                            XLT_SQL = "SELECT DISTINCT NF, CR_DEBITO, CR_CREDITO, VALOR_RATEIO FROM ConsFINExpFinDominioRateio " & _
                                      " WHERE COD_NF = " & XLO_EXPORTACAO!COD_NF & "" & _
                                      " AND CONTA_DEBITO = " & XLO_EXPORTACAO!CONTA_DEBITO & "" & _
                                      " ORDER BY NF"
                                      
                            SubQOpenRecordset XLO_RATEIO, XLT_SQL, Estatico
                            
                            While Not XLO_RATEIO.EOF
                                Print #1, REGISTRO1310(XLO_RATEIO)
                                XLO_RATEIO.MoveNext
                            
                            Wend
                            XLO_RATEIO.Close
                        Else
                             Print #1, REGISTRO3300(XLO_EXPORTACAO)
                        End If
                                      
                        
                      
                        
                        ' SubQOpenRecordset XLO_RATEIO, "SELECT * FROM ConsFINExpFinDominioRateio WHERE COD_NF = " & XLO_EXPORTACAO!COD_NF, Estatico
                        ' XLT_SQL = "pr_sel_FINExpFinDominioRateio " & XLO_EXPORTACAO!COD_NF & ""
                        ' XLT_SQL = "pr_sel_FINExpFinDominioRateio2 " & XLO_EXPORTACAO!COD_NF & ", '" & XLO_EXPORTACAO!CONTA_DEBITO & "'"
                        XLT_SQL = "pr_sel_FINExpFinDominioRateio2 " & XLO_EXPORTACAO!COD_NF & ", '" & XLT_CONTA & "'"
                        
                        SubQOpenRecordset XLO_RATEIO, XLT_SQL, Dinamico
                                                
                        While Not XLO_RATEIO.EOF
                            '**********RATEIO**********
                            Print #1, REGISTRORATEIO(XLO_RATEIO, IIf((XLO_EXPORTACAO!NF) = "ENTRADA", "1310", "3310"))
                            
                            XLO_RATEIO.MoveNext
                        Wend
                        
                        XLO_RATEIO.Close
                    

                    End If
                    '
                    ' Fim do Bloco #2
                    ' -------------------------------------------------------------------------------------------------------------

                    XLO_EXPORTACAO.MoveNext
                                    
                Wend

            ElseIf optLancamento.Value = True Then
            
                '********** IDENTIFICADOR - LANÇAMENTOS CONTÁBEIS **********
                Print #1, REGISTRO6000
                
                While Not XLO_EXPORTACAO.EOF
                
                    '********** LANÇAMENTOS CONTÁBEIS **********
                    Print #1, REGISTRO6100(XLO_EXPORTACAO)
                                        
                    '**********REATEIO POR CENTRO DE RESULTADO*******************
                    '*** 02-12-2021 | Dino Porto                              ***
                    '*** Incluído para adicionar o rateio por centro de custo ***
                    '*** Chamado: 28429                                       ***
                    '************************************************************
                    If FunNulo(XLO_EXPORTACAO!CONTA_DEBITO) <> "" And (Mid$(FunNulo(XLO_EXPORTACAO!CONTA_DEBITO), 1, 1) <> "1" And Mid$(FunNulo(XLO_EXPORTACAO!CONTA_DEBITO), 1, 1) <> "2") Then
                                                
                           Print #1, REGISTRO6110(XLO_EXPORTACAO)
                                                                          
                     End If
                                        
                    XLO_EXPORTACAO.MoveNext
                    
                Wend
                
            End If
            
            XLO_EXPORTACAO.Close
            
            If (XLB_ARQUIVOABERTO) Then
            
                Close #1
                XLB_ARQUIVOABERTO = False
                
            End If

            Conexao.Execute ("INSERT INTO ExpFinDominio(expf_tx_descricao, expf_dt_inicio, expf_dt_fim, expf_tx_tipo, expf_dt_operacao)" & _
            " VALUES('Exportacao Dominio - " & dtpInicio.Value & " - " & dtpFim.Value & "'" & _
            ", '" & Format(dtpInicio.Value, "MM-dd-yyyy") & "' , '" & Format(dtpFim.Value, "MM-dd-yyyy") & "' , '" & XLT_TIPO_EXPORTACAO & "', '" & Format$(Now, "yyyy/MM/dd HH:mm:ss") & "')")
            
            MsgBox "Exportação realizada com sucesso!", vbInformation + vbOKOnly, "ATENÇÃO"
            
        End If
    End If
    
Exit Sub

TrataErro:

    If XLB_ARQUIVOABERTO Then
        Close #1
    End If
    
    'ERRO 32755 OCORRE QUANDO O USUÁRIO CLICA EM CANCELAR NA CAIXA DE DIÁLOGO DE SALVAR O ARQUIVO.
    If Err.Number <> 32755 Then
        MsgBox "Ocorreu um erro inesperado. Entre em contato com o suporte. Detalhe do Erro: " & vbCrLf & Err.Description, vbCritical, "Erro"
    Else
        MsgBox "Você cancelou a exportação!", vbExclamation, "Aviso"
    End If
    
End Sub

Private Sub Form_Load()
    subManutencaoJanelasAtivas "I", "FrmExpDominio"
    
    dtpInicio.Value = Date
    dtpFim.Value = Date
    optNF.Value = True
End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub txtEmpresa_KeyPress(KeyAscii As Integer)
    If (KeyAscii >= 48 And KeyAscii <= 57) Or (KeyAscii = 8) Then
        'do nothing
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtEmpresa_LostFocus()
    txtEmpresa.Text = Format(txtEmpresa.Text, "000")
End Sub
