VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form FrmExpDominio 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Exportação para o Domínio"
   ClientHeight    =   3720
   ClientLeft      =   2520
   ClientTop       =   3435
   ClientWidth     =   7290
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
   ScaleHeight     =   3720
   ScaleWidth      =   7290
   StartUpPosition =   1  'CenterOwner
   Begin VB.OptionButton optNFS 
      Caption         =   "NF's de Serviço"
      Enabled         =   0   'False
      Height          =   495
      Left            =   3360
      TabIndex        =   12
      Top             =   1680
      Width           =   1575
   End
   Begin VB.OptionButton optLancamento 
      Caption         =   "Lançamentos Contábeis"
      Enabled         =   0   'False
      Height          =   495
      Left            =   5040
      TabIndex        =   10
      Top             =   1680
      Width           =   2055
   End
   Begin VB.OptionButton optNFE 
      Caption         =   "NF's de Entrada"
      Enabled         =   0   'False
      Height          =   495
      Left            =   1680
      TabIndex        =   9
      Top             =   1680
      Width           =   1575
   End
   Begin VB.CommandButton CmdExportar 
      Caption         =   "&Exportar"
      Enabled         =   0   'False
      Height          =   345
      Left            =   2280
      TabIndex        =   2
      Top             =   2400
      Width           =   1020
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   345
      Left            =   3360
      TabIndex        =   3
      Top             =   2400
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
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   6960
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1290
         TabIndex        =   0
         Top             =   285
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "dd/MM/yyyy"
         Format          =   10027009
         CurrentDate     =   43101
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   4320
         TabIndex        =   1
         Top             =   285
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "dd/MM/yyyy"
         Format          =   10027009
         CurrentDate     =   43101
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         Caption         =   "Fim:"
         Height          =   255
         Left            =   3840
         TabIndex        =   6
         Top             =   330
         Width           =   375
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         Caption         =   "Início:"
         Height          =   255
         Left            =   630
         TabIndex        =   5
         Top             =   330
         Width           =   735
      End
   End
   Begin MSComDlg.CommonDialog DlgSalvar 
      Left            =   6600
      Top             =   2880
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSDataListLib.DataCombo CboEmpresas 
      Bindings        =   "FrmExpDominio.frx":000C
      Height          =   315
      Left            =   1080
      TabIndex        =   13
      Top             =   1080
      Width           =   6015
      _ExtentX        =   10610
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "DESCCOMBO"
      BoundColumn     =   "empr_cd_empresa"
      Text            =   "CboEmpresas"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSAdodcLib.Adodc DatEmpresas 
      Height          =   330
      Left            =   5880
      Top             =   3480
      Visible         =   0   'False
      Width           =   2295
      _ExtentX        =   4048
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   1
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
      Caption         =   "DatEmpresas"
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
      Caption         =   "(*)  Para exportação de NF's de  Entrada ou NF's de Serviço, serão consideradas as datas de entrada das notas."
      Height          =   615
      Left            =   1200
      TabIndex        =   11
      Top             =   3000
      Width           =   4455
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
      TabIndex        =   8
      Top             =   1800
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
      TabIndex        =   7
      Top             =   1080
      Width           =   855
   End
End
Attribute VB_Name = "FrmExpDominio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim XLT_DOMEMP          As String               'Código da empresa no Dominio (800, ...)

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
        IIf(FunNulo(XLO_EXPORTACAO!VAL_ALIQUOTA) = "", "", (XLO_EXPORTACAO!VAL_ALIQUOTA)) & "|" & _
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
        XLT_DOMEMP & "|" & _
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

Private Sub CboEmpresas_Click(Area As Integer)

    If CboEmpresas.Text <> "" Then
    
        DatEmpresas.Recordset.Bookmark = CboEmpresas.SelectedItem
    
        If DatEmpresas.Recordset.Fields("domn_tx_ExpNFE") = "S" Then
            optNFE.Enabled = True
        Else
            optNFE.Enabled = False
        End If
        
        If DatEmpresas.Recordset.Fields("domn_tx_ExpNFS") = "S" Then
            optNFS.Enabled = True
        Else
            optNFS.Enabled = False
        End If
        
        If DatEmpresas.Recordset.Fields("domn_tx_ExpLanctos") = "S" Then
            optLancamento.Enabled = True
        Else
            optLancamento.Enabled = False
        End If
            
        CmdExportar.Enabled = True
        optNFS.Value = True

    End If

End Sub

Private Sub CmdExportar_Click()
    On Error GoTo TrataErro
    
    Dim XLT_CGCEMP          As String               'CGC da empresa sem áscara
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
    Dim XLT_AUX             As String               'String auxiliar
    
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

    XLB_EXPORTACAO = False
    XLB_ARQUIVOABERTO = False
    
    If CboEmpresas.Text = "" Then
        MsgBox "A empresa é um campo obrigatório.", vbInformation + vbOKOnly, "ATENÇÃO"
        Exit Sub
    End If
    
    If optNFS.Value = True Then
        XLT_TIPO_EXPORTACAO = "SAIDA"
    ElseIf optNFE.Value = True Then
        XLT_TIPO_EXPORTACAO = "ENTRADA"
    Else
        XLT_TIPO_EXPORTACAO = "LANCAMENTO"
    End If
    
    XLT_AUX = DatEmpresas.Recordset.Fields("empr_tx_CGC")
    XLT_CGCEMP = Mid(XLT_AUX, 1, 2) + Mid(XLT_AUX, 4, 3) + Mid(XLT_AUX, 8, 3) + Mid(XLT_AUX, 12, 4) + Mid(XLT_AUX, 17, 2)
    XLT_DOMEMP = Format(DatEmpresas.Recordset.Fields("domn_cd_Dominio"), "000")
    
    XLT_SQL = "SELECT COUNT(expf_cd_codigo) EXISTE FROM ExpFinDominio " & _
              " WHERE expf_dt_inicio >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
              "   AND expf_dt_fim    <= " & FunNuloData(dtpFim.Value, NomeSgbd) & _
              "   AND expf_cd_Dominio = " & DatEmpresas.Recordset.Fields("domn_cd_Dominio") & _
              "   AND expf_tx_tipo = '" & XLT_TIPO_EXPORTACAO & "'"
    
    SubQOpenRecordset XLO_VERIFICADATA, XLT_SQL, Estatico
    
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
    
        If optNFS.Value = True Then
        
            'CONTAS A RECEBER - NFs SAIDA / SERVIÇO
            XLT_SQL = "SELECT * FROM ConsFINExpFinDominio2 " & _
                      " WHERE NF = 'SERVICO' " & _
                      "   AND DAT_ENTRADA >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & _
                      "   AND DAT_ENTRADA <= " & FunNuloData(dtpFim.Value, NomeSgbd) & "" & _
                      "   AND COD_EMPRESA = " & DatEmpresas.Recordset.Fields("empr_cd_Empresa") & "" & _
                      " ORDER BY NF, NUM_DOCUMENTO"
                    
        ElseIf optNFE.Value = True Then
        
            'CONTAS A PAGAR - NFs ENTRADA
            XLT_SQL = "SELECT * FROM ConsFINExpFinDominio2 " & _
                      " WHERE NF = 'ENTRADA' " & _
                      "   AND DAT_ENTRADA >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & _
                      "   AND DAT_ENTRADA <= " & FunNuloData(dtpFim.Value, NomeSgbd) & "" & _
                      "   AND COD_EMPRESA = " & DatEmpresas.Recordset.Fields("empr_cd_Empresa") & "" & _
                      " ORDER BY NF, NUM_DOCUMENTO"
                    
        ElseIf optLancamento.Value = True Then
        
           'LANÇAMENTOS
            XLT_SQL = "pr_sel_FINExpFinDominioLancamento " & Format(FunNuloData(dtpInicio.Value, NomeSgbd), "MM/dd/yyyy") & ", " & Format(FunNuloData(dtpFim.Value, NomeSgbd), "MM/dd/yyy") & ", " & DatEmpresas.Recordset.Fields("empr_cd_Empresa") & ""
        
        End If
        
        SubQOpenRecordset XLO_EXPORTACAO, XLT_SQL, Estatico
        
        If (XLO_EXPORTACAO.EOF) Then
            XLO_EXPORTACAO.Close
            MsgBox "Não há registros para serem exportador no período escolhido", vbInformation, "Período sem dados"
        Else
            
'            If (optNFS.Value = True) Or (optNFE.Value = True) Then
'                DlgSalvar.FileName = "Exportação Domínio Notas Fiscais " + XLT_TIPO_EXPORTACAO + "_" + Replace(dtpInicio.Value, "/", "-") + " à " + Replace(dtpFim.Value, "/", "-")
'            Else
'                DlgSalvar.FileName = "Exportação Domínio Lancamentos_" + Replace(dtpInicio.Value, "/", "-") + " à " + Replace(dtpFim.Value, "/", "-")
'            End If

            XLT_AUX = "Exportação_Domínio_" + XLT_DOMEMP + "_" + XLT_TIPO_EXPORTACAO + "_" + Replace(dtpInicio.Value, "/", "-") + "_a_" + Replace(dtpFim.Value, "/", "-")
            DlgSalvar.Filter = "Text (*.txt)|*.txt"
            DlgSalvar.FileName = XLT_AUX
            DlgSalvar.DialogTitle = "Arquivo de Exportação para o Domínio"
            DlgSalvar.InitDir = XGT_LOCALARQ
            DlgSalvar.CancelError = True
            DlgSalvar.ShowSave
                        
'            If DlgSalvar.FileName <> "" Then
'                XGT_LOCALARQ = DlgSalvar.FileName
'            Else
'                If (optNFS.Value = True) Or (optNFE.Value = True) Then
'                    XGT_LOCALARQ = "Exportação Domínio Notas Fiscais " + XLT_TIPO_EXPORTACAO + "_" + Replace(dtpInicio.Value, "/", "-") + " à " + Replace(dtpFim.Value, "/", "-")
'                Else
'                    XGT_LOCALARQ = "Exportação Domínio Lancamentos_" + Replace(dtpInicio.Value, "/", "-") + " à " + Replace(dtpFim.Value, "/", "-")
'                End If
'            End If
            
            If DlgSalvar.FileName <> "" Then
                XGT_LOCALARQ = DlgSalvar.FileName
            Else
                XGT_LOCALARQ = XLT_AUX
            End If
                        
            XGT_ARQUIVO = DlgSalvar.FileTitle
            
            Open XGT_LOCALARQ For Output As #1
            XLB_ARQUIVOABERTO = True
                    
            
            '********** IDENTIFICADOR DA EMPRESA **********
            Print #1, "0000" & "|" & IIf(XLT_CGCEMP = "", Space(14), Right(XLT_CGCEMP, 14) & Space(14 - Len(Right(XLT_CGCEMP, 14)))) & "|"
            
            
            XLO_EXPORTACAO.MoveFirst
            
            If (optNFS.Value = True) Or (optNFE.Value = True) Then
            
                While Not XLO_EXPORTACAO.EOF
                                 
                    '
                    ' Bloco #1 - executa somente 1 vez para cada NF que retorne em XLO_EXPORTACAO
                    ' Cria as linhas 1000, 1020, ... e 3000, 3020, ...
                    ' -------------------------------------------------------------------------------------------------------------
                    
                    'If XLO_EXPORTACAO!NUM_DOCUMENTO <> DOCUMENTO And XLO_EXPORTACAO!VAL_CONTABIL <> VAL_CONTABIL Then
                    If XLO_EXPORTACAO!NUM_DOCUMENTO <> DOCUMENTO Then
                    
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
                        Else
                            Print #1, REGISTRO3300(XLO_EXPORTACAO)
                        End If
                        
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
            
            XLT_SQL = "INSERT INTO ExpFinDominio (" & _
                      "expf_tx_descricao, expf_dt_inicio, expf_dt_fim, expf_tx_tipo, expf_dt_operacao, expf_cd_Dominio" & _
                      ") VALUES (" & _
                      "'Exportacao Dominio - " & dtpInicio.Value & " - " & dtpFim.Value & "', " & _
                      "'" & Format(dtpInicio.Value, "MM-dd-yyyy") & "', " & _
                      "'" & Format(dtpFim.Value, "MM-dd-yyyy") & "', " & _
                      "'" & XLT_TIPO_EXPORTACAO & "', " & _
                      "'" & Format$(Now, "yyyy/MM/dd HH:mm:ss") & "', " & _
                      " " & DatEmpresas.Recordset.Fields("domn_cd_Dominio") & ")"


            Conexao.Execute (XLT_SQL)
            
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

    Dim XLT_SQL As String
    
    subManutencaoJanelasAtivas "I", "FrmExpDominio"
    
    XLT_SQL = "SELECT * FROM ConsGENEmpresaDominioCombo ORDER BY empr_cd_Empresa"
    subConectarControleDadosNV DatEmpresas, XLT_SQL, Estatico
    
    dtpInicio.Value = Date
    dtpFim.Value = Date
    
End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

