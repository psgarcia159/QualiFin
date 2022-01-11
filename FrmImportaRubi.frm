VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmImportaRubi 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Importação Folha Rubi"
   ClientHeight    =   9225
   ClientLeft      =   9165
   ClientTop       =   330
   ClientWidth     =   12825
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9225
   ScaleWidth      =   12825
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraRegime 
      Caption         =   "Regime"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   120
      TabIndex        =   38
      Top             =   0
      Width           =   3015
      Begin VB.OptionButton optCompetencia 
         Caption         =   "Competência"
         Height          =   255
         Left            =   1560
         TabIndex        =   40
         Top             =   240
         Width           =   1335
      End
      Begin VB.OptionButton optCaixa 
         Caption         =   "Caixa"
         Height          =   255
         Left            =   240
         TabIndex        =   39
         Top             =   240
         Value           =   -1  'True
         Width           =   735
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Odonto"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   120
      TabIndex        =   32
      Top             =   3720
      Width           =   12615
      Begin MSAdodcLib.Adodc datCCOdontoOrigemCusto 
         Height          =   330
         Left            =   11040
         Top             =   240
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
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
         Caption         =   ""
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
      Begin MSAdodcLib.Adodc datCCOdontoDestinoCusto 
         Height          =   330
         Left            =   11040
         Top             =   480
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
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
         Caption         =   ""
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
      Begin MSMask.MaskEdBox txtCCOdontoOrigemCusto 
         Height          =   330
         Left            =   1050
         TabIndex        =   33
         Top             =   240
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   9
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo cboCCOdontoOrigemCusto 
         Bindings        =   "FrmImportaRubi.frx":0000
         Height          =   330
         Left            =   1980
         TabIndex        =   34
         Top             =   240
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
         Text            =   "cboCCOdontoOrigemCusto"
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
      Begin MSMask.MaskEdBox txtCCOdontoDestinoCusto 
         Height          =   330
         Left            =   7320
         TabIndex        =   35
         Top             =   240
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   10
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo cboCCOdontoDestinoCusto 
         Bindings        =   "FrmImportaRubi.frx":0025
         Height          =   330
         Left            =   8280
         TabIndex        =   36
         Top             =   240
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
         Text            =   "cboCCOdontoDestinoCusto"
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
      Begin MSAdodcLib.Adodc datCCOdontoOrigemDespesa 
         Height          =   330
         Left            =   11040
         Top             =   720
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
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
         Caption         =   ""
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
      Begin MSAdodcLib.Adodc datCCOdontoDestinoDespesa 
         Height          =   330
         Left            =   11040
         Top             =   960
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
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
         Caption         =   ""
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
      Begin MSMask.MaskEdBox txtCCOdontoOrigemDespesa 
         Height          =   330
         Left            =   1050
         TabIndex        =   47
         Top             =   720
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   9
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo cboCCOdontoOrigemDespesa 
         Bindings        =   "FrmImportaRubi.frx":004B
         Height          =   330
         Left            =   1980
         TabIndex        =   48
         Top             =   720
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
         Text            =   "cboCCOdontoOrigemDespesa"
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
      Begin MSMask.MaskEdBox txtCCOdontoDestinoDespesa 
         Height          =   330
         Left            =   7320
         TabIndex        =   49
         Top             =   720
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   10
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo cboCCOdontoDestinoDespesa 
         Bindings        =   "FrmImportaRubi.frx":0072
         Height          =   330
         Left            =   8280
         TabIndex        =   50
         Top             =   720
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
         Text            =   "cboCCOdontoDestinoDespesa"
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
      Begin VB.Label Label8 
         Caption         =   "C/C Origem Custo:"
         Height          =   390
         Left            =   120
         TabIndex        =   53
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label Label11 
         Caption         =   "C/C Destino Despesa:"
         Height          =   390
         Left            =   6360
         TabIndex        =   52
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Label10 
         Caption         =   "C/C Origem Despesa:"
         Height          =   390
         Left            =   120
         TabIndex        =   51
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Label7 
         Caption         =   "C/C Destino Custo:"
         Height          =   390
         Left            =   6360
         TabIndex        =   37
         Top             =   240
         Width           =   1335
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Médicas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   120
      TabIndex        =   25
      Top             =   2400
      Width           =   12615
      Begin MSAdodcLib.Adodc datCCMedicasDestinoCusto 
         Height          =   330
         Left            =   11040
         Top             =   480
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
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
         Caption         =   ""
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
      Begin MSAdodcLib.Adodc datCCMedicasOrigemCusto 
         Height          =   330
         Left            =   11040
         Top             =   240
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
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
         Caption         =   ""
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
      Begin MSMask.MaskEdBox txtCCMedicasOrigemCusto 
         Height          =   330
         Left            =   1050
         TabIndex        =   26
         Top             =   240
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   8
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo cboCCMedicasOrigemCusto 
         Bindings        =   "FrmImportaRubi.frx":009A
         Height          =   330
         Left            =   1980
         TabIndex        =   27
         Top             =   240
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
         Text            =   "cboCCMedicasOrigemCusto"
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
      Begin MSMask.MaskEdBox txtCCMedicasDestinoCusto 
         Height          =   330
         Left            =   7320
         TabIndex        =   29
         Top             =   240
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   10
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo cboCCMedicasDestinoCusto 
         Bindings        =   "FrmImportaRubi.frx":00C0
         Height          =   330
         Left            =   8280
         TabIndex        =   30
         Top             =   240
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
         Text            =   "cboCCMedicasDestinoCusto"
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
      Begin MSAdodcLib.Adodc datCCMedicasDestinoDespesa 
         Height          =   330
         Left            =   11040
         Top             =   960
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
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
         Caption         =   ""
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
      Begin MSAdodcLib.Adodc datCCMedicasOrigemDespesa 
         Height          =   330
         Left            =   11040
         Top             =   720
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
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
         Caption         =   ""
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
      Begin MSMask.MaskEdBox txtCCMedicasOrigemDespesa 
         Height          =   330
         Left            =   1050
         TabIndex        =   41
         Top             =   720
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   8
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo cboCCMedicasOrigemDespesa 
         Bindings        =   "FrmImportaRubi.frx":00E7
         Height          =   330
         Left            =   1980
         TabIndex        =   42
         Top             =   720
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
         Text            =   "cboCCMedicasOrigemDespesa"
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
      Begin MSMask.MaskEdBox txtCCMedicasDestinoDespesa 
         Height          =   330
         Left            =   7320
         TabIndex        =   43
         Top             =   720
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   10
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo cboCCMedicasDestinoDespesa 
         Bindings        =   "FrmImportaRubi.frx":010F
         Height          =   330
         Left            =   8280
         TabIndex        =   44
         Top             =   720
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
         Text            =   "cboCCMedicasDestinoDespesa"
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
      Begin VB.Label Label9 
         Caption         =   "C/C Origem Despesa:"
         Height          =   390
         Left            =   120
         TabIndex        =   46
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "C/C Destino Despesa:"
         Height          =   390
         Left            =   6360
         TabIndex        =   45
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Label6 
         Caption         =   "C/C Destino Custo:"
         Height          =   390
         Left            =   6360
         TabIndex        =   31
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label Label5 
         Caption         =   "C/C Origem Custo:"
         Height          =   390
         Left            =   120
         TabIndex        =   28
         Top             =   240
         Width           =   1215
      End
   End
   Begin VB.CommandButton CmdExport 
      Height          =   330
      Left            =   120
      Picture         =   "FrmImportaRubi.frx":0138
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   8280
      Width           =   375
   End
   Begin VB.Frame fraNumeroProvisao 
      Caption         =   "Número da Provisão"
      Height          =   520
      Left            =   10080
      TabIndex        =   21
      Top             =   0
      Width           =   2655
      Begin VB.Label lblNumeroProvisao 
         Caption         =   "0"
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
         Left            =   240
         TabIndex        =   22
         Top             =   240
         Width           =   2175
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "IRRF funcionários"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   120
      TabIndex        =   14
      Top             =   1560
      Width           =   12615
      Begin VB.TextBox txtCCProvisaoIRRFSalariosOrigem 
         Height          =   315
         Left            =   1050
         MaxLength       =   7
         TabIndex        =   16
         Top             =   300
         Width           =   855
      End
      Begin VB.TextBox txtCCProvisaoIRRFSalariosDestino 
         Height          =   315
         Left            =   7320
         MaxLength       =   7
         TabIndex        =   15
         Top             =   300
         Width           =   855
      End
      Begin MSDataListLib.DataCombo cboCCProvisaoIRRFSalariosOrigem 
         Bindings        =   "FrmImportaRubi.frx":02E7
         Height          =   315
         Left            =   1980
         TabIndex        =   17
         Top             =   300
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "coco_cd_codigo"
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo cboCCProvisaoIRRFSalariosDestino 
         Bindings        =   "FrmImportaRubi.frx":0315
         Height          =   315
         Left            =   8280
         TabIndex        =   18
         Top             =   300
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "coco_cd_codigo"
         Text            =   ""
      End
      Begin MSAdodcLib.Adodc datCCProvisaoIRRFSalariosOrigem 
         Height          =   330
         Left            =   11040
         Top             =   480
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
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
         Caption         =   ""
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
      Begin MSAdodcLib.Adodc datCCProvisaoIRRFSalariosDestino 
         Height          =   330
         Left            =   11040
         Top             =   240
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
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
         Caption         =   ""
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
      Begin VB.Label Label2 
         Caption         =   "C/C Destino:"
         Height          =   255
         Left            =   6360
         TabIndex        =   20
         Top             =   360
         Width           =   975
      End
      Begin VB.Label Label4 
         Caption         =   "C/C Origem:"
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   360
         Width           =   975
      End
   End
   Begin VB.Frame Frame8 
      Caption         =   "INSS funcionários"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   120
      TabIndex        =   7
      Top             =   720
      Width           =   12615
      Begin VB.TextBox txtCCProvisaoINSSSalariosDestino 
         Height          =   315
         Left            =   7320
         MaxLength       =   7
         TabIndex        =   9
         Top             =   300
         Width           =   855
      End
      Begin VB.TextBox txtCCProvisaoINSSSalariosOrigem 
         Height          =   315
         Left            =   1050
         MaxLength       =   7
         TabIndex        =   8
         Top             =   300
         Width           =   855
      End
      Begin MSDataListLib.DataCombo cboCCProvisaoINSSSalariosOrigem 
         Bindings        =   "FrmImportaRubi.frx":0344
         Height          =   315
         Left            =   1980
         TabIndex        =   10
         Top             =   300
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "coco_cd_codigo"
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo cboCCProvisaoINSSSalariosDestino 
         Bindings        =   "FrmImportaRubi.frx":0372
         Height          =   315
         Left            =   8280
         TabIndex        =   11
         Top             =   300
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "coco_cd_codigo"
         Text            =   ""
      End
      Begin MSAdodcLib.Adodc datCCProvisaoINSSSalariosOrigem 
         Height          =   330
         Left            =   11040
         Top             =   480
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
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
         Caption         =   ""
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
      Begin MSAdodcLib.Adodc datCCProvisaoINSSSalariosDestino 
         Height          =   330
         Left            =   11040
         Top             =   240
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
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
         Caption         =   ""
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
      Begin VB.Label Label20 
         Caption         =   "C/C Origem:"
         Height          =   255
         Left            =   120
         TabIndex        =   13
         Top             =   360
         Width           =   975
      End
      Begin VB.Label Label19 
         Caption         =   "C/C Destino:"
         Height          =   255
         Left            =   6360
         TabIndex        =   12
         Top             =   360
         Width           =   975
      End
   End
   Begin VB.CommandButton cmdImportarDados 
      Caption         =   "Importar Dados"
      Height          =   495
      Left            =   9240
      TabIndex        =   2
      Top             =   8640
      Width           =   1095
   End
   Begin VB.CommandButton cmdGravar 
      Caption         =   "Gravar"
      Height          =   495
      Left            =   10440
      TabIndex        =   1
      Top             =   8640
      Width           =   1095
   End
   Begin VB.CommandButton cmdSair 
      Caption         =   "Sair"
      Height          =   495
      Left            =   11640
      TabIndex        =   0
      Top             =   8640
      Width           =   1095
   End
   Begin MSComCtl2.DTPicker dtpProvisao 
      Height          =   315
      Left            =   5400
      TabIndex        =   6
      Top             =   240
      Width           =   1275
      _ExtentX        =   2249
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "MM/yyyy"
      Format          =   153419779
      CurrentDate     =   37460
   End
   Begin MSAdodcLib.Adodc adoFolhaRubi 
      Height          =   330
      Left            =   600
      Top             =   8280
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
      Caption         =   "adoFolhaRubi"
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
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   8640
      Top             =   8640
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin TrueOleDBGrid70.TDBGrid tdbgFolhaRubi 
      Height          =   3135
      Left            =   120
      TabIndex        =   23
      Top             =   5040
      Width           =   12615
      _ExtentX        =   22251
      _ExtentY        =   5530
      _LayoutType     =   4
      _RowHeight      =   25
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Centro de Resultado"
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Retido INSS"
      Columns(1).DataField=   ""
      Columns(1).NumberFormat=   "Standard"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Retido IRRF"
      Columns(2).DataField=   ""
      Columns(2).NumberFormat=   "Standard"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Retido Médicas"
      Columns(3).DataField=   ""
      Columns(3).NumberFormat=   "Standard"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Retido Odonto"
      Columns(4).DataField=   ""
      Columns(4).NumberFormat=   "Standard"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Codigo CR"
      Columns(5).DataField=   ""
      Columns(5).NumberFormat=   "Standard"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   6
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectors=   0   'False
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=6"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=9551"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=9472"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=528"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).AllowFocus=0"
      Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(9)=   "Column(0)._MinWidth=113"
      Splits(0)._ColumnProps(10)=   "Column(1).Width=2910"
      Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=2831"
      Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=18"
      Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(16)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(17)=   "Column(2).Width=2963"
      Splits(0)._ColumnProps(18)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._WidthInPix=2884"
      Splits(0)._ColumnProps(20)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(21)=   "Column(2)._ColStyle=18"
      Splits(0)._ColumnProps(22)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(23)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(24)=   "Column(3).Width=3307"
      Splits(0)._ColumnProps(25)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(26)=   "Column(3)._WidthInPix=3228"
      Splits(0)._ColumnProps(27)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(28)=   "Column(3)._ColStyle=18"
      Splits(0)._ColumnProps(29)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(30)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(31)=   "Column(4).Width=2646"
      Splits(0)._ColumnProps(32)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(33)=   "Column(4)._WidthInPix=2566"
      Splits(0)._ColumnProps(34)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(35)=   "Column(4)._ColStyle=18"
      Splits(0)._ColumnProps(36)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(37)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(38)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(39)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(40)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(41)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(42)=   "Column(5)._ColStyle=20"
      Splits(0)._ColumnProps(43)=   "Column(5).Visible=0"
      Splits(0)._ColumnProps(44)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(45)=   "Column(5).Order=6"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   3
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      ColumnFooters   =   -1  'True
      DataMode        =   4
      DefColWidth     =   0
      HeadLines       =   2
      FootLines       =   2
      MultipleLines   =   0
      CellTipsWidth   =   0
      MultiSelect     =   2
      DeadAreaBackColor=   12632256
      RowDividerColor =   12632256
      RowSubDividerColor=   12632256
      DirectionAfterEnter=   1
      MaxRows         =   250000
      ViewColumnCaptionWidth=   0
      ViewColumnWidth =   0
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
      _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=42,.bold=0,.fontsize=825,.italic=0"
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
      _StyleDefs(24)  =   "Splits(0).Style:id=29,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=128,.parent=4"
      _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=30,.parent=2"
      _StyleDefs(27)  =   "Splits(0).FooterStyle:id=31,.parent=3"
      _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=32,.parent=5"
      _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=124,.parent=6"
      _StyleDefs(30)  =   "Splits(0).EditorStyle:id=123,.parent=7"
      _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=125,.parent=8"
      _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=126,.parent=9"
      _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=127,.parent=10"
      _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=129,.parent=11"
      _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=130,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=134,.parent=29,.alignment=0"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=131,.parent=30,.alignment=2"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=132,.parent=31,.bold=-1,.fontsize=825"
      _StyleDefs(39)  =   ":id=132,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(40)  =   ":id=132,.fontname=MS Sans Serif"
      _StyleDefs(41)  =   "Splits(0).Columns(0).EditorStyle:id=133,.parent=123"
      _StyleDefs(42)  =   "Splits(0).Columns(1).Style:id=254,.parent=29,.alignment=1"
      _StyleDefs(43)  =   "Splits(0).Columns(1).HeadingStyle:id=251,.parent=30"
      _StyleDefs(44)  =   "Splits(0).Columns(1).FooterStyle:id=252,.parent=31,.namedParent=35,.bold=-1"
      _StyleDefs(45)  =   ":id=252,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(46)  =   ":id=252,.fontname=MS Sans Serif"
      _StyleDefs(47)  =   "Splits(0).Columns(1).EditorStyle:id=253,.parent=123"
      _StyleDefs(48)  =   "Splits(0).Columns(2).Style:id=16,.parent=29,.alignment=1"
      _StyleDefs(49)  =   "Splits(0).Columns(2).HeadingStyle:id=13,.parent=30"
      _StyleDefs(50)  =   "Splits(0).Columns(2).FooterStyle:id=14,.parent=31,.namedParent=35,.bold=-1"
      _StyleDefs(51)  =   ":id=14,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(52)  =   ":id=14,.fontname=MS Sans Serif"
      _StyleDefs(53)  =   "Splits(0).Columns(2).EditorStyle:id=15,.parent=123"
      _StyleDefs(54)  =   "Splits(0).Columns(3).Style:id=20,.parent=29,.alignment=1"
      _StyleDefs(55)  =   "Splits(0).Columns(3).HeadingStyle:id=17,.parent=30"
      _StyleDefs(56)  =   "Splits(0).Columns(3).FooterStyle:id=18,.parent=31,.namedParent=35"
      _StyleDefs(57)  =   "Splits(0).Columns(3).EditorStyle:id=19,.parent=123"
      _StyleDefs(58)  =   "Splits(0).Columns(4).Style:id=24,.parent=29,.alignment=1"
      _StyleDefs(59)  =   "Splits(0).Columns(4).HeadingStyle:id=21,.parent=30"
      _StyleDefs(60)  =   "Splits(0).Columns(4).FooterStyle:id=22,.parent=31,.namedParent=35"
      _StyleDefs(61)  =   "Splits(0).Columns(4).EditorStyle:id=23,.parent=123"
      _StyleDefs(62)  =   "Splits(0).Columns(5).Style:id=266,.parent=29"
      _StyleDefs(63)  =   "Splits(0).Columns(5).HeadingStyle:id=263,.parent=30"
      _StyleDefs(64)  =   "Splits(0).Columns(5).FooterStyle:id=264,.parent=31"
      _StyleDefs(65)  =   "Splits(0).Columns(5).EditorStyle:id=265,.parent=123"
      _StyleDefs(66)  =   "Named:id=33:Normal"
      _StyleDefs(67)  =   ":id=33,.parent=0"
      _StyleDefs(68)  =   "Named:id=34:Heading"
      _StyleDefs(69)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(70)  =   ":id=34,.wraptext=-1"
      _StyleDefs(71)  =   "Named:id=35:Footing"
      _StyleDefs(72)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H80000005&,.fgcolor=&H80000012&"
      _StyleDefs(73)  =   ":id=35,.bold=-1,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(74)  =   ":id=35,.fontname=MS Sans Serif"
      _StyleDefs(75)  =   "Named:id=36:Selected"
      _StyleDefs(76)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(77)  =   "Named:id=37:Caption"
      _StyleDefs(78)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(79)  =   "Named:id=38:HighlightRow"
      _StyleDefs(80)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(81)  =   "Named:id=39:EvenRow"
      _StyleDefs(82)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(83)  =   "Named:id=40:OddRow"
      _StyleDefs(84)  =   ":id=40,.parent=33"
      _StyleDefs(85)  =   "Named:id=41:RecordSelector"
      _StyleDefs(86)  =   ":id=41,.parent=34"
      _StyleDefs(87)  =   "Named:id=42:FilterBar"
      _StyleDefs(88)  =   ":id=42,.parent=33"
   End
   Begin VB.Label lblData 
      Caption         =   "Mês do Pagamento:"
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
      Left            =   3360
      TabIndex        =   5
      Top             =   315
      Width           =   1965
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "Total Geral:"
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
      Left            =   9360
      TabIndex        =   4
      Top             =   8280
      Width           =   1575
   End
   Begin VB.Label lblTotalGeralProvisao 
      Alignment       =   1  'Right Justify
      Caption         =   "0,00"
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
      Left            =   10920
      TabIndex        =   3
      Top             =   8280
      Width           =   1815
   End
End
Attribute VB_Name = "FrmImportaRubi"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim XFV_FOLHARUBI As New XArrayDB

Const GRID_CR = 0
Const GRID_VALORRETIDOINSS = 1
Const GRID_VALORRETIDOIRRF = 2
Const GRID_VALORRETIDOMEDICAS = 3
Const GRID_VALORRETIDOODONTO = 4
Const GRID_CODIGOCR = 5

Private Function LerBancoDados() As Double
    Dim XLI_I As Integer
    Dim XLI_COLUNA As Integer
    Dim XLI_LINHA As Integer
    Dim XLD_TOTALLINHA As Double
    Dim XLD_INICIO As Date
    Dim XLD_FIM As Date
    Dim XLD_VALORRETIDOINSS As Double
    Dim XLD_VALORRETIDOIRRF As Double
    Dim XLD_VALORRETIDOMEDICAS As Double
    Dim XLD_VALORRETIDOODONTO As Double
    Dim XLD_TOTALGERAL As Double
    
    XLD_VALORRETIDOINSS = 0
    XLD_VALORRETIDOIRRF = 0
    XLD_VALORRETIDOMEDICAS = 0
    XLD_VALORRETIDOODONTO = 0
    XLD_TOTALGERAL = 0
    
    If optCaixa.Value Then
        subCarregaDadosNV adoFolhaRubi, "", "", "", "EXEC sp_ImportaFolhaRubi @empresa = " & CStr(PCodEmpresa) & ", @competencia = " & FunNuloData(DateAdd("d", -1, CDate("01/" & Format(dtpProvisao.Value, "MM/yyyy"))), "Sql Server")
    Else
        subCarregaDadosNV adoFolhaRubi, "", "", "", "EXEC sp_ImportaFolhaRubi @empresa = " & CStr(PCodEmpresa) & ", @competencia = " & FunNuloData(DateAdd("d", -1, DateAdd("m", 1, CDate("01/" & Format(dtpProvisao.Value, "MM/yyyy")))), "Sql Server")
    End If
    'subCarregaDadosNV adoFolhaRubi, "", "", "", "EXEC sp_ImportaFolhaRubi @empresa = " & CStr(PCodEmpresa) & ", @competencia = " & FunNuloData(CDate("01/" & Format(dtpProvisao.Value, "MM/yyyy")), "Sql Server")
    If Not adoFolhaRubi.Recordset.EOF And Not adoFolhaRubi.Recordset.BOF Then
        adoFolhaRubi.Recordset.MoveFirst
    End If

    XLI_I = 0
    While Not adoFolhaRubi.Recordset.EOF

        If XFV_FOLHARUBI.UpperBound(1) <> 0 Or XFV_FOLHARUBI(0, 0) <> Empty Then
           XFV_FOLHARUBI.Insert 1, XFV_FOLHARUBI.UpperBound(1) + 1
        End If

        XLI_LINHA = XFV_FOLHARUBI.UpperBound(1)
        For XLI_COLUNA = 0 To GRID_CODIGOCR

                If (XLI_COLUNA = GRID_CODIGOCR) Then
                    XFV_FOLHARUBI(XLI_LINHA, GRID_CODIGOCR) = CStr(adoFolhaRubi.Recordset("CRId"))
                ElseIf (XLI_COLUNA = GRID_CR) Then
                    XFV_FOLHARUBI(XLI_LINHA, GRID_CR) = adoFolhaRubi.Recordset("CRCodigo") & " - " & adoFolhaRubi.Recordset("CRDescricao")
                ElseIf (XLI_COLUNA = GRID_VALORRETIDOINSS) Then
                     XFV_FOLHARUBI(XLI_LINHA, GRID_VALORRETIDOINSS) = CDbl(adoFolhaRubi.Recordset("INSSRetido"))
                     XLD_VALORRETIDOINSS = XLD_VALORRETIDOINSS + XFV_FOLHARUBI(XLI_LINHA, GRID_VALORRETIDOINSS)
                ElseIf (XLI_COLUNA = GRID_VALORRETIDOIRRF) Then
                     XFV_FOLHARUBI(XLI_LINHA, GRID_VALORRETIDOIRRF) = CDbl(adoFolhaRubi.Recordset("IRRFRetido"))
                     XLD_VALORRETIDOIRRF = XLD_VALORRETIDOIRRF + XFV_FOLHARUBI(XLI_LINHA, GRID_VALORRETIDOIRRF)
                ElseIf (XLI_COLUNA = GRID_VALORRETIDOMEDICAS) Then
                     XFV_FOLHARUBI(XLI_LINHA, GRID_VALORRETIDOMEDICAS) = CDbl(adoFolhaRubi.Recordset("MedicasRetido"))
                     XLD_VALORRETIDOMEDICAS = XLD_VALORRETIDOMEDICAS + XFV_FOLHARUBI(XLI_LINHA, GRID_VALORRETIDOMEDICAS)
                ElseIf (XLI_COLUNA = GRID_VALORRETIDOODONTO) Then
                     XFV_FOLHARUBI(XLI_LINHA, GRID_VALORRETIDOODONTO) = CDbl(adoFolhaRubi.Recordset("OdontoRetido"))
                     XLD_VALORRETIDOODONTO = XLD_VALORRETIDOODONTO + XFV_FOLHARUBI(XLI_LINHA, GRID_VALORRETIDOODONTO)
                End If
        Next

        adoFolhaRubi.Recordset.MoveNext
    Wend
    adoFolhaRubi.Recordset.Close
    
    XLD_TOTALGERAL = XLD_TOTALGERAL + XLD_VALORRETIDOINSS + XLD_VALORRETIDOIRRF + XLD_VALORRETIDOMEDICAS + XLD_VALORRETIDOODONTO

    tdbgFolhaRubi.Columns(GRID_CR).FooterText = "TOTAL"
    tdbgFolhaRubi.Columns(GRID_VALORRETIDOINSS).FooterText = CStr(FormatNumber(XLD_VALORRETIDOINSS, 2, True, True, True))
    tdbgFolhaRubi.Columns(GRID_VALORRETIDOIRRF).FooterText = CStr(FormatNumber(XLD_VALORRETIDOIRRF, 2, True, True, True))
    tdbgFolhaRubi.Columns(GRID_VALORRETIDOMEDICAS).FooterText = CStr(FormatNumber(XLD_VALORRETIDOMEDICAS, 2, True, True, True))
    tdbgFolhaRubi.Columns(GRID_VALORRETIDOODONTO).FooterText = CStr(FormatNumber(XLD_VALORRETIDOODONTO, 2, True, True, True))

    LerBancoDados = XLD_TOTALGERAL
End Function

Private Sub InsereProvisaoINSSRetidoFuncionarios(HistoricoProvisao As String, ColunaProvisao As Integer, NumeroProvisao As Integer, Lote As Integer, ContaCorrenteOrigem As Integer, ContaCorrenteDestino As Integer, ValorProvisao As Double, TipoDocumentoPagar As Integer, TipoDocumentoReceber As Integer)
       
        Dim XLI_I As Integer
        Dim XLI_J As Integer
        Dim XLI_FATURA As Long
        Dim XLI_IDNOTAFISCAL As Long
        Dim XLI_IDDUPLICATA As Long
        Dim XLI_CONTACONTABILORIGEM As Integer
        Dim XLI_CONTACONTABILDESTINO As Integer
        Dim XLO_RS As ADODB.Recordset
        Dim XLI_DISTRIBUIDO As Integer
        Dim XLO_CR As ADODB.Recordset
          
        SubQOpenRecordset XLO_RS, "SELECT coco_cd_codigo, plco_cd_Conta FROM ContasCorrente WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & " AND coco_cd_codigo IN (" & ContaCorrenteOrigem & ", " & ContaCorrenteDestino & ")", Estatico
        While Not XLO_RS.EOF
            If XLO_RS!coco_cd_codigo = ContaCorrenteOrigem Then
                XLI_CONTACONTABILORIGEM = XLO_RS!plco_cd_conta
'            ElseIf XLO_RS!coco_cd_codigo = ContaCorrenteDestino Then
'                XLI_CONTACONTABILDESTINO = IIf(PEmpresa = "QUALIDADOS CONSULTORIA E SISTEMAS LTDA", 340, 919)
            End If
            XLO_RS.MoveNext
        Wend
        XLO_RS.Close
        
        For XLI_I = 0 To 1 Step 1
            SubQOpenRecordset XLO_RS, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
            XLO_RS.AddNew
            
            XLI_FATURA = FunPegaGuardaUltimo("F")
            XLO_RS!nofi_dt_emissao = Format$(dtpProvisao.Value, "DD/MM/YY")
            
            If XLI_I = 0 Then
                XLO_RS!nofi_tx_tipomov = "S"
            Else
                XLO_RS!nofi_tx_tipomov = "E"
            End If
            
            XLO_RS!nofi_tx_status = "R"
            XLO_RS!nofi_nr_documento = Format(FunPegaGuardaUltimo("D"), "A000000000")
            XLO_RS!nofi_nr_provisao = NumeroProvisao
            XLO_RS!focl_cd_forncli = Null
            XLO_RS!nofi_tx_serie = "U"
            
            If XLI_I = 0 Then
                XLO_RS!tido_cd_TipoDoc = TipoDocumentoPagar
            Else
                XLO_RS!tido_cd_TipoDoc = TipoDocumentoReceber
            End If
            
            XLO_RS!nofi_dt_entrada = Format$(dtpProvisao.Value, "DD/MM/YY")
            XLO_RS!nofi_tx_historico = "TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY")
            XLO_RS!nofi_vl_valor = ValorProvisao
            
            XLI_DISTRIBUIDO = 0
            
            Dim i As Integer
            For i = 0 To XFV_FOLHARUBI.UpperBound(1)
                If CDbl(XFV_FOLHARUBI(i, ColunaProvisao)) > 0 Then
                    XLI_DISTRIBUIDO = XLI_DISTRIBUIDO + 1
                End If
            Next i
            
            If (XLI_DISTRIBUIDO > 1) Then
                XLO_RS!nofi_tx_distribuir = "S"
            Else
                XLO_RS!nofi_tx_distribuir = "N"
            End If
            
            XLO_RS!nofi_nr_fatura = XLI_FATURA
            XLO_RS!nofi_tx_tipofatura = "1"
            XLO_RS!empr_cd_empresa = PCodEmpresa
            
            XLO_RS.Update
            XLI_IDNOTAFISCAL = XLO_RS!nofi_cd_notafiscal
            XLO_RS.Close
           
            XLI_J = 0
            While XLI_J <= XFV_FOLHARUBI.UpperBound(1)
                    If (CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)) <> 0) Then
                    
                        SubQOpenRecordset XLO_CR, "SELECT cere_tx_classe FROM CentroResultados WHERE cere_cd_Pcr = '" & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & "' AND empr_cd_Empresa = " & CStr(PCodEmpresa) & "", Dinamico
                        
                        Conexao.Execute "INSERT INTO DISTRIBUICAO " & _
                                "(" & _
                                "    plco_cd_Conta, " & _
                                "    cere_cd_Pcr, " & _
                                "    nofi_cd_notafiscal, " & _
                                "    dist_vl_valor, " & _
                                "    dist_vl_GlosaDevolucao, " & _
                                "    iden_cd_Projeto " & _
                                ") " & _
                                "VALUES " & _
                                "( " & _
                                "    " & IIf(XLO_CR!cere_tx_classe = "R", 1997, 340) & ", " & _
                                "    " & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & ", " & _
                                "    " & XLI_IDNOTAFISCAL & ", " & _
                                "    " & Replace(CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)), ",", ".") & ", " & _
                                "    0, " & _
                                "    NULL " & _
                                ")"
                    End If
                     
                XLI_J = XLI_J + 1
            Wend
            
            SubQOpenRecordset XLO_RS, "SELECT * FROM Duplicatas WHERE dupl_cd_duplicata = -1", Dinamico
            XLO_RS.AddNew
            
            XLO_RS!dupl_nr_duplicata = "U"
            XLO_RS!dupl_dt_vencimento = Format$(dtpProvisao.Value, "DD/MM/YY")
            XLO_RS!dupl_vl_GlosaDevolucao = 0
            XLO_RS!dupl_vl_valor = ValorProvisao
            XLO_RS!dupl_tx_status = "R"
            XLO_RS!dupl_tx_tipopagrec = "4"
            XLO_RS!dupl_tx_docpagrec = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
            If (XLI_I = 0) Then
                XLO_RS!coco_cd_codigo = ContaCorrenteOrigem
            Else
                XLO_RS!coco_cd_codigo = ContaCorrenteDestino
            End If
            XLO_RS!bafo_cd_codigo = Null
            If (XLI_I = 0) Then
                XLO_RS!dupl_tx_debcred = "D"
            Else
                XLO_RS!dupl_tx_debcred = "C"
            End If
            XLO_RS!dupl_nr_fatura = XLI_FATURA
            XLO_RS!dupl_dt_pagrec = Format$(dtpProvisao.Value, "DD/MM/YY")
            
            XLO_RS.Update
            XLI_IDDUPLICATA = XLO_RS!dupl_cd_Duplicata
            XLO_RS.Close
            
            If (XLI_I = 1) Then
                XLI_J = 0
                While XLI_J <= XFV_FOLHARUBI.UpperBound(1)
                    If (CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)) <> 0) Then
                        
                        SubQOpenRecordset XLO_CR, "SELECT cere_tx_classe FROM CentroResultados WHERE cere_cd_Pcr = '" & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & "' AND empr_cd_Empresa = " & CStr(PCodEmpresa) & "", Dinamico
                        
                        XGT_SQL = "INSERT INTO LANCAMENTOS " & _
                                "(" & _
                                    "   lanc_dt_data, " & _
                                    "   lanc_nr_Lote, " & _
                                    "   lanc_cd_Lanc, " & _
                                    "   empr_cd_empresa, " & _
                                    "   plco_cd_Debito, " & _
                                    "   cere_cd_PcrDebitar, " & _
                                    "   plco_cd_Credito, " & _
                                    "   cere_cd_PcrCreditar, " & _
                                    "   lanc_vl_valor, " & _
                                    "   lanc_tx_Historico, " & _
                                    "   lanc_tx_DescCustos, " & _
                                    "   iden_cd_Projeto, " & _
                                    "   lanc_cd_OrigemFin, " & _
                                    "   lanc_tx_Origem, " & _
                                    "   lanc_cd_Estoque, " & _
                                    "   lanc_cd_Patrimonio "
                            XGT_SQL = XGT_SQL & _
                                ") " & _
                                "VALUES " & _
                                "( "
                                
                                
                                If CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)) > 0 Then
                                    XGT_SQL = XGT_SQL & _
                                            "   " & FunNuloData(dtpProvisao.Value, NomeSgbd) & ", " & _
                                            "   " & Lote & ", " & _
                                            "   " & funDefinirCodigoLanc(dtpProvisao.Value, Lote) & ", " & _
                                            "   " & CStr(PCodEmpresa) & ", " & _
                                            "   " & IIf(XLO_CR!cere_tx_classe = "R", 1997, 340) & ", " & _
                                            "   " & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & ", " & _
                                            "   NULL, " & _
                                            "   NULL, " & _
                                            "   " & Replace(CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)), ",", ".") & ", " & _
                                            "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   NULL, " & _
                                            "   " & XLI_IDDUPLICATA & ", " & _
                                            "   'FD', " & _
                                            "   null, " & _
                                            "   null " & _
                                        ")"
                                ElseIf (CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)) < 0) Then
                                    XGT_SQL = XGT_SQL & _
                                            "   " & FunNuloData(dtpProvisao.Value, NomeSgbd) & ", " & _
                                            "   " & Lote & ", " & _
                                            "   " & funDefinirCodigoLanc(dtpProvisao.Value, Lote) & ", " & _
                                            "   " & CStr(PCodEmpresa) & ", " & _
                                            "   NULL, " & _
                                            "   NULL, " & _
                                            "   " & IIf(XLO_CR!cere_tx_classe = "R", 1997, 340) & ", " & _
                                            "   " & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & ", " & _
                                            "   " & Replace(Abs(CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao))), ",", ".") & ", " & _
                                            "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   NULL, " & _
                                            "   " & XLI_IDDUPLICATA & ", " & _
                                            "   'FD', " & _
                                            "   null, " & _
                                            "   null " & _
                                        ")"
                                End If
                                
                            Conexao.Execute XGT_SQL
                    End If
                    XLI_J = XLI_J + 1
                Wend
                
                XGT_SQL = "INSERT INTO LANCAMENTOS " & _
                            "(" & _
                                "   lanc_dt_data, " & _
                                "   lanc_nr_Lote, " & _
                                "   lanc_cd_Lanc, " & _
                                "   empr_cd_empresa, " & _
                                "   plco_cd_Debito, " & _
                                "   cere_cd_PcrDebitar, " & _
                                "   plco_cd_Credito, " & _
                                "   cere_cd_PcrCreditar, " & _
                                "   lanc_vl_valor, " & _
                                "   lanc_tx_Historico, " & _
                                "   lanc_tx_DescCustos, " & _
                                "   iden_cd_Projeto, " & _
                                "   lanc_cd_OrigemFin, " & _
                                "   lanc_tx_Origem, " & _
                                "   lanc_cd_Estoque, " & _
                                "   lanc_cd_Patrimonio "
                XGT_SQL = XGT_SQL & _
                                ") " & _
                                "VALUES " & _
                                "( "
                XGT_SQL = XGT_SQL & _
                                "   " & FunNuloData(dtpProvisao.Value, NomeSgbd) & ", " & _
                                "   " & Lote & ", " & _
                                "   " & funDefinirCodigoLanc(dtpProvisao.Value, Lote) & ", " & _
                                "   " & CStr(PCodEmpresa) & ", " & _
                                "   NULL, " & _
                                "   NULL, " & _
                                "   " & XLI_CONTACONTABILORIGEM & ", " & _
                                "   NULL, " & _
                                "   " & Replace(ValorProvisao, ",", ".") & ", " & _
                                "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                "   NULL, " & _
                                "   " & XLI_IDDUPLICATA & ", " & _
                                "   'FD', " & _
                                "   null, " & _
                                "   null " & _
                            ")"
                                
                            Conexao.Execute XGT_SQL
            End If
        Next XLI_I
End Sub

Private Sub InsereProvisaoIRRFRetidoFuncionarios(HistoricoProvisao As String, ColunaProvisao As Integer, NumeroProvisao As Integer, Lote As Integer, ContaCorrenteOrigem As Integer, ContaCorrenteDestino As Integer, ValorProvisao As Double, TipoDocumentoPagar As Integer, TipoDocumentoReceber As Integer)
       
        Dim XLI_I As Integer
        Dim XLI_J As Integer
        Dim XLI_FATURA As Long
        Dim XLI_IDNOTAFISCAL As Long
        Dim XLI_IDDUPLICATA As Long
        Dim XLI_CONTACONTABILORIGEM As Integer
        Dim XLI_CONTACONTABILDESTINO As Integer
        Dim XLO_RS As ADODB.Recordset
        Dim XLI_DISTRIBUIDO As Integer
        Dim XLO_CR As ADODB.Recordset
          
        SubQOpenRecordset XLO_RS, "SELECT coco_cd_codigo, plco_cd_Conta FROM ContasCorrente WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & " AND coco_cd_codigo IN (" & ContaCorrenteOrigem & ", " & ContaCorrenteDestino & ")", Estatico
        While Not XLO_RS.EOF
            If XLO_RS!coco_cd_codigo = ContaCorrenteOrigem Then
                XLI_CONTACONTABILORIGEM = XLO_RS!plco_cd_conta
'            ElseIf XLO_RS!coco_cd_codigo = ContaCorrenteDestino Then
'                XLI_CONTACONTABILDESTINO = IIf(PEmpresa = "QUALIDADOS CONSULTORIA E SISTEMAS LTDA", 340, 919)
            End If
            XLO_RS.MoveNext
        Wend
        XLO_RS.Close
            
        For XLI_I = 0 To 1 Step 1
            SubQOpenRecordset XLO_RS, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
            XLO_RS.AddNew
        
            XLI_FATURA = FunPegaGuardaUltimo("F")
            XLO_RS!nofi_dt_emissao = Format$(dtpProvisao.Value, "DD/MM/YY")
            
            If XLI_I = 0 Then
                XLO_RS!nofi_tx_tipomov = "S"
            Else
                XLO_RS!nofi_tx_tipomov = "E"
            End If
            
            XLO_RS!nofi_tx_status = "R"
            XLO_RS!nofi_nr_documento = Format(FunPegaGuardaUltimo("D"), "A000000000")
            XLO_RS!nofi_nr_provisao = NumeroProvisao
            XLO_RS!focl_cd_forncli = Null
            XLO_RS!nofi_tx_serie = "U"
            
            If XLI_I = 0 Then
                XLO_RS!tido_cd_TipoDoc = TipoDocumentoPagar
            Else
                XLO_RS!tido_cd_TipoDoc = TipoDocumentoReceber
            End If
            
            XLO_RS!nofi_dt_entrada = Format$(dtpProvisao.Value, "DD/MM/YY")
            XLO_RS!nofi_tx_historico = "TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY")
            XLO_RS!nofi_vl_valor = ValorProvisao
            
            XLI_DISTRIBUIDO = 0
            
            Dim i As Integer
            For i = 0 To XFV_FOLHARUBI.UpperBound(1)
                If CDbl(XFV_FOLHARUBI(i, ColunaProvisao)) > 0 Then
                    XLI_DISTRIBUIDO = XLI_DISTRIBUIDO + 1
                End If
            Next i
            
            If (XLI_DISTRIBUIDO > 1) Then
                XLO_RS!nofi_tx_distribuir = "S"
            Else
                XLO_RS!nofi_tx_distribuir = "N"
            End If
            
            XLO_RS!nofi_nr_fatura = XLI_FATURA
            XLO_RS!nofi_tx_tipofatura = "1"
            XLO_RS!empr_cd_empresa = PCodEmpresa
            
            XLO_RS.Update
            XLI_IDNOTAFISCAL = XLO_RS!nofi_cd_notafiscal
            XLO_RS.Close
           
            XLI_J = 0
            While XLI_J <= XFV_FOLHARUBI.UpperBound(1)
                    If (CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)) <> 0) Then
                    
                        SubQOpenRecordset XLO_CR, "SELECT cere_tx_classe FROM CentroResultados WHERE cere_cd_Pcr = '" & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & "' AND empr_cd_Empresa = " & CStr(PCodEmpresa) & "", Dinamico
                    
                        Conexao.Execute "INSERT INTO DISTRIBUICAO " & _
                                "(" & _
                                "    plco_cd_Conta, " & _
                                "    cere_cd_Pcr, " & _
                                "    nofi_cd_notafiscal, " & _
                                "    dist_vl_valor, " & _
                                "    dist_vl_GlosaDevolucao, " & _
                                "    iden_cd_Projeto " & _
                                ") " & _
                                "VALUES " & _
                                "( " & _
                                "    " & IIf(XLO_CR!cere_tx_classe = "R", 1997, 340) & ", " & _
                                "    " & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & ", " & _
                                "    " & XLI_IDNOTAFISCAL & ", " & _
                                "    " & Replace(CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)), ",", ".") & ", " & _
                                "    0, " & _
                                "    NULL " & _
                                ")"
                    End If
                     
                XLI_J = XLI_J + 1
            Wend
            
            SubQOpenRecordset XLO_RS, "SELECT * FROM Duplicatas WHERE dupl_cd_duplicata = -1", Dinamico
            XLO_RS.AddNew
            
            XLO_RS!dupl_nr_duplicata = "U"
            XLO_RS!dupl_dt_vencimento = Format$(dtpProvisao.Value, "DD/MM/YY")
            XLO_RS!dupl_vl_GlosaDevolucao = 0
            XLO_RS!dupl_vl_valor = ValorProvisao
            XLO_RS!dupl_tx_status = "R"
            XLO_RS!dupl_tx_tipopagrec = "4"
            XLO_RS!dupl_tx_docpagrec = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
            If (XLI_I = 0) Then
                XLO_RS!coco_cd_codigo = ContaCorrenteOrigem
            Else
                XLO_RS!coco_cd_codigo = ContaCorrenteDestino
            End If
            XLO_RS!bafo_cd_codigo = Null
            If (XLI_I = 0) Then
                XLO_RS!dupl_tx_debcred = "D"
            Else
                XLO_RS!dupl_tx_debcred = "C"
            End If
            XLO_RS!dupl_nr_fatura = XLI_FATURA
            XLO_RS!dupl_dt_pagrec = Format$(dtpProvisao.Value, "DD/MM/YY")
            
            XLO_RS.Update
            XLI_IDDUPLICATA = XLO_RS!dupl_cd_Duplicata
            XLO_RS.Close
            
            If (XLI_I = 1) Then
                XLI_J = 0
                While XLI_J <= XFV_FOLHARUBI.UpperBound(1)
                    If (CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)) <> 0) Then
                        
                        SubQOpenRecordset XLO_CR, "SELECT cere_tx_classe FROM CentroResultados WHERE cere_cd_Pcr = '" & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & "' AND empr_cd_Empresa = " & CStr(PCodEmpresa) & "", Dinamico
                        
                        XGT_SQL = "INSERT INTO LANCAMENTOS " & _
                                "(" & _
                                    "   lanc_dt_data, " & _
                                    "   lanc_nr_Lote, " & _
                                    "   lanc_cd_Lanc, " & _
                                    "   empr_cd_empresa, " & _
                                    "   plco_cd_Debito, " & _
                                    "   cere_cd_PcrDebitar, " & _
                                    "   plco_cd_Credito, " & _
                                    "   cere_cd_PcrCreditar, " & _
                                    "   lanc_vl_valor, " & _
                                    "   lanc_tx_Historico, " & _
                                    "   lanc_tx_DescCustos, " & _
                                    "   iden_cd_Projeto, " & _
                                    "   lanc_cd_OrigemFin, " & _
                                    "   lanc_tx_Origem, " & _
                                    "   lanc_cd_Estoque, " & _
                                    "   lanc_cd_Patrimonio "
                            XGT_SQL = XGT_SQL & _
                                ") " & _
                                "VALUES " & _
                                "( "
                                
                                
                                If CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)) > 0 Then
                                    XGT_SQL = XGT_SQL & _
                                            "   " & FunNuloData(dtpProvisao.Value, NomeSgbd) & ", " & _
                                            "   " & Lote & ", " & _
                                            "   " & funDefinirCodigoLanc(dtpProvisao.Value, Lote) & ", " & _
                                            "   " & CStr(PCodEmpresa) & ", " & _
                                            "   " & IIf(XLO_CR!cere_tx_classe = "R", 1997, 340) & ", " & _
                                            "   " & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & ", " & _
                                            "   NULL, " & _
                                            "   NULL, " & _
                                            "   " & Replace(CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)), ",", ".") & ", " & _
                                            "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   NULL, " & _
                                            "   " & XLI_IDDUPLICATA & ", " & _
                                            "   'FD', " & _
                                            "   null, " & _
                                            "   null " & _
                                        ")"
                                ElseIf (CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)) < 0) Then
                                    XGT_SQL = XGT_SQL & _
                                            "   " & FunNuloData(dtpProvisao.Value, NomeSgbd) & ", " & _
                                            "   " & Lote & ", " & _
                                            "   " & funDefinirCodigoLanc(dtpProvisao.Value, Lote) & ", " & _
                                            "   " & CStr(PCodEmpresa) & ", " & _
                                            "   NULL, " & _
                                            "   NULL, " & _
                                            "   " & IIf(XLO_CR!cere_tx_classe = "R", 1997, 340) & ", " & _
                                            "   " & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & ", " & _
                                            "   " & Replace(Abs(CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao))), ",", ".") & ", " & _
                                            "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   NULL, " & _
                                            "   " & XLI_IDDUPLICATA & ", " & _
                                            "   'FD', " & _
                                            "   null, " & _
                                            "   null " & _
                                        ")"
                                End If
                                
                            Conexao.Execute XGT_SQL
                    End If
                    XLI_J = XLI_J + 1
                Wend
                
                XGT_SQL = "INSERT INTO LANCAMENTOS " & _
                            "(" & _
                                "   lanc_dt_data, " & _
                                "   lanc_nr_Lote, " & _
                                "   lanc_cd_Lanc, " & _
                                "   empr_cd_empresa, " & _
                                "   plco_cd_Debito, " & _
                                "   cere_cd_PcrDebitar, " & _
                                "   plco_cd_Credito, " & _
                                "   cere_cd_PcrCreditar, " & _
                                "   lanc_vl_valor, " & _
                                "   lanc_tx_Historico, " & _
                                "   lanc_tx_DescCustos, " & _
                                "   iden_cd_Projeto, " & _
                                "   lanc_cd_OrigemFin, " & _
                                "   lanc_tx_Origem, " & _
                                "   lanc_cd_Estoque, " & _
                                "   lanc_cd_Patrimonio "
                XGT_SQL = XGT_SQL & _
                                ") " & _
                                "VALUES " & _
                                "( "
                XGT_SQL = XGT_SQL & _
                                "   " & FunNuloData(dtpProvisao.Value, NomeSgbd) & ", " & _
                                "   " & Lote & ", " & _
                                "   " & funDefinirCodigoLanc(dtpProvisao.Value, Lote) & ", " & _
                                "   " & CStr(PCodEmpresa) & ", " & _
                                "   NULL, " & _
                                "   NULL, " & _
                                "   " & XLI_CONTACONTABILORIGEM & ", " & _
                                "   NULL, " & _
                                "   " & Replace(ValorProvisao, ",", ".") & ", " & _
                                "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                "   NULL, " & _
                                "   " & XLI_IDDUPLICATA & ", " & _
                                "   'FD', " & _
                                "   null, " & _
                                "   null " & _
                            ")"
                                
                            Conexao.Execute XGT_SQL
            End If
        Next XLI_I
End Sub

Private Sub InsereProvisaoOdontoRetidoFuncionarios(HistoricoProvisao As String, ColunaProvisao As Integer, NumeroProvisao As Integer, Lote As Integer, _
ContaContabilOrigem_CUSTO As Integer, _
ContaContabilDestino_CUSTO As Integer, _
ContaContabilOrigem_DESPESA As Integer, _
ContaContabilDestino_DESPESA As Integer, _
ValorProvisao As Double, TipoDocumentoPagar As Integer, TipoDocumentoReceber As Integer)
       
        Dim XLI_I As Integer
        Dim XLI_J As Integer
        Dim XLI_FATURA As Long
        Dim XLI_IDNOTAFISCAL As Long
        Dim XLI_IDDUPLICATA As Long
        Dim XLO_RS As ADODB.Recordset
        Dim XLI_DISTRIBUIDO As Integer
        Dim XLO_CR As ADODB.Recordset
          
        For XLI_I = 0 To 1 Step 1
            SubQOpenRecordset XLO_RS, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
            XLO_RS.AddNew
        
            XLI_FATURA = FunPegaGuardaUltimo("F")
            XLO_RS!nofi_dt_emissao = Format$(dtpProvisao.Value, "DD/MM/YY")
            
            If XLI_I = 0 Then
                XLO_RS!nofi_tx_tipomov = "S"
            Else
                XLO_RS!nofi_tx_tipomov = "E"
            End If
            
            XLO_RS!nofi_tx_status = "R"
            XLO_RS!nofi_nr_documento = Format(FunPegaGuardaUltimo("D"), "A000000000")
            XLO_RS!nofi_nr_provisao = NumeroProvisao
            XLO_RS!focl_cd_forncli = Null
            XLO_RS!nofi_tx_serie = "U"
            
            If XLI_I = 0 Then
                XLO_RS!tido_cd_TipoDoc = TipoDocumentoPagar
            Else
                XLO_RS!tido_cd_TipoDoc = TipoDocumentoReceber
            End If
            
            XLO_RS!nofi_dt_entrada = Format$(dtpProvisao.Value, "DD/MM/YY")
            XLO_RS!nofi_tx_historico = "TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY")
            XLO_RS!nofi_vl_valor = ValorProvisao
            
            XLI_DISTRIBUIDO = 0
            
            Dim i As Integer
            For i = 0 To XFV_FOLHARUBI.UpperBound(1)
                If CDbl(XFV_FOLHARUBI(i, ColunaProvisao)) > 0 Then
                    XLI_DISTRIBUIDO = XLI_DISTRIBUIDO + 1
                End If
            Next i
            
            If (XLI_DISTRIBUIDO > 1) Then
                XLO_RS!nofi_tx_distribuir = "S"
            Else
                XLO_RS!nofi_tx_distribuir = "N"
            End If
            
            XLO_RS!nofi_nr_fatura = XLI_FATURA
            XLO_RS!nofi_tx_tipofatura = "1"
            XLO_RS!empr_cd_empresa = PCodEmpresa
            
            XLO_RS.Update
            XLI_IDNOTAFISCAL = XLO_RS!nofi_cd_notafiscal
            XLO_RS.Close
           
            XLI_J = 0
            If XLI_I = 0 Then
                While XLI_J <= XFV_FOLHARUBI.UpperBound(1)
                        If (CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)) <> 0) Then
                            
                            SubQOpenRecordset XLO_CR, "SELECT cere_tx_classe FROM CentroResultados WHERE cere_cd_Pcr = '" & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & "' AND empr_cd_Empresa = " & CStr(PCodEmpresa) & "", Dinamico
                            
                            Conexao.Execute "INSERT INTO DISTRIBUICAO " & _
                                    "(" & _
                                    "    plco_cd_Conta, " & _
                                    "    cere_cd_Pcr, " & _
                                    "    nofi_cd_notafiscal, " & _
                                    "    dist_vl_valor, " & _
                                    "    dist_vl_GlosaDevolucao, " & _
                                    "    iden_cd_Projeto " & _
                                    ") " & _
                                    "VALUES " & _
                                    "( " & _
                                    "    " & IIf(XLO_CR!cere_tx_classe = "R", ContaContabilOrigem_CUSTO, ContaContabilOrigem_DESPESA) & ", " & _
                                    "    " & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & ", " & _
                                    "    " & XLI_IDNOTAFISCAL & ", " & _
                                    "    " & Replace(CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)), ",", ".") & ", " & _
                                    "    0, " & _
                                    "    NULL " & _
                                    ")"
                        End If
                         
                    XLI_J = XLI_J + 1
                Wend
            Else
            While XLI_J <= XFV_FOLHARUBI.UpperBound(1)
                    If (CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)) <> 0) Then
                        
                        SubQOpenRecordset XLO_CR, "SELECT cere_tx_classe FROM CentroResultados WHERE cere_cd_Pcr = '" & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & "' AND empr_cd_Empresa = " & CStr(PCodEmpresa) & "", Dinamico
                        
                        Conexao.Execute "INSERT INTO DISTRIBUICAO " & _
                                "(" & _
                                "    plco_cd_Conta, " & _
                                "    cere_cd_Pcr, " & _
                                "    nofi_cd_notafiscal, " & _
                                "    dist_vl_valor, " & _
                                "    dist_vl_GlosaDevolucao, " & _
                                "    iden_cd_Projeto " & _
                                ") " & _
                                "VALUES " & _
                                "( " & _
                                "    " & IIf(XLO_CR!cere_tx_classe = "R", ContaContabilDestino_CUSTO, ContaContabilDestino_DESPESA) & ", " & _
                                "    " & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & ", " & _
                                "    " & XLI_IDNOTAFISCAL & ", " & _
                                "    " & Replace(CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)), ",", ".") & ", " & _
                                "    0, " & _
                                "    NULL " & _
                                ")"
                    End If
                     
                XLI_J = XLI_J + 1
            Wend
            End If
            SubQOpenRecordset XLO_RS, "SELECT * FROM Duplicatas WHERE dupl_cd_duplicata = -1", Dinamico
            XLO_RS.AddNew
            
            XLO_RS!dupl_nr_duplicata = "U"
            XLO_RS!dupl_dt_vencimento = Format$(dtpProvisao.Value, "DD/MM/YY")
            XLO_RS!dupl_vl_GlosaDevolucao = 0
            XLO_RS!dupl_vl_valor = ValorProvisao
            XLO_RS!dupl_tx_status = "R"
            XLO_RS!dupl_tx_tipopagrec = "4"
            XLO_RS!dupl_tx_docpagrec = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
            If (XLI_I = 0) Then
                XLO_RS!coco_cd_codigo = Null
            Else
                XLO_RS!coco_cd_codigo = Null
            End If
            XLO_RS!bafo_cd_codigo = Null
            If (XLI_I = 0) Then
                XLO_RS!dupl_tx_debcred = "D"
            Else
                XLO_RS!dupl_tx_debcred = "C"
            End If
            XLO_RS!dupl_nr_fatura = XLI_FATURA
            XLO_RS!dupl_dt_pagrec = Format$(dtpProvisao.Value, "DD/MM/YY")
            
            XLO_RS.Update
            XLI_IDDUPLICATA = XLO_RS!dupl_cd_Duplicata
            XLO_RS.Close
            
            If (XLI_I = 1) Then
              
                
                XLI_J = 0
                While XLI_J <= XFV_FOLHARUBI.UpperBound(1)
                    If (CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)) <> 0) Then
                    
                        SubQOpenRecordset XLO_CR, "SELECT cere_tx_classe FROM CentroResultados WHERE cere_cd_Pcr = '" & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & "' AND empr_cd_Empresa = " & CStr(PCodEmpresa) & "", Dinamico
                        
                        XGT_SQL = "INSERT INTO LANCAMENTOS " & _
                                "(" & _
                                    "   lanc_dt_data, " & _
                                    "   lanc_nr_Lote, " & _
                                    "   lanc_cd_Lanc, " & _
                                    "   empr_cd_empresa, " & _
                                    "   plco_cd_Debito, " & _
                                    "   cere_cd_PcrDebitar, " & _
                                    "   plco_cd_Credito, " & _
                                    "   cere_cd_PcrCreditar, " & _
                                    "   lanc_vl_valor, " & _
                                    "   lanc_tx_Historico, " & _
                                    "   lanc_tx_DescCustos, " & _
                                    "   iden_cd_Projeto, " & _
                                    "   lanc_cd_OrigemFin, " & _
                                    "   lanc_tx_Origem, " & _
                                    "   lanc_cd_Estoque, " & _
                                    "   lanc_cd_Patrimonio "
                            XGT_SQL = XGT_SQL & _
                                ") " & _
                                "VALUES " & _
                                "( "
                                
                                
                                If CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)) > 0 Then
                                    XGT_SQL = XGT_SQL & _
                                            "   " & FunNuloData(dtpProvisao.Value, NomeSgbd) & ", " & _
                                            "   " & Lote & ", " & _
                                            "   " & funDefinirCodigoLanc(dtpProvisao.Value, Lote) & ", " & _
                                            "   " & CStr(PCodEmpresa) & ", " & _
                                            "   NULL, " & _
                                            "   NULL, " & _
                                            "   " & IIf(XLO_CR!cere_tx_classe = "R", ContaContabilDestino_CUSTO, ContaContabilDestino_DESPESA) & ", " & _
                                            "   " & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & ", " & _
                                            "   " & Replace(CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)), ",", ".") & ", " & _
                                            "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   NULL, " & _
                                            "   " & XLI_IDDUPLICATA & ", " & _
                                            "   'FD', " & _
                                            "   null, " & _
                                            "   null " & _
                                        ")"
                                ElseIf (CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)) < 0) Then
                                    XGT_SQL = XGT_SQL & _
                                            "   " & FunNuloData(dtpProvisao.Value, NomeSgbd) & ", " & _
                                            "   " & Lote & ", " & _
                                            "   " & funDefinirCodigoLanc(dtpProvisao.Value, Lote) & ", " & _
                                            "   " & CStr(PCodEmpresa) & ", " & _
                                            "   " & IIf(XLO_CR!cere_tx_classe = "R", ContaContabilDestino_CUSTO, ContaContabilDestino_DESPESA) & ", " & _
                                            "   " & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & ", " & _
                                            "   NULL, " & _
                                            "   NULL, " & _
                                            "   " & Replace(Abs(CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao))), ",", ".") & ", " & _
                                            "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   NULL, " & _
                                            "   " & XLI_IDDUPLICATA & ", " & _
                                            "   'FD', " & _
                                            "   null, " & _
                                            "   null " & _
                                        ")"
                                End If
                                
                            Conexao.Execute XGT_SQL
                    End If
                    XLI_J = XLI_J + 1
                Wend
                
                
                XLI_J = 0
                While XLI_J <= XFV_FOLHARUBI.UpperBound(1)
                    If (CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)) <> 0) Then
                    
                        SubQOpenRecordset XLO_CR, "SELECT cere_tx_classe FROM CentroResultados WHERE cere_cd_Pcr = '" & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & "' AND empr_cd_Empresa = " & CStr(PCodEmpresa) & "", Dinamico
                        
                        XGT_SQL = "INSERT INTO LANCAMENTOS " & _
                                    "(" & _
                                        "   lanc_dt_data, " & _
                                        "   lanc_nr_Lote, " & _
                                        "   lanc_cd_Lanc, " & _
                                        "   empr_cd_empresa, " & _
                                        "   plco_cd_Debito, " & _
                                        "   cere_cd_PcrDebitar, " & _
                                        "   plco_cd_Credito, " & _
                                        "   cere_cd_PcrCreditar, " & _
                                        "   lanc_vl_valor, " & _
                                        "   lanc_tx_Historico, " & _
                                        "   lanc_tx_DescCustos, " & _
                                        "   iden_cd_Projeto, " & _
                                        "   lanc_cd_OrigemFin, " & _
                                        "   lanc_tx_Origem, " & _
                                        "   lanc_cd_Estoque, " & _
                                        "   lanc_cd_Patrimonio "
                        XGT_SQL = XGT_SQL & _
                                        ") " & _
                                        "VALUES " & _
                                        "( "
                        XGT_SQL = XGT_SQL & _
                                        "   " & FunNuloData(dtpProvisao.Value, NomeSgbd) & ", " & _
                                        "   " & Lote & ", " & _
                                        "   " & funDefinirCodigoLanc(dtpProvisao.Value, Lote) & ", " & _
                                        "   " & CStr(PCodEmpresa) & ", " & _
                                        "   " & IIf(XLO_CR!cere_tx_classe = "R", ContaContabilOrigem_CUSTO, ContaContabilOrigem_DESPESA) & ", " & _
                                        "   " & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & ", " & _
                                        "   NULL, " & _
                                        "   NULL, " & _
                                        "   " & Replace(CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)), ",", ".") & ", " & _
                                        "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                        "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                        "   NULL, " & _
                                        "   " & XLI_IDDUPLICATA & ", " & _
                                        "   'FD', " & _
                                        "   null, " & _
                                        "   null " & _
                                    ")"
                                
                        Conexao.Execute XGT_SQL
                    End If
                    XLI_J = XLI_J + 1
                Wend
            End If
        Next XLI_I
End Sub

Private Sub InsereProvisaoMedicasRetidoFuncionarios(HistoricoProvisao As String, ColunaProvisao As Integer, NumeroProvisao As Integer, Lote As Integer, _
ContaContabilOrigem_CUSTO As Integer, _
ContaContabilDestino_CUSTO As Integer, _
ContaContabilOrigem_DESPESA As Integer, _
ContaContabilDestino_DESPESA As Integer, _
ValorProvisao As Double, TipoDocumentoPagar As Integer, TipoDocumentoReceber As Integer)
       
        Dim XLI_I As Integer
        Dim XLI_J As Integer
        Dim XLI_FATURA As Long
        Dim XLI_IDNOTAFISCAL As Long
        Dim XLI_IDDUPLICATA As Long
        Dim XLO_RS As ADODB.Recordset
        Dim XLI_DISTRIBUIDO As Integer
        Dim XLO_CR As ADODB.Recordset
  
        For XLI_I = 0 To 1 Step 1
            SubQOpenRecordset XLO_RS, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
            XLO_RS.AddNew
        
            XLI_FATURA = FunPegaGuardaUltimo("F")
            XLO_RS!nofi_dt_emissao = Format$(dtpProvisao.Value, "DD/MM/YY")
            
            If XLI_I = 0 Then
                XLO_RS!nofi_tx_tipomov = "S"
            Else
                XLO_RS!nofi_tx_tipomov = "E"
            End If
            
            XLO_RS!nofi_tx_status = "R"
            XLO_RS!nofi_nr_documento = Format(FunPegaGuardaUltimo("D"), "A000000000")
            XLO_RS!nofi_nr_provisao = NumeroProvisao
            XLO_RS!focl_cd_forncli = Null
            XLO_RS!nofi_tx_serie = "U"
            
            If XLI_I = 0 Then
                XLO_RS!tido_cd_TipoDoc = TipoDocumentoPagar
            Else
                XLO_RS!tido_cd_TipoDoc = TipoDocumentoReceber
            End If
            
            XLO_RS!nofi_dt_entrada = Format$(dtpProvisao.Value, "DD/MM/YY")
            XLO_RS!nofi_tx_historico = "TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY")
            XLO_RS!nofi_vl_valor = ValorProvisao
            
            XLI_DISTRIBUIDO = 0
            
            Dim i As Integer
            For i = 0 To XFV_FOLHARUBI.UpperBound(1)
                If CDbl(XFV_FOLHARUBI(i, ColunaProvisao)) > 0 Then
                    XLI_DISTRIBUIDO = XLI_DISTRIBUIDO + 1
                End If
            Next i
            
            If (XLI_DISTRIBUIDO > 1) Then
                XLO_RS!nofi_tx_distribuir = "S"
            Else
                XLO_RS!nofi_tx_distribuir = "N"
            End If
            
            XLO_RS!nofi_nr_fatura = XLI_FATURA
            XLO_RS!nofi_tx_tipofatura = "1"
            XLO_RS!empr_cd_empresa = PCodEmpresa
            
            XLO_RS.Update
            XLI_IDNOTAFISCAL = XLO_RS!nofi_cd_notafiscal
            XLO_RS.Close
           
            XLI_J = 0
            If XLI_I = 0 Then
                While XLI_J <= XFV_FOLHARUBI.UpperBound(1)
                        If (CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)) <> 0) Then
                            
                            SubQOpenRecordset XLO_CR, "SELECT cere_tx_classe FROM CentroResultados WHERE cere_cd_Pcr = '" & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & "' AND empr_cd_Empresa = " & CStr(PCodEmpresa) & "", Dinamico
                            
                            Conexao.Execute "INSERT INTO DISTRIBUICAO " & _
                                    "(" & _
                                    "    plco_cd_Conta, " & _
                                    "    cere_cd_Pcr, " & _
                                    "    nofi_cd_notafiscal, " & _
                                    "    dist_vl_valor, " & _
                                    "    dist_vl_GlosaDevolucao, " & _
                                    "    iden_cd_Projeto " & _
                                    ") " & _
                                    "VALUES " & _
                                    "( " & _
                                    "    " & IIf(XLO_CR!cere_tx_classe = "R", ContaContabilOrigem_CUSTO, ContaContabilOrigem_DESPESA) & ", " & _
                                    "    " & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & ", " & _
                                    "    " & XLI_IDNOTAFISCAL & ", " & _
                                    "    " & Replace(CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)), ",", ".") & ", " & _
                                    "    0, " & _
                                    "    NULL " & _
                                    ")"
                        End If
                         
                    XLI_J = XLI_J + 1
                Wend
            Else
                While XLI_J <= XFV_FOLHARUBI.UpperBound(1)
                        If (CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)) <> 0) Then
                        
                            SubQOpenRecordset XLO_CR, "SELECT cere_tx_classe FROM CentroResultados WHERE cere_cd_Pcr = '" & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & "' AND empr_cd_Empresa = " & CStr(PCodEmpresa) & "", Dinamico
                            
                            Conexao.Execute "INSERT INTO DISTRIBUICAO " & _
                                    "(" & _
                                    "    plco_cd_Conta, " & _
                                    "    cere_cd_Pcr, " & _
                                    "    nofi_cd_notafiscal, " & _
                                    "    dist_vl_valor, " & _
                                    "    dist_vl_GlosaDevolucao, " & _
                                    "    iden_cd_Projeto " & _
                                    ") " & _
                                    "VALUES " & _
                                    "( " & _
                                    "    " & IIf(XLO_CR!cere_tx_classe = "R", ContaContabilDestino_CUSTO, ContaContabilDestino_DESPESA) & ", " & _
                                    "    " & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & ", " & _
                                    "    " & XLI_IDNOTAFISCAL & ", " & _
                                    "    " & Replace(CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)), ",", ".") & ", " & _
                                    "    0, " & _
                                    "    NULL " & _
                                    ")"
                        End If
                         
                    XLI_J = XLI_J + 1
                Wend
            End If
            SubQOpenRecordset XLO_RS, "SELECT * FROM Duplicatas WHERE dupl_cd_duplicata = -1", Dinamico
            XLO_RS.AddNew
            
            XLO_RS!dupl_nr_duplicata = "U"
            XLO_RS!dupl_dt_vencimento = Format$(dtpProvisao.Value, "DD/MM/YY")
            XLO_RS!dupl_vl_GlosaDevolucao = 0
            XLO_RS!dupl_vl_valor = ValorProvisao
            XLO_RS!dupl_tx_status = "R"
            XLO_RS!dupl_tx_tipopagrec = "4"
            XLO_RS!dupl_tx_docpagrec = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
            If (XLI_I = 0) Then
                XLO_RS!coco_cd_codigo = Null
            Else
                XLO_RS!coco_cd_codigo = Null
            End If
            XLO_RS!bafo_cd_codigo = Null
            If (XLI_I = 0) Then
                XLO_RS!dupl_tx_debcred = "D"
            Else
                XLO_RS!dupl_tx_debcred = "C"
            End If
            XLO_RS!dupl_nr_fatura = XLI_FATURA
            XLO_RS!dupl_dt_pagrec = Format$(dtpProvisao.Value, "DD/MM/YY")
            
            XLO_RS.Update
            XLI_IDDUPLICATA = XLO_RS!dupl_cd_Duplicata
            XLO_RS.Close
            
            If (XLI_I = 1) Then
                XLI_J = 0
                While XLI_J <= XFV_FOLHARUBI.UpperBound(1)
                    If (CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)) <> 0) Then
                        
                        SubQOpenRecordset XLO_CR, "SELECT cere_tx_classe FROM CentroResultados WHERE cere_cd_Pcr = '" & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & "' AND empr_cd_Empresa = " & CStr(PCodEmpresa) & "", Dinamico
                        
                        XGT_SQL = "INSERT INTO LANCAMENTOS " & _
                                "(" & _
                                    "   lanc_dt_data, " & _
                                    "   lanc_nr_Lote, " & _
                                    "   lanc_cd_Lanc, " & _
                                    "   empr_cd_empresa, " & _
                                    "   plco_cd_Debito, " & _
                                    "   cere_cd_PcrDebitar, " & _
                                    "   plco_cd_Credito, " & _
                                    "   cere_cd_PcrCreditar, " & _
                                    "   lanc_vl_valor, " & _
                                    "   lanc_tx_Historico, " & _
                                    "   lanc_tx_DescCustos, " & _
                                    "   iden_cd_Projeto, " & _
                                    "   lanc_cd_OrigemFin, " & _
                                    "   lanc_tx_Origem, " & _
                                    "   lanc_cd_Estoque, " & _
                                    "   lanc_cd_Patrimonio "
                            XGT_SQL = XGT_SQL & _
                                ") " & _
                                "VALUES " & _
                                "( "
                                
                                
                                If CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)) > 0 Then
                                    XGT_SQL = XGT_SQL & _
                                            "   " & FunNuloData(dtpProvisao.Value, NomeSgbd) & ", " & _
                                            "   " & Lote & ", " & _
                                            "   " & funDefinirCodigoLanc(dtpProvisao.Value, Lote) & ", " & _
                                            "   " & CStr(PCodEmpresa) & ", " & _
                                            "   NULL, " & _
                                            "   NULL, " & _
                                            "   " & IIf(XLO_CR!cere_tx_classe = "R", ContaContabilDestino_CUSTO, ContaContabilDestino_DESPESA) & ", " & _
                                            "   " & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & ", " & _
                                            "   " & Replace(CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)), ",", ".") & ", " & _
                                            "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   NULL, " & _
                                            "   " & XLI_IDDUPLICATA & ", " & _
                                            "   'FD', " & _
                                            "   null, " & _
                                            "   null " & _
                                        ")"
                                ElseIf (CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)) < 0) Then
                                    XGT_SQL = XGT_SQL & _
                                            "   " & FunNuloData(dtpProvisao.Value, NomeSgbd) & ", " & _
                                            "   " & Lote & ", " & _
                                            "   " & funDefinirCodigoLanc(dtpProvisao.Value, Lote) & ", " & _
                                            "   " & CStr(PCodEmpresa) & ", " & _
                                            "   " & IIf(XLO_CR!cere_tx_classe = "R", ContaContabilDestino_CUSTO, ContaContabilDestino_DESPESA) & ", " & _
                                            "   " & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & ", " & _
                                            "   NULL, " & _
                                            "   NULL, " & _
                                            "   " & Replace(Abs(CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao))), ",", ".") & ", " & _
                                            "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                            "   NULL, " & _
                                            "   " & XLI_IDDUPLICATA & ", " & _
                                            "   'FD', " & _
                                            "   null, " & _
                                            "   null " & _
                                        ")"
                                End If
                                
                            Conexao.Execute XGT_SQL
                    End If
                    XLI_J = XLI_J + 1
                Wend
                
                XLI_J = 0
                While XLI_J <= XFV_FOLHARUBI.UpperBound(1)
                    If (CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)) <> 0) Then
                        
                        SubQOpenRecordset XLO_CR, "SELECT cere_tx_classe FROM CentroResultados WHERE cere_cd_Pcr = '" & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & "' AND empr_cd_Empresa = " & CStr(PCodEmpresa) & "", Dinamico
                        
                        XGT_SQL = "INSERT INTO LANCAMENTOS " & _
                                    "(" & _
                                        "   lanc_dt_data, " & _
                                        "   lanc_nr_Lote, " & _
                                        "   lanc_cd_Lanc, " & _
                                        "   empr_cd_empresa, " & _
                                        "   plco_cd_Debito, " & _
                                        "   cere_cd_PcrDebitar, " & _
                                        "   plco_cd_Credito, " & _
                                        "   cere_cd_PcrCreditar, " & _
                                        "   lanc_vl_valor, " & _
                                        "   lanc_tx_Historico, " & _
                                        "   lanc_tx_DescCustos, " & _
                                        "   iden_cd_Projeto, " & _
                                        "   lanc_cd_OrigemFin, " & _
                                        "   lanc_tx_Origem, " & _
                                        "   lanc_cd_Estoque, " & _
                                        "   lanc_cd_Patrimonio "
                        XGT_SQL = XGT_SQL & _
                                        ") " & _
                                        "VALUES " & _
                                        "( "
                        XGT_SQL = XGT_SQL & _
                                        "   " & FunNuloData(dtpProvisao.Value, NomeSgbd) & ", " & _
                                        "   " & Lote & ", " & _
                                        "   " & funDefinirCodigoLanc(dtpProvisao.Value, Lote) & ", " & _
                                        "   " & CStr(PCodEmpresa) & ", " & _
                                        "   " & IIf(XLO_CR!cere_tx_classe = "R", ContaContabilOrigem_CUSTO, ContaContabilOrigem_DESPESA) & ", " & _
                                        "   " & XFV_FOLHARUBI(XLI_J, GRID_CODIGOCR) & ", " & _
                                        "   NULL, " & _
                                        "   NULL, " & _
                                        "   " & Replace(CDbl(XFV_FOLHARUBI(XLI_J, ColunaProvisao)), ",", ".") & ", " & _
                                        "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                        "   'TRANSF PROVISÃO " & HistoricoProvisao & " " & Format$(dtpProvisao.Value, "MM/YYYY") & "' , " & _
                                        "   NULL, " & _
                                        "   " & XLI_IDDUPLICATA & ", " & _
                                        "   'FD', " & _
                                        "   null, " & _
                                        "   null " & _
                                    ")"
                                        
                        Conexao.Execute XGT_SQL
                    
                    End If
                    
                    XLI_J = XLI_J + 1
                Wend
            End If
        Next XLI_I
End Sub

Private Sub cmdExport_Click()
 Dim sLine As String
    Dim tmpFile As String
    Dim outFile As String
    Dim i As Integer
    
    ' Sets the Dialog Title to Save File
    CommonDialog1.DialogTitle = "Salvar arquivo"

    ' Sets the File List box to Text File and All Files
    CommonDialog1.Filter = "Arquivo CSV (*.csv)|*.csv"

    ' Set the default files type to Text File
    CommonDialog1.FilterIndex = 1

    ' Sets the flags - Hide Read only, prompt to overwrite, and path must exist
    CommonDialog1.Flags = cdlOFNHideReadOnly + cdlOFNOverwritePrompt + cdlOFNPathMustExist

    ' Set dialog box so an error occurs if the dialogbox is cancelled
    CommonDialog1.CancelError = True

    ' Enables error handling to catch cancel error
    On Error Resume Next
    ' display the dialog box
    CommonDialog1.ShowSave
    If Err Then
        ' This code runs if the dialog was cancelled
        Exit Sub
    End If
    
    'Call your export function
    outFile = CommonDialog1.FileName
    tmpFile = outFile & ".tmp"
    
    tdbgFolhaRubi.ExportToDelimitedFile tmpFile, , ";"
 
    Close tmpFile
    
    'Now use this to add the Headers (to a new file)
    Open tmpFile For Input As #1
    Open outFile For Output As #2
 
    'Write Headers
    For i = 0 To tdbgFolhaRubi.Columns.Count - 1
         If i = 0 And tdbgFolhaRubi.Columns(i).Visible Then
             sLine = Chr(34) & tdbgFolhaRubi.Columns(i).Caption & Chr(34)
         ElseIf tdbgFolhaRubi.Columns(i).Visible Then
             sLine = sLine & ";" & Chr(34) & tdbgFolhaRubi.Columns(i).Caption & Chr(34)
         End If
    Next
 
    Print #2, sLine

     'Write contents of original file
    Do Until EOF(1)
         Line Input #1, sLine
         Print #2, sLine
    Loop
 
    Close #1
    Close #2
 
    Kill tmpFile
          
    Screen.MousePointer = vbDefault
    
    MsgBox "Total exportado: " & XFV_FOLHARUBI.Count(1) & " registros", vbInformation, "Informação"
    
End Sub

Private Sub cmdImportarDados_Click()
    Dim XLD_TOTALGERAL As Double
    
    XFV_FOLHARUBI.ReDim 0, 0, 0, 5
    XFV_FOLHARUBI.Clear
    tdbgFolhaRubi.Array = XFV_FOLHARUBI
    
    XLD_TOTALGERAL = LerBancoDados
    
    tdbgFolhaRubi.ReBind
    Set tdbgFolhaRubi.Array = XFV_FOLHARUBI
    
    lblTotalGeralProvisao.Caption = CStr(FormatNumber(XLD_TOTALGERAL, 2, True, True, True))
End Sub

Private Function validaCampos() As Boolean
    
    Dim result As Boolean
    Dim message As String
    
    result = False
    message = ""
    
    If cboCCProvisaoINSSSalariosOrigem.Text = "" Then
        message = message & "Conta corrente origem para INSS é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCProvisaoINSSSalariosDestino.Text = "" Then
        message = message & "Conta corrente destino para INSS é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCProvisaoIRRFSalariosOrigem.Text = "" Then
        message = message & "Conta corrente origem para IRRF é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCProvisaoIRRFSalariosDestino.Text = "" Then
        message = message & "Conta corrente destino para IRRF é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCMedicasOrigemCusto.Text = "" Then
        message = message & "Conta contábil origem para Médicas é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCMedicasDestinoCusto.Text = "" Then
         message = message & "Conta contábil destino para Médicas é obrigatório" & vbCrLf
        result = True
    End If
     
    If cboCCOdontoOrigemCusto.Text = "" Then
        message = message & "Conta contábil origem para Odonto é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCOdontoDestinoCusto.Text = "" Then
        message = message & "Conta contábil destino para Odonto é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCMedicasOrigemDespesa.Text = "" Then
        message = message & "Conta contábil origem para Médicas é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCMedicasDestinoDespesa.Text = "" Then
         message = message & "Conta contábil destino para Médicas é obrigatório" & vbCrLf
        result = True
    End If
     
    If cboCCOdontoOrigemDespesa.Text = "" Then
        message = message & "Conta contábil origem para Odonto é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboCCOdontoDestinoDespesa.Text = "" Then
        message = message & "Conta contábil destino para Odonto é obrigatório" & vbCrLf
        result = True
    End If
    
    If result = True Then
        MsgBox message, vbInformation, "Informação"
    End If
    
    validaCampos = result

End Function

Private Sub cmdGravar_Click()
    Dim XLI_TIPODOCPAGAR As Integer
    Dim XLI_TIPODOCRECEBER As Integer
    Dim XLI_NUMEROPROVISAO As Integer
    Dim XLI_LOTE As Integer
    Dim XLI_I As Integer
    Dim XLI_SQL As String
    Dim XLO_ProvisaoRetencaoFolha As ADODB.Recordset

    Me.MousePointer = vbHourglass

    If validaCampos = True Then
        Exit Sub
    End If
    
    SubQOpenRecordset XLO_ProvisaoRetencaoFolha, "SELECT * FROM ContasProvisaoRetencaoFolha WHERE empr_cd_empresa =" & PCodEmpresa, "Estatico"
    
    datCCMedicasOrigemCusto.Recordset.Bookmark = cboCCMedicasOrigemCusto.SelectedItem
    datCCMedicasDestinoCusto.Recordset.Bookmark = cboCCMedicasDestinoCusto.SelectedItem
    datCCMedicasOrigemDespesa.Recordset.Bookmark = cboCCMedicasOrigemDespesa.SelectedItem
    datCCMedicasDestinoDespesa.Recordset.Bookmark = cboCCMedicasDestinoDespesa.SelectedItem
    
    datCCOdontoOrigemCusto.Recordset.Bookmark = cboCCOdontoOrigemCusto.SelectedItem
    datCCOdontoDestinoCusto.Recordset.Bookmark = cboCCOdontoDestinoCusto.SelectedItem
    datCCOdontoOrigemDespesa.Recordset.Bookmark = cboCCOdontoOrigemDespesa.SelectedItem
    datCCOdontoDestinoDespesa.Recordset.Bookmark = cboCCOdontoDestinoDespesa.SelectedItem
    
    If (XLO_ProvisaoRetencaoFolha.BOF And XLO_ProvisaoRetencaoFolha.EOF) Then
        XLI_SQL = "INSERT INTO ContasProvisaoRetencaoFolha ( " & _
                  "empr_cd_empresa, coco_cd_origemINSS, coco_cd_destinoINSS, coco_cd_origemIRRF, coco_cd_destinoIRRF, " & _
                  "plco_cd_origemMedicas_Custo, plco_cd_destinoMedicas_Custo, plco_cd_origemMedicas_Despesa, plco_cd_destinoMedicas_Despesa" & _
                  ", plco_cd_origemOdonto_Custo, plco_cd_destinoOdonto_Custo, plco_cd_origemOdonto_Despesa, plco_cd_destinoOdonto_Despesa) " & _
                  "VALUES ( " & _
                  " " & PCodEmpresa & ", " & CInt(txtCCProvisaoINSSSalariosOrigem.Text) & ", " & CInt(txtCCProvisaoINSSSalariosDestino.Text) & "," & CInt(txtCCProvisaoIRRFSalariosOrigem.Text) & ", " & CInt(txtCCProvisaoIRRFSalariosDestino.Text) & "," & _
                  " " & datCCMedicasOrigemCusto.Recordset.Fields("plco_cd_conta") & "," & datCCMedicasDestinoCusto.Recordset.Fields("plco_cd_conta") & _
                  ", " & datCCMedicasOrigemDespesa.Recordset.Fields("plco_cd_conta") & "," & datCCMedicasDestinoDespesa.Recordset.Fields("plco_cd_conta") & _
                  ", " & datCCOdontoOrigemCusto.Recordset.Fields("plco_cd_conta") & ", " & datCCOdontoDestinoCusto.Recordset.Fields("plco_cd_conta") & _
                  ", " & datCCOdontoOrigemDespesa.Recordset.Fields("plco_cd_conta") & ", " & datCCOdontoDestinoDespesa.Recordset.Fields("plco_cd_conta") & ")"
    Else
        XLI_SQL = "UPDATE ContasProvisaoRetencaoFolha SET " & _
                  "coco_cd_origemINSS = " & CInt(txtCCProvisaoINSSSalariosOrigem.Text) & ", coco_cd_destinoINSS = " & CInt(txtCCProvisaoINSSSalariosDestino.Text) & ", coco_cd_origemIRRF = " & CInt(txtCCProvisaoIRRFSalariosOrigem.Text) & ", coco_cd_destinoIRRF = " & CInt(txtCCProvisaoIRRFSalariosDestino.Text) & ", " & _
                  "plco_cd_origemMedicas_Custo = " & datCCMedicasOrigemCusto.Recordset.Fields("plco_cd_conta") & _
                  ", plco_cd_destinoMedicas_Custo = " & datCCMedicasDestinoCusto.Recordset.Fields("plco_cd_conta") & _
                  ", plco_cd_origemMedicas_Despesa = " & datCCMedicasOrigemDespesa.Recordset.Fields("plco_cd_conta") & _
                  ", plco_cd_destinoMedicas_Despesa = " & datCCMedicasDestinoDespesa.Recordset.Fields("plco_cd_conta") & _
                  ", plco_cd_origemOdonto_Custo = " & datCCOdontoOrigemCusto.Recordset.Fields("plco_cd_conta") & _
                  ", plco_cd_destinoOdonto_Custo = " & datCCOdontoDestinoCusto.Recordset.Fields("plco_cd_conta") & _
                  ", plco_cd_origemOdonto_Despesa = " & datCCOdontoOrigemDespesa.Recordset.Fields("plco_cd_conta") & _
                  ", plco_cd_destinoOdonto_Despesa = " & datCCOdontoDestinoDespesa.Recordset.Fields("plco_cd_conta") & _
                  " WHERE empr_cd_empresa = " & PCodEmpresa & ""
    End If
  
    Conexao.Execute XLI_SQL
    
    'PEGA OS CODIGOS DOS TIPOS DE DOCUMENTOS PARA PAGAR E RECEBER
    Dim XLO_RS As ADODB.Recordset
    SubQOpenRecordset XLO_RS, "SELECT tido_cd_tipodoc, tido_tx_sigla FROM TipoDocumentos WHERE tido_tx_sigla IN ('TBCR', 'TBCP')", Estatico
    While Not XLO_RS.EOF

        If (XLO_RS!tido_tx_sigla = "TBCP") Then
            XLI_TIPODOCPAGAR = FunNulo(XLO_RS!tido_cd_TipoDoc)
        ElseIf (XLO_RS!tido_tx_sigla = "TBCR") Then
            XLI_TIPODOCRECEBER = FunNulo(XLO_RS!tido_cd_TipoDoc)
        End If

        XLO_RS.MoveNext
    Wend
    XLO_RS.Close
    Set XLO_RS = Nothing

    XLI_NUMEROPROVISAO = FunPegaGuardaUltimo("P")

    SubQOpenRecordset XLO_RS, "SELECT * FROM Lancamentos WHERE lanc_dt_data = " & FunNuloData(dtpProvisao.Value, NomeSgbd) & " AND lanc_tx_origem LIKE 'F%' AND empr_cd_empresa = " & PCodEmpresa & " ORDER BY lanc_nr_lote DESC, lanc_cd_lanc DESC", Estatico
    If XLO_RS.EOF Then
       XLI_LOTE = (FunDefinirUltimoLote(dtpProvisao.Value))
    Else
       XLI_LOTE = XLO_RS!lanc_nr_Lote
    End If
    XLO_RS.Close

    XLI_I = 0
    While XLI_I <= XFV_FOLHARUBI.UpperBound(1)
         Conexao.Execute "INSERT INTO ProventosProvisao " & _
                 "(" & _
                 "    nofi_nr_provisao, " & _
                 "    cere_cd_Pcr, " & _
                 "    prpr_vl_totalproventos " & _
                 ") " & _
                 "VALUES " & _
                 "( " & _
                 "    " & XLI_NUMEROPROVISAO & ", " & _
                 "    " & XFV_FOLHARUBI(XLI_I, GRID_CODIGOCR) & ", " & _
                 "    " & Replace(CDbl(XFV_FOLHARUBI(XLI_I, GRID_VALORRETIDOINSS)) + CDbl(XFV_FOLHARUBI(XLI_I, GRID_VALORRETIDOIRRF)), ",", ".") & " " & _
                 ")"

        XLI_I = XLI_I + 1
    Wend

    Dim XLT_TIPO As String

    XLT_TIPO = "3" 'CONSIDERA CONTA SALARIOS

    Conexao.Execute "INSERT INTO Provisao " & _
                 "(" & _
                 "    nofi_nr_provisao, " & _
                 "    plco_cd_conta " & _
                 ") " & _
                 "VALUES " & _
                 "( " & _
                 "    " & XLI_NUMEROPROVISAO & ", " & _
                 "    " & IIf(PEmpresa = "QUALIDADOS C. E SISTEMAS LTDA SALVADOR", "340", "8362") & " " & _
                ")"


    If (CDbl(tdbgFolhaRubi.Columns(GRID_VALORRETIDOINSS).FooterText) <> 0) Then
        InsereProvisaoINSSRetidoFuncionarios "INSS RETIDO FUNCIONÁRIOS", GRID_VALORRETIDOINSS, XLI_NUMEROPROVISAO, XLI_LOTE, cboCCProvisaoINSSSalariosOrigem.BoundText, cboCCProvisaoINSSSalariosDestino.BoundText, CDbl(tdbgFolhaRubi.Columns(GRID_VALORRETIDOINSS).FooterText), XLI_TIPODOCPAGAR, XLI_TIPODOCRECEBER
    End If

    If (CDbl(tdbgFolhaRubi.Columns(GRID_VALORRETIDOIRRF).FooterText) <> 0) Then
        InsereProvisaoIRRFRetidoFuncionarios "IRRF RETIDO FUNCIONÁRIOS", GRID_VALORRETIDOIRRF, XLI_NUMEROPROVISAO, XLI_LOTE, cboCCProvisaoIRRFSalariosOrigem.BoundText, cboCCProvisaoIRRFSalariosDestino.BoundText, CDbl(tdbgFolhaRubi.Columns(GRID_VALORRETIDOIRRF).FooterText), XLI_TIPODOCPAGAR, XLI_TIPODOCRECEBER
    End If

    SubQOpenRecordset XLO_RS, "select tido_cd_tipodoc from tipodocumentos where tido_tx_sigla = 'TRCC'", Estatico
    If XLO_RS.EOF Then
        XLI_TIPODOCPAGAR = XLO_RS!tido_cd_TipoDoc
        XLI_TIPODOCRECEBER = XLO_RS!tido_cd_TipoDoc
    Else
        XLI_TIPODOCPAGAR = 101
        XLI_TIPODOCRECEBER = 101
    End If
    XLO_RS.Close

    Dim XLI_CONTACONTABILORIGEM_CUSTO As Integer
    Dim XLI_CONTACONTABILDESTINO_CUSTO As Integer
    Dim XLI_CONTACONTABILORIGEM_DESPESA As Integer
    Dim XLI_CONTACONTABILDESTINO_DESPESA As Integer
    'MEDICAS ORIGEM CUSTO
    SubQOpenRecordset XLO_RS, "select plco_cd_conta from planocontas where empr_cd_empresa = " & CStr(PCodEmpresa) & "  and plco_cd_codreduzido = '" & CStr(cboCCMedicasOrigemCusto.BoundText) & "'", Estatico
    If Not XLO_RS.EOF Then
        XLI_CONTACONTABILORIGEM_CUSTO = XLO_RS!plco_cd_conta
    End If
    XLO_RS.Close
    'MEDICAS DESTINO CUSTO
    SubQOpenRecordset XLO_RS, "select plco_cd_conta from planocontas where empr_cd_empresa = " & CStr(PCodEmpresa) & "  and plco_cd_codreduzido = '" & CStr(cboCCMedicasDestinoCusto.BoundText) & "'", Estatico
    If Not XLO_RS.EOF Then
        XLI_CONTACONTABILDESTINO_CUSTO = XLO_RS!plco_cd_conta
    End If
    XLO_RS.Close
    'MEDICAS ORIGEM DESPESA
    SubQOpenRecordset XLO_RS, "select plco_cd_conta from planocontas where empr_cd_empresa = " & CStr(PCodEmpresa) & "  and plco_cd_codreduzido = '" & CStr(cboCCMedicasOrigemDespesa.BoundText) & "'", Estatico
    If Not XLO_RS.EOF Then
        XLI_CONTACONTABILORIGEM_DESPESA = XLO_RS!plco_cd_conta
    End If
    XLO_RS.Close
    'MEDICAS DESTINO DESPESA
    SubQOpenRecordset XLO_RS, "select plco_cd_conta from planocontas where empr_cd_empresa = " & CStr(PCodEmpresa) & "  and plco_cd_codreduzido = '" & CStr(cboCCMedicasDestinoDespesa.BoundText) & "'", Estatico
    If Not XLO_RS.EOF Then
        XLI_CONTACONTABILDESTINO_DESPESA = XLO_RS!plco_cd_conta
    End If
    XLO_RS.Close
    ' GRAVA A PROVISÃO MEDICAS
    If (CDbl(tdbgFolhaRubi.Columns(GRID_VALORRETIDOMEDICAS).FooterText) <> 0) Then
        InsereProvisaoMedicasRetidoFuncionarios "MÉDICAS RETIDO FUNCIONÁRIOS", _
        GRID_VALORRETIDOMEDICAS, _
        XLI_NUMEROPROVISAO, _
        XLI_LOTE, _
        XLI_CONTACONTABILORIGEM_CUSTO, _
        XLI_CONTACONTABILDESTINO_CUSTO, _
        XLI_CONTACONTABILORIGEM_DESPESA, _
        XLI_CONTACONTABILDESTINO_DESPESA, _
        CDbl(tdbgFolhaRubi.Columns(GRID_VALORRETIDOMEDICAS).FooterText), _
        XLI_TIPODOCPAGAR, _
        XLI_TIPODOCRECEBER
    End If
    ' ODONTO ORIGEM CUSTO
    SubQOpenRecordset XLO_RS, "select plco_cd_conta from planocontas where empr_cd_empresa = " & CStr(PCodEmpresa) & "  and plco_cd_codreduzido = '" & CStr(cboCCOdontoOrigemCusto.BoundText) & "'", Estatico
    If Not XLO_RS.EOF Then
        XLI_CONTACONTABILORIGEM_CUSTO = XLO_RS!plco_cd_conta
    End If
    XLO_RS.Close
    ' ODONTO DESTINO CUSTO
    SubQOpenRecordset XLO_RS, "select plco_cd_conta from planocontas where empr_cd_empresa = " & CStr(PCodEmpresa) & "  and plco_cd_codreduzido = '" & CStr(cboCCOdontoDestinoCusto.BoundText) & "'", Estatico
    If Not XLO_RS.EOF Then
        XLI_CONTACONTABILDESTINO_CUSTO = XLO_RS!plco_cd_conta
    End If
    XLO_RS.Close
    ' ODONTO ORIGEM DESPESA
    SubQOpenRecordset XLO_RS, "select plco_cd_conta from planocontas where empr_cd_empresa = " & CStr(PCodEmpresa) & "  and plco_cd_codreduzido = '" & CStr(cboCCOdontoOrigemDespesa.BoundText) & "'", Estatico
    If Not XLO_RS.EOF Then
        XLI_CONTACONTABILORIGEM_DESPESA = XLO_RS!plco_cd_conta
    End If
    XLO_RS.Close
    ' ODONTO DESTINO DESPESA
    SubQOpenRecordset XLO_RS, "select plco_cd_conta from planocontas where empr_cd_empresa = " & CStr(PCodEmpresa) & "  and plco_cd_codreduzido = '" & CStr(cboCCOdontoDestinoDespesa.BoundText) & "'", Estatico
    If Not XLO_RS.EOF Then
        XLI_CONTACONTABILDESTINO_DESPESA = XLO_RS!plco_cd_conta
    End If
    XLO_RS.Close
    ' GRAVA A PROVISÃO ODONTO
    If (CDbl(tdbgFolhaRubi.Columns(GRID_VALORRETIDOODONTO).FooterText) <> 0) Then
        InsereProvisaoOdontoRetidoFuncionarios "ODONTO RETIDO FUNCIONÁRIOS", _
        GRID_VALORRETIDOODONTO, _
        XLI_NUMEROPROVISAO, _
        XLI_LOTE, _
        XLI_CONTACONTABILORIGEM_CUSTO, _
        XLI_CONTACONTABILDESTINO_CUSTO, _
        XLI_CONTACONTABILORIGEM_DESPESA, _
        XLI_CONTACONTABILDESTINO_DESPESA, _
        CDbl(tdbgFolhaRubi.Columns(GRID_VALORRETIDOODONTO).FooterText), _
        XLI_TIPODOCPAGAR, _
        XLI_TIPODOCRECEBER
    End If

    lblNumeroProvisao.Caption = CStr(Format(XLI_NUMEROPROVISAO, "0"))

    CmdGravar.Enabled = False
    cmdImportarDados.Enabled = False
    
    Me.MousePointer = vbDefault
    
    MsgBox "Operação efetuada com sucesso", vbInformation, "Informação"
    
End Sub

Private Sub CmdSair_Click()
    Unload Me
End Sub

Private Sub dtpProvisao_LostFocus()
    dtpProvisao.Value = DateAdd("d", -1, DateAdd("m", 1, CDate("01/" & Month(dtpProvisao.Value) & "/" & Year(dtpProvisao.Value))))
End Sub

Private Sub Form_Load()
    Dim XLO_RS As ADODB.Recordset
    Dim XLI_I As Integer
    Dim XLI_J As Integer
    Dim XLI_LINHA As Integer
    Dim XLI_COLUNA As Integer
    Dim XLD_VALORRETIDOINSS As Double
    Dim XLD_VALORRETIDOIRRF As Double
    Dim XLO_ProvisaoRetencaoFolha As ADODB.Recordset
    Dim XLD_TOTALGERAL As Double
        
    lblNumeroProvisao.Caption = ""

    If (XGT_MESTRABALHO = "00:00:00") Then
        dtpProvisao.Value = DateAdd("d", -1, CDate("01/" & Month(Now) & "/" & Year(Now)))
    Else
        dtpProvisao.Value = DateAdd("d", -1, CDate("01/" & Month(XGT_MESTRABALHO) & "/" & Year(XGT_MESTRABALHO)))
    End If
    
    subConectarControleDadosNV datCCProvisaoINSSSalariosOrigem, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'B' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    subConectarControleDadosNV datCCProvisaoINSSSalariosDestino, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
     
    subConectarControleDadosNV datCCProvisaoIRRFSalariosOrigem, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'B' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    subConectarControleDadosNV datCCProvisaoIRRFSalariosDestino, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico

    subConectarControleDadosNV datCCMedicasOrigemCusto, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
    subConectarControleDadosNV datCCMedicasDestinoCusto, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
    
    subConectarControleDadosNV datCCMedicasOrigemDespesa, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
    subConectarControleDadosNV datCCMedicasDestinoDespesa, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
    
    subConectarControleDadosNV datCCOdontoOrigemCusto, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
    subConectarControleDadosNV datCCOdontoDestinoCusto, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
    
    subConectarControleDadosNV datCCOdontoOrigemDespesa, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
    subConectarControleDadosNV datCCOdontoDestinoDespesa, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
 
    SubQOpenRecordset XLO_ProvisaoRetencaoFolha, "SELECT * FROM ContasProvisaoRetencaoFolha WHERE empr_cd_empresa =" & PCodEmpresa, "Estatico"
        
    If Not (XLO_ProvisaoRetencaoFolha.BOF And XLO_ProvisaoRetencaoFolha.EOF) Then
        txtCCProvisaoINSSSalariosOrigem.Text = XLO_ProvisaoRetencaoFolha!coco_cd_origemINSS
        txtCCProvisaoINSSSalariosOrigem_LostFocus
        
        txtCCProvisaoIRRFSalariosOrigem.Text = XLO_ProvisaoRetencaoFolha!coco_cd_origemIRRF
        txtCCProvisaoIRRFSalariosOrigem_LostFocus
        
        txtCCProvisaoINSSSalariosDestino.Text = XLO_ProvisaoRetencaoFolha!coco_cd_destinoINSS
        txtCCProvisaoINSSSalariosDestino_LostFocus
        
        txtCCProvisaoIRRFSalariosDestino.Text = XLO_ProvisaoRetencaoFolha!coco_cd_destinoIRRF
        txtCCProvisaoIRRFSalariosDestino_LostFocus
        
        'Medicas_Origem - CUSTO
        datCCMedicasOrigemCusto.Recordset.Filter = "plco_cd_Conta = " + XLO_ProvisaoRetencaoFolha!plco_cd_origemMedicas_Custo
        txtCCMedicasOrigemCusto.Text = datCCMedicasOrigemCusto.Recordset.Fields("plco_cd_CodReduzido")
        txtCCMedicasOrigemCusto_LostFocus
        
        'Medicas_Destino - CUSTO
        datCCMedicasDestinoCusto.Recordset.Filter = "plco_cd_Conta = " + XLO_ProvisaoRetencaoFolha!plco_cd_destinoMedicas_Custo
        txtCCMedicasDestinoCusto.Text = datCCMedicasDestinoCusto.Recordset.Fields("plco_cd_CodReduzido")
        txtCCMedicasDestinoCusto_LostFocus
        
        'Medicas_Origem - DESPESA
        datCCMedicasOrigemDespesa.Recordset.Filter = "plco_cd_Conta = " + XLO_ProvisaoRetencaoFolha!plco_cd_origemMedicas_Despesa
        txtCCMedicasOrigemDespesa.Text = datCCMedicasOrigemDespesa.Recordset.Fields("plco_cd_CodReduzido")
        txtCCMedicasOrigemDespesa_LostFocus
        
        'Medicas_Destino - DESPESA
        datCCMedicasDestinoDespesa.Recordset.Filter = "plco_cd_Conta = " + XLO_ProvisaoRetencaoFolha!plco_cd_destinoMedicas_Despesa
        txtCCMedicasDestinoDespesa.Text = datCCMedicasDestinoDespesa.Recordset.Fields("plco_cd_CodReduzido")
        txtCCMedicasDestinoDespesa_LostFocus
        
        'Odonto_Origem - CUSTO
        datCCOdontoOrigemCusto.Recordset.Filter = "plco_cd_Conta = " + XLO_ProvisaoRetencaoFolha!plco_cd_origemOdonto_Custo
        txtCCOdontoOrigemCusto.Text = datCCOdontoOrigemCusto.Recordset.Fields("plco_cd_CodReduzido")
        txtCCOdontoOrigemCusto_LostFocus
        
        'Odonto_Destino - CUSTO
        datCCOdontoDestinoCusto.Recordset.Filter = "plco_cd_Conta = " + XLO_ProvisaoRetencaoFolha!plco_cd_destinoOdonto_Custo
        txtCCOdontoDestinoCusto.Text = datCCOdontoDestinoCusto.Recordset.Fields("plco_cd_CodReduzido")
        txtCCOdontoDestinoCusto_LostFocus
        
        'Odonto_Origem - DESPESA
        datCCOdontoOrigemDespesa.Recordset.Filter = "plco_cd_Conta = " + XLO_ProvisaoRetencaoFolha!plco_cd_origemOdonto_Despesa
        txtCCOdontoOrigemDespesa.Text = datCCOdontoOrigemDespesa.Recordset.Fields("plco_cd_CodReduzido")
        txtCCOdontoOrigemDespesa_LostFocus
        
        'Odonto_Destino - DESPESA
        datCCOdontoDestinoDespesa.Recordset.Filter = "plco_cd_Conta = " + XLO_ProvisaoRetencaoFolha!plco_cd_destinoOdonto_Despesa
        txtCCOdontoDestinoDespesa.Text = datCCOdontoDestinoDespesa.Recordset.Fields("plco_cd_CodReduzido")
        txtCCOdontoDestinoDespesa_LostFocus
    
    End If
'    If (PEmpresa = "QUALIDADOS CONSULTORIA E SISTEMAS LTDA" And xChave <= 0) Then
'
'        txtCCProvisaoINSSSalariosOrigem.Text = 181
'        txtCCProvisaoINSSSalariosOrigem_LostFocus
'
'        txtCCProvisaoIRRFSalariosOrigem.Text = 181
'        txtCCProvisaoIRRFSalariosOrigem_LostFocus
'
'        txtCCProvisaoINSSSalariosDestino.Text = 212
'        txtCCProvisaoINSSSalariosDestino_LostFocus
'
'        txtCCProvisaoIRRFSalariosDestino.Text = 242
'        txtCCProvisaoIRRFSalariosDestino_LostFocus
'
'        txtCCMedicasOrigem.Text = 1407
'        txtCCMedicasOrigem_LostFocus
'
'        txtCCMedicasDestino.Text = 1471
'        txtCCMedicasDestino_LostFocus
'
'        txtCCOdontoOrigem.Text = 1407
'        txtCCOdontoOrigem_LostFocus
'
'        txtCCOdontoDestino.Text = 1471
'        txtCCOdontoDestino_LostFocus
'
'        cmdGravar.Enabled = True
'        cmdImportarDados.Enabled = True
'    ElseIf (PEmpresa = "QUALINFO SERVICOS DE INFORMATICA LTDA - EPP" And xChave <= 0) Then
'
'        txtCCProvisaoINSSSalariosOrigem.Text = 256
'        txtCCProvisaoINSSSalariosOrigem_LostFocus
'
'        txtCCProvisaoIRRFSalariosOrigem.Text = 256
'        txtCCProvisaoIRRFSalariosOrigem_LostFocus
'
'        txtCCProvisaoINSSSalariosDestino.Text = 261
'        txtCCProvisaoINSSSalariosDestino_LostFocus
'
'        txtCCProvisaoIRRFSalariosDestino.Text = 260
'        txtCCProvisaoIRRFSalariosDestino_LostFocus
'
'        txtCCMedicasOrigem.Text = 1407
'        txtCCMedicasOrigem_LostFocus
'
'        txtCCMedicasDestino.Text = 1471
'        txtCCMedicasDestino_LostFocus
'
'        txtCCOdontoOrigem.Text = 1407
'        txtCCOdontoOrigem_LostFocus
'
'        txtCCOdontoDestino.Text = 1471
'        txtCCOdontoDestino_LostFocus
'
'        cmdGravar.Enabled = True
'        cmdImportarDados.Enabled = True
'
'    Else
'        cmdGravar.Enabled = False
'        cmdImportarDados.Enabled = False
'
'        lblNumeroProvisao.Caption = CStr(xChave)
'
'
'        XGT_SQL = _
'            "SELECT DISTINCT DUPLICATAS.dupl_cd_duplicata, DUPLICATAS.coco_cd_codigo, Duplicatas.dupl_dt_PagRec FROM NotasFiscais " & _
'            "INNER JOIN Distribuicao ON NotasFiscais.nofi_cd_notafiscal = Distribuicao.nofi_cd_notafiscal " & _
'            "INNER JOIN Duplicatas ON Duplicatas.dupl_nr_fatura  = NotasFiscais.nofi_nr_fatura " & _
'            "INNER JOIN PlanoContas ON PlanoContas.plco_cd_Conta = Distribuicao.plco_cd_Conta " & _
'            "WHERE NotasFiscais.nofi_nr_provisao = " & CStr(xChave) & "  AND NotasFiscais.nofi_tx_tipomov = 'S' " & _
'            "UNION ALL " & _
'            "SELECT DISTINCT DUPLICATAS.dupl_cd_duplicata, DUPLICATAS.coco_cd_codigo, Duplicatas.dupl_dt_PagRec FROM NotasFiscais " & _
'            "INNER JOIN Distribuicao ON NotasFiscais.nofi_cd_notafiscal = Distribuicao.nofi_cd_notafiscal " & _
'            "INNER JOIN Duplicatas ON Duplicatas.dupl_nr_fatura  = NotasFiscais.nofi_nr_fatura " & _
'            "INNER JOIN PlanoContas ON PlanoContas.plco_cd_Conta = Distribuicao.plco_cd_Conta " & _
'            "WHERE NotasFiscais.nofi_nr_provisao = " & CStr(xChave) & "  AND NotasFiscais.nofi_tx_tipomov = 'E' " & _
'            "ORDER BY 1 "
'
'        SubQOpenRecordset XLO_RS, XGT_SQL, Estatico
'
'        XLI_I = 0
'        While Not XLO_RS.EOF
'
'
'            If XLI_I = 0 Then
'                txtCCProvisaoINSSSalariosOrigem.Text = XLO_RS!coco_cd_codigo
'                txtCCProvisaoINSSSalariosOrigem_LostFocus
'            ElseIf XLI_I = 1 Then
'                txtCCProvisaoINSSSalariosDestino.Text = XLO_RS!coco_cd_codigo
'                txtCCProvisaoINSSSalariosDestino_LostFocus
'            ElseIf XLI_I = 2 Then
'                txtCCProvisaoIRRFSalariosOrigem.Text = XLO_RS!coco_cd_codigo
'                txtCCProvisaoIRRFSalariosOrigem_LostFocus
'            ElseIf XLI_I = 3 Then
'                txtCCProvisaoIRRFSalariosDestino.Text = XLO_RS!coco_cd_codigo
'                txtCCProvisaoIRRFSalariosDestino_LostFocus
'            End If
'
'            XLI_I = XLI_I + 1
'            XLO_RS.MoveNext
'        Wend
'        XLO_RS.Close
'
'        SubQOpenRecordset XLO_RS, "SELECT TOP 1 nofi_dt_emissao FROM NOTASFISCAIS WHERE nofi_nr_provisao = " & CStr(xChave), Estatico
'        While Not XLO_RS.EOF
'            dtpProvisao.Value = XLO_RS!nofi_dt_emissao
'            XLO_RS.MoveNext
'        Wend
'        XLO_RS.Close
'
'        XLI_I = 0
'
'        XLD_TOTALGERAL = 0
'
'        XFV_FOLHARUBI.ReDim 0, 0, 0, 3
'        XFV_FOLHARUBI.Clear
'        tdbgFolhaRubi.Array = XFV_FOLHARUBI
'
'        XGT_SQL = _
'            "SELECT TAB.*, ProventosProvisao.prpr_vl_totalproventos AS TotalProventos FROM " & _
'            "(SELECT " & _
'            "   CENTRORESULTADOS.cere_cd_Pcr CRId,  " & _
'            "   CentroResultados.cere_cd_Estruturado CRCodigo,  " & _
'            "   CentroResultados.cere_tx_Descricao CRDescricao,   " & _
'            "   ISNULL(ProvisaoINSS.ProvisaoINSS, 0) ProvisaoINSS, " & _
'            "   ISNULL(ProvisaoIRRF.ProvisaoIRRF, 0) ProvisaoIRRF, " & _
'            "   ISNULL(ProvisaoINSS.ProvisaoINSS, 0) + ISNULL(ProvisaoIRRF.ProvisaoIRRF, 0) TotalCR " & _
'            "FROM " & _
'            "CENTRORESULTADOS "
'
'
'        XGT_SQL = XGT_SQL & _
'            "LEFT JOIN  " & _
'            "( " & _
'            "   SELECT Distribuicao.cere_cd_Pcr, dist_vl_valor AS ProvisaoINSS FROM NotasFiscais  " & _
'            "   INNER JOIN Distribuicao ON NotasFiscais.nofi_cd_notafiscal = Distribuicao.nofi_cd_notafiscal  " & _
'            "   INNER JOIN Duplicatas ON Duplicatas.dupl_nr_fatura  = NotasFiscais.nofi_nr_fatura  " & _
'            "   INNER JOIN PlanoContas ON PlanoContas.plco_cd_Conta = Distribuicao.plco_cd_Conta  " & _
'            "   WHERE  " & _
'            "       NotasFiscais.nofi_nr_provisao = " & CStr(xChave) & "    " & _
'            "       AND NotasFiscais.nofi_tx_tipomov = 'E' " & _
'            "       AND NotasFiscais.nofi_tx_historico = 'TRANSF PROVISÃO INSS RETIDO FUNCIONÁRIOS ' + REPLICATE('0', 2 - LEN(CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR))) + CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR) + '/' + CAST(YEAR(NotasFiscais.nofi_dt_emissao) AS VARCHAR) " & _
'            ") ProvisaoINSS ON ProvisaoINSS.cere_cd_Pcr = CentroResultados.cere_cd_Pcr  "
'
'        XGT_SQL = XGT_SQL & _
'            "LEFT JOIN  " & _
'            "( " & _
'            "   SELECT Distribuicao.cere_cd_Pcr, dist_vl_valor AS ProvisaoIRRF FROM NotasFiscais  " & _
'            "   INNER JOIN Distribuicao ON NotasFiscais.nofi_cd_notafiscal = Distribuicao.nofi_cd_notafiscal  " & _
'            "   INNER JOIN Duplicatas ON Duplicatas.dupl_nr_fatura  = NotasFiscais.nofi_nr_fatura  " & _
'            "   INNER JOIN PlanoContas ON PlanoContas.plco_cd_Conta = Distribuicao.plco_cd_Conta  " & _
'            "   WHERE  " & _
'            "       NotasFiscais.nofi_nr_provisao = " & CStr(xChave) & "    " & _
'            "       AND NotasFiscais.nofi_tx_tipomov = 'E' " & _
'            "       AND NotasFiscais.nofi_tx_historico = 'TRANSF PROVISÃO IRRF RETIDO FUNCIONÁRIOS ' + REPLICATE('0', 2 - LEN(CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR))) + CAST(MONTH(NotasFiscais.nofi_dt_emissao) AS VARCHAR) + '/' + CAST(YEAR(NotasFiscais.nofi_dt_emissao) AS VARCHAR) " & _
'            ") ProvisaoIRRF ON ProvisaoIRRF.cere_cd_Pcr = CentroResultados.cere_cd_Pcr       "
'
'        XGT_SQL = XGT_SQL & _
'            "WHERE  " & _
'            "   NOT ProvisaoINSS.ProvisaoINSS IS NULL OR  " & _
'            "   NOT ProvisaoIRRF.ProvisaoIRRF IS NULL " & _
'            ") AS TAB INNER JOIN ProventosProvisao ON ProventosProvisao.nofi_nr_provisao = " & CStr(xChave) & "  AND ProventosProvisao.cere_cd_Pcr = TAB.CRId"
'
'        SubQOpenRecordset XLO_RS, XGT_SQL, Estatico
'
'        XFV_FOLHARUBI.Insert 1, XLO_RS.RecordCount - 1
'
'        XLI_I = 0
'        While Not XLO_RS.EOF
'
'            XFV_FOLHARUBI(XLI_I, 0) = XLO_RS!CRCodigo & " - " & XLO_RS!CRDescricao
'
'            XFV_FOLHARUBI(XLI_I, GRID_VALORRETIDOINSS) = CStr(XLO_RS!ProvisaoINSS)
'            XLD_VALORRETIDOINSS = XLD_VALORRETIDOINSS + XLO_RS!ProvisaoINSS3
'
'            XFV_FOLHARUBI(XLI_I, GRID_VALORRETIDOIRRF) = CStr(XLO_RS!ProvisaoIRRF)
'            XLD_VALORRETIDOIRRF = XLD_VALORRETIDOIRRF + XLO_RS!ProvisaoIRRF
'
'            XLD_TOTALGERAL = XLD_TOTALGERAL + XLO_RS!TotalCR
'
'            XLI_I = XLI_I + 1
'            XLO_RS.MoveNext
'
'        Wend
'        XLO_RS.Close
'
'        tdbgFolhaRubi.Columns(GRID_CR).FooterText = "TOTAL"
'        tdbgFolhaRubi.Columns(GRID_VALORRETIDOINSS).FooterText = CStr(FormatNumber(XLD_VALORRETIDOINSS, 2, True, True, True))
'        tdbgFolhaRubi.Columns(GRID_VALORRETIDOIRRF).FooterText = CStr(FormatNumber(XLD_VALORRETIDOIRRF, 2, True, True, True))
'
'
'        lblTotalGeralProvisao.Caption = CStr(FormatNumber(XLD_TOTALGERAL, 2, True, True, True))
'    End If
End Sub

Private Sub optCaixa_Click()
    If optCaixa.Value = True Then
        lblData.Caption = "Mês do Pagamento:"
    Else
        lblData.Caption = "Mês de Competência:"
    End If
End Sub

Private Sub optCompetencia_Click()
    If optCaixa.Value = True Then
        lblData.Caption = "Mês do Pagamento:"
    Else
        lblData.Caption = "Mês de Competência:"
    End If
End Sub

Private Sub txtCCProvisaoINSSSalariosOrigem_GotFocus()
    Call subSelecionaTXT(txtCCProvisaoINSSSalariosOrigem)
End Sub

Private Sub txtCCProvisaoINSSSalariosOrigem_LostFocus()
   If txtCCProvisaoINSSSalariosOrigem.Text <> "" Then
        cboCCProvisaoINSSSalariosOrigem.BoundText = txtCCProvisaoINSSSalariosOrigem.Text
        If cboCCProvisaoINSSSalariosOrigem.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisaoINSSSalariosOrigem.SetFocus
        End If
    End If
End Sub

Private Sub cboCCProvisaoINSSSalariosOrigem_Change()
    If cboCCProvisaoINSSSalariosOrigem.Text <> "" Then
        datCCProvisaoINSSSalariosOrigem.Recordset.Bookmark = cboCCProvisaoINSSSalariosOrigem.SelectedItem
        txtCCProvisaoINSSSalariosOrigem.Text = cboCCProvisaoINSSSalariosOrigem.BoundText
    End If
End Sub

Private Sub txtCCProvisaoINSSSalariosDestino_GotFocus()
    Call subSelecionaTXT(txtCCProvisaoINSSSalariosDestino)
End Sub

Private Sub txtCCProvisaoINSSSalariosDestino_LostFocus()
   If txtCCProvisaoINSSSalariosDestino.Text <> "" Then
        cboCCProvisaoINSSSalariosDestino.BoundText = txtCCProvisaoINSSSalariosDestino.Text
        If cboCCProvisaoINSSSalariosDestino.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisaoINSSSalariosDestino.SetFocus
        End If
    End If
End Sub
    
Private Sub cboCCProvisaoINSSSalariosDestino_Change()
    If cboCCProvisaoINSSSalariosDestino.Text <> "" Then
        datCCProvisaoINSSSalariosDestino.Recordset.Bookmark = cboCCProvisaoINSSSalariosDestino.SelectedItem
        txtCCProvisaoINSSSalariosDestino.Text = cboCCProvisaoINSSSalariosDestino.BoundText
    End If
End Sub

Private Sub txtCCProvisaoIRRFSalariosOrigem_GotFocus()
    Call subSelecionaTXT(txtCCProvisaoIRRFSalariosOrigem)
End Sub

Private Sub txtCCProvisaoIRRFSalariosOrigem_LostFocus()
   If txtCCProvisaoIRRFSalariosOrigem.Text <> "" Then
        cboCCProvisaoIRRFSalariosOrigem.BoundText = txtCCProvisaoIRRFSalariosOrigem.Text
        If cboCCProvisaoIRRFSalariosOrigem.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisaoIRRFSalariosOrigem.SetFocus
        End If
    End If
End Sub

Private Sub cboCCProvisaoIRRFSalariosOrigem_Change()
    If cboCCProvisaoIRRFSalariosOrigem.Text <> "" Then
        datCCProvisaoIRRFSalariosOrigem.Recordset.Bookmark = cboCCProvisaoIRRFSalariosOrigem.SelectedItem
        txtCCProvisaoIRRFSalariosOrigem.Text = cboCCProvisaoIRRFSalariosOrigem.BoundText
    End If
End Sub

Private Sub txtCCProvisaoIRRFSalariosDestino_GotFocus()
    Call subSelecionaTXT(txtCCProvisaoIRRFSalariosDestino)
End Sub

Private Sub txtCCProvisaoIRRFSalariosDestino_LostFocus()
   If txtCCProvisaoIRRFSalariosDestino.Text <> "" Then
        cboCCProvisaoIRRFSalariosDestino.BoundText = txtCCProvisaoIRRFSalariosDestino.Text
        If cboCCProvisaoIRRFSalariosDestino.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCProvisaoIRRFSalariosDestino.SetFocus
        End If
    End If
End Sub
    
Private Sub cboCCProvisaoIRRFSalariosDestino_Change()
    If cboCCProvisaoIRRFSalariosDestino.Text <> "" Then
        datCCProvisaoIRRFSalariosDestino.Recordset.Bookmark = cboCCProvisaoIRRFSalariosDestino.SelectedItem
        txtCCProvisaoIRRFSalariosDestino.Text = cboCCProvisaoIRRFSalariosDestino.BoundText
    End If
End Sub

Private Sub cboCCMedicasOrigemCusto_Change()
    If cboCCMedicasOrigemCusto.Text <> "" Then
        txtCCMedicasOrigemCusto.Text = cboCCMedicasOrigemCusto.BoundText
    End If
End Sub

Private Sub cboCCMedicasDestinoCusto_Change()
    If cboCCMedicasDestinoCusto.Text <> "" Then
        txtCCMedicasDestinoCusto.Text = cboCCMedicasDestinoCusto.BoundText
    End If
End Sub

Private Sub cboCCMedicasOrigemDespesa_Change()
    If cboCCMedicasOrigemDespesa.Text <> "" Then
        txtCCMedicasOrigemDespesa.Text = cboCCMedicasOrigemDespesa.BoundText
    End If
End Sub

Private Sub cboCCMedicasDestinoDespesa_Change()
    If cboCCMedicasDestinoDespesa.Text <> "" Then
        txtCCMedicasDestinoDespesa.Text = cboCCMedicasDestinoDespesa.BoundText
    End If
End Sub

Private Sub cboCCOdontoOrigemCusto_Change()
    If cboCCOdontoOrigemCusto.Text <> "" Then
        txtCCOdontoOrigemCusto.Text = cboCCOdontoOrigemCusto.BoundText
    End If
End Sub

Private Sub cboCCOdontoDestinoCusto_Change()
    If cboCCOdontoDestinoCusto.Text <> "" Then
        txtCCOdontoDestinoCusto.Text = cboCCOdontoDestinoCusto.BoundText
    End If
End Sub

Private Sub cboCCOdontoOrigemDespesa_Change()
    If cboCCOdontoOrigemDespesa.Text <> "" Then
        txtCCOdontoOrigemDespesa.Text = cboCCOdontoOrigemDespesa.BoundText
    End If
End Sub

Private Sub cboCCOdontoDestinoDespesa_Change()
    If cboCCOdontoDestinoDespesa.Text <> "" Then
        txtCCOdontoDestinoDespesa.Text = cboCCOdontoDestinoDespesa.BoundText
    End If
End Sub

Private Sub txtCCMedicasOrigemCusto_GotFocus()
    Call subSelecionaMSK(txtCCMedicasOrigemCusto)
End Sub

Private Sub txtCCMedicasOrigemCusto_LostFocus()
    If txtCCMedicasOrigemCusto.Text <> "" Then
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            txtCCMedicasOrigemCusto.Text = Format(txtCCMedicasOrigemCusto.Text, XGT_MSKCODREDUZIDO)
        End If
        cboCCMedicasOrigemCusto.BoundText = txtCCMedicasOrigemCusto.Text
        If cboCCMedicasOrigemCusto.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCMedicasOrigemCusto.SetFocus
        End If
    End If
End Sub

Private Sub txtCCMedicasDestinoCusto_GotFocus()
    Call subSelecionaMSK(txtCCMedicasDestinoCusto)
End Sub

Private Sub txtCCMedicasDestinoCusto_LostFocus()
    If txtCCMedicasDestinoCusto.Text <> "" Then
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            txtCCMedicasDestinoCusto.Text = Format(txtCCMedicasDestinoCusto.Text, XGT_MSKCODREDUZIDO)
        End If
        cboCCMedicasDestinoCusto.BoundText = txtCCMedicasDestinoCusto.Text
        If cboCCMedicasDestinoCusto.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCMedicasDestinoCusto.SetFocus
        End If
    End If
End Sub

Private Sub txtCCMedicasOrigemDespesa_GotFocus()
    Call subSelecionaMSK(txtCCMedicasOrigemDespesa)
End Sub

Private Sub txtCCMedicasOrigemDespesa_LostFocus()
    If txtCCMedicasOrigemDespesa.Text <> "" Then
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            txtCCMedicasOrigemDespesa.Text = Format(txtCCMedicasOrigemDespesa.Text, XGT_MSKCODREDUZIDO)
        End If
        cboCCMedicasOrigemDespesa.BoundText = txtCCMedicasOrigemDespesa.Text
        If cboCCMedicasOrigemDespesa.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCMedicasOrigemDespesa.SetFocus
        End If
    End If
End Sub

Private Sub txtCCMedicasDestinoDespesa_GotFocus()
    Call subSelecionaMSK(txtCCMedicasDestinoDespesa)
End Sub

Private Sub txtCCMedicasDestinoDespesa_LostFocus()
    If txtCCMedicasDestinoDespesa.Text <> "" Then
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            txtCCMedicasDestinoDespesa.Text = Format(txtCCMedicasDestinoDespesa.Text, XGT_MSKCODREDUZIDO)
        End If
        cboCCMedicasDestinoDespesa.BoundText = txtCCMedicasDestinoDespesa.Text
        If cboCCMedicasDestinoDespesa.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCMedicasDestinoDespesa.SetFocus
        End If
    End If
End Sub

Private Sub txtCCOdontoOrigemCusto_GotFocus()
    Call subSelecionaMSK(txtCCOdontoOrigemCusto)
End Sub

Private Sub txtCCOdontoOrigemCusto_LostFocus()
    If txtCCOdontoOrigemCusto.Text <> "" Then
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            txtCCOdontoOrigemCusto.Text = Format(txtCCOdontoOrigemCusto.Text, XGT_MSKCODREDUZIDO)
        End If
        cboCCOdontoOrigemCusto.BoundText = txtCCOdontoOrigemCusto.Text
        If cboCCOdontoOrigemCusto.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCOdontoOrigemCusto.SetFocus
        End If
    End If
End Sub

Private Sub txtCCOdontoDestinoCusto_GotFocus()
    Call subSelecionaMSK(txtCCOdontoDestinoCusto)
End Sub

Private Sub txtCCOdontoDestinoCusto_LostFocus()
    If txtCCOdontoDestinoCusto.Text <> "" Then
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            txtCCOdontoDestinoCusto.Text = Format(txtCCOdontoDestinoCusto.Text, XGT_MSKCODREDUZIDO)
        End If
        cboCCOdontoDestinoCusto.BoundText = txtCCOdontoDestinoCusto.Text
        If cboCCOdontoDestinoCusto.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCOdontoDestinoCusto.SetFocus
        End If
    End If
End Sub
Private Sub txtCCOdontoOrigemDespesa_GotFocus()
    Call subSelecionaMSK(txtCCOdontoOrigemDespesa)
End Sub

Private Sub txtCCOdontoOrigemDespesa_LostFocus()
    If txtCCOdontoOrigemDespesa.Text <> "" Then
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            txtCCOdontoOrigemDespesa.Text = Format(txtCCOdontoOrigemDespesa.Text, XGT_MSKCODREDUZIDO)
        End If
        cboCCOdontoOrigemDespesa.BoundText = txtCCOdontoOrigemDespesa.Text
        If cboCCOdontoOrigemDespesa.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCOdontoOrigemDespesa.SetFocus
        End If
    End If
End Sub

Private Sub txtCCOdontoDestinoDespesa_GotFocus()
    Call subSelecionaMSK(txtCCOdontoDestinoDespesa)
End Sub

Private Sub txtCCOdontoDestinoDespesa_LostFocus()
    If txtCCOdontoDestinoDespesa.Text <> "" Then
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            txtCCOdontoDestinoDespesa.Text = Format(txtCCOdontoDestinoDespesa.Text, XGT_MSKCODREDUZIDO)
        End If
        cboCCOdontoDestinoDespesa.BoundText = txtCCOdontoDestinoDespesa.Text
        If cboCCOdontoDestinoDespesa.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtCCOdontoDestinoDespesa.SetFocus
        End If
    End If
End Sub

