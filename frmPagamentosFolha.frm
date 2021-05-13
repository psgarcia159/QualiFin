VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmPagamentosFolha 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Pagamentos da Folha"
   ClientHeight    =   8490
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12360
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8490
   ScaleWidth      =   12360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSair 
      Caption         =   "Sair"
      Height          =   495
      Left            =   1560
      TabIndex        =   13
      Top             =   6480
      Width           =   1095
   End
   Begin VB.CommandButton cmdGravar 
      Caption         =   "Gravar"
      Height          =   495
      Left            =   120
      TabIndex        =   12
      Top             =   6480
      Width           =   1095
   End
   Begin TabDlg.SSTab SSTab 
      Height          =   6255
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12375
      _ExtentX        =   21828
      _ExtentY        =   11033
      _Version        =   393216
      Tabs            =   2
      TabHeight       =   520
      TabCaption(0)   =   "Contas Correntes"
      TabPicture(0)   =   "frmPagamentosFolha.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "lblDataTransferencia"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label1"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label5"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "dtpFim"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "dtpInicio"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "dtpTransferencia"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "frmINSS13"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Frame2"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Frame3"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "fraNumeroProvisao"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Frame1"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Frame4"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "cmdPesquisar"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).ControlCount=   13
      TabCaption(1)   =   "Pagamentos"
      TabPicture(1)   =   "frmPagamentosFolha.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "tdgAnalitico"
      Tab(1).Control(1)=   "adoAnalitico"
      Tab(1).Control(2)=   "cmdExportPagamentos"
      Tab(1).ControlCount=   3
      Begin VB.CommandButton cmdPesquisar 
         Caption         =   "Pesquisar"
         Height          =   375
         Left            =   5160
         TabIndex        =   45
         Top             =   550
         Width           =   1575
      End
      Begin VB.Frame Frame4 
         Caption         =   "IRRF"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   120
         TabIndex        =   35
         Top             =   3960
         Width           =   6015
         Begin VB.TextBox txtIRRF 
            Height          =   315
            Left            =   1080
            MaxLength       =   7
            TabIndex        =   36
            Top             =   320
            Width           =   555
         End
         Begin MSDataListLib.DataCombo cboIRRF 
            Bindings        =   "frmPagamentosFolha.frx":0038
            Height          =   315
            Left            =   1680
            TabIndex        =   37
            Top             =   320
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin MSAdodcLib.Adodc datIRRF 
            Height          =   330
            Left            =   6120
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
         Begin VB.Label Label13 
            Caption         =   "C/C Origem:"
            Height          =   255
            Left            =   120
            TabIndex        =   38
            Top             =   360
            Width           =   975
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "INSS"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   6240
         TabIndex        =   31
         Top             =   3000
         Width           =   6015
         Begin VB.TextBox txtINSS 
            Height          =   315
            Left            =   1080
            MaxLength       =   7
            TabIndex        =   32
            Top             =   320
            Width           =   555
         End
         Begin MSDataListLib.DataCombo cboINSS 
            Bindings        =   "frmPagamentosFolha.frx":004E
            Height          =   315
            Left            =   1680
            TabIndex        =   33
            Top             =   320
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin MSAdodcLib.Adodc datINSS 
            Height          =   330
            Left            =   6120
            Top             =   360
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
         Begin VB.Label Label11 
            Caption         =   "C/C Origem:"
            Height          =   255
            Left            =   120
            TabIndex        =   34
            Top             =   360
            Width           =   975
         End
      End
      Begin VB.Frame fraNumeroProvisao 
         Caption         =   "Número da Provisão"
         Height          =   615
         Left            =   9600
         TabIndex        =   10
         Top             =   360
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
            TabIndex        =   11
            Top             =   240
            Width           =   2175
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "13º Salário"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   6240
         TabIndex        =   6
         Top             =   2040
         Width           =   6015
         Begin VB.TextBox txt13Salario 
            Height          =   315
            Left            =   1080
            MaxLength       =   7
            TabIndex        =   7
            Top             =   300
            Width           =   555
         End
         Begin MSDataListLib.DataCombo cbo13Salario 
            Bindings        =   "frmPagamentosFolha.frx":0064
            Height          =   315
            Left            =   1680
            TabIndex        =   8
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
         Begin MSAdodcLib.Adodc dat13Salario 
            Height          =   330
            Left            =   6120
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
         Begin VB.Label Label10 
            Caption         =   "C/C Origem:"
            Height          =   255
            Left            =   120
            TabIndex        =   9
            Top             =   360
            Width           =   975
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Férias"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   120
         TabIndex        =   4
         Top             =   2040
         Width           =   6015
         Begin VB.TextBox txtFerias 
            Height          =   315
            Left            =   1080
            MaxLength       =   7
            TabIndex        =   24
            Top             =   320
            Width           =   555
         End
         Begin MSDataListLib.DataCombo cboFerias 
            Bindings        =   "frmPagamentosFolha.frx":007F
            Height          =   315
            Left            =   1680
            TabIndex        =   25
            Top             =   320
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin MSAdodcLib.Adodc datFerias 
            Height          =   330
            Left            =   6240
            Top             =   360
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
         Begin VB.Label Label7 
            Caption         =   "C/C Origem:"
            Height          =   255
            Left            =   120
            TabIndex        =   5
            Top             =   360
            Width           =   975
         End
      End
      Begin VB.Frame frmINSS13 
         Caption         =   "FGTS"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   120
         TabIndex        =   2
         Top             =   3000
         Width           =   6015
         Begin VB.TextBox txtFGTS 
            Height          =   315
            Left            =   1080
            MaxLength       =   7
            TabIndex        =   26
            Top             =   320
            Width           =   555
         End
         Begin MSDataListLib.DataCombo cboFGTS 
            Bindings        =   "frmPagamentosFolha.frx":0097
            Height          =   315
            Left            =   1680
            TabIndex        =   27
            Top             =   320
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin MSAdodcLib.Adodc datFGTS 
            Height          =   330
            Left            =   6120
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
         Begin VB.Label Label6 
            Caption         =   "C/C Origem:"
            Height          =   255
            Left            =   120
            TabIndex        =   3
            Top             =   360
            Width           =   975
         End
      End
      Begin VB.CommandButton cmdExportPagamentos 
         Height          =   330
         Left            =   -63240
         Picture         =   "frmPagamentosFolha.frx":00AD
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   5640
         Width           =   375
      End
      Begin MSAdodcLib.Adodc adoAnalitico 
         Height          =   375
         Left            =   -74880
         Top             =   5640
         Visible         =   0   'False
         Width           =   3495
         _ExtentX        =   6165
         _ExtentY        =   661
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
      Begin MSComCtl2.DTPicker dtpTransferencia 
         Height          =   315
         Left            =   1680
         TabIndex        =   22
         Top             =   1440
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         _Version        =   393216
         DateIsNull      =   -1  'True
         Format          =   125304833
         CurrentDate     =   37460
      End
      Begin TrueOleDBGrid70.TDBGrid tdgAnalitico 
         Bindings        =   "frmPagamentosFolha.frx":025C
         Height          =   5055
         Left            =   -74880
         TabIndex        =   28
         Top             =   480
         Width           =   12015
         _ExtentX        =   21193
         _ExtentY        =   8916
         _LayoutType     =   4
         _RowHeight      =   25
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Provisão"
         Columns(0).DataField=   "TipoDoc"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Centro de Resultado"
         Columns(1).DataField=   "CRDescricao"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Estruturado"
         Columns(2).DataField=   "CREstruturado"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   16
         Columns(3)._MaxComboItems=   5
         Columns(3).ValueItems(0)._DefaultItem=   0
         Columns(3).ValueItems(0).Value=   "1"
         Columns(3).ValueItems(0).Value.vt=   8
         Columns(3).ValueItems(0).DisplayValue=   "Simples"
         Columns(3).ValueItems(0).DisplayValue.vt=   8
         Columns(3).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(3).ValueItems(1)._DefaultItem=   0
         Columns(3).ValueItems(1).Value=   "2"
         Columns(3).ValueItems(1).Value.vt=   8
         Columns(3).ValueItems(1).DisplayValue=   "Simples"
         Columns(3).ValueItems(1).DisplayValue.vt=   8
         Columns(3).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(3).ValueItems(2)._DefaultItem=   0
         Columns(3).ValueItems(2).Value=   "3"
         Columns(3).ValueItems(2).Value.vt=   8
         Columns(3).ValueItems(2).DisplayValue=   "Composta"
         Columns(3).ValueItems(2).DisplayValue.vt=   8
         Columns(3).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
         Columns(3).ValueItems.Count=   3
         Columns(3).Caption=   "Valor"
         Columns(3).DataField=   "Valor"
         Columns(3).NumberFormat=   "Standard"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   4
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).Size  =   3
         Splits(0).Size.vt=   2
         Splits(0).RecordSelectors=   0   'False
         Splits(0).RecordSelectorWidth=   503
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0).ScrollBars=   0
         Splits(0).AllowColMove=   -1  'True
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=4"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=20"
         Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
         Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(8)=   "Column(0).Merge=1"
         Splits(0)._ColumnProps(9)=   "Column(0)._MinWidth=113"
         Splits(0)._ColumnProps(10)=   "Column(1).Width=7938"
         Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=7858"
         Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=528"
         Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
         Splits(0)._ColumnProps(16)=   "Column(1).AllowFocus=0"
         Splits(0)._ColumnProps(17)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(18)=   "Column(1)._MinWidth=113"
         Splits(0)._ColumnProps(19)=   "Column(2).Width=1773"
         Splits(0)._ColumnProps(20)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(2)._WidthInPix=1693"
         Splits(0)._ColumnProps(22)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(23)=   "Column(2)._ColStyle=20"
         Splits(0)._ColumnProps(24)=   "Column(2).WrapText=1"
         Splits(0)._ColumnProps(25)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(26)=   "Column(3).Width=2461"
         Splits(0)._ColumnProps(27)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(28)=   "Column(3)._WidthInPix=2381"
         Splits(0)._ColumnProps(29)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(30)=   "Column(3)._ColStyle=786"
         Splits(0)._ColumnProps(31)=   "Column(3).WrapText=1"
         Splits(0)._ColumnProps(32)=   "Column(3).AllowFocus=0"
         Splits(0)._ColumnProps(33)=   "Column(3).Order=4"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   3
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         ColumnFooters   =   -1  'True
         DefColWidth     =   0
         HeadLines       =   2
         FootLines       =   2
         MultipleLines   =   1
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
         _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=50,.parent=29"
         _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=47,.parent=30"
         _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=48,.parent=31"
         _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=49,.parent=123"
         _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=134,.parent=29,.alignment=0"
         _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=131,.parent=30,.alignment=2"
         _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=132,.parent=31"
         _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=133,.parent=123"
         _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=90,.parent=29"
         _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=87,.parent=30"
         _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=88,.parent=31,.namedParent=35"
         _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=89,.parent=123"
         _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=138,.parent=29,.alignment=1"
         _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=135,.parent=30,.alignment=1"
         _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=136,.parent=31"
         _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=137,.parent=123"
         _StyleDefs(52)  =   "Named:id=33:Normal"
         _StyleDefs(53)  =   ":id=33,.parent=0"
         _StyleDefs(54)  =   "Named:id=34:Heading"
         _StyleDefs(55)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(56)  =   ":id=34,.wraptext=-1"
         _StyleDefs(57)  =   "Named:id=35:Footing"
         _StyleDefs(58)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H80000005&,.fgcolor=&H80000012&"
         _StyleDefs(59)  =   ":id=35,.bold=-1,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(60)  =   ":id=35,.fontname=MS Sans Serif"
         _StyleDefs(61)  =   "Named:id=36:Selected"
         _StyleDefs(62)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(63)  =   "Named:id=37:Caption"
         _StyleDefs(64)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(65)  =   "Named:id=38:HighlightRow"
         _StyleDefs(66)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(67)  =   "Named:id=39:EvenRow"
         _StyleDefs(68)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(69)  =   "Named:id=40:OddRow"
         _StyleDefs(70)  =   ":id=40,.parent=33"
         _StyleDefs(71)  =   "Named:id=41:RecordSelector"
         _StyleDefs(72)  =   ":id=41,.parent=34"
         _StyleDefs(73)  =   "Named:id=42:FilterBar"
         _StyleDefs(74)  =   ":id=42,.parent=33"
      End
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1680
         TabIndex        =   43
         Top             =   600
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         _Version        =   393216
         Format          =   125304833
         CurrentDate     =   37438
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3720
         TabIndex        =   44
         Top             =   600
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         _Version        =   393216
         Format          =   125304833
         CurrentDate     =   37468
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         Height          =   255
         Left            =   3120
         TabIndex        =   42
         Top             =   660
         Width           =   495
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Início:"
         Height          =   255
         Left            =   120
         TabIndex        =   41
         Top             =   660
         Width           =   1455
      End
      Begin VB.Label lblDataTransferencia 
         Caption         =   "Data Transferência:"
         Height          =   255
         Left            =   120
         TabIndex        =   23
         Top             =   1500
         Width           =   1455
      End
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc adoSintetico 
      Height          =   375
      Left            =   120
      Top             =   7680
      Visible         =   0   'False
      Width           =   4575
      _ExtentX        =   8070
      _ExtentY        =   661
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
   Begin VB.Label lblTotalIRRF 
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
      Left            =   9960
      TabIndex        =   40
      Top             =   7800
      Width           =   2055
   End
   Begin VB.Label Label15 
      Alignment       =   1  'Right Justify
      Caption         =   "Total Pago IRRF:"
      Height          =   255
      Left            =   8280
      TabIndex        =   39
      Top             =   7800
      Width           =   1695
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "Total Pago INSS:"
      Height          =   255
      Left            =   8280
      TabIndex        =   30
      Top             =   7440
      Width           =   1695
   End
   Begin VB.Label lblTotalINSS 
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
      Left            =   9960
      TabIndex        =   29
      Top             =   7440
      Width           =   2055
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
      Left            =   8400
      TabIndex        =   21
      Top             =   8160
      Width           =   1575
   End
   Begin VB.Label lblTotalGeral 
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
      Left            =   9960
      TabIndex        =   20
      Top             =   8160
      Width           =   2055
   End
   Begin VB.Label lblTotalFGTS 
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
      Left            =   9960
      TabIndex        =   19
      Top             =   7080
      Width           =   2055
   End
   Begin VB.Label Label14 
      Alignment       =   1  'Right Justify
      Caption         =   "Total Pago FGTS:"
      Height          =   255
      Left            =   8280
      TabIndex        =   18
      Top             =   7080
      Width           =   1695
   End
   Begin VB.Label lblTotalFerias 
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
      Left            =   9960
      TabIndex        =   17
      Top             =   6720
      Width           =   2055
   End
   Begin VB.Label lblTotal13Salario 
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
      Left            =   9960
      TabIndex        =   16
      Top             =   6360
      Width           =   2055
   End
   Begin VB.Label lblTituloTotalProvisaoIRRF 
      Alignment       =   1  'Right Justify
      Caption         =   "Total Pago Férias:"
      Height          =   255
      Left            =   8400
      TabIndex        =   15
      Top             =   6720
      Width           =   1575
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Total Pago 13º Salário:"
      Height          =   255
      Left            =   8280
      TabIndex        =   14
      Top             =   6360
      Width           =   1695
   End
   Begin VB.Line Line 
      X1              =   8280
      X2              =   12480
      Y1              =   8100
      Y2              =   8100
   End
End
Attribute VB_Name = "frmPagamentosFolha"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const PROVISAO As Integer = 0
Const CENTRORESULTADO As Integer = 1
Const ESTRUTURADO As Integer = 2
Const VALOR As Integer = 3

Private Sub PreencherDados(XLD_INICIO As Date, XLD_FINAL As Date, XLI_EMPRESA As Integer, XLI_TIPODOC13SALARIO As Integer, XLI_TIPODOCFERIAS As Integer, XLI_TIPODOCFGTS As Integer, XLI_TIPODOCINSS As Integer, XLI_TIPODOCIRRF As Integer)
    Dim XLD_FERIAS As Double
    Dim XLD_13SALARIO As Double
    Dim XLD_FGTS As Double
    Dim XLD_INSS As Double
    Dim XLD_IRRF As Double
    Dim XLD_TOTAL As Double
    
    subCarregaDadosNV adoAnalitico, "", "", "", "EXEC pr_sel_pagamentosFolha @empresa = " & CStr(XLI_EMPRESA) & ", @analitico = 1, @inicio = " & FunNuloData(XLD_INICIO, "Sql Server") & ", @fim = " & FunNuloData(XLD_FINAL, "Sql Server") & ", @tipodoc13salario = " & CStr(XLI_TIPODOC13SALARIO) & ", @tipodocFerias = " & CStr(XLI_TIPODOCFERIAS) & ", @tipodocFgts = " & CStr(XLI_TIPODOCFGTS) & ", @tipodocInss = " & CStr(XLI_TIPODOCINSS) & ", @tipodocIrrf = " & CStr(XLI_TIPODOCIRRF)
    subCarregaDadosNV adoSintetico, "", "", "", "EXEC pr_sel_pagamentosFolha @empresa = " & CStr(XLI_EMPRESA) & ", @analitico = 0, @inicio = " & FunNuloData(XLD_INICIO, "Sql Server") & ", @fim = " & FunNuloData(XLD_FINAL, "Sql Server") & ", @tipodoc13salario = " & CStr(XLI_TIPODOC13SALARIO) & ", @tipodocFerias = " & CStr(XLI_TIPODOCFERIAS) & ", @tipodocFgts = " & CStr(XLI_TIPODOCFGTS) & ", @tipodocInss = " & CStr(XLI_TIPODOCINSS) & ", @tipodocIrrf = " & CStr(XLI_TIPODOCIRRF)
    
    XLD_FERIAS = 0
    XLD_13SALARIO = 0
    XLD_FGTS = 0
    XLD_INSS = 0
    XLD_IRRF = 0
    XLD_TOTAL = 0
    
    If (Not adoAnalitico.Recordset.EOF And Not adoAnalitico.Recordset.BOF) Then
        adoAnalitico.Recordset.MoveFirst
    End If
    
    While Not adoAnalitico.Recordset.EOF And Not adoAnalitico.Recordset.BOF
    
            XLD_TOTAL = XLD_TOTAL + CDbl(adoAnalitico.Recordset("Valor"))
            
            If (CInt(adoAnalitico.Recordset("IdTipoDoc")) = XLI_TIPODOC13SALARIO) Then
                XLD_13SALARIO = XLD_13SALARIO + CDbl(adoAnalitico.Recordset("Valor"))
            ElseIf (CInt(adoAnalitico.Recordset("IdTipoDoc")) = XLI_TIPODOCFERIAS) Then
                XLD_FERIAS = XLD_FERIAS + CDbl(adoAnalitico.Recordset("Valor"))
            ElseIf (CInt(adoAnalitico.Recordset("IdTipoDoc")) = XLI_TIPODOCFGTS) Then
                XLD_FGTS = XLD_FGTS + CDbl(adoAnalitico.Recordset("Valor"))
            ElseIf (CInt(adoAnalitico.Recordset("IdTipoDoc")) = XLI_TIPODOCINSS) Then
                XLD_INSS = XLD_INSS + CDbl(adoAnalitico.Recordset("Valor"))
            ElseIf (CInt(adoAnalitico.Recordset("IdTipoDoc")) = XLI_TIPODOCIRRF) Then
                XLD_IRRF = XLD_IRRF + CDbl(adoAnalitico.Recordset("Valor"))
            End If
    
            adoAnalitico.Recordset.MoveNext
    Wend
    
    lblTotal13Salario.Caption = CStr(FormatNumber(XLD_13SALARIO, 2, True, True, True))
    lblTotalFerias.Caption = CStr(FormatNumber(XLD_FERIAS, 2, True, True, True))
    lblTotalFGTS.Caption = CStr(FormatNumber(XLD_FGTS, 2, True, True, True))
    lblTotalINSS.Caption = CStr(FormatNumber(XLD_INSS, 2, True, True, True))
    lblTotalIRRF.Caption = CStr(FormatNumber(XLD_IRRF, 2, True, True, True))
    
    lblTotalGeral.Caption = CStr(FormatNumber(XLD_TOTAL, 2, True, True, True))
    
    tdgAnalitico.Columns(ESTRUTURADO).FooterText = "TOTAL"
    tdgAnalitico.Columns(VALOR).FooterText = CStr(FormatNumber(XLD_TOTAL, 2, True, True, True))
End Sub

Private Sub cmdExportPagamentos_Click()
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
    
    tdgAnalitico.ExportToDelimitedFile tmpFile, , ";"
 
    Close tmpFile
    
    'Now use this to add the Headers (to a new file)
    Open tmpFile For Input As #1
    Open outFile For Output As #2
 
    'Write Headers
    
    For i = 0 To tdgAnalitico.Columns.Count - 1
         If i = 0 Then
             sLine = Chr(34) & tdgAnalitico.Columns(i).Caption & Chr(34)
         Else
             sLine = sLine & ";" & Chr(34) & tdgAnalitico.Columns(i).Caption & Chr(34)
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
    
    MsgBox "Total exportado: " & adoAnalitico.Recordset.RecordCount & " registros", vbInformation, "Informação"
    
End Sub

Private Function validaCampos() As Boolean

    Dim result As Boolean
    Dim message As String
    
    result = False
    message = ""

    If cboFerias.Text = "" Then
        message = message & "Conta corrente origem para Férias é obrigatório" & vbCrLf
        result = True
    End If
    
    If cbo13Salario.Text = "" Then
        message = message & "Conta corrente origem para 13º Salário é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboINSS.Text = "" Then
        message = message & "Conta corrente origem para INSS é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboFGTS.Text = "" Then
        message = message & "Conta corrente origem para FGTS é obrigatório" & vbCrLf
        result = True
    End If
    
    If cboIRRF.Text = "" Then
        message = message & "Conta corrente origem para IRRF é obrigatório" & vbCrLf
        result = True
    End If
    
    If result = True Then
         MsgBox message, vbInformation, "Informação"
    End If
    
    validaCampos = result

End Function

Private Sub cmdGravar_Click()
    
    Dim XLI_PROVISAO As Integer
    Dim XLI_I As Integer
    Dim XLI_SQL As String
    Dim XLO_RS As ADODB.Recordset
    
    Me.MousePointer = vbHourglass
    
    If validaCampos = True Then
        Exit Sub
    End If
    
    SubQOpenRecordset XLO_RS, "SELECT * FROM ContasProvisaoPagamentosFolha WHERE empr_cd_empresa =" & PCodEmpresa, "Estatico"
    
    If (XLO_RS.BOF And XLO_RS.EOF) Then
    
        XLI_SQL = "INSERT INTO ContasProvisaoPagamentosFolha (" & _
                  "empr_cd_empresa, coco_cd_origemFerias, coco_cd_origem13, " & _
                  "coco_cd_origemFGTS, coco_cd_origemINSS, coco_cd_origemIRRF) VALUES ( " & _
                  "" & PCodEmpresa & "," & CInt(txtFerias.Text) & "," & CInt(txt13Salario.Text) & "," & _
                  "" & CInt(txtFGTS.Text) & "," & CInt(txtINSS.Text) & "," & CInt(txtIRRF.Text) & ")"
    Else
        XLI_SQL = "UPDATE ContasProvisaoPagamentosFolha SET " & _
                  "coco_cd_origemFerias = " & CInt(txtFerias.Text) & ", coco_cd_origem13 = " & CInt(txt13Salario.Text) & ", coco_cd_origemFGTS = " & CInt(txtFGTS.Text) & "," & _
                  "coco_cd_origemINSS = " & CInt(txtINSS.Text) & ", coco_cd_origemIRRF = " & CInt(txtIRRF.Text) & " WHERE empr_cd_empresa = " & PCodEmpresa
    End If
    
    Conexao.Execute XLI_SQL
    
    XLI_PROVISAO = FunPegaGuardaUltimo("P")
    adoSintetico.Recordset.MoveFirst

    While Not adoSintetico.Recordset.BOF And Not adoSintetico.Recordset.EOF
        If CInt(adoSintetico.Recordset("IdTipoDoc").Value) = 146 Then
            Transferencia XLI_PROVISAO, 146, "13º SALARIO", cbo13Salario.BoundText, CInt(adoSintetico.Recordset("ContaCorrenteCodigo")), adoSintetico.Recordset("ContaCorrenteDestino"), 137, 137, dtpTransferencia.Value, adoAnalitico
        ElseIf CInt(adoSintetico.Recordset("IdTipoDoc").Value) = 147 Then
            Transferencia XLI_PROVISAO, 147, "FERIAS", cboFerias.BoundText, CInt(adoSintetico.Recordset("ContaCorrenteCodigo")), adoSintetico.Recordset("ContaCorrenteDestino"), 137, 137, dtpTransferencia.Value, adoAnalitico
        ElseIf CInt(adoSintetico.Recordset("IdTipoDoc").Value) = 148 Then
            Transferencia XLI_PROVISAO, 148, "FGTS", cboFGTS.BoundText, CInt(adoSintetico.Recordset("ContaCorrenteCodigo")), adoSintetico.Recordset("ContaCorrenteDestino"), 137, 137, dtpTransferencia.Value, adoAnalitico
        ElseIf CInt(adoSintetico.Recordset("IdTipoDoc").Value) = 149 Then
            Transferencia XLI_PROVISAO, 149, "INSS", cboINSS.BoundText, CInt(adoSintetico.Recordset("ContaCorrenteCodigo")), adoSintetico.Recordset("ContaCorrenteDestino"), 137, 137, dtpTransferencia.Value, adoAnalitico
        ElseIf CInt(adoSintetico.Recordset("IdTipoDoc").Value) = 151 Then
            Transferencia XLI_PROVISAO, 151, "IRRF", cboIRRF.BoundText, CInt(adoSintetico.Recordset("ContaCorrenteCodigo")), adoSintetico.Recordset("ContaCorrenteDestino"), 137, 137, dtpTransferencia.Value, adoAnalitico
        End If
        adoSintetico.Recordset.MoveNext
    Wend

    'Conexao.Execute "EXEC sp_ProvisaoISS @empresa = " & CStr(PCodEmpresa) & ", @emissao = " & FunNuloData("01/" & Month(dtpCompetenciaISS.Value) & "/" & Year(dtpCompetenciaISS.Value), "Sql Server") & ", @NumeroProvisao = " & CStr(Format(XLI_PROVISAO, "0"))

    cmdGravar.Enabled = False
    lblNumeroProvisao.Caption = CStr(Format(XLI_PROVISAO, "0"))
    
    Me.MousePointer = vbDefault

    MsgBox "Operação efetuada com sucesso", vbInformation, "Informação"
End Sub

Private Sub CmdPesquisar_Click()
    PreencherDados dtpInicio.Value, dtpFim.Value, PCodEmpresa, 146, 147, 148, 149, 151
End Sub

Private Sub CmdSair_Click()
    Unload Me
End Sub

Private Sub Transferencia(XLI_PROVISAO As Integer, XLI_TIPODOC As Integer, XLT_TIPO As String, ContaCorrente As Integer, ContaCorrenteDestino As Integer, DescricaoContaCorrenteDestino As String, TipoDocumentoPagar As Integer, TipoDocumentoReceber As Integer, Pagamento As Date, dados As Adodc)
        Dim XLI_I As Integer
        Dim XLI_FATURA As Long
        Dim XLI_IDNOTAFISCAL As Long
        Dim XLI_IDDUPLICATA As Long
        Dim XLD_VALORBRUTO As Double
        Dim XLO_RS As ADODB.Recordset
        Dim XLO_CR As ADODB.Recordset
        Dim XLI_CONTACONTABIL As Integer
        Dim XLI_CONTACONTABILDESTINO As Integer

        'VALOR BRUTO
        dados.Recordset.MoveFirst
        While Not dados.Recordset.BOF And Not dados.Recordset.EOF
            If dados.Recordset("IdTipoDoc") = XLI_TIPODOC And CInt(dados.Recordset("ContaCorrenteCodigo")) = ContaCorrenteDestino Then
                XLD_VALORBRUTO = XLD_VALORBRUTO + CDbl(dados.Recordset("Valor").Value)
            End If
            dados.Recordset.MoveNext
        Wend

        SubQOpenRecordset XLO_RS, "SELECT coco_cd_codigo, plco_cd_Conta FROM ContasCorrente WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & " AND coco_cd_codigo IN (" & ContaCorrente & ", " & ContaCorrenteDestino & ")", Estatico
        While Not XLO_RS.EOF
            If XLO_RS!coco_cd_codigo = ContaCorrente Then
                XLI_CONTACONTABIL = XLO_RS!plco_cd_conta
            ElseIf XLO_RS!coco_cd_codigo = ContaCorrenteDestino Then
                XLI_CONTACONTABILDESTINO = XLO_RS!plco_cd_conta
            End If
            XLO_RS.MoveNext
        Wend
        XLO_RS.Close

        For XLI_I = 0 To 1

            SubQOpenRecordset XLO_RS, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
            XLO_RS.AddNew

            XLI_FATURA = FunPegaGuardaUltimo("F")
            XLO_RS!nofi_dt_emissao = Format$(dtpTransferencia.Value, "DD/MM/YY")

            If (XLI_I = 0 Or XLI_I = 2) Then
                XLO_RS!nofi_tx_tipomov = "S"
            Else
                XLO_RS!nofi_tx_tipomov = "E"
            End If

            XLO_RS!nofi_tx_status = "R"
            XLO_RS!nofi_nr_documento = Format(FunPegaGuardaUltimo("D"), "A000000000")
            XLO_RS!nofi_nr_provisao = XLI_PROVISAO
            XLO_RS!focl_cd_forncli = Null
            XLO_RS!nofi_tx_serie = "U"

            If (XLI_I = 0) Then
                XLO_RS!tido_cd_TipoDoc = TipoDocumentoPagar
            Else
                XLO_RS!tido_cd_TipoDoc = TipoDocumentoReceber
            End If

            XLO_RS!nofi_dt_entrada = Format$(dtpTransferencia.Value, "DD/MM/YY")

            If (XLI_I = 0) Then
                XLO_RS!nofi_tx_historico = "TRANSF " & XLT_TIPO & " p/ " & DescricaoContaCorrenteDestino & " " & Format$(dtpTransferencia.Value, "MM/YYYY")
            Else
                XLO_RS!nofi_tx_historico = "TRANSF " & XLT_TIPO & " " & Format$(dtpTransferencia.Value, "MM/YYYY")
            End If

            XLO_RS!nofi_vl_valor = XLD_VALORBRUTO

            If (dados.Recordset.RecordCount > 1) Then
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

            dados.Recordset.MoveFirst
            While Not dados.Recordset.BOF And Not dados.Recordset.EOF
                    If (CDbl(dados.Recordset("Valor").Value) > 0 And dados.Recordset("IdTipoDoc") = XLI_TIPODOC) And CInt(dados.Recordset("ContaCorrenteCodigo")) = ContaCorrenteDestino Then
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
                                    "    " & IIf(XLI_I = 0, XLI_CONTACONTABIL, XLI_CONTACONTABILDESTINO) & ", " & _
                                    "    " & dados.Recordset("CRId").Value & ", " & _
                                    "    " & XLI_IDNOTAFISCAL & ", " & _
                                    "    " & Replace(dados.Recordset("Valor").Value, ",", ".") & ", " & _
                                    "    0, " & _
                                    "    NULL " & _
                                    ")"
                End If

                dados.Recordset.MoveNext
            Wend

            SubQOpenRecordset XLO_RS, "SELECT * FROM Duplicatas WHERE dupl_cd_duplicata = -1", Dinamico
            XLO_RS.AddNew

            XLO_RS!dupl_nr_duplicata = "U"
            XLO_RS!dupl_dt_vencimento = Format$(Pagamento, "DD/MM/YY")
            XLO_RS!dupl_vl_GlosaDevolucao = 0
            XLO_RS!dupl_vl_valor = XLD_VALORBRUTO
            XLO_RS!dupl_tx_status = "R"
            XLO_RS!dupl_tx_tipopagrec = "4"
            XLO_RS!dupl_tx_docpagrec = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")

            If (XLI_I = 0) Then
                XLO_RS!coco_cd_codigo = ContaCorrente
            ElseIf (XLI_I = 1) Then
                XLO_RS!coco_cd_codigo = ContaCorrenteDestino
            End If

            XLO_RS!bafo_cd_codigo = Null
            If (XLI_I = 0 Or XLI_I = 2) Then
                XLO_RS!dupl_tx_debcred = "D"
            Else
                XLO_RS!dupl_tx_debcred = "C"
            End If

            XLO_RS!dupl_nr_fatura = XLI_FATURA
            XLO_RS!dupl_dt_pagrec = Format$(Pagamento, "DD/MM/YY")

            XLO_RS.Update
            XLI_IDDUPLICATA = XLO_RS!dupl_cd_Duplicata
            XLO_RS.Close

        Next XLI_I
End Sub

Private Sub txtFGTS_GotFocus()
    Call subSelecionaTXT(txtFGTS)
End Sub

Private Sub txtFGTS_LostFocus()
   If txtFGTS.Text <> "" Then
        cboFGTS.BoundText = txtFGTS.Text
        If cboFGTS.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtFGTS.SetFocus
        End If
    End If
End Sub

Private Sub cboFGTS_Change()
    If cboFGTS.Text <> "" Then
        datFGTS.Recordset.Bookmark = cboFGTS.SelectedItem
        txtFGTS.Text = cboFGTS.BoundText
    End If
End Sub
    
Private Sub txtIRRF_GotFocus()
    Call subSelecionaTXT(txtIRRF)
End Sub

Private Sub txtIRRF_LostFocus()
   If txtIRRF.Text <> "" Then
        cboIRRF.BoundText = txtIRRF.Text
        If cboIRRF.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtIRRF.SetFocus
        End If
    End If
End Sub

Private Sub cboIRRF_Change()
    If cboIRRF.Text <> "" Then
        datIRRF.Recordset.Bookmark = cboIRRF.SelectedItem
        txtIRRF.Text = cboIRRF.BoundText
    End If
End Sub

Private Sub txtINSS_GotFocus()
    Call subSelecionaTXT(txtINSS)
End Sub

Private Sub txtINSS_LostFocus()
   If txtINSS.Text <> "" Then
        cboINSS.BoundText = txtINSS.Text
        If cboINSS.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtINSS.SetFocus
        End If
    End If
End Sub

Private Sub cboINSS_Change()
    If cboINSS.Text <> "" Then
        datINSS.Recordset.Bookmark = cboINSS.SelectedItem
        txtINSS.Text = cboINSS.BoundText
    End If
End Sub

Private Sub txtFerias_GotFocus()
    Call subSelecionaTXT(txtFerias)
End Sub

Private Sub txtFerias_LostFocus()
   If txtFerias.Text <> "" Then
        cboFerias.BoundText = txtFerias.Text
        If cboFerias.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txtFerias.SetFocus
        End If
    End If
End Sub

Private Sub cboFerias_Change()
    If cboFerias.Text <> "" Then
        datFerias.Recordset.Bookmark = cboFerias.SelectedItem
        txtFerias.Text = cboFerias.BoundText
    End If
End Sub

Private Sub txt13Salario_GotFocus()
    Call subSelecionaTXT(txt13Salario)
End Sub

Private Sub txt13Salario_LostFocus()
   If txt13Salario.Text <> "" Then
        cbo13Salario.BoundText = txt13Salario.Text
        If cbo13Salario.Text = "" Then
            MsgBox "Não existe Conta Corrente com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            txt13Salario.SetFocus
        End If
    End If
End Sub

Private Sub cbo13Salario_Change()
    If cbo13Salario.Text <> "" Then
        dat13Salario.Recordset.Bookmark = cbo13Salario.SelectedItem
        txt13Salario.Text = cbo13Salario.BoundText
    End If
End Sub

Private Sub Form_Load()

    Dim XLI_I As Integer
    Dim XLO_RS As ADODB.Recordset

    lblNumeroProvisao.Caption = ""

'    Pesquisa por CGC Raiz - Samuel 26/09/18
    If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
        subConectarControleDadosNV datFerias, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
        
        subConectarControleDadosNV dat13Salario, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
        
        subConectarControleDadosNV datFGTS, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
        
        subConectarControleDadosNV datINSS, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
        
        subConectarControleDadosNV datIRRF, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
    Else
        subConectarControleDadosNV datFerias, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
        
        subConectarControleDadosNV dat13Salario, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
        
        subConectarControleDadosNV datFGTS, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
        
        subConectarControleDadosNV datINSS, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
        
        subConectarControleDadosNV datIRRF, "SELECT * FROM ConsGENCCcombo WHERE coco_tx_provisao = 'P' AND  empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    End If
    
    
    If (XGT_MESTRABALHO = "00:00:00") Then
        dtpInicio.Value = Now
        dtpFim.Value = Now
        dtpTransferencia.Value = Now
    Else
        dtpInicio.Value = XGT_MESTRABALHO
        dtpFim.Value = DateAdd("d", -1, DateAdd("m", 1, XGT_MESTRABALHO))
        dtpTransferencia.Value = DateAdd("d", -1, DateAdd("m", 1, XGT_MESTRABALHO))
    End If
    
    SubQOpenRecordset XLO_RS, "SELECT * FROM ContasProvisaoPagamentosFolha WHERE empr_cd_empresa =" & PCodEmpresa, "Estatico"
    
    If Not (XLO_RS.BOF And XLO_RS.EOF) Then
        txtFerias.Text = XLO_RS!coco_cd_origemFerias
        txtFerias_LostFocus
        txtFGTS.Text = XLO_RS!coco_cd_origemFGTS
        txtFGTS_LostFocus
        txt13Salario.Text = XLO_RS!coco_cd_origem13
        txt13Salario_LostFocus
        txtINSS.Text = XLO_RS!coco_cd_origemINSS
        txtINSS_LostFocus
        txtIRRF.Text = XLO_RS!coco_cd_origemIRRF
        txtIRRF_LostFocus
    End If
    
'    If (PEmpresa = "QUALIDADOS CONSULTORIA E SISTEMAS LTDA" And xChave <= 0) Then
'
'        txtFerias.Text = 218
'        txtFerias_LostFocus
'        txtFGTS.Text = 219
'        txtFGTS_LostFocus
'        txt13Salario.Text = 217
'        txt13Salario_LostFocus
'        txtINSS.Text = 212
'        txtINSS_LostFocus
'        txtIRRF.Text = 242
'        txtIRRF_LostFocus
'    ElseIf (PEmpresa = "QUALINFO SERVICOS DE INFORMATICA LTDA - EPP" And xChave <= 0) Then
'        txtFerias.Text = 258
'        txtFerias_LostFocus
'        txtFGTS.Text = 259
'        txtFGTS_LostFocus
'        txt13Salario.Text = 257
'        txt13Salario_LostFocus
'        txtINSS.Text = 261
'        txtINSS_LostFocus
'        txtIRRF.Text = 260
'        txtIRRF_LostFocus
'
'    Else
'        cmdGravar.Enabled = False
'
'
'        lblNumeroProvisao.Caption = CStr(xChave)
'
'        If (PEmpresa = "QUALIDADOS CONSULTORIA E SISTEMAS LTDA") Then
'            txtFerias.Text = 218
'            txtFerias_LostFocus
'            txtFGTS.Text = 219
'            txtFGTS_LostFocus
'            txt13Salario.Text = 217
'            txt13Salario_LostFocus
'            txtINSS.Text = 212
'            txtINSS_LostFocus
'            txtIRRF.Text = 242
'            txtIRRF_LostFocus
'        End If
'
        
        
'        subCarregaDadosNV adoAnalitico, "", "", "", "select * from HistoricoProvisaoImpostosIR where NumeroProvisao = " & CStr(xChave)
'        subCarregaDadosNV adoAnalitico, "", "", "", "select * from HistoricoProvisaoImpostosISS where NumeroProvisao = " & CStr(xChave)
'
'        Dim XLD_FATURAMENTO As Double
'        Dim XLD_VALORRETIDOISS As Double
'        Dim XLD_RETENCAOISS As Double
'        Dim XLD_PROVISAOISS As Double
'
'
'        Dim XLD_DEVIDO_IRPJ As Double
'        Dim XLD_VALORRETIDO_IRPJ As Double
'        Dim XLD_PROVISAO_IRPJ As Double
'
'        Dim XLD_DEVIDO_CSLL As Double
'        Dim XLD_VALORRETIDO_CSLL As Double
'        Dim XLD_PROVISAO_CSLL As Double
'
'        Dim XLD_DEVIDO_COFINS As Double
'        Dim XLD_TRANSF_IRPJ_COFINS As Double
'        Dim XLD_TRANSF_CSLL_COFINS As Double
'        Dim XLD_VALORRETIDO_COFINS As Double
'        Dim XLD_PROVISAO_COFINS As Double
'
'        Dim XLD_DEVIDO_PIS As Double
'        Dim XLD_VALORRETIDO_PIS As Double
'        Dim XLD_TRANSF_COFINS_PIS As Double
'        Dim XLD_PROVISAO_PIS As Double
'
'
'
'        XLD_FATURAMENTO = 0
'
'        XLD_DEVIDO_IRPJ = 0
'        XLD_VALORRETIDO_IRPJ = 0
'        XLD_PROVISAO_IRPJ = 0
'
'        XLD_DEVIDO_CSLL = 0
'        XLD_VALORRETIDO_CSLL = 0
'        XLD_PROVISAO_CSLL = 0
'
'        XLD_DEVIDO_COFINS = 0
'        XLD_TRANSF_IRPJ_COFINS = 0
'        XLD_TRANSF_CSLL_COFINS = 0
'        XLD_VALORRETIDO_COFINS = 0
'        XLD_PROVISAO_COFINS = 0
'
'        XLD_DEVIDO_PIS = 0
'        XLD_VALORRETIDO_PIS = 0
'        XLD_TRANSF_COFINS_PIS = 0
'        XLD_PROVISAO_PIS = 0
'
'        XLD_VALORRETIDOISS = 0
'        XLD_RETENCAOISS = 0
'        XLD_PROVISAOISS = 0
'
'
'
'        If (Not adoAnalitico.Recordset.EOF And Not adoAnalitico.Recordset.BOF) Then
'            adoAnalitico.Recordset.MoveFirst
'        End If
'
'        While Not adoAnalitico.Recordset.EOF And Not adoAnalitico.Recordset.BOF
'
'                XLD_FATURAMENTO = XLD_FATURAMENTO + CDbl(adoAnalitico.Recordset("ValorFaturado"))
'
'                XLD_VALORRETIDOISS = XLD_VALORRETIDOISS + CDbl(adoAnalitico.Recordset("ValorRetidoISS"))
'                XLD_RETENCAOISS = XLD_RETENCAOISS + CDbl(adoAnalitico.Recordset("RetencaoISS"))
'                XLD_PROVISAOISS = XLD_PROVISAOISS + CDbl(adoAnalitico.Recordset("ValorProvisaoISS"))
'
'                adoAnalitico.Recordset.MoveNext
'        Wend
'
'
'        tdbgISS.Columns(GRIDISS_ESTRUTURADO).FooterText = "TOTAIS"
'        tdbgISS.Columns(GRIDISS_FATURAMENTO).FooterText = CStr(FormatNumber(XLD_FATURAMENTO, 2, True, True, True))
'        tdbgISS.Columns(GRIDISS_VALORRETIDOISS).FooterText = CStr(FormatNumber(XLD_VALORRETIDOISS, 2, True, True, True))
'
'        tdbgISS.Columns(GRIDISS_PROVISAOISS).FooterText = CStr(FormatNumber(XLD_PROVISAOISS, 2, True, True, True))
'
'
'        If Not adoAnalitico.Recordset.EOF And Not adoAnalitico.Recordset.BOF Then
'            adoAnalitico.Recordset.MoveFirst
'        End If
'        While Not adoAnalitico.Recordset.EOF And Not adoAnalitico.Recordset.BOF
'
'                XLD_FATURAMENTO = XLD_FATURAMENTO + CDbl(FunNuloVal(adoAnalitico.Recordset("ValorFaturado")))
'
'                XLD_DEVIDO_IRPJ = XLD_DEVIDO_IRPJ + CDbl(FunNuloVal(adoAnalitico.Recordset("ValorDevidoIRRF")))
'                XLD_VALORRETIDO_IRPJ = XLD_VALORRETIDO_IRPJ + CDbl(FunNuloVal(adoAnalitico.Recordset("ValorRetidoIRRF")))
'                XLD_PROVISAO_IRPJ = XLD_PROVISAO_IRPJ + CDbl(FunNuloVal(adoAnalitico.Recordset("ValorProvisaoIRRF")))
'
'                XLD_DEVIDO_CSLL = XLD_DEVIDO_CSLL + CDbl(FunNuloVal(adoAnalitico.Recordset("ValorDevidoCSLL")))
'                XLD_VALORRETIDO_CSLL = XLD_VALORRETIDO_CSLL + CDbl(FunNuloVal(adoAnalitico.Recordset("ValorRetidoCSLL")))
'                XLD_PROVISAO_CSLL = XLD_PROVISAO_CSLL + CDbl(FunNuloVal(adoAnalitico.Recordset("ValorProvisaoCSLL")))
'
'                XLD_DEVIDO_COFINS = XLD_DEVIDO_COFINS + CDbl(FunNuloVal(adoAnalitico.Recordset("ValorDevidoCOFINS")))
'                XLD_TRANSF_IRPJ_COFINS = XLD_TRANSF_IRPJ_COFINS + CDbl(FunNuloVal(adoAnalitico.Recordset("TransfIRPJCOFINS")))
'                XLD_TRANSF_CSLL_COFINS = XLD_TRANSF_CSLL_COFINS + CDbl(FunNuloVal(adoAnalitico.Recordset("TransfCSLLCOFINS")))
'                XLD_VALORRETIDO_COFINS = XLD_VALORRETIDO_COFINS + CDbl(FunNuloVal(adoAnalitico.Recordset("ValorRetidoCOFINS")))
'                XLD_PROVISAO_COFINS = XLD_PROVISAO_COFINS + CDbl(FunNuloVal(adoAnalitico.Recordset("ValorProvisaoCOFINS")))
'
'
'                XLD_DEVIDO_PIS = XLD_DEVIDO_PIS + CDbl(FunNuloVal(adoAnalitico.Recordset("ValorDevidoPIS")))
'                XLD_TRANSF_COFINS_PIS = XLD_TRANSF_COFINS_PIS + CDbl(FunNuloVal(adoAnalitico.Recordset("TransfCOFINSPIS")))
'                XLD_VALORRETIDO_PIS = XLD_VALORRETIDO_PIS + CDbl(FunNuloVal(adoAnalitico.Recordset("ValorRetidoPIS")))
'                XLD_PROVISAO_PIS = XLD_PROVISAO_PIS + CDbl(FunNuloVal(adoAnalitico.Recordset("ValorProvisaoPIS")))
'
'
'                adoAnalitico.Recordset.MoveNext
'        Wend
'
'
'        tdbgIRPJCSLLCOFINSPIS.Columns(ESTRUTURADO).FooterText = "TOTAIS"
'        tdbgIRPJCSLLCOFINSPIS.Columns(VALORFATURADO).FooterText = CStr(FormatNumber(XLD_FATURAMENTO, 2, True, True, True))
'
'        tdbgIRPJCSLLCOFINSPIS.Columns(DEVIDO_IRPJ).FooterText = CStr(FormatNumber(XLD_DEVIDO_IRPJ, 2, True, True, True))
'        tdbgIRPJCSLLCOFINSPIS.Columns(RETIDO_IRPJ).FooterText = CStr(FormatNumber(XLD_VALORRETIDO_IRPJ, 2, True, True, True))
'        tdbgIRPJCSLLCOFINSPIS.Columns(PROVISAO_IRPJ).FooterText = CStr(FormatNumber(XLD_PROVISAO_IRPJ, 2, True, True, True))
'
'
'        tdbgIRPJCSLLCOFINSPIS.Columns(DEVIDO_CSLL).FooterText = CStr(FormatNumber(XLD_DEVIDO_CSLL, 2, True, True, True))
'        tdbgIRPJCSLLCOFINSPIS.Columns(RETIDO_CSLL).FooterText = CStr(FormatNumber(XLD_VALORRETIDO_CSLL, 2, True, True, True))
'        tdbgIRPJCSLLCOFINSPIS.Columns(PROVISAO_CSLL).FooterText = CStr(FormatNumber(XLD_PROVISAO_CSLL, 2, True, True, True))
'
'
'        tdbgIRPJCSLLCOFINSPIS.Columns(DEVIDO_COFINS).FooterText = CStr(FormatNumber(XLD_DEVIDO_COFINS, 2, True, True, True))
'        tdbgIRPJCSLLCOFINSPIS.Columns(RETIDO_COFINS).FooterText = CStr(FormatNumber(XLD_VALORRETIDO_COFINS, 2, True, True, True))
'        tdbgIRPJCSLLCOFINSPIS.Columns(TRANSF_IRPJ_COFINS).FooterText = CStr(FormatNumber(XLD_TRANSF_IRPJ_COFINS, 2, True, True, True))
'        tdbgIRPJCSLLCOFINSPIS.Columns(TRANSF_CSLL_COFINS).FooterText = CStr(FormatNumber(XLD_TRANSF_CSLL_COFINS, 2, True, True, True))
'        tdbgIRPJCSLLCOFINSPIS.Columns(PROVISAO_COFINS).FooterText = CStr(FormatNumber(XLD_PROVISAO_COFINS, 2, True, True, True))
'
'
'        tdbgIRPJCSLLCOFINSPIS.Columns(DEVIDO_PIS).FooterText = CStr(FormatNumber(XLD_DEVIDO_PIS, 2, True, True, True))
'        tdbgIRPJCSLLCOFINSPIS.Columns(RETIDO_PIS).FooterText = CStr(FormatNumber(XLD_VALORRETIDO_PIS, 2, True, True, True))
'        tdbgIRPJCSLLCOFINSPIS.Columns(TRANSF_COFINS_PIS).FooterText = CStr(FormatNumber(XLD_TRANSF_COFINS_PIS, 2, True, True, True))
'        tdbgIRPJCSLLCOFINSPIS.Columns(PROVISAO_PIS).FooterText = CStr(FormatNumber(XLD_PROVISAO_PIS, 2, True, True, True))
'
'        lblTotalFerias.Caption = CStr(FormatNumber(XLD_PROVISAO_IRPJ, 2, True, True, True))
'        lblTotal13Salario.Caption = CStr(FormatNumber(XLD_PROVISAO_CSLL, 2, True, True, True))
'        lblTotalFGTS.Caption = CStr(FormatNumber(XLD_PROVISAO_COFINS, 2, True, True, True))
'        lblTotalProvisaoPIS.Caption = CStr(FormatNumber(XLD_PROVISAO_PIS, 2, True, True, True))
'
'
'        If (XLD_PROVISAO_IRPJ >= 0) Then
'            lblTotalFerias.ForeColor = &HFF0000
'        Else
'            lblTotalFerias.ForeColor = &HFF&
'        End If
'
'        If (XLD_PROVISAO_CSLL >= 0) Then
'            lblTotal13Salario.ForeColor = &HFF0000
'        Else
'            lblTotal13Salario.ForeColor = &HFF&
'        End If
'
'        If (XLD_PROVISAO_COFINS >= 0) Then
'            lblTotalFGTS.ForeColor = &HFF0000
'        Else
'            lblTotalFGTS.ForeColor = &HFF&
'        End If
'
'        If (XLD_PROVISAO_PIS >= 0) Then
'            lblTotalProvisaoPIS.ForeColor = &HFF0000
'        Else
'            lblTotalProvisaoPIS.ForeColor = &HFF&
'        End If
'
'        If (tdbgISS.Columns(GRIDISS_PROVISAOISS).FooterText <> "") Then
'            XLD_PROVISAOISS = CDbl(tdbgISS.Columns(GRIDISS_PROVISAOISS).FooterText)
'        Else
'            XLD_PROVISAOISS = 0
'        End If
'
'        lblTotalProvisaoISS.Caption = CStr(FormatNumber(XLD_PROVISAOISS, 2, True, True, True))
'        If (XLD_PROVISAOISS >= 0) Then
'            lblTotalProvisaoISS.ForeColor = &HFF0000
'        Else
'            lblTotalProvisaoISS.ForeColor = &HFF&
'        End If
'
'        lblTotalGeral.Caption = CStr(FormatNumber(XLD_PROVISAO_IRPJ + XLD_PROVISAO_CSLL + XLD_PROVISAO_COFINS + XLD_PROVISAO_PIS + XLD_PROVISAOISS, 2, True, True, True))
'
'        If (XLD_PROVISAO_IRPJ + XLD_PROVISAO_CSLL + XLD_PROVISAO_COFINS + XLD_PROVISAO_PIS + XLD_PROVISAOISS >= 0) Then
'            lblTotalGeral.ForeColor = &HFF0000
'        Else
'            lblTotalGeral.ForeColor = &HFF&
'        End If
      
    'End If
    
End Sub


