VERSION 5.00
Object = "{F6125AB1-8AB1-11CE-A77F-08002B2F4E98}#2.0#0"; "MSRDC20.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "TDBG7.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form FrmComposicao 
   Caption         =   "Cadastro de Composição"
   ClientHeight    =   5655
   ClientLeft      =   60
   ClientTop       =   1140
   ClientWidth     =   9525
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   5655
   ScaleWidth      =   9525
   Begin MSRDC.MSRDC DatContaCorrente 
      Height          =   330
      Left            =   120
      Top             =   1920
      Visible         =   0   'False
      Width           =   2400
      _ExtentX        =   4233
      _ExtentY        =   582
      _Version        =   393216
      Options         =   0
      CursorDriver    =   0
      BOFAction       =   0
      EOFAction       =   0
      RecordsetType   =   1
      LockType        =   3
      QueryType       =   0
      Prompt          =   3
      Appearance      =   1
      QueryTimeout    =   30
      RowsetSize      =   100
      LoginTimeout    =   15
      KeysetSize      =   0
      MaxRows         =   0
      ErrorThreshold  =   -1
      BatchSize       =   15
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Enabled         =   -1  'True
      ReadOnly        =   0   'False
      Appearance      =   -1  'True
      DataSourceName  =   ""
      RecordSource    =   ""
      UserName        =   ""
      Password        =   ""
      Connect         =   ""
      LogMessages     =   ""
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
   End
   Begin MSRDC.MSRDC DatCodigo 
      Height          =   330
      Left            =   120
      Top             =   1560
      Visible         =   0   'False
      Width           =   2400
      _ExtentX        =   4233
      _ExtentY        =   582
      _Version        =   393216
      Options         =   0
      CursorDriver    =   0
      BOFAction       =   0
      EOFAction       =   0
      RecordsetType   =   1
      LockType        =   3
      QueryType       =   0
      Prompt          =   3
      Appearance      =   1
      QueryTimeout    =   30
      RowsetSize      =   100
      LoginTimeout    =   15
      KeysetSize      =   0
      MaxRows         =   0
      ErrorThreshold  =   -1
      BatchSize       =   15
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Enabled         =   -1  'True
      ReadOnly        =   0   'False
      Appearance      =   -1  'True
      DataSourceName  =   ""
      RecordSource    =   ""
      UserName        =   ""
      Password        =   ""
      Connect         =   ""
      LogMessages     =   ""
      Caption         =   "DatCodigo"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSPanel PanPrincipal 
      Height          =   5655
      Left            =   0
      TabIndex        =   13
      Top             =   0
      Width           =   9495
      _Version        =   65536
      _ExtentX        =   16748
      _ExtentY        =   9975
      _StockProps     =   15
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.CommandButton CmdGravar 
         Caption         =   "Gravar"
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
         Left            =   5430
         TabIndex        =   11
         Top             =   5160
         Width           =   975
      End
      Begin VB.CommandButton CmdAlterar 
         Caption         =   "Alterar"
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
         Left            =   3120
         TabIndex        =   9
         Top             =   5160
         Width           =   975
      End
      Begin VB.CommandButton CmdRemover 
         Caption         =   "Remover"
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
         Left            =   4275
         TabIndex        =   10
         Top             =   5160
         Width           =   975
      End
      Begin VB.CommandButton CmdInserir 
         Caption         =   "Inserir"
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
         Left            =   1920
         TabIndex        =   8
         Top             =   5160
         Width           =   975
      End
      Begin VB.CommandButton CmdSair 
         Caption         =   "Sair"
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
         Left            =   6630
         TabIndex        =   12
         Top             =   5160
         Width           =   975
      End
      Begin TrueDBGrid70.TDBGrid TdbGrid1 
         Height          =   2385
         Left            =   120
         OleObjectBlob   =   "FrmComposicao.frx":0000
         TabIndex        =   0
         Top             =   120
         Width           =   9255
      End
      Begin Threed.SSPanel PanTipo 
         Height          =   1935
         Left            =   135
         TabIndex        =   14
         Top             =   3000
         Width           =   9255
         _Version        =   65536
         _ExtentX        =   16325
         _ExtentY        =   3413
         _StockProps     =   15
         BackColor       =   12632256
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BorderWidth     =   1
         BevelInner      =   2
         Begin TrueDBGrid70.TDBGrid GrdCodigo 
            Bindings        =   "FrmComposicao.frx":3399
            Height          =   915
            Left            =   9120
            OleObjectBlob   =   "FrmComposicao.frx":33B1
            TabIndex        =   21
            Top             =   960
            Visible         =   0   'False
            Width           =   5775
         End
         Begin TrueDBGrid70.TDBGrid GrdContaCorrente 
            Bindings        =   "FrmComposicao.frx":4E47
            Height          =   915
            Left            =   9120
            OleObjectBlob   =   "FrmComposicao.frx":4E66
            TabIndex        =   22
            Top             =   0
            Visible         =   0   'False
            Width           =   5775
         End
         Begin VB.TextBox TxtValor 
            Height          =   315
            Left            =   7650
            MaxLength       =   14
            TabIndex        =   3
            Top             =   240
            Width           =   1320
         End
         Begin Threed.SSPanel PnlPagamento 
            Height          =   1095
            Left            =   240
            TabIndex        =   15
            Top             =   720
            Width           =   8655
            _Version        =   65536
            _ExtentX        =   15266
            _ExtentY        =   1931
            _StockProps     =   15
            BackColor       =   12632256
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BorderWidth     =   1
            BevelOuter      =   0
            BevelInner      =   2
            Begin VB.TextBox txtDocPagamento 
               Height          =   315
               Left            =   6840
               MaxLength       =   7
               TabIndex        =   7
               Top             =   600
               Width           =   1380
            End
            Begin VB.ComboBox CboTipoPagamento 
               Height          =   315
               ItemData        =   "FrmComposicao.frx":7173
               Left            =   6180
               List            =   "FrmComposicao.frx":718C
               Style           =   2  'Dropdown List
               TabIndex        =   5
               Top             =   120
               Width           =   2070
            End
            Begin MSMask.MaskEdBox MskContaCorrente 
               Height          =   315
               Left            =   1920
               TabIndex        =   6
               Top             =   600
               Width           =   615
               _ExtentX        =   1085
               _ExtentY        =   556
               _Version        =   393216
               PromptInclude   =   0   'False
               MaxLength       =   4
               Mask            =   "####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox MskDataPagamento 
               Height          =   315
               Left            =   1920
               TabIndex        =   4
               Top             =   120
               Width           =   960
               _ExtentX        =   1693
               _ExtentY        =   556
               _Version        =   393216
               MaxLength       =   8
               Mask            =   "##/##/##"
               PromptChar      =   " "
            End
            Begin Threed.SSPanel PnlContaCorrente 
               Height          =   315
               Left            =   2880
               TabIndex        =   16
               Top             =   600
               Width           =   2745
               _Version        =   65536
               _ExtentX        =   4842
               _ExtentY        =   556
               _StockProps     =   15
               BackColor       =   12632256
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BorderWidth     =   1
               BevelOuter      =   1
               BevelInner      =   1
            End
            Begin VB.Label Label4 
               Alignment       =   1  'Right Justify
               Caption         =   "Doc. Pagto.:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   5040
               TabIndex        =   20
               Top             =   600
               Width           =   1725
            End
            Begin VB.Label Label1 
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
               Height          =   315
               Index           =   0
               Left            =   120
               TabIndex        =   19
               Top             =   600
               Width           =   1725
            End
            Begin VB.Label LblTipoPagamento 
               Alignment       =   1  'Right Justify
               Caption         =   "Tipo Pagamento:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   4320
               TabIndex        =   18
               Top             =   120
               Width           =   1725
            End
            Begin VB.Label Label3 
               Alignment       =   1  'Right Justify
               Caption         =   "Data Pagamento:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   120
               TabIndex        =   17
               Top             =   120
               Width           =   1725
            End
            Begin VB.Image ImgContaCorrente 
               Height          =   300
               Left            =   2520
               Picture         =   "FrmComposicao.frx":71E5
               Top             =   607
               Width           =   300
            End
         End
         Begin MSMask.MaskEdBox MskCodigo 
            Height          =   285
            Left            =   1200
            TabIndex        =   1
            Top             =   240
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   503
            _Version        =   393216
            PromptInclude   =   0   'False
            AllowPrompt     =   -1  'True
            MaxLength       =   3
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MskVencimento 
            Height          =   315
            Left            =   6000
            TabIndex        =   2
            Top             =   240
            Width           =   960
            _ExtentX        =   1693
            _ExtentY        =   556
            _Version        =   393216
            MaxLength       =   8
            Mask            =   "##/##/##"
            PromptChar      =   " "
         End
         Begin Threed.SSPanel PnlCodigo 
            Height          =   315
            Left            =   2160
            TabIndex        =   23
            Top             =   240
            Width           =   2745
            _Version        =   65536
            _ExtentX        =   4842
            _ExtentY        =   556
            _StockProps     =   15
            BackColor       =   12632256
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BorderWidth     =   1
            BevelOuter      =   1
            BevelInner      =   1
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Código:"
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
            Index           =   3
            Left            =   120
            TabIndex        =   26
            Top             =   240
            Width           =   975
         End
         Begin VB.Label LblFax 
            Alignment       =   1  'Right Justify
            Caption         =   "Dt. Venc.:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   4200
            TabIndex        =   25
            Top             =   240
            Width           =   1725
         End
         Begin VB.Label LblTelex 
            Caption         =   "Valor:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   7080
            TabIndex        =   24
            Top             =   240
            Width           =   555
         End
         Begin VB.Image ImgCodigo 
            Height          =   300
            Left            =   1800
            Picture         =   "FrmComposicao.frx":77B7
            Top             =   240
            Width           =   300
         End
      End
      Begin VB.Label LblValorComposicao 
         Caption         =   "LblValorComposicao"
         Height          =   255
         Left            =   7440
         TabIndex        =   31
         Top             =   5160
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.Label LblValorPendente 
         Alignment       =   1  'Right Justify
         Caption         =   "LblValorPendente"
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
         Left            =   7035
         TabIndex        =   28
         Top             =   2640
         Width           =   1575
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Valor Total (R$):"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   918
         TabIndex        =   30
         Top             =   2640
         Width           =   1815
      End
      Begin VB.Label LblValorTotal 
         Alignment       =   1  'Right Justify
         Caption         =   "LblValorTotal"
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
         Left            =   2831
         TabIndex        =   27
         Top             =   2640
         Width           =   1455
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         Caption         =   "Valor Pendente (R$):"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   4800
         TabIndex        =   29
         Top             =   2640
         Width           =   2175
      End
   End
End
Attribute VB_Name = "FrmComposicao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim VetorComposicao As New XArray
Function CalculaValores(InsAlt As String) As Boolean
'Calcula os valores : Total, Pendente e Composicao na inserção e alteração
'Se CalculaValores= TRUE    >> Valores calculados sem problemas
'Se CalculaValores= FALSE  >> Houve problemas
    CalculaValores = False
    If InsAlt = "Ins" Then
        If CDbl(TxtValor.Text) > CDbl(LblValorPendente.Caption) Then
            MsgBox "O valor não pode ser maior que o valor pendente", vbCritical, "VALOR INVÁLIDO"
        Else
            LblValorPendente.Caption = Format$(CDbl(LblValorPendente.Caption) - CDbl(TxtValor.Text), "##,##0.00")
            LblValorComposicao.Caption = Format$(CDbl(LblValorComposicao.Caption) + CDbl(TxtValor.Text), "##,##0.00")
            CalculaValores = True
        End If
    Else
        If CDbl(TxtValor.Text) > (CDbl(LblValorPendente.Caption) + CDbl(VetorComposicao(TDBGrid1.Bookmark, 3))) Then
            MsgBox "O valor não pode ser maior que o valor pendente", vbCritical, "VALOR INVÁLIDO"
        Else
            LblValorPendente.Caption = Format$(CDbl(LblValorPendente.Caption) + CDbl(VetorComposicao(TDBGrid1.Bookmark, 3)) - CDbl(TxtValor.Text), "##,##0.00")
            LblValorComposicao.Caption = Format$(CDbl(LblValorComposicao.Caption) - CDbl(VetorComposicao(TDBGrid1.Bookmark, 3)) + CDbl(TxtValor.Text), "##,##0.00")
            CalculaValores = True
        End If
    End If
End Function
Function ConsistenciaDatas() As Boolean
'Verifica se as datas seguem a ordem de preenchimento
'Se ConsistenciaDatas= TRUE    >> Datas consistentes
'Se ConsistenciaDatas= FALSE  >> Datas não consistentes
    ConsistenciaDatas = False
    
    If VerificaQtdCodigo <> 0 Then
        If DateDiff("d", FrmContasPagar.MskEmissao.Text, MskVencimento.Text) < 0 Then
            MsgBox "A data de vencimento é anterior a data de emissão !", vbExclamation, "ATENÇÃO"
            MskVencimento.SetFocus
            Exit Function
        End If
    End If
    
    If Not IsNumeric(MskCodigo.Text) Then
        If IsDate(MskDataPagamento.Text) Then
            If DateDiff("d", FrmContasPagar.MskEmissao.Text, MskDataPagamento.Text) < 0 Then
                MsgBox "A data de pagamento é anterior a data de vencimento !", vbCritical, "ATENÇÃO"
                MskDataPagamento.SetFocus
                Exit Function
            End If
        End If
    End If
    ConsistenciaDatas = True
End Function
Function DataIRRF() As String
'Calcula a data para descontos do tipo IRRF
'Dia 5 do próximo mês referente a 1ª Parcela
    DataIRRF = DateAdd("m", 1, ("05/" & Format$(Month(MskVencimento.Text), "00") & "/" & Mid$(Year(MskVencimento.Text), 3, 2)))
End Function
Function DataISS() As String
'Calcula a data para descontos do tipo ISS
'Primeira quarta-feira da próxima semana a partir da 1ª Parcela
'1   Sunday (Default)
'2   Monday
'3   Tuesday
'4   Wednesday
'5   Thursday
'6   Friday
'7   Saturday

    Select Case Weekday(MskVencimento.Text)
        Case 1, 2, 3, 4
            DataISS = Format$(DateAdd("d", 4, MskVencimento.Text), "dd/mm/yy")
        Case Else
            DataISS = Format$(MskVencimento.Text, "dd/mm/yy")
    End Select
    While Not Weekday(DataISS) = 4
        DataISS = Format$(DateAdd("d", 1, DataISS), "dd/mm/yy")
    Wend
End Function
Function CriaDescricao(Cod As String) As String
'Descrição do código quando não for numérico
    If Cod = "U" Then
        CriaDescricao = "Parcela Única"
    Else
        CriaDescricao = Str$((Asc(Cod) - 64)) & "ª Parcela"
    End If
End Function
Sub AddEditRow()
'Adiciona ou altera um registro do grid
    Dim Linha As Integer
    If CmdInserir.Value Then
        Linha = VetorComposicao.UpperBound(1)
        VetorComposicao(Linha, 0) = Trim$(MskCodigo.Text)
        VetorComposicao(Linha, 1) = PnlCodigo.Caption
        VetorComposicao.Insert 1, VetorComposicao.UpperBound(1) + 1
    Else
        MskCodigo.Text = TDBGrid1.Columns(0).Text
        PnlCodigo.Caption = TDBGrid1.Columns(1).Text
        Linha = TDBGrid1.Bookmark
    End If
    
    If IsDate(MskVencimento.Text) Then
        VetorComposicao(Linha, 2) = MskVencimento.Text
    Else
        VetorComposicao(Linha, 2) = ""
    End If
    
    VetorComposicao(Linha, 3) = TxtValor.Text
    
    If Not IsNumeric(MskCodigo.Text) Then
        If IsDate(MskDataPagamento.Text) Then
            VetorComposicao(Linha, 4) = MskDataPagamento.Text
        End If
        
        If CboTipoPagamento.ListIndex >= 0 Then
            VetorComposicao(Linha, 5) = CboTipoPagamento.List(CboTipoPagamento.ListIndex)
        End If
        
        VetorComposicao(Linha, 6) = Mskcontacorrente.Text
        
        VetorComposicao(Linha, 7) = txtDocPagamento.Text
    End If
    
    If CDbl(LblValorPendente.Caption) = 0 Then
        CmdInserir.Enabled = False
    Else
        CmdInserir.Enabled = True
    End If
End Sub
Sub GravarComposicao()
    Dim RecDuplic As Object, RecDesc As Object
    Dim RecDuplicEnt As Object, RecDescEnt As Object
    Dim cont As Long
    QOpenRecordset RecDuplic, "SELECT * FROM DUPLICATAS WHERE Codfornecedor=-1", Dinamico
    QOpenRecordset RecDesc, "SELECT * FROM DescontosEntrada WHERE Codfornecedor=-1", Dinamico
    QOpenRecordset RecDuplicEnt, "SELECT * FROM DocumentoDuplicataEntrada WHERE Codfornecedor=-1", Dinamico
    QOpenRecordset RecDescEnt, "SELECT * FROM DocDescontoEntrada WHERE Codfornecedor=-1", Dinamico
    
    Duplic = PegaUltimoAno("FaturaD", 5, Val(Mid$(FrmContasPagar.MskEntrada.Text, 7, 2)))
    For cont = 0 To VetorComposicao.UpperBound(1) - 1
        If IsNumeric(VetorComposicao(cont, 0)) Then
            'Grava Descontos de Entrada
            RecDesc.AddNew
                RecDesc!NumDesconto = Mid$(FrmContasPagar.MskEntrada.Text, 7, 2) & Duplic
                RecDesc!CodDesconto = VetorComposicao(cont, 0)
                RecDesc!DtPrevisaoRecolhimento = Format$(VetorComposicao(cont, 2), "mm/dd/yy")
                RecDesc!Valor = CDbl(VetorComposicao(cont, 3))
                If IsDate(VetorComposicao(cont, 4)) Then
                    RecDesc!DtRecolhimento = Format$(VetorComposicao(cont, 4), "mm/dd/yy")
                End If
            RecDesc.Update
            
            'Grava Descontos de Entrada X EntradaDocumentos
            RecDescEnt.AddNew
                RecDescEnt!NumDesconto = Mid$(FrmContasPagar.MskEntrada.Text, 7, 2) & Duplic
                RecDescEnt!CodDesconto = VetorComposicao(cont, 0)
                If IsNumeric(FrmContasPagar.MskFornecedor.Text) Then
                    RecDescEnt!CodFornecedor = CLng(FrmContasPagar.MskFornecedor.Text)
                Else
                    RecDuplic!CodFornecedor = 0
                End If
                RecDescEnt!NumDocumento = FrmContasPagar.MskNumdocumento.Text
                RecDescEnt!Serie = FrmContasPagar.TxtSerie.Text
            RecDescEnt.Update
        Else
            'Grava Duplicatas
            RecDuplic.AddNew
                RecDuplic!NumDuplicata = Duplic & "/" & Mid$(FrmContasPagar.MskEntrada.Text, 7, 2) & "-" & VetorComposicao(cont, 0)
                RecDuplic!DebitoCredito = "D"
                RecDuplic!CodDescAcre = 0
                RecDuplic!Status = FrmContasPagar.CboStatus.ListIndex
                If IsNumeric(FrmContasPagar.MskFornecedor.Text) Then
                    RecDuplic!CodFornecedor = CLng(FrmContasPagar.MskFornecedor.Text)
                Else
                    RecDuplic!CodFornecedor = 0
                End If
                RecDuplic!DtVencimento = Format$(VetorComposicao(cont, 2), "mm/dd/yy")
                RecDuplic!Valor = CDbl(VetorComposicao(cont, 3))
                RecDuplic!TipoPagRec = IndexTipoPagto(VetorComposicao(cont, 5))
                RecDuplic!DtPagRec = Format$(VetorComposicao(cont, 4), "mm/dd/yy")
                RecDuplic!DocumentoPagRec = VetorComposicao(cont, 7)
                RecDuplic!CodContaCorrente = VetorComposicao(cont, 6)
            RecDuplic.Update
            
            'Grava Duplicatas X EntradaDocumentos
            RecDuplicEnt.AddNew
                RecDuplicEnt!NumDuplicata = Duplic & "/" & Mid$(FrmContasPagar.MskEntrada.Text, 7, 2) & "-" & VetorComposicao(cont, 0)
                RecDuplicEnt!DebitoCredito = "D"
                RecDuplicEnt!CodDescAcre = 0
                If IsNumeric(FrmContasPagar.MskFornecedor.Text) Then
                    RecDuplicEnt!CodFornecedor = FrmContasPagar.MskFornecedor.Text
                Else
                   RecDuplic!CodFornecedor = 0
                End If
                RecDuplicEnt!NumDocumento = FrmContasPagar.MskNumdocumento.Text
                RecDuplicEnt!Serie = FrmContasPagar.TxtSerie.Text
            RecDuplicEnt.Update
        End If
    Next
End Sub

Function IndexTipoPagto(Texto As String) As String
    Select Case Texto
        Case "(Nenhum)"
            IndexTipoPagto = "0"
        Case "Cheque"
            IndexTipoPagto = "1"
        Case "Borderô 1"
            IndexTipoPagto = "2"
        Case "Borderô 2"
            IndexTipoPagto = "3"
        Case "Débito em Conta"
            IndexTipoPagto = "4"
        Case "Crédito em Conta"
            IndexTipoPagto = "5"
        Case "Dinheiro"
            IndexTipoPagto = "6"
    End Select
End Function

Sub PrepararInsercao()
    MskVencimento.Mask = ""
    MskVencimento.Text = ""
    MskVencimento.Mask = "##/##/##"
    
    TxtValor.Text = ""
    
    MskDataPagamento.Mask = ""
    MskDataPagamento.Text = ""
    MskDataPagamento.Mask = "##/##/##"
    
    CboTipoPagamento.ListIndex = 0
    
    Mskcontacorrente.Mask = ""
    Mskcontacorrente.Text = ""
    Mskcontacorrente.Mask = "####"
    
    PnlContaCorrente.Caption = ""
    
    txtDocPagamento.Text = ""
End Sub
Function TestaGridVazio(Grid As TDBGrid) As Boolean
'Verifica se o grid está vazio
    If Grid.ApproxCount = 1 Then
        TestaGridVazio = True
    Else
        TestaGridVazio = False
    End If
End Function
Function ExisteCodigo() As Boolean
    Dim cont As Integer
    ExisteCodigo = False
    For cont = 0 To VetorComposicao.UpperBound(1) - 1
        If VetorComposicao(cont, 0) = MskCodigo.Text Then
            ExisteCodigo = True
            MsgBox "Este código já existe !", vbCritical, "ATENÇÃO"
            Exit Function
        End If
    Next
End Function
Function VerificaQtdCodigo() As Integer
    Dim cont As Integer
    VerificaQtdCodigo = 0
    For cont = 0 To VetorComposicao.UpperBound(1) - 1
        If Not IsNumeric(VetorComposicao(cont, 0)) Then
            VerificaQtdCodigo = VerificaQtdCodigo + 1
        End If
    Next
End Function
Private Sub CmdAlterar_Click()
    Dim cont As Integer
    If ChecarCampos Then Exit Sub
    If Not ConsistenciaDatas Then Exit Sub
    If Not CalculaValores("Alt") Then Exit Sub
    AddEditRow
    TDBGrid1.ReBind
    TDBGrid1.EditActive = True
    TDBGrid1.EditActive = False
    TDBGrid1.SetFocus
End Sub
Private Sub CmdGravar_Click()
    If VerificaQtdCodigo <> 0 Then
        GravarComposicao
        VetorComposicao.Clear
        Unload FrmComposicao
    End If
End Sub
Private Sub CmdInserir_Click()
    Dim Cont1 As Integer
    Dim RecDesconto As Object
    If ChecarCampos Then Exit Sub 'Verifica Preenchimento de Campos Obrigatórios
    If ExisteCodigo Then Exit Sub 'Verifica se o Código já existe
    If Not ConsistenciaDatas Then Exit Sub 'Verifica Validade das Datas
    If Not CalculaValores("Ins") Then Exit Sub 'Calcula os Novos Valores
    AddEditRow 'Adiciona o Registro Corrente
    If Trim$(MskCodigo.Text) = "A" Or Trim$(MskCodigo.Text) = "U" Then
        For Cont1 = 0 To (VetorComposicao.UpperBound(1)) - 1
            If IsNumeric(VetorComposicao(Cont1, 0)) Then
                QOpenRecordset RecDesconto, "SELECT * FROM Descontos WHERE CodDesconto=" & CLng(VetorComposicao(Cont1, 0)), Dinamico
                If RecDesconto!TipoDesconto = "ISS" Then
                    VetorComposicao(Cont1, 2) = DataISS
                ElseIf RecDesconto!TipoDesconto = "IRRF" Then
                    VetorComposicao(Cont1, 2) = DataIRRF
                End If
                RecDesconto.Close
            End If
        Next
    End If
    TDBGrid1.ReBind
    TDBGrid1.EditActive = True
    TDBGrid1.EditActive = False
    TDBGrid1.SetFocus
End Sub
Function ChecarCampos() As Boolean
'Verifica se campos obrigatórios foram devidamente preenchidos
'Se ChecarCampos= TRUE    >> Campos obrigatórios OK
'Se ChecarCampos= FALSE  >> Existem campos obrigatórios inválidos
    ChecarCampos = True
    If ObrigatorioMSK(MskCodigo, "Código é Obrigatório") Then Exit Function
    
    If VerificaQtdCodigo <> 0 Then
        If ObrigatorioMSK(MskVencimento, "Data de Vencimento é Obrigatória") Then Exit Function
    End If
    
    If ObrigatorioTXT(TxtValor, "Valor é Obrigatório") Then Exit Function
    
    If Not IsNumeric(MskCodigo.Text) Then

        If CboTipoPagamento.ListIndex = 0 Then
            MsgBox "Tipo de Pagamento é Obrigatório", vbCritical, "CAMPO OBRIGATÓRIO"
            CboTipoPagamento.SetFocus
            Exit Function
        End If
        If ObrigatorioMSK(Mskcontacorrente, "Conta Corrente é Obrigatória") Then Exit Function
    End If
    
    ChecarCampos = False
End Function
Private Sub CmdRemover_Click()
    If Not (VetorComposicao.UpperBound(1) = TDBGrid1.Bookmark) Then
        LblValorPendente.Caption = Format$(CDbl(LblValorPendente.Caption) + CDbl(TxtValor.Text), "##,##0.00")
        LblValorComposicao.Caption = Format$(CDbl(LblValorComposicao.Caption) - CDbl(TxtValor.Text), "##,##0.00")
        VetorComposicao.Delete 1, TDBGrid1.Bookmark
        If CDbl(LblValorPendente.Caption) = 0 Then
            CmdInserir.Enabled = False
        Else
            CmdInserir.Enabled = True
        End If
    End If
    TDBGrid1.ReOpen
    TDBGrid1.SetFocus
    
    If TestaGridVazio(TDBGrid1) Then
        CmdAlterar.Enabled = False
        CmdRemover.Enabled = False
        PrepararInsercao
        MskCodigo.Text = ""
        PnlCodigo.Caption = ""
    End If
End Sub
Private Sub CmdSair_Click()
    Dim Resposta As Integer
    If VerificaQtdCodigo <> 0 Then
        Resposta = MsgBox("Deseja gravar parcelas antes de sair ?", vbQuestion + vbYesNo, "ATENÇÃO")
        If Resposta = 6 Then
            CmdGravar_Click
        End If
    Else
        VetorComposicao.Clear
        Unload Me
    End If
End Sub
Private Sub Form_Load()
    Dim RecebeValor As String, ValorComposicao As Double
    
    ConectarControleDados DatContaCorrente, "SELECT ContasCorrente.*, Bancos.Descricao From ContasCorrente, Bancos Where Bancos.CodBanco=ContasCorrente.CodBanco ORDER BY Bancos.Descricao, NomeAgencia", Dinamico
    ConectarControleDados DatCodigo, "SELECT Descontos.* From Descontos ORDER BY CodDesconto", Dinamico
    
    CboTipoPagamento.ListIndex = 0
    If TelaContasPagar.CmdInserir.Value Then
        Dim RecFornecedores As Object
        
        LblValorTotal.Caption = FrmContasPagar.TxtValor.Text
        
        QOpenRecordset RecFornecedores, "SELECT ImpostoFornecedor.CodIRRFISS, ImpostoFornecedor.Percentual, ImpostoFornecedor.Tipo, Descontos.Descricao FROM Descontos, ImpostoFornecedor WHERE Descontos.CodDesconto = ImpostoFornecedor.CodIRRFISS AND ImpostoFornecedor.CodFornecedor=" & CLng(FrmContasPagar.MskFornecedor.Text), Dinamico
        If Not (RecFornecedores.EOF And RecFornecedores.BOF) Then
            VetorComposicao.ReDim 0, RecFornecedores.RowCount, 0, 7
            RecFornecedores.MoveFirst
            Dim Cont1 As Long
            For Cont1 = 0 To VetorComposicao.UpperBound(1) - 1
                VetorComposicao(Cont1, 0) = Format$(Trim(Str(RecFornecedores!CodIRRFISS)), "000")
                
                RecebeValor = RecFornecedores!Descricao
                VetorComposicao(Cont1, 1) = RecebeValor
                
                VetorComposicao(Cont1, 3) = Format$(((RecFornecedores!Percentual) * CDbl(FrmContasPagar.TxtValor.Text)) / 100, "##,##0.00")
                               
                VetorComposicao(Cont1, 5) = CboTipoPagamento.List(CboTipoPagamento.ListIndex)
                
                ValorComposicao = CDbl(ValorComposicao) + CDbl(Format$(((RecFornecedores!Percentual) * CDbl(FrmContasPagar.TxtValor.Text)) / 100, "##,##0.00"))
                
                RecFornecedores.MoveNext
            Next
            LblValorComposicao.Caption = ValorComposicao
            LblValorPendente.Caption = Format$(CDbl(LblValorTotal.Caption) - ValorComposicao, "##,##0.00")
        End If
    Else
    End If
    TDBGrid1.Array = VetorComposicao
    
    If TestaGridVazio(TDBGrid1) Then
        CmdAlterar.Enabled = False
        CmdRemover.Enabled = False
    End If

'    Dim RecDuplicata As Object, RecEntradaDocumento As Object
'    Dim Selecao As String
'    Selecao = "SELECT DUPLICATAS.NumDuplicata, Mid$([NumDuplicata],10,1) AS Letra, "
'    Selecao = Selecao & "DUPLICATAS.Descricao, DUPLICATAS.DtVencimento, DUPLICATAS.Valor, "
'    Selecao = Selecao & "DUPLICATAS.DtPagRec, DUPLICATAS.TipoPagRec, DUPLICATAS.CodContaCorrente, "
'    Selecao = Selecao & "DUPLICATAS.DocumentoPagRec FROM DUPLICATAS, DocumentoDuplicataEntrada "
'    Selecao = Selecao & "WHERE DUPLICATAS.NumDuplicata = DocumentoDuplicataEntrada.NumDuplicata "
'    Selecao = Selecao & "AND DUPLICATAS.CodDescAcre=DocumentoDuplicataEntrada.CodDescAcre "
'    Selecao = Selecao & "AND DUPLICATAS.DebitoCredito=DocumentoDuplicataEntrada.DebitoCredito "
'    Selecao = Selecao & "AND DUPLICATAS.CodDescAcre=0 AND "
'    Selecao = Selecao & "DocumentoDuplicataEntrada.CodFornecedor=" & CLng(FrmContasPagar.MskFornecedor.Text)
'    Selecao = Selecao & " AND DocumentoDuplicataEntrada.NumDocumento='" & FrmContasPagar.MskNumdocumento.Text
'    Selecao = Selecao & "' AND DocumentoDuplicataEntrada.Serie=" & FrmContasPagar.TxtSerie.Text
'    QOpenRecordset RecDuplicata, Selecao, Estatico
End Sub
Private Sub GrdContaCorrente_DblClick()
    GrdContaCorrente.Visible = False
    Mskcontacorrente.Text = Format(QFields(DatContaCorrente, "CodContaCorrente"), "0000")
    PnlContaCorrente.Caption = QFields(DatContaCorrente, "CodAgencia") & "-" & QFields(DatContaCorrente, "NumConta")
    Mskcontacorrente.SetFocus
End Sub
Private Sub GrdContaCorrente_LostFocus()
    GrdContaCorrente.Visible = False
End Sub
Private Sub ImgContaCorrente_Click()
    If GrdContaCorrente.Visible Then
        GrdContaCorrente.Visible = False
        Mskcontacorrente.SetFocus
    Else
        GrdContaCorrente.Left = 2160
        GrdContaCorrente.Top = 480
        GrdContaCorrente.Visible = True
    End If
End Sub
Private Sub MskCodigo_GotFocus()
    MskCodigo.SelStart = 0
    MskCodigo.SelLength = Len(MskCodigo.Text)
End Sub
Private Sub MskCodigo_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
End Sub
Private Sub MskContaCorrente_LostFocus()
    If IsNumeric(Mskcontacorrente.Text) Then
        PnlContaCorrente.Caption = TextoExisteGridContaCorrente(DatContaCorrente, "CodContaCorrente", CLng(Mskcontacorrente.Text), "N", Mskcontacorrente, "Esta Conta Corrente Não Existe !", "CodAgencia", "NumConta", "0000")
    End If
End Sub
Function TextoExisteGridContaCorrente(ControleDados As Object, Campo As String, Valor As Variant, TipoValor As String, Mascara As MaskEdBox, TextoErro As String, Campo1 As String, Campo2 As String, Formato As String) As String
    'TextoExisteGrid -> Retorna Campo texto p/ Pnl ou Txt
    'ControleDados   -> Data que será filtrado
    'Campo              -> Campo que será filtrado
    'Valor                 -> Valor que será procurado
    'TipoValor           -> N:numérico ; T:texto
    'Mascara            -> MaskEdBox onde será pego o valor
    'TextoErro          -> Texto apresentado caso não encontrado
    'Campo1            -> Campo texto p/ Pnl ou Txt
    'Formato            -> Colocar máscara usando 0 ex.: ## fica "00"
    
    Dim Selecao As String
    Dim RecSelecao As Object
    Dim Ordem As String
    Selecao = UCase(ControleDados.sql)
    If InStr(Selecao, "ORDER BY") <> 0 Then
        Ordem = Mid$(Selecao, InStr(Selecao, "ORDER BY"))
        Selecao = Mid$(Selecao, 1, Len(Selecao) - Len(Ordem))
    Else
        Ordem = ""
    End If
    If InStr(Selecao, "WHERE") = 0 Then
        If TipoValor = "N" Then
            Selecao = Selecao + " WHERE " + Campo + "=" + Str$(Valor)
        Else
            Selecao = Selecao + " WHERE " + Campo + "='" + UCase(Valor) + "'"
        End If
    Else
        If TipoValor = "N" Then
            Selecao = Selecao + " AND " + Campo + "=" + Str$(Valor)
        Else
            Selecao = Selecao + " AND " + Campo + "='" + UCase(Valor) + "'"
        End If
    End If
    QOpenRecordset RecSelecao, Selecao + " " + Ordem, "Estatico"
    If RecSelecao.EOF And RecSelecao.BOF Then
        MsgBox TextoErro, vbCritical, "ATENÇÃO"
        TextoExisteGridContaCorrente = ""
        Mascara.SetFocus
    Else
        If TipoValor = "N" Then
            Mascara.Text = Format$(Val(Mascara.Text), Formato)
        End If
        TextoExisteGridContaCorrente = RecSelecao(Campo1) & "-" & RecSelecao(Campo2)
    End If
End Function
Private Sub GrdCodigo_DblClick()
    GrdCodigo.Visible = False
    MskCodigo.Text = Format(QFields(DatCodigo, "CodDesconto"), "000")
    PnlCodigo.Caption = QFields(DatCodigo, "Descricao")
    MskCodigo.SetFocus
End Sub
Private Sub GrdCodigo_LostFocus()
    GrdCodigo.Visible = False
End Sub
Private Sub ImgCodigo_Click()
    If GrdCodigo.Visible Then
        GrdCodigo.Visible = False
        MskCodigo.SetFocus
    Else
        GrdCodigo.Left = 1200
        GrdCodigo.Top = 480
        GrdCodigo.Visible = True
    End If
End Sub
Private Sub MskCodigo_LostFocus()
    Dim cont As Integer
    MskCodigo.Text = Trim$(MskCodigo.Text)
    If MskCodigo.Text <> "" Then
        If IsNumeric(MskCodigo.Text) Then
            PnlCodigo.Caption = TextoExisteGrid(DatCodigo, "CodDesconto", MskCodigo.Text, "N", MskCodigo, "Este Codigo de Desconto ou Acréscimo Não Existe !", "Descricao", "000")
        Else
            PnlCodigo.Caption = CriaDescricao(MskCodigo.Text)
            PrepararInsercao
        End If
        TxtValor.Text = Trim$(LblValorPendente.Caption)
    End If
End Sub

Public Function PegaUltimoAno(CampoChave As String, TamanhoCampo As Byte, AnoAtual As Long)
   
   'Retorna o último valor da chave primária de uma tabela
   
   Dim tb_ultimos As Object
    
    QOpenRecordset tb_ultimos, "select * from UltimosAno Where Ano=" & AnoAtual, Dinamico
    
    If tb_ultimos.EOF Then
       PegaUltimoAno = Right$("0000000001", TamanhoCampo)
    Else
       If IsNull(QRecordsetFields(tb_ultimos, CampoChave)) Then
          PegaUltimoAno = Right$("0000000001", TamanhoCampo)
       Else
          PegaUltimoAno = Right$(Format$(Val(QRecordsetFields(tb_ultimos, CampoChave)) + 1, "0000000000"), TamanhoCampo)
       End If
    End If
    
    tb_ultimos.Close

End Function

Private Sub MskVencimento_LostFocus()
    If Not IsDate(MskDataPagamento.Text) Then
        MskDataPagamento.Text = MskVencimento.Text
    End If
End Sub


Private Sub TdbGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    If TDBGrid1.Columns(0).Text <> "" Then
        MskCodigo.Text = Nulo(VetorComposicao(TDBGrid1.Bookmark, 0))
        PnlCodigo.Caption = Nulo(VetorComposicao(TDBGrid1.Bookmark, 1))
        
        If IsDate(VetorComposicao(TDBGrid1.Bookmark, 2)) Then
            MskVencimento.Text = VetorComposicao(TDBGrid1.Bookmark, 2)
        Else
            MskVencimento.Mask = ""
            MskVencimento.Text = ""
            MskVencimento.Mask = "##/##/##"
        End If
        
        TxtValor.Text = Nulo(VetorComposicao(TDBGrid1.Bookmark, 3))
        
        If IsDate(VetorComposicao(TDBGrid1.Bookmark, 4)) Then
            MskDataPagamento.Text = VetorComposicao(TDBGrid1.Bookmark, 4)
        Else
            MskDataPagamento.Mask = ""
            MskDataPagamento.Text = ""
            MskDataPagamento.Mask = "##/##/##"
        End If
        
        If Nulo(VetorComposicao(TDBGrid1.Bookmark, 5)) <> "" Then
            CboTipoPagamento.ListIndex = 0
            While Not CboTipoPagamento.List(CboTipoPagamento.ListIndex) = VetorComposicao(TDBGrid1.Bookmark, 5)
                CboTipoPagamento.ListIndex = CboTipoPagamento.ListIndex + 1
            Wend
        End If
        
        Mskcontacorrente.Text = Nulo(VetorComposicao(TDBGrid1.Bookmark, 6))
        MskContaCorrente_LostFocus
        If Mskcontacorrente.Text = "" Then
            PnlContaCorrente.Caption = ""
        End If
        
        txtDocPagamento.Text = Nulo(VetorComposicao(TDBGrid1.Bookmark, 7))
        
        MskCodigo.Enabled = False
        ImgCodigo.Enabled = False
        CmdAlterar.Enabled = True
        
        TDBGrid1.SetFocus
    
    Else
        PrepararInsercao
        
        MskCodigo.Enabled = True
        ImgCodigo.Enabled = True
        
        MskCodigo.Text = ""
        PnlCodigo.Caption = ""
        
        CmdAlterar.Enabled = False
        
        MskCodigo.SetFocus
    End If
    
    
    If Not TestaGridVazio(TDBGrid1) Then
        CmdRemover.Enabled = True
    End If
    
End Sub
Private Sub TxtValor_LostFocus()
    If IsNumeric(TxtValor.Text) Then
        TxtValor.Text = Format$(Trim(TxtValor.Text), "##,##0.00")
    Else
        TxtValor.Text = ""
    End If
End Sub
