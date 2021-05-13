VERSION 5.00
Begin VB.Form FrmConfiguraCheque 
   BackColor       =   &H00FFFFFF&
   Caption         =   "Configuração de Cheques"
   ClientHeight    =   6795
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10290
   LinkTopic       =   "FrmConfiguraCheque"
   ScaleHeight     =   11.963
   ScaleMode       =   0  'User
   ScaleWidth      =   18.15
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox Text14 
      BackColor       =   &H00FFFFC0&
      Height          =   285
      Left            =   8880
      TabIndex        =   20
      Top             =   3600
      Width           =   375
   End
   Begin VB.TextBox Text12 
      BackColor       =   &H00FFFFC0&
      Height          =   285
      Left            =   7200
      TabIndex        =   19
      Top             =   3600
      Width           =   375
   End
   Begin VB.TextBox Text10 
      BackColor       =   &H00FFFFC0&
      Height          =   285
      Left            =   5280
      TabIndex        =   18
      Top             =   3600
      Width           =   375
   End
   Begin VB.TextBox Text9 
      BackColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   4800
      TabIndex        =   17
      Top             =   3600
      Width           =   375
   End
   Begin VB.TextBox Text8 
      BackColor       =   &H00FFFFC0&
      Height          =   285
      Left            =   840
      TabIndex        =   11
      Top             =   2640
      Width           =   375
   End
   Begin VB.TextBox Text1 
      BackColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   360
      TabIndex        =   10
      Top             =   2640
      Width           =   375
   End
   Begin VB.TextBox Text7 
      BackColor       =   &H00FFFFC0&
      Height          =   285
      Left            =   8040
      TabIndex        =   9
      Top             =   1800
      Width           =   375
   End
   Begin VB.TextBox Text3 
      BackColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   7560
      TabIndex        =   8
      Top             =   1800
      Width           =   375
   End
   Begin VB.TextBox Text6 
      BackColor       =   &H00FFFFC0&
      Height          =   285
      Left            =   2520
      TabIndex        =   7
      Top             =   2160
      Width           =   375
   End
   Begin VB.TextBox Text2 
      BackColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   2040
      TabIndex        =   6
      Top             =   2160
      Width           =   375
   End
   Begin VB.TextBox Text5 
      BackColor       =   &H00FFFFC0&
      Height          =   285
      Left            =   1200
      TabIndex        =   3
      Top             =   720
      Width           =   375
   End
   Begin VB.TextBox Text4 
      BackColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   1200
      TabIndex        =   2
      Top             =   360
      Width           =   375
   End
   Begin VB.Line Line9 
      X1              =   8.466
      X2              =   17.568
      Y1              =   8.239
      Y2              =   8.239
   End
   Begin VB.Label Label9 
      BackColor       =   &H00FFFFFF&
      Caption         =   "de"
      Height          =   255
      Left            =   6960
      TabIndex        =   16
      Top             =   3720
      Width           =   255
   End
   Begin VB.Label Label8 
      BackColor       =   &H00FFFFFF&
      Caption         =   "de"
      Height          =   255
      Left            =   8640
      TabIndex        =   15
      Top             =   3720
      Width           =   255
   End
   Begin VB.Line Line8 
      X1              =   8.466
      X2              =   17.568
      Y1              =   6.972
      Y2              =   6.972
   End
   Begin VB.Label Label7 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ou à sua ordem"
      Height          =   255
      Left            =   8760
      TabIndex        =   14
      Top             =   3240
      Width           =   1215
   End
   Begin VB.Line Line7 
      X1              =   1.27
      X2              =   15.24
      Y1              =   6.127
      Y2              =   6.127
   End
   Begin VB.Label Label6 
      BackColor       =   &H00FFFFFF&
      Caption         =   "a"
      Height          =   255
      Left            =   360
      TabIndex        =   13
      Top             =   3240
      Width           =   255
   End
   Begin VB.Label Label5 
      BackColor       =   &H00FFFFFF&
      Caption         =   "e centavos acima"
      Height          =   255
      Left            =   8640
      TabIndex        =   12
      Top             =   2760
      Width           =   1335
   End
   Begin VB.Line Line6 
      X1              =   0.635
      X2              =   15.24
      Y1              =   5.282
      Y2              =   5.282
   End
   Begin VB.Label Label4 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Coluna"
      Height          =   255
      Left            =   480
      TabIndex        =   5
      Top             =   720
      Width           =   615
   End
   Begin VB.Label Label3 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Linha"
      Height          =   255
      Left            =   480
      TabIndex        =   4
      Top             =   360
      Width           =   615
   End
   Begin VB.Line Line5 
      X1              =   3.598
      X2              =   17.568
      Y1              =   4.437
      Y2              =   4.437
   End
   Begin VB.Label Label2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Pague por este cheque a quantia de"
      Height          =   375
      Left            =   360
      TabIndex        =   1
      Top             =   2040
      Width           =   1575
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "R$"
      Height          =   255
      Left            =   7080
      TabIndex        =   0
      Top             =   1845
      Width           =   375
   End
   Begin VB.Line Line4 
      X1              =   0.423
      X2              =   0.423
      Y1              =   2.535
      Y2              =   10.986
   End
   Begin VB.Line Line1 
      X1              =   0.212
      X2              =   17.991
      Y1              =   10.563
      Y2              =   10.563
   End
   Begin VB.Line Line3 
      X1              =   17.7
      X2              =   17.7
      Y1              =   2.535
      Y2              =   10.986
   End
   Begin VB.Line Line2 
      X1              =   0.212
      X2              =   17.991
      Y1              =   2.958
      Y2              =   2.958
   End
End
Attribute VB_Name = "FrmConfiguraCheque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
