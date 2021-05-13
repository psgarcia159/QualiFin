VERSION 5.00
Begin VB.Form ConcBanco 
   Caption         =   "Form1"
   ClientHeight    =   1245
   ClientLeft      =   4050
   ClientTop       =   2700
   ClientWidth     =   3900
   LinkTopic       =   "Form1"
   ScaleHeight     =   1245
   ScaleWidth      =   3900
   Begin VB.CommandButton Command1 
      Caption         =   "CmdConcBancaria"
      Height          =   375
      Left            =   900
      TabIndex        =   0
      Top             =   450
      Width           =   2055
   End
End
Attribute VB_Name = "ConcBanco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()
    Dim XLO_DOCPAGREC As Object

    'SubQOpenRecordset XLO_DOCPAGREC, "SELECT * FROM Duplicatas WHERE dupl_tx_tipopagrec<>6 and dupl_tx_status='R' and (dupl_tx_docpagRec ='' or dupl_tx_docpagrec is null)", Estatico
    'SubQOpenRecordset XLO_DOCPAGREC, "SELECT * FROM Duplicatas WHERE dupl_tx_tipopagrec<>6 and dupl_tx_tipopagrec<>1 and dupl_tx_status='R' and (dupl_tx_docpagRec ='' or dupl_tx_docpagrec is null)", Estatico
    SubQOpenRecordset XLO_DOCPAGREC, "SELECT * FROM Duplicatas WHERE dupl_tx_tipopagrec<>1 and dupl_tx_status='R' and (dupl_tx_docpagRec ='' or dupl_tx_docpagrec is null)", Estatico
    While Not XLO_DOCPAGREC.EOF
        If XLO_DOCPAGREC!dupl_tx_TipoPagRec = 2 Or XLO_DOCPAGREC!dupl_tx_TipoPagRec = 3 Or XLO_DOCPAGREC!dupl_tx_TipoPagRec = 7 Then
            XLO_DOCPAGREC!dupl_tx_DocPagRec = CStr(FunPegaGuardaUltimo("B"))
        Else
            XLO_DOCPAGREC!dupl_tx_DocPagRec = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
        End If
        XLO_DOCPAGREC.Update
        XLO_DOCPAGREC.MoveNext
    Wend
    XLO_DOCPAGREC.Close
End Sub


