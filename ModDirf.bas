Attribute VB_Name = "ModDirf"
Option Explicit

Sub subGeraDirf()
  Dim XLO_RSDIRF As ADODB.Recordset, XLO_RSMES As ADODB.Recordset
  Dim XLT_ARQUIVO As String
  Dim XLT_TEXTO As String
  Dim XLI_I As Integer, XLI_J As Integer
  Dim XLT_SQL As String
  Dim VLF_TRI(1 To 12) As Double, VLF_RET(1 To 12) As Double
  Dim XLT_EMPRESA As String
  Dim XLT_CGC As String
  Dim XLT_CGCCPF As String
  Dim XLT_CGCANT As String
  
  XLT_SQL = "SELECT * FROM ConsFINDirf_2 WHERE Ano = " & Year(Now) - 1 & " AND empr_cd_empresa = " & PCodEmpresa
    ' " AND (focl_tx_CGCCPF = '04.858.722/0001-32' OR focl_tx_CGCCPF = '211.603.415-91')"

  SubQOpenRecordset XLO_RSDIRF, XLT_SQL, Estatico
  
  XLT_ARQUIVO = App.Path & "\teste.txt"
  
  Open XLT_ARQUIVO For Output As #1
  
  'REGISTRO TIPO 1 - INFORMAÇÕES DO DECLARANTE
  XLT_EMPRESA = Left(XLO_RSDIRF!empr_tx_razaosocial, 60) + Space(60 - Len(Left(XLO_RSDIRF!empr_tx_razaosocial, 60)))
  XLT_CGC = Mid(XLO_RSDIRF!empr_tx_CGC, 1, 2) + Mid(XLO_RSDIRF!empr_tx_CGC, 4, 3) + Mid(XLO_RSDIRF!empr_tx_CGC, 8, 3) + Mid(XLO_RSDIRF!empr_tx_CGC, 12, 4) + Mid(XLO_RSDIRF!empr_tx_CGC, 17, 2)
  
  XLI_I = XLI_I + 1
  
  XLT_TEXTO = _
    Format(XLI_I, "00000000") & _
    "1" & _
    XLT_CGC & _
    "DIRF" & _
    " & Year(Now) - 1 & " & _
    "O" & _
    "1" & _
    "2" & _
    "0" & _
    "0" & _
    " & Year(Now) & " & _
    "0" & _
    " " & _
    XLT_EMPRESA & _
    "23109017504" & _
    Space(37) & _
    XLT_CGC & _
    Space(12) & _
    Space(229)
    'PAREI NO CPF
  XLT_TEXTO = XLT_TEXTO & _
    "23109017504" & _
    "ALEX OLIVA" & Space(50) & _
    "0071" & _
    "99999999" & _
    "999999" & _
    "99999999" & _
    Space(50) & _
    Space(165) & _
    Space(12) & _
    "9"
    
  Print #1, funTiraAcento(XLT_TEXTO, True)  'Impressão do registro tipo 1
  
  XLT_CGCANT = ""
  
  While Not XLO_RSDIRF.EOF
    
    If XLT_CGCANT <> XLO_RSDIRF!focl_tx_cgccpf Then 'Estava causando duplicidade (verificar depois)
      XLI_I = XLI_I + 1
      
      XLT_CGCANT = XLO_RSDIRF!focl_tx_cgccpf
      
      If XLO_RSDIRF!focl_tx_tipo = "F" Then
        XLT_CGCCPF = "000" & Mid(XLO_RSDIRF!focl_tx_cgccpf, 1, 3) + Mid(XLO_RSDIRF!focl_tx_cgccpf, 5, 3) + Mid(XLO_RSDIRF!focl_tx_cgccpf, 9, 3) + Mid(XLO_RSDIRF!focl_tx_cgccpf, 13, 2)
      Else
        XLT_CGCCPF = Mid(XLO_RSDIRF!focl_tx_cgccpf, 1, 2) + Mid(XLO_RSDIRF!focl_tx_cgccpf, 4, 3) + Mid(XLO_RSDIRF!focl_tx_cgccpf, 8, 3) + Mid(XLO_RSDIRF!focl_tx_cgccpf, 12, 4) + Mid(XLO_RSDIRF!focl_tx_cgccpf, 17, 2)
      End If
      
      XLT_TEXTO = _
        Format(XLI_I, "00000000") & _
        "2" & _
        XLT_CGC & _
        XLO_RSDIRF!desc_nr_atividade & _
        IIf(XLO_RSDIRF!focl_tx_tipo = "F", 1, 2) & _
        XLT_CGCCPF & _
        Left(XLO_RSDIRF!focl_tx_RazaoSocial, 60) + Space(60 - Len(Left(XLO_RSDIRF!focl_tx_RazaoSocial, 60)))
      
      For XLI_J = 1 To 12
        SubQOpenRecordset XLO_RSMES, XLT_SQL & " AND Mes = " & XLI_J & _
          " AND focl_tx_cgccpf = '" & XLO_RSDIRF!focl_tx_cgccpf & "'", Dinamico
        If XLO_RSMES.EOF Then
          XLT_TEXTO = XLT_TEXTO & "000000000000000" & "000000000000000" & "000000000000000"
        Else
          XLT_TEXTO = XLT_TEXTO & _
            Format(Format(XLO_RSMES!nofi_vl_valor, "Standard") * 100, "000000000000000") & _
            "000000000000000" & _
            Format(Format(XLO_RSMES!deen_vl_valor, "Standard") * 100, "000000000000000")
          VLF_TRI(XLI_J) = VLF_TRI(XLI_J) + XLO_RSMES!nofi_vl_valor
          VLF_RET(XLI_J) = VLF_RET(XLI_J) + XLO_RSMES!deen_vl_valor
        End If
        XLO_RSMES.Close
        Set XLO_RSMES = Nothing
      Next
      XLT_TEXTO = XLT_TEXTO & _
        "000000000000000" & "000000000000000" & "000000000000000" & _
        "0" & _
        Space(8) & _
        Space(32) & _
        "9"
      
      Print #1, funTiraAcento(XLT_TEXTO, True)  'Impressão do registro tipo 2
    End If
    XLO_RSDIRF.MoveNext
  Wend
'
'  XLT_TEXTO = _
'    Format(XLI_I, "00000000") & _
'    "3" & _
'    XLT_CGC & _
'    XLO_RSDIRF!desc_nr_atividade & _
'    Format(XLI_I - 1, "00000000") & _
'    Space(67)
'
'  For XLI_J = 1 To 12
'    XLT_TEXTO = XLT_TEXTO & _
'      Format(Format(VLF_TRI(XLI_J), "Standard") * 100, "000000000000000") & _
'      "000000000000000" & _
'      Format(Format(VLF_RET(XLI_J), "Standard") * 100, "000000000000000")
'  Next
'
'  XLT_TEXTO = XLT_TEXTO & _
'    "000000000000000" & "000000000000000" & "000000000000000" & _
'    Space(30) & _
'    Space(12) & _
'    "9"
  
  Close #1
  
  XLO_RSDIRF.Close
  Set XLO_RSDIRF = Nothing
  
  MsgBox "Exportação realizada com sucesso!", vbInformation

End Sub
