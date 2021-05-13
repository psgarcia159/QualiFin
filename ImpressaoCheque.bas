Attribute VB_Name = "ImpressaoCheque"
Option Explicit

 Global XValorCheque As Double

Function funCalculaMes(Xmes As String) As String

'Essa função retorna o mês por extenso
   If Xmes = "01" Then
        funCalculaMes = "JANEIRO"
   ElseIf Xmes = "02" Then
        funCalculaMes = "FEVEREIRO"
   ElseIf Xmes = "03" Then
        funCalculaMes = "MARÇO"
   ElseIf Xmes = "04" Then
        funCalculaMes = "ABRIL"
   ElseIf Xmes = "05" Then
        funCalculaMes = "MAIO"
   ElseIf Xmes = "06" Then
        funCalculaMes = "JUNHO"
   ElseIf Xmes = "07" Then
        funCalculaMes = "JULHO"
   ElseIf Xmes = "08" Then
        funCalculaMes = "AGOSTO"
   ElseIf Xmes = "09" Then
        funCalculaMes = "SETEMBRO"
   ElseIf Xmes = "10" Then
        funCalculaMes = "OUTUBRO"
   ElseIf Xmes = "11" Then
        funCalculaMes = "NOVEMBRO"
   ElseIf Xmes = "12" Then
        funCalculaMes = "DEZEMBRO"
   End If
   
End Function



Sub funImprimeCheque(XForm As Form, VALOR As Double, CodBanco As Integer, Cidade As String, Nominal As String, Data As String)

'Rotina de impressão do cheque e da cópia de cheque
    
    Dim RecebeCampo As String
    Dim LargPapel As Single, AltPapel As Single
    Dim ResPadrao As Object
    Dim GuardaY, GuardaX As Single
    Dim XFim As Single, final As Integer, X As Integer
    Dim linha1 As String 'Primeira linha do valor do cheque por extenso
    Dim linha2 As String 'Segunda linha do valor do cheque por extenso
    Dim XLI_PRINTER As Integer 'IMPRESSORA
    Dim XLB_ARQUIVOABERTO  As Boolean 'Informa se a porta da impressora está aberta, em caso de erro
    
    SubQOpenRecordset ResPadrao, "SELECT * FROM Bancos WHERE banc_cd_codigo=" & CodBanco, "Estatico"
    
    If ResPadrao.EOF And ResPadrao.BOF Then
        If MsgBox("O banco deve estar cadastrado!", vbInformation + vbOK, "ATENÇÃO") = vbOK Then
            Exit Sub
        End If
    End If
    
    
    'IMPRESSAO DE CHEQUES DO BANCO SANTANDER E ITAU
    If (ResPadrao!banc_cd_codigo = "353") Then
    'If ((UCase(PCliente) = "PLENA") And ((ResPadrao!banc_cd_codigo = "353") Or (ResPadrao!banc_cd_codigo = "33") Or _
    '    ((ResPadrao!banc_cd_codigo = "341") And (PEmpresa <> "QUALIDADOS CONSULTORIA E SISTEMAS LTDA" Or _
     '       PEmpresa <> "QUALINFO SERVICOS DE INFORMATICA LTDA - EPP")))) Then
    
        On Error GoTo TrataErroImpressao
        
        XLI_PRINTER = FreeFile
        Open "LPT1" For Output As #XLI_PRINTER
        XLB_ARQUIVOABERTO = True
        
        'VALOR DO CHEQUE
        RecebeCampo = FunNulo(Format$(VALOR, "standard"))
        'Print #XLI_PRINTER, Space(40); Chr(27) + Chr(50), Chr(27) + "x1", Chr(27) + "E" + RecebeCampo 'Configura a impressora para LQ (Letter-Quality), configura negrito e imprime o valor do cheque
        Print #XLI_PRINTER, Space(40); Chr(27) + Chr(50), Chr(27) + "x1", Chr(27) + "F", Chr(27) + "k1" + RecebeCampo 'Configura a impressora para LQ (Letter-Quality) e imprime o valor do cheque
        
        
        'VALOR DO CHEQUE POR EXTENSO
        RecebeCampo = funExtenso(VALOR)
        
        
        XFim = 17 - ResPadrao!banc_vl_colext 'em centimetros
        
        If Len(RecebeCampo) <= 54 Then ' máximo suportado em uma linha de cheque com fonte 10
            final = Len(RecebeCampo)
        Else
            final = 54
        End If
        
        'Formação da primeira e segunda linha do valor do cheque por extenso
        If Len(RecebeCampo) > 54 Then
            While Mid(RecebeCampo, final, 1) <> " "
                final = final - 1
            Wend
            linha1 = Mid(RecebeCampo, 1, final)
            linha2 = Mid(RecebeCampo, final + 1, Len(RecebeCampo) - final)
        Else
           linha1 = RecebeCampo
           linha2 = ""
        End If
        
        linha1 = Trim(linha1)
        linha2 = Trim(linha2)
        
        If Len(RecebeCampo) <= 54 And linha2 = "" Then
            While Len(linha1) < 54
                linha1 = linha1 + "*"
            Wend
        End If
        
        If Len(RecebeCampo) > 54 And linha2 <> "" Then
            While Len(linha2) < 56
                linha2 = linha2 + "*"
            Wend
        End If
        
        
        'Print #XLI_PRINTER, Chr(27) + Chr(51) + "3", Chr(27) + "F", Chr(27) + "k0" + "" 'desativa negrito, seta fonte para Times e imprime uma linha em branco
        Print #XLI_PRINTER, Chr(27) + Chr(50), Chr(27) + "F", Chr(27) + "k1" + "" 'desativa negrito, seta fonte para Times e imprime uma linha em branco
        'Print #XLI_PRINTER, Space(1), linha1 'imprime a primeira linha do valor por extenso do cheque
        Print #XLI_PRINTER, Space(1), Chr(27) + "k1" + linha1 'imprime a primeira linha do valor por extenso do cheque
        
        'Continuacao do valor do cheque por extenso
        If linha2 <> "" Then
            'Print #XLI_PRINTER, Tab(5); Chr(27) + Chr(50) + linha2
            Print #XLI_PRINTER, Tab(5); Chr(27) + Chr(50), Chr(27) + "k1" + linha2
        Else
            'Print #XLI_PRINTER, Chr(27) + Chr(50) + linha2
            Print #XLI_PRINTER, Chr(27) + Chr(50), Chr(27) + "k1" + linha2
        End If
        
        'NOMINAL DO CHEQUE
        RecebeCampo = FunNulo(UCase(Nominal))
        'Print #XLI_PRINTER, Tab(5); Chr(27) + Chr(48) + funTiraAcento(RecebeCampo, True)
        Print #XLI_PRINTER, Tab(5); Chr(27) + Chr(50), Chr(27) + "k1" + funTiraAcento(RecebeCampo, True)
        
        
        'CIDADE
        RecebeCampo = FunNulo(UCase(Cidade))
        
        'DIA
        'RecebeCampo = RecebeCampo + Space(4) + Format$(Data, "DD")
        RecebeCampo = RecebeCampo + Space(2) + Format$(Data, "DD")
        
        'MÊS
        'RecebeCampo = RecebeCampo + Space(3) + funTiraAcento(funCalculaMes(Format$(Data, "MM")), True)
        RecebeCampo = RecebeCampo + Space(2) + funTiraAcento(funCalculaMes(Format$(Data, "MM")), True)
        
        'ANO
        'RecebeCampo = "  " + RecebeCampo + Space(9) + Format$(Data, "YYYY")
        RecebeCampo = "  " + RecebeCampo + Space(3) + Format$(Data, "YYYY")
        
        'Print #XLI_PRINTER, "" 'imprime linha em branco
        Print #XLI_PRINTER, Chr(27) + "k1" + "" 'imprime linha em branco
        'Print #XLI_PRINTER, Tab(33); RecebeCampo 'imprime cidade e data do cheque
        Print #XLI_PRINTER, Tab(33); Chr(27) + "k1" + RecebeCampo 'imprime cidade e data do cheque

        Close #XLI_PRINTER
        XLB_ARQUIVOABERTO = False
    ElseIf (ResPadrao!banc_cd_codigo = "341") And (PEmpresa = "QUALIDADOS C. E SISTEMAS LTDA SALVADOR" Or _
            PEmpresa = "QUALINFO S. DE INFORMATICA LTDA - EPP SALVADOR") Then
        'VALOR DO CHEQUE
        
        Printer.CurrentY = ResPadrao!banc_vl_linvalor - 0.9
        RecebeCampo = FunNulo(Format$(VALOR, "standard"))
        subQuebraTexto RecebeCampo, ResPadrao!banc_vl_colvalor, 4, 11, "TIMES", True, False
        
        'VALOR DO CHEQUE POR EXTENSO
        Printer.CurrentY = ResPadrao!banc_vl_linext - 0.9
        GuardaY = Printer.CurrentY
        RecebeCampo = funExtenso(VALOR)
      
        XFim = 17 - ResPadrao!banc_vl_colext 'em centimetros
        If Len(RecebeCampo) <= 68 Then ' máximo suportado em uma linha de cheque com fonte 10
            final = Len(RecebeCampo)
        Else
            final = 68
        End If
        If Printer.TextWidth(RecebeCampo) > XFim Then
           Do While Mid(RecebeCampo, final, 1) <> " " And (Printer.TextWidth(Left(RecebeCampo, (Len(RecebeCampo) - final))) > XFim)
              final = final - 1
           Loop
           linha1 = Mid(RecebeCampo, 1, final)
           linha2 = Mid(RecebeCampo, final + 1, Len(RecebeCampo) - final)
        Else
           linha1 = RecebeCampo
           linha2 = ""
        End If
        linha1 = Trim(linha1)
        linha2 = Trim(linha2)
        If Printer.TextWidth(linha1) < XFim And linha2 = "" Then
            While Printer.TextWidth(linha1) < XFim
                linha1 = linha1 + "*"
            Wend
        End If
        If Printer.TextWidth(linha2) < (XFim + 2) Then
            While Printer.TextWidth(linha2) < (XFim + 2)
                linha2 = linha2 + "*"
            Wend
        End If
        
        'subQuebraTexto RecebeCampo, ResPadrao!banc_vl_colext, 10, 10, "ARIAL", False, False
        subImprimeTexto linha1, ResPadrao!banc_vl_colext, Printer.CurrentY, 10, "arial", False, False
        
        'Continuacao do cheque
        Printer.CurrentY = GuardaY + 0.7
        GuardaY = Printer.CurrentY
        subImprimeTexto linha2, ResPadrao!banc_vl_colext - 2, Printer.CurrentY, 10, "arial", False, False
            
        'NOMINAL DO CHEQUE
        Printer.CurrentY = ResPadrao!banc_vl_LinNom - 0.8
        'Printer.CurrentY = GuardaY + 0.5 '= 2.4
        RecebeCampo = FunNulo(UCase(Nominal))
        subQuebraTexto RecebeCampo, 1, 15, 10, "ARIAL", False, False
        
        'CIDADE
        Printer.CurrentY = ResPadrao!banc_vl_lindata - 1 'altura da linha
        GuardaY = Printer.CurrentY
        Printer.CurrentX = ResPadrao!banc_vl_coldata - 0.5
        GuardaX = Printer.CurrentX
        RecebeCampo = FunNulo(UCase(Cidade))
        subQuebraTexto RecebeCampo, GuardaX, 2.8, 10, "Arial", False, False
        
        'DIA
        Printer.CurrentY = GuardaY
        GuardaX = GuardaX + 2 'espaço entre cidade
        RecebeCampo = Format$(Data, "DD")
        subQuebraTexto RecebeCampo, GuardaX, 1, 10, "Arial", False, False
        
        'MÊS
        Printer.CurrentY = GuardaY
        GuardaX = GuardaX + 2.3
        RecebeCampo = funCalculaMes(Format$(Data, "MM"))
        subQuebraTexto RecebeCampo, GuardaX, 3.3, 10, "Arial", False, False
        
        'ANO
        Printer.CurrentY = GuardaY
        GuardaY = Printer.CurrentY
        GuardaX = GuardaX + 2.4
        RecebeCampo = Format$(Data, "YYYY")
        subQuebraTexto RecebeCampo, GuardaX, 1.2, 10, "ARIAL", False, False
     'Banco do Brasil
     ElseIf (ResPadrao!banc_cd_codigo = "1") Then
    
        'VALOR DO CHEQUE
        Printer.CurrentY = ResPadrao!banc_vl_linvalor - 0.7
        RecebeCampo = FunNulo(Format$(VALOR, "standard"))
        subQuebraTexto RecebeCampo, ResPadrao!banc_vl_colvalor, 4, 10, "Arial", False, False
    
    
        'VALOR DO CHEQUE POR EXTENSO
        Printer.CurrentY = ResPadrao!banc_vl_linext - 0.7
        GuardaY = Printer.CurrentY
        RecebeCampo = funExtenso(VALOR)
            
        
        XFim = 17 - ResPadrao!banc_vl_colext 'em centimetros
        If Len(RecebeCampo) <= 68 Then ' máximo suportado em uma linha de cheque com fonte 10
            final = Len(RecebeCampo)
        Else
            final = 68
        End If
        If Printer.TextWidth(RecebeCampo) > XFim Then
           Do While Mid(RecebeCampo, final, 1) <> " " And (Printer.TextWidth(Left(RecebeCampo, (Len(RecebeCampo) - final))) > XFim)
              final = final - 1
           Loop
           linha1 = Mid(RecebeCampo, 1, final)
           linha2 = Mid(RecebeCampo, final + 1, Len(RecebeCampo) - final)
        Else
           linha1 = RecebeCampo
           linha2 = ""
        End If
        linha1 = Trim(linha1)
        linha2 = Trim(linha2)
        If Printer.TextWidth(linha1) < XFim And linha2 = "" Then
            While Printer.TextWidth(linha1) < XFim
                linha1 = linha1 + "*"
            Wend
        End If
        If Printer.TextWidth(linha2) < (XFim + 2) Then
            While Printer.TextWidth(linha2) < (XFim + 2)
                linha2 = linha2 + "*"
            Wend
        End If
        
        subImprimeTexto linha1, ResPadrao!banc_vl_colext, Printer.CurrentY, 10, "Arial", False, False
        
        'Continuacao do cheque
        Printer.CurrentY = GuardaY + 0.7
        GuardaY = Printer.CurrentY
        subImprimeTexto linha2, ResPadrao!banc_vl_colext - 2, Printer.CurrentY, 10, "Arial", False, False
    
        
        'NOMINAL DO CHEQUE
        Printer.CurrentY = ResPadrao!banc_vl_LinNom - 0.6
        RecebeCampo = FunNulo(UCase(Nominal))
        subQuebraTexto RecebeCampo, 1, 15, 10, "Arial", False, False
        
        'CIDADE
        Printer.CurrentY = ResPadrao!banc_vl_lindata - 0.6
        GuardaY = Printer.CurrentY
        Printer.CurrentX = ResPadrao!banc_vl_coldata
        GuardaX = Printer.CurrentX
        RecebeCampo = FunNulo(UCase(Cidade))
        subQuebraTexto RecebeCampo, GuardaX, 2.8, 10, "Arial", False, False
        
        'DIA
        Printer.CurrentY = GuardaY
        GuardaX = GuardaX + 3
        RecebeCampo = Format$(Data, "DD")
        subQuebraTexto RecebeCampo, GuardaX, 1, 10, "Arial", False, False
        
        'MÊS
        Printer.CurrentY = GuardaY
        GuardaX = GuardaX + 1.5
        RecebeCampo = funCalculaMes(Format$(Data, "MM"))
        subQuebraTexto RecebeCampo, GuardaX, 3.3, 10, "Arial", False, False
        
        'ANO
        Printer.CurrentY = GuardaY
        GuardaY = Printer.CurrentY
        GuardaX = GuardaX + 3.3
        RecebeCampo = Format$(Data, "YYYY")
        subQuebraTexto RecebeCampo, GuardaX, 1.2, 10, "Arial", False, False
       
    'Banco Bradesco
    ElseIf (ResPadrao!banc_cd_codigo = "237") Then
    
        'VALOR DO CHEQUE
        Printer.CurrentY = ResPadrao!banc_vl_linvalor - 0.9
        RecebeCampo = FunNulo(Format$(VALOR, "standard"))
        subQuebraTexto RecebeCampo, ResPadrao!banc_vl_colvalor + 0.2, 4, 10, "Arial", False, False
    
    
        'VALOR DO CHEQUE POR EXTENSO
        Printer.CurrentY = ResPadrao!banc_vl_linext - 0.6
        GuardaY = Printer.CurrentY
        RecebeCampo = funExtenso(VALOR)
            
        
        XFim = 17 - ResPadrao!banc_vl_colext 'em centimetros
        If Len(RecebeCampo) <= 68 Then ' máximo suportado em uma linha de cheque com fonte 10
            final = Len(RecebeCampo)
        Else
            final = 68
        End If
        If Printer.TextWidth(RecebeCampo) > XFim Then
           Do While Mid(RecebeCampo, final, 1) <> " " And (Printer.TextWidth(Left(RecebeCampo, (Len(RecebeCampo) - final))) > XFim)
              final = final - 1
           Loop
           linha1 = Mid(RecebeCampo, 1, final)
           linha2 = Mid(RecebeCampo, final + 1, Len(RecebeCampo) - final)
        Else
           linha1 = RecebeCampo
           linha2 = ""
        End If
        linha1 = Trim(linha1)
        linha2 = Trim(linha2)
        If Printer.TextWidth(linha1) < XFim And linha2 = "" Then
            While Printer.TextWidth(linha1) < XFim
                linha1 = linha1 + "*"
            Wend
        End If
        If Printer.TextWidth(linha2) < (XFim + 2) Then
            While Printer.TextWidth(linha2) < (XFim + 2)
                linha2 = linha2 + "*"
            Wend
        End If

        subImprimeTexto linha1, ResPadrao!banc_vl_colext + 0.3, Printer.CurrentY, 10, "Arial", False, False
        
        'Continuacao do cheque
        Printer.CurrentY = GuardaY + 0.7
        GuardaY = Printer.CurrentY
        subImprimeTexto linha2, ResPadrao!banc_vl_colext - 2, Printer.CurrentY, 10, "Arial", False, False
    
        
        'NOMINAL DO CHEQUE
        Printer.CurrentY = ResPadrao!banc_vl_LinNom - 0.5
        RecebeCampo = FunNulo(UCase(Nominal))
        subQuebraTexto RecebeCampo, 1.4, 15, 10, "Arial", False, False
        
        'CIDADE
        Printer.CurrentY = ResPadrao!banc_vl_lindata - 0.5
        GuardaY = Printer.CurrentY
        Printer.CurrentX = ResPadrao!banc_vl_coldata
        GuardaX = Printer.CurrentX
        RecebeCampo = FunNulo(UCase(Cidade))
        subQuebraTexto RecebeCampo, GuardaX, 2.8, 10, "Arial", False, False
        
        'DIA
        Printer.CurrentY = GuardaY
        GuardaX = GuardaX + 3
        RecebeCampo = Format$(Data, "DD")
        subQuebraTexto RecebeCampo, GuardaX, 1, 10, "Arial", False, False
        
        'MÊS
        Printer.CurrentY = GuardaY
        GuardaX = GuardaX + 1.5
        RecebeCampo = funCalculaMes(Format$(Data, "MM"))
        subQuebraTexto RecebeCampo, GuardaX, 3.3, 10, "Arial", False, False
        
        'ANO
        Printer.CurrentY = GuardaY
        GuardaY = Printer.CurrentY
        GuardaX = GuardaX + 3.4
        RecebeCampo = Format$(Data, "YYYY")
        subQuebraTexto RecebeCampo, GuardaX, 1.2, 10, "Arial", False, False
        
    'IMPRESSAO DE CHEQUES DE OUTROS BANCOS
    Else
    
        'VALOR DO CHEQUE
        'Printer.CurrentY = ResPadrao!banc_vl_linvalor - 0.5
        Printer.CurrentY = ResPadrao!banc_vl_linvalor - 0.9
        RecebeCampo = FunNulo(Format$(VALOR, "standard"))
        'subQuebraTexto RecebeCampo, ResPadrao!banc_vl_colvalor, 4, 11, "TIMES", False, False
        subQuebraTexto RecebeCampo, ResPadrao!banc_vl_colvalor, 4, 10, "Arial", False, False
    
    
        'VALOR DO CHEQUE POR EXTENSO
        'Printer.CurrentY = ResPadrao!banc_vl_linext - 0.5
        Printer.CurrentY = ResPadrao!banc_vl_linext - 0.9
        GuardaY = Printer.CurrentY
        RecebeCampo = funExtenso(VALOR)
            
        
        XFim = 17 - ResPadrao!banc_vl_colext 'em centimetros
        If Len(RecebeCampo) <= 68 Then ' máximo suportado em uma linha de cheque com fonte 10
            final = Len(RecebeCampo)
        Else
            final = 68
        End If
        If Printer.TextWidth(RecebeCampo) > XFim Then
           Do While Mid(RecebeCampo, final, 1) <> " " And (Printer.TextWidth(Left(RecebeCampo, (Len(RecebeCampo) - final))) > XFim)
              final = final - 1
           Loop
           linha1 = Mid(RecebeCampo, 1, final)
           linha2 = Mid(RecebeCampo, final + 1, Len(RecebeCampo) - final)
        Else
           linha1 = RecebeCampo
           linha2 = ""
        End If
        linha1 = Trim(linha1)
        linha2 = Trim(linha2)
        If Printer.TextWidth(linha1) < XFim And linha2 = "" Then
            While Printer.TextWidth(linha1) < XFim
                linha1 = linha1 + "*"
            Wend
        End If
        If Printer.TextWidth(linha2) < (XFim + 2) Then
            While Printer.TextWidth(linha2) < (XFim + 2)
                linha2 = linha2 + "*"
            Wend
        End If
        
        'subQuebraTexto RecebeCampo, ResPadrao!banc_vl_colext, 10, 10, "ARIAL", False, False
        subImprimeTexto linha1, ResPadrao!banc_vl_colext + 0.2, Printer.CurrentY, 10, "Arial", False, False
        
        'Continuacao do cheque
        Printer.CurrentY = GuardaY + 0.7
        GuardaY = Printer.CurrentY
        subImprimeTexto linha2, ResPadrao!banc_vl_colext - 2, Printer.CurrentY, 10, "Arial", False, False
    
        
        'NOMINAL DO CHEQUE
        'Printer.CurrentY = ResPadrao!banc_vl_LinNom - 0.5
        Printer.CurrentY = ResPadrao!banc_vl_LinNom - 0.8
        'Printer.CurrentY = GuardaY + 0.5 '= 2.4
        RecebeCampo = FunNulo(UCase(Nominal))
        subQuebraTexto RecebeCampo, 1, 15, 10, "Arial", False, False
        
        'CIDADE
        'Printer.CurrentY = ResPadrao!banc_vl_lindata - 0.5
        Printer.CurrentY = ResPadrao!banc_vl_lindata - 1.1
        GuardaY = Printer.CurrentY
        Printer.CurrentX = ResPadrao!banc_vl_coldata
        GuardaX = Printer.CurrentX
        RecebeCampo = FunNulo(UCase(Cidade))
        subQuebraTexto RecebeCampo, GuardaX, 2.8, 10, "Arial", False, False
        
        'DIA
        Printer.CurrentY = GuardaY
        GuardaX = GuardaX + 3
        RecebeCampo = Format$(Data, "DD")
        subQuebraTexto RecebeCampo, GuardaX, 1, 10, "Arial", False, False
        
        'MÊS
        Printer.CurrentY = GuardaY
        GuardaX = GuardaX + 1.5
        RecebeCampo = funCalculaMes(Format$(Data, "MM"))
        subQuebraTexto RecebeCampo, GuardaX, 3.3, 10, "Arial", False, False
        
        'ANO
        Printer.CurrentY = GuardaY
        GuardaY = Printer.CurrentY
        'GuardaX = GuardaX + 3.7
        GuardaX = GuardaX + 3.2
        RecebeCampo = Format$(Data, "YYYY")
        subQuebraTexto RecebeCampo, GuardaX, 1.2, 10, "Arial", False, False
      
      
    End If
    
    
    'IMPRESSAO DO VERSO DO CHEQUE
    If XForm.TxtVerso.Text <> "" Then
        Printer.EndDoc
        If MsgBox("Confirma impressão do verso do cheque?", vbQuestion + vbYesNo, "ATENÇÃO") = vbYes Then
        
            If (ResPadrao!banc_cd_codigo = "353") Then
            
                On Error GoTo TrataErroImpressao
        
                XLI_PRINTER = FreeFile
                Open "LPT1" For Output As #XLI_PRINTER
                XLB_ARQUIVOABERTO = True
                
                RecebeCampo = XForm.TxtVerso.Text
                Print #XLI_PRINTER, Space(1), RecebeCampo
                
                Print #XLI_PRINTER, "" 'imprime linha em branco
                
                RecebeCampo = PEmpresa
                Print #XLI_PRINTER, Space(1), RecebeCampo
                
                Close #XLI_PRINTER
                XLB_ARQUIVOABERTO = False
            Else
                'Printer.NewPage
                Printer.CurrentY = Printer.CurrentY + 0.5
                RecebeCampo = XForm.TxtVerso.Text
                subQuebraTexto RecebeCampo, 2, 13.5, 9, "ARIAL", False, False
                
                Printer.CurrentY = Printer.CurrentY + 1.5
                RecebeCampo = PEmpresa
                subQuebraTexto RecebeCampo, 2, 13.5, 9, "ARIAL", False, False
                            
                Printer.EndDoc
            End If
        End If
    Else
        Printer.EndDoc
    End If
    
    ResPadrao.Close
    
    Exit Sub
    
TrataErroImpressao:
    
    If XLB_ARQUIVOABERTO Then Close #XLI_PRINTER

    funTrataErros (ComMensagem)

    
End Sub

