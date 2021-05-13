Attribute VB_Name = "FuncoesGenericas"
Option Explicit
Global Filtros() As String ' Array para armazenar os Filtros da Tabela
Global ContFil As Integer ' Contador que armazena o número de filtros ativos
Global Filtrou As Boolean ' Informa se Algum campo foi filtrado
Global Ordem As String ' Nome do Campo que tem a chave da Tabela ativa
Global Campos_Obrig As String ' Lista dos campos que são obrigatórios na tabela
Global Formulario As Form ' Indica o Formulario Ativo
'Global TipoVar As String ' Tipo do campo a ser filtrado
Global FiltroOrig As String ' Indica os filtros determinados pelo próprio sistema
Global FiltroAtual As String ' Indica o filtro atual da tabela corrente
Global filtra_especial As Integer ' Indica se a tabela utilizada possui filtros pré-definidos
                                               ' pelo sistema em FiltroOrig
                                                                                
Global Tem_Filtro As Boolean ' Informa se já foi relizado um filtro na tabela pelo usuário
Global ConTelaOrdem As Integer ' Indica o número de chaves utilizados para ordenação
Global Ordens() As Integer    ' Vetor que mantem a ordem dos campos
Global Vetor() As Variant ' Vetor para auxílio na criação da tabela padrao
Global Quantid As Long  ' Quantidade de registros da tabela

'* Funcoes de manipulacao de arquivos INI
' Leitura de arquivo INI
Declare Function GetPrivateProfileString _
   Lib "kernel32" _
   Alias "GetPrivateProfileStringA" (ByVal lpApplicationName As String, _
                                     ByVal lpKeyName As Any, _
                                     ByVal lpDefault As String, _
                                     ByVal lpReturnedString As String, _
                                     ByVal nSize As Long, _
                                     ByVal lpFileName As String) As Long
' Gravação em arquivo INI
Declare Function WritePrivateProfileString _
   Lib "kernel32" _
   Alias "WritePrivateProfileStringA" (ByVal lpApplicationName As String, _
                                       ByVal lpKeyName As Any, _
                                       ByVal lpString As Any, _
                                       ByVal lpFileName As String) As Long


Sub SubImagemFundo(XLL_RESOLUCAO As Long)
   
    If XLL_RESOLUCAO < 10000 Then   '640x480
        FrmImportacao.Picture = LoadPicture(App.Path & "\ImagemFundo640.jpg", vbLPLarge, vbLPColor)
    ElseIf XLL_RESOLUCAO > 10000 And XLL_RESOLUCAO < 13000 Then  '800x600
        FrmImportacao.Picture = LoadPicture(App.Path & "\ImagemFundo800.jpg", vbLPLarge, vbLPColor)
    Else        '1024x728 ou superior
        FrmImportacao.Picture = LoadPicture(App.Path & "\ImagemFundo1024.jpg", vbLPLarge, vbLPColor)
    End If
    
End Sub
' Realiza a chamada do formulário de Filtro, de acordo com o tipo de dados da coluna do grid.
Function FunExecutaFiltroUnbound(VetorCampos As Variant, Vetor As XArray, Grid As TDBGrid, XForm As Form, Posicaox As Single, XLT_SQL As String)
    
    Dim CurCol As Integer 'Receberá o numero da coluna clicada
           
    'If FunTabelaVazia(ControleDados) Then       'Verifica se tabela está vazia
    '   Exit Function
    'End If
    
    CurCol = XForm.TDBGrid1.ColContaining(Posicaox)   'A variável "curcol" contém o numero da coluna clicada
    
    If CurCol >= 0 Then 'Corresponde a um campo qualquer da tabela
       XForm.TDBGrid1.Col = CurCol
       
       If XForm.TDBGrid1.Columns(CurCol).HeadFont.Italic Then
          MsgBox "Campo já se encontra filtrado", 32, "ERRO"
          Exit Function
       End If
       
       'TipoVar = funTipoCampo(ControleDados, XForm.TDBGrid1.Columns, CurCol)
       XGT_CAMPOFILTRO = XForm.TDBGrid1.Columns(CurCol).FooterText
       'If TipoVar = "N" Or TipoVar = "D" Or TipoVar = "Y" Then
       If XGT_CAMPOFILTRO = "N" Or XGT_CAMPOFILTRO = "D" Or XGT_CAMPOFILTRO = "Y" Then
           FiltroNumerico.Label2.Caption = XForm.TDBGrid1.Columns(CurCol).Caption
           'FiltroNumerico.ControleDados() = ControleDados
           FiltroNumerico.Grid() = XForm.TDBGrid1.Columns
           FiltroNumerico.ColunaGrid() = CurCol
           FiltroNumerico.Show 1
       Else
           FiltroCaracter.Label2.Caption = XForm.TDBGrid1.Columns(CurCol).Caption
           'FiltroCaracter.ControleDados() = ControleDados
           FiltroCaracter.Grid() = XForm.TDBGrid1.Columns
           FiltroCaracter.ColunaGrid() = CurCol
           FiltroCaracter.Show 1
       End If

       If Filtrou = True Then
         subCarregaVetor FiltroAtual, VetorCampos, Vetor, Grid
       End If
    End If

End Function


'retorna String limpa do arquivo INI
Function FunStrArqIni(XLT_TEXTO As String) As String
    Dim XLI_INDICE As Integer
    Dim XLT_RESULTADO As String
    XLT_RESULTADO = ""
    For XLI_INDICE = 1 To Len(XLT_TEXTO)
        If Asc(Mid(XLT_TEXTO, XLI_INDICE, 1)) <> 0 Then
            XLT_RESULTADO = XLT_RESULTADO + Mid(XLT_TEXTO, XLI_INDICE, 1)
        End If
    Next
    FunStrArqIni = XLT_RESULTADO
End Function

'Transforma uma string formatada com "," para uma formatacao com "." ex: "10,2" ficará "10.2"
Public Function FunTrataFloat(ByVal XVariavel As String) As String
    If XVariavel = "" Then
        FunTrataFloat = "0"
    Else
        FunTrataFloat = Str(CDbl(XVariavel))
    End If
End Function

'Verifica se KeyAscii é um número
Function FunDigito(KeyAscii As Integer)
    If KeyAscii < 48 Or KeyAscii > 57 Then
        FunDigito = False
    Else
        FunDigito = True
    End If
End Function




'Trata variavel para incluir valor nulo em campo de tabelas
Function FunNulo(Texto As Variant) As String
    If IsNull(Texto) Or IsEmpty(Texto) Or Texto = "" Then
        FunNulo = ""
    Else
        FunNulo = Texto
    End If
End Function



Function funNuloDataHora(Texto As Variant, Banco As String, Tipo As String) As String
    'xTipo define se a hora é de inicio ou de fim
    If Not IsDate(Texto) Then
        funNuloDataHora = "Null"
    ElseIf Banco = "Access" Then
            funNuloDataHora = "#" & Format(CVDate(Texto), "MM/DD/YY")
            If Tipo = "I" Then
                funNuloDataHora = funNuloDataHora & " 00:00#"
            Else
                funNuloDataHora = funNuloDataHora & " 23:59#"
            End If
        ElseIf Banco = "Sql Server" Then
            funNuloDataHora = "'" & Format(CVDate(Texto), "MM/DD/YY")
            If Tipo = "I" Then
                funNuloDataHora = funNuloDataHora & " 00:00'"
            Else
                funNuloDataHora = funNuloDataHora & " 23:59'"
            End If
    End If
End Function

'Verifica se Datax é uma data válida
Function FunVerificaData(ByVal Datax As String) As Integer
    Dim Mes, Dia, Ano, DiaAux As Integer
    
    Datax = Trim$(Datax)
    Dia = Trim$(Left$(Datax, 2))
    Mes = Trim$(Mid$(Datax, 4, 2))
    Ano = Trim$(Mid$(Datax, 7, 2))
    
    If Len(Dia) <> 2 Or Len(Mes) <> 2 Or Len(Ano) <> 2 Then 'Se tamanho diferente de 8
       MsgBox "Formato Correto: DD/MM/AA", 16, "DATA INVÁLIDA"
       FunVerificaData = False
       Exit Function
    End If
    
    If Dia < "01" Or Dia > "31" Then
       MsgBox "Dia Inválido !", 16, "DATA INVÁLIDA"
       FunVerificaData = False
       Exit Function
    End If
    
    Select Case Mes
           Case "01", "03", "05", "07", "08", "10", "12"
                If Dia < "01" Or Dia > "31" Then
                   MsgBox "Dia deve ser de 01 a 31", 16, "DATA INVÁLIDA"
                   FunVerificaData = False
                   Exit Function
                End If
           Case "04", "06", "09", "11"
                If Dia < "01" Or Dia > "30" Then
                   MsgBox "Dia deve ser de 01 a 30", 16, "DATA INVÁLIDA"
                   FunVerificaData = False
                   Exit Function
                End If
           Case "02"
                DiaAux = 28
                'Verifica se o ano é bissexto
                If (Val(Ano) Mod 4) = 0 Then
                   DiaAux = 29
                End If
                If Dia < "01" Or Dia > Format(DiaAux, "00") Then
                   MsgBox "Dia deve ser de 01 a " + Format(DiaAux, "00"), 16, "DATA INVÁLIDA"
                   FunVerificaData = False
                   Exit Function
                End If
           Case Else
                MsgBox "Mês deve ser de 01 a 12", 16, "DATA INVÁLIDA"
                FunVerificaData = False
                Exit Function
    End Select
    
    If Ano < "00" Or Ano > "99" Then
       MsgBox "Ano Inválido !", 16, "DATA INVÁLIDA"
       FunVerificaData = False
       Exit Function
    End If
    
    FunVerificaData = True

End Function


'Torna o preenchimento do combo obrigatório
Function FunObrigatorioCBO(combo As DataCombo, Texto As String) As Boolean
    If combo.Text = "" Then
        MsgBox Texto, vbCritical, "CAMPO OBRIGATÓRIO"
        FunObrigatorioCBO = True
        If combo.Enabled = True Then combo.SetFocus
    End If
End Function




Function FunNuloData(Texto As Variant, Banco As String) As String
    If Not IsDate(Texto) Then
        FunNuloData = "Null"
    ElseIf Banco = "Access" Then
        FunNuloData = "#" & Format(CVDate(Texto), "MM/DD/YY") & "#"
    ElseIf Banco = "Sql Server" Then
        FunNuloData = "'" & Format(CVDate(Texto), "MM/DD/YY") & "'"
    Else
        FunNuloData = "'" & Format(CVDate(Texto), "MM/DD/YY") & "'"
    End If
End Function



Function FunNuloVal(Texto As Variant) As String
    If IsNull(Texto) Or IsEmpty(Texto) Or Texto = "" Then
        FunNuloVal = 0
    Else
        FunNuloVal = Texto
    End If
End Function

Function FunNuloBancoVal(Texto As Variant) As String
    If IsNull(Texto) Or Texto = Empty Then
        FunNuloBancoVal = "Null"
    Else
        FunNuloBancoVal = Trim(Str(Texto))
    End If
End Function

Function FunNuloBanco(Texto As Variant) As String
    If IsNull(Texto) Or Texto = Empty Then
        FunNuloBanco = "Null"
    Else
        FunNuloBanco = Trim(Str(Texto))
    End If
End Function







