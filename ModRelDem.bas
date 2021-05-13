Attribute VB_Name = "ModRelDem"
Option Explicit

Type StructRelDem
  TipoPlano As String     'PC -> Plano de Contas / PA -> Plano Alternativo
  TipoRel As String       'A -> Analitico / S -> Sintético / Q -> Quadro
  Agrupamento As String   'PC -> Plano de Contas / CR -> Centro de Resultado
  ConsultaBase As String  'Nome da consulta da base (Caixa ou Competência)
  TemIndexador As Boolean 'Indica se possui indexação monetária
  CodMoeda As String      'Código da moeda
  TipoIndexador As String 'D -> Diário / M -> Mensal
  Selecao As String       'Filtros para a consulta
  SubSelecao As String    'Filtro para subconsultas principal do quadro
  SubAcum As String       'Filtro para subconsulta acumulada do quadro
End Type

Function funSQLRelDemCustos(Reldem As StructRelDem) As String
  Dim XLT_Select As String, XLT_From As String, XLT_WHERE As String, XLT_Group As String
  
  'Inicializa as variáveis
  XLT_Select = ""    'Guarda os campos do SELECT
  XLT_From = ""
  XLT_Group = ""     'Guarda os campos do GROUP BY
  XLT_WHERE = ""
  
  'Select
  XLT_Select = funSelectDemonstrativo(Reldem) & " "
  'FROM da consulta
  XLT_From = funFromDemonstrativo(Reldem) & " "
  'WHERE da consulta
  XLT_WHERE = funWhereDemonstrativo(Reldem) & " "
  'GROUP BY
  XLT_Group = funGroupDemonstrativo(Reldem) & " "

  funSQLRelDemCustos = XLT_Select & XLT_From & XLT_WHERE & XLT_Group
End Function

Function funSQLRelQuadroCustos(Reldem As StructRelDem) As String
  Dim XLT_Select As String, XLT_From As String, XLT_WHERE As String, XLT_Group As String
  
  'Inicializa as variáveis
  XLT_Select = ""    'Guarda os campos do SELECT
  XLT_From = ""
  XLT_Group = ""     'Guarda os campos do GROUP BY
  XLT_WHERE = ""
  
  'Select
  XLT_Select = funSelectQuadro(Reldem) & " "
  'FROM da consulta
  XLT_From = funFromQuadro(Reldem) & " "
  'WHERE da consulta
  XLT_WHERE = funWhereQuadro(Reldem) & " "
  'GROUP BY
'  XLT_Group = funGroupQuadro(Reldem) & " "

  funSQLRelQuadroCustos = XLT_Select & XLT_From & XLT_WHERE & XLT_Group & _
    " ORDER BY CentroResultados.cere_cd_estruturado"
'  Dim sql As String, Campos_Select As String, _
'    Campos_Comuns As String, Campos_Group As String
'
'  'Inicializa as variáveis
'  sql = ""              'Guarda a string de SQL que será retornada
'  Campos_Select = ""    'Guarda os campos exclusivos do SELECT
'  Campos_Group = ""     'Guarda os campos exclusivos do GROUP BY
'  Campos_Comuns = ""    'Campos comuns ao SELECT e GROUP BY
'
'  'SELECT Inicial----------------------------------------------
'  'Credito
'  Campos_Select = Campos_Select & funSubConQuadro(RelDem, "CREDITO")
'  'Debito
'  Campos_Select = Campos_Select & funSubConQuadro(RelDem, "DEBITO")
'  'Caso tenha indexador, faz uma subconsulta na tabela de moedas.
'  Campos_Select = Campos_Select & funIndexador(RelDem) & ", "
'  '------------------------------------------------------------
'  'Campo que está em todos os relatórios
'  Campos_Comuns = Campos_Comuns & _
'      RelDem.ConsultaBase & ".DATA, " & _
'      RelDem.ConsultaBase & ".PCR, " & _
'      RelDem.ConsultaBase & ".cere_cd_estruturado, " & _
'      RelDem.ConsultaBase & ".cere_tx_descricao, "
'  'Campo para o quadro por CR
'  If RelDem.Agrupamento = "CR" Then
'    Campos_Comuns = Campos_Comuns & _
'      "CentroResultados.cere_cd_UltNivel, " & _
'      "CentroResultados.cere_tx_tipo"
'  End If
'  'Separando os campos do SELECT e GROUP BY
'  Campos_Group = Campos_Comuns
'  Campos_Select = Campos_Select & Campos_Comuns
'  'Campos que variam entre PC e PA, com exceção para os rel. de quadro por CR
'  If RelDem.Agrupamento <> "CR" Then
'    Campos_Select = Campos_Select & funCamposPC(RelDem) & " "
'    Campos_Group = Campos_Group & funGroupByPC(RelDem) & " "
'  End If
'  '------------------------------------------------------------
'
'  'FROM da consulta
'  sql = "SELECT " & Campos_Select & funFROM(RelDem) & " "
'  'GROUP BY
'  sql = sql & " GROUP BY " & Campos_Group
'
'  funSQLRelQuadroCustos = sql

End Function

Function funSQLRelResumoCustos(Reldem As StructRelDem) As String
  Dim XLT_Select As String, XLT_From As String, XLT_WHERE As String
  Dim XLT_Group As String, XLT_Order As String
  
  'Inicializa as variáveis
  XLT_Select = ""    'Guarda os campos do SELECT
  XLT_From = ""
  XLT_Group = ""     'Guarda os campos do GROUP BY
  XLT_WHERE = ""
  
  'Select
  XLT_Select = "SELECT "
  XLT_Select = XLT_Select & "sum(credito) AS CREDITO, "
  XLT_Select = XLT_Select & "sum(debito) AS DEBITO, "
  If Reldem.Agrupamento = "PC" Then
    If Reldem.TipoPlano = "PC" Then
      XLT_Select = XLT_Select & "plco_cd_estruturado  AS CODESTRUT, " 'Codigo estruturado para agrupamento e relacionamento com subrel.
      XLT_Select = XLT_Select & "plco_tx_desccontabil AS DESCRICAO "
    Else
      XLT_Select = XLT_Select & "plco_cd_estruturado AS CODESTRUT, " 'Codigo estruturado para agrupamento e relacionamento com subrel.
      XLT_Select = XLT_Select & "plco_tx_descricao AS DESCRICAO "
    End If
  Else
    XLT_Select = XLT_Select & "cere_cd_estruturado AS CODESTRUT, "
    XLT_Select = XLT_Select & "cere_tx_descricao AS DESCRICAO "
  End If
  
  'FROM da consulta
  XLT_From = "FROM " & Reldem.ConsultaBase & " "
  
  'WHERE da consulta
  XLT_WHERE = "WHERE " & Reldem.Selecao & " "
  
  'GROUP BY
  XLT_Group = "GROUP BY "
  XLT_Group = XLT_Group & "cere_cd_estruturado, "
  XLT_Group = XLT_Group & "cere_tx_descricao "
  If Reldem.Agrupamento = "PC" Then
    XLT_Group = "GROUP BY "
    If Reldem.TipoPlano = "PC" Then
      XLT_Group = XLT_Group & "plco_cd_estruturado, " 'Codigo estruturado para agrupamento e relacionamento com subrel.
      XLT_Group = XLT_Group & "plco_tx_desccontabil "
    Else
      XLT_Group = XLT_Group & "plco_cd_estruturado, " 'Codigo estruturado para agrupamento e relacionamento com subrel.
      XLT_Group = XLT_Group & "plco_tx_descricao "
    End If
  End If
  
  'ORDER BY
  XLT_Order = "ORDER BY "
  XLT_Order = XLT_Order & "cere_cd_estruturado"
  If Reldem.Agrupamento = "PC" Then
    XLT_Order = "ORDER BY "
    If Reldem.TipoPlano = "PC" Then
      XLT_Order = XLT_Order & "plco_cd_estruturado " 'Codigo estruturado para agrupamento e relacionamento com subrel.
    Else
      XLT_Order = XLT_Order & "plco_cd_estruturado " 'Codigo estruturado para agrupamento e relacionamento com subrel.
    End If
  End If

  funSQLRelResumoCustos = XLT_Select & XLT_From & XLT_WHERE & XLT_Group & XLT_Order

End Function


Function funIndexador(Reldem As StructRelDem) As String
  Dim Sql As String
  
  If Reldem.TemIndexador Then
    If Reldem.TipoIndexador = "D" Then
    'Indexador diário
      Sql = _
        " (SELECT cotacoesmoedas.cota_vl_valor " & _
        "FROM cotacoesmoedas " & _
        "WHERE cotacoesmoedas.moed_cd_codmoeda = " & Reldem.CodMoeda & _
        " AND cotacoesmoedas.cota_dt_datacotacao = " & Reldem.ConsultaBase & ".DATA) AS COTACAO "
    Else
    'Indexador Mensal
      Sql = _
        " (SELECT cotacoesmoedas.cota_vl_valor " & _
        "FROM cotacoesmoedas " & _
        "WHERE cotacoesmoedas.moed_cd_codmoeda = " & Reldem.CodMoeda & _
        " AND CONVERT(char(8), cotacoesmoedas.cota_dt_datacotacao, 3) = ('01/' + right(CONVERT(char(8), " & Reldem.ConsultaBase & ".DATA, 3),5))) AS COTACAO "
    End If
  Else
    Sql = " 1 AS COTACAO "
  End If
  
  funIndexador = Sql
End Function

'Function funFROM(RelDem As StructRelDem) As String
'  Dim Sql As String
'
'  'FROM da consulta varia de acordo com PC ou PA e o tipo do relatório (A/S/Q)
'  If RelDem.TipoRel <> "Q" Or RelDem.Agrupamento <> "CR" Then
'    If RelDem.TipoPlano = "PC" Then
'      'From para rel. de PC
'      Sql = _
'        " FROM PlanoContas, " & RelDem.ConsultaBase & " " & _
'        "WHERE LEFT(" & RelDem.ConsultaBase & ".plco_cd_estruturado, PlanoContas.plco_nr_TamNivel) = " & _
'        "LEFT(PlanoContas.plco_cd_estruturado, PlanoContas.plco_nr_TamNivel) " & _
'        "AND " & RelDem.Selecao & " "
'    Else
'      'From para rel. de PA
'      Sql = _
'        " FROM PlanosDiversos, ItensPDiversos, " & RelDem.ConsultaBase & " " & _
'        "WHERE LEFT(" & RelDem.ConsultaBase & ".itpd_cd_estruturado, ItensPDiversos.itpd_nr_TamNivel) = " & _
'        "LEFT(ItensPDiversos.itpd_cd_estruturado, ItensPDiversos.itpd_nr_TamNivel) " & _
'        "AND PlanosDiversos.pldi_cd_Codigo = ItensPDiversos.pldi_cd_Codigo " & _
'        "AND " & RelDem.Selecao & " "
'    End If
'  Else
'    'From para rel. de quadro por CR
'    Sql = _
'      " FROM CentroResultados, " & RelDem.ConsultaBase & " " & _
'      "WHERE LEFT(" & RelDem.ConsultaBase & ".cere_cd_Estruturado, CentroResultados.cere_nr_TamNivel) = " & _
'      "LEFT(CentroResultados.cere_cd_Estruturado, CentroResultados.cere_nr_TamNivel) " & _
'      "AND " & RelDem.Selecao & " "
'  End If
'  funFROM = Sql
'
'End Function
'
'Function funCamposPC(RelDem As StructRelDem) As String
'  Dim sql As String
'
'  If RelDem.TipoPlano = "PC" Then
'    'Campos do Plano de Contas
'    sql = _
'      " PlanoContas.plco_cd_estruturado, " & _
'      "PlanoContas.plco_cd_codreduzido, " & _
'      "PlanoContas.plco_tx_desccontabil, " & _
'      "PlanoContas.plco_tx_Tipo, " & _
'      "PlanoContas.plco_cd_ultnivel, " & _
'      "PlanoContas.plco_nr_TamNivel, " & _
'      "PlanoContas.plco_cd_EstrutSM "
'  Else
'    'Campos do Plano Alternativo
'    sql = _
'      " ItensPDiversos.itpd_cd_estruturado as plco_cd_estruturado, " & _
'      "'' as plco_cd_codreduzido, " & _
'      "ItensPDiversos.itpd_tx_descricao as plco_tx_desccontabil, " & _
'      "ItensPDiversos.itpd_tx_Tipo as plco_tx_tipo, " & _
'      "ItensPDiversos.itpd_cd_ultnivel as plco_cd_ultnivel, " & _
'      "ItensPDiversos.itpd_nr_tamnivel as plco_nr_TamNivel, " & _
'      "ItensPDiversos.itpd_cd_estrutSM as plco_cd_EstrutSM "
'  End If
'  funCamposPC = sql
'End Function
'
'Function funGroupByPC(RelDem As StructRelDem) As String
'  Dim sql As String
'
'  If RelDem.TipoPlano = "PC" Then
'    'Campos do Plano de Contas
'    sql = _
'      " PlanoContas.plco_cd_estruturado, " & _
'      "PlanoContas.plco_cd_codreduzido, " & _
'      "PlanoContas.plco_tx_desccontabil, " & _
'      "PlanoContas.plco_tx_Tipo, " & _
'      "PlanoContas.plco_cd_ultnivel, " & _
'      "PlanoContas.plco_nr_TamNivel, " & _
'      "PlanoContas.plco_cd_EstrutSM "
'  Else
'    'Campos do Plano Alternativo
'    sql = _
'      " ItensPDiversos.itpd_cd_estruturado, " & _
'      "ItensPDiversos.itpd_tx_descricao, " & _
'      "ItensPDiversos.itpd_tx_Tipo, " & _
'      "ItensPDiversos.itpd_cd_ultnivel, " & _
'      "ItensPDiversos.itpd_nr_tamnivel, " & _
'      "ItensPDiversos.itpd_cd_estrutSM "
'  End If
'  funGroupByPC = sql
'End Function
'
'Function funSubConQuadro(RelDem As StructRelDem, Campo As String) As String
'  Dim Sql As String
'  If RelDem.TipoPlano = "PC" Then
'    If RelDem.Agrupamento = "PC" Then
'      'Subconsulta do Credito / Debito do PC e agrupado por PC
'      Sql = _
'        "(SELECT SUM(subconsulta." & Campo & ")" & _
'        "  FROM " & RelDem.ConsultaBase & " as subconsulta" & _
'        "  WHERE " & _
'        "    subconsulta.plco_cd_EstrutSM LIKE (" & RelDem.ConsultaBase & ".plco_cd_EstrutSM + '%')" & _
'        "    AND subconsulta.PCR = " & RelDem.ConsultaBase & ".PCR AND " & RelDem.SubSelecao & _
'        ") AS " & Campo & ", "
'    Else
'      'Subconsulta do Credito / Debito do PC e agrupado por CR
'      Sql = _
'        "(SELECT SUM(subconsulta." & Campo & ")" & _
'        "  FROM " & RelDem.ConsultaBase & " as subconsulta" & _
'        "  WHERE subconsulta.PCR = " & RelDem.ConsultaBase & ".PCR AND " & RelDem.SubSelecao & _
'        ") AS " & Campo & ", "
'    End If
'  Else
'    If RelDem.Agrupamento = "PC" Then
'      'Subconsulta do Credito / Debito do PA e agrupado por PA
'      Sql = _
'        "(SELECT SUM(subconsulta." & Campo & ")" & _
'        "  FROM " & RelDem.ConsultaBase & " as subconsulta" & _
'        "  WHERE " & _
'        "    subconsulta.itpd_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')" & _
'        "    AND subconsulta.PCR = " & RelDem.ConsultaBase & ".PCR AND " & RelDem.SubSelecao & _
'        ") AS " & Campo & ", "
'    Else
'      'Subconsulta do Credito / Debito do PA e agrupado por CR
'      Sql = _
'        "(SELECT SUM(subconsulta." & Campo & ")" & _
'        "  FROM " & RelDem.ConsultaBase & " as subconsulta" & _
'        "  WHERE subconsulta.PCR = " & RelDem.ConsultaBase & ".PCR AND " & RelDem.SubSelecao & _
'        ") AS " & Campo & ", "
'    End If
'  End If
'  funSubConQuadro = Sql
'End Function

Function funSelectDemonstrativo(Reldem As StructRelDem) As String
  Dim Campos_Select As String
  
  'SELECT ------------------------------------------------------------------------------
  Campos_Select = "SELECT "
  Campos_Select = Campos_Select & _
    " SUM(" & Reldem.ConsultaBase & ".CREDITO) AS CREDITO, " & _
    " SUM(" & Reldem.ConsultaBase & ".DEBITO) AS DEBITO, "              'Debito / Credito
  Campos_Select = Campos_Select & funIndexador(Reldem) & ", "           'Indexador
  Campos_Select = Campos_Select & Reldem.ConsultaBase & ".DATA, "       'DATA, necessário para calcular as cotações
  If Reldem.TipoPlano = "PC" Then
    Campos_Select = Campos_Select & "PlanoContas.plco_cd_estruturado, " 'Codigo estruturado para agrupamento e relacionamento com subrel.
  Else
    Campos_Select = Campos_Select & _
      "ItensPDiversos.itpd_cd_estruturado AS plco_cd_estruturado, "     'Codigo estruturado para agrupamento e relacionamento com subrel.
  End If
  If Reldem.Agrupamento = "CR" Then
    Campos_Select = Campos_Select & "CentroResultados.cere_cd_estruturado, "  'Codigo estrut. para agrupamento e relacionamento com subrel
    Campos_Select = Campos_Select & "CentroResultados.cere_tx_descricao, "    'Descricao do CR
  End If
  If Reldem.TipoRel = "S" Then  'Campos específicos da parte sintética
    If Reldem.TipoPlano = "PC" Then
      Campos_Select = Campos_Select & "PlanoContas.plco_cd_codreduzido, "
      Campos_Select = Campos_Select & "PlanoContas.plco_tx_desccontabil, "
      Campos_Select = Campos_Select & "PlanoContas.plco_tx_Tipo, "
      Campos_Select = Campos_Select & "PlanoContas.plco_cd_ultnivel "
    Else
      Campos_Select = Campos_Select & "'' as plco_cd_codreduzido, "
      Campos_Select = Campos_Select & "ItensPDiversos.itpd_tx_descricao as plco_tx_desccontabil, "
      Campos_Select = Campos_Select & "ItensPDiversos.itpd_tx_Tipo as plco_tx_Tipo, "
      Campos_Select = Campos_Select & "ItensPDiversos.itpd_cd_ultnivel as plco_cd_ultnivel "
    End If
  Else  'Campos específicos da parte analítica
    Campos_Select = Campos_Select & Reldem.ConsultaBase & ".DTEMISSAO, "
    Campos_Select = Campos_Select & Reldem.ConsultaBase & ".DESCRICAO, "
    Campos_Select = Campos_Select & Reldem.ConsultaBase & ".NUMDOC, "
    Campos_Select = Campos_Select & Reldem.ConsultaBase & ".STATUS "
  End If
  '----------------------------------------------------------------------------------------
  
  funSelectDemonstrativo = Campos_Select
End Function

Function funGroupDemonstrativo(Reldem As StructRelDem) As String
  Dim Group As String
  
  Group = "GROUP BY "
  'SELECT ------------------------------------------------------------------------------
  Group = Group & Reldem.ConsultaBase & ".DATA, "       'DATA, necessário para calcular as cotações
  If Reldem.TipoPlano = "PC" Then
    Group = Group & "PlanoContas.plco_cd_estruturado, " 'Codigo estruturado para agrupamento e relacionamento com subrel.
  Else
    Group = Group & "ItensPDiversos.itpd_cd_estruturado, "     'Codigo estruturado para agrupamento e relacionamento com subrel.
  End If
  If Reldem.Agrupamento = "CR" Then
    Group = Group & "CentroResultados.cere_cd_estruturado, "  'Codigo estrut. para agrupamento e relacionamento com subrel
    Group = Group & "CentroResultados.cere_tx_descricao, "    'Descricao do CR
  End If
  If Reldem.TipoRel = "S" Then  'Campos específicos da parte sintética
    If Reldem.TipoPlano = "PC" Then
      Group = Group & "PlanoContas.plco_cd_codreduzido, "
      Group = Group & "PlanoContas.plco_tx_desccontabil, "
      Group = Group & "PlanoContas.plco_tx_Tipo, "
      Group = Group & "PlanoContas.plco_cd_ultnivel "
    Else
'      Group = Group & "ItensPDiversos.itpd_cd_codreduzido, "
      Group = Group & "ItensPDiversos.itpd_tx_descricao, "
      Group = Group & "ItensPDiversos.itpd_tx_Tipo, "
      Group = Group & "ItensPDiversos.itpd_cd_ultnivel "
    End If
  Else  'Campos específicos da parte analítica
    Group = Group & Reldem.ConsultaBase & ".DTEMISSAO, "
    Group = Group & Reldem.ConsultaBase & ".DESCRICAO, "
    Group = Group & Reldem.ConsultaBase & ".NUMDOC, "
    Group = Group & Reldem.ConsultaBase & ".STATUS "
  End If
  '----------------------------------------------------------------------------------------
  
  funGroupDemonstrativo = Group
End Function

Function funWhereDemonstrativo(Reldem As StructRelDem) As String
  Dim Sql As String
  
  Sql = "WHERE "
  If Reldem.TipoRel = "S" Then
    If Reldem.TipoPlano = "PC" Then
      Sql = Sql & Reldem.ConsultaBase & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') "
'Colocado para não duplicar dados em multiempresa
      Sql = Sql & " AND " & Reldem.ConsultaBase & ".empr_cd_empresa = PlanoContas.empr_cd_empresa "
    Else
      Sql = Sql & Reldem.ConsultaBase & ".plco_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') "
    End If
    If Reldem.Agrupamento = "CR" Then
      Sql = Sql & "AND " & Reldem.ConsultaBase & ".PCR = CentroResultados.cere_cd_pcr "
    End If
  Else
    If Reldem.TipoPlano = "PC" Then
      Sql = Sql & Reldem.ConsultaBase & ".PCONTA = PlanoContas.plco_cd_conta "
'Colocado para não duplicar dados em multiempresa
      Sql = Sql & " AND " & Reldem.ConsultaBase & ".empr_cd_empresa = PlanoContas.empr_cd_empresa "
    Else
      Sql = Sql & Reldem.ConsultaBase & ".plco_cd_Estruturado = ItensPDiversos.itpd_cd_estruturado "
    End If
    If Reldem.Agrupamento = "CR" Then
      Sql = Sql & "AND " & Reldem.ConsultaBase & ".PCR = CentroResultados.cere_cd_pcr "
    End If
  End If
  Sql = Sql & " AND " & Reldem.Selecao & " "
  
  funWhereDemonstrativo = Sql
End Function

Function funFromDemonstrativo(Reldem As StructRelDem) As String
  Dim Sql As String
  
  Sql = "FROM "
  If Reldem.TipoPlano = "PC" Then
    If Reldem.Agrupamento = "PC" Then
      Sql = Sql & "PlanoContas, " & Reldem.ConsultaBase & " "
    Else
      Sql = Sql & "PlanoContas, CentroResultados, " & Reldem.ConsultaBase & " "
    End If
  Else
    If Reldem.Agrupamento = "PC" Then
      Sql = Sql & "ItensPDiversos, " & Reldem.ConsultaBase & " "
    Else
      Sql = Sql & "ItensPDiversos, CentroResultados, " & Reldem.ConsultaBase & " "
    End If
  End If
  funFromDemonstrativo = Sql
End Function

Function funSelectQuadro(Reldem As StructRelDem) As String
  Dim Sql As String
  
  Sql = "SELECT "
  Sql = Sql & funSubQuadro(Reldem, "CREDITO", True)
  Sql = Sql & ") AS CREDITO_ANT,"
  Sql = Sql & funSubQuadro(Reldem, "DEBITO", True)
  Sql = Sql & ") AS DEBITO_ANT,"
  Sql = Sql & funSubQuadro(Reldem, "CREDITO", False)
  Sql = Sql & ") AS CREDITO,"
  Sql = Sql & funSubQuadro(Reldem, "DEBITO", False)
  Sql = Sql & ") AS DEBITO,"
  Sql = Sql & "CentroResultados.cere_cd_estruturado, "
  Sql = Sql & "CentroResultados.cere_tx_descricao, "
  Sql = Sql & "CentroResultados.cere_tx_tipo, "
  Sql = Sql & "CentroResultados.cere_cd_ultnivel "
  If Reldem.Agrupamento = "PC" Then
    Sql = Sql & ", "
    If Reldem.TipoPlano = "PC" Then
      Sql = Sql & "PlanoContas.plco_cd_estruturado, " 'Codigo estruturado para agrupamento e relacionamento com subrel.
      Sql = Sql & "PlanoContas.plco_tx_desccontabil, "
      Sql = Sql & "PlanoContas.plco_tx_tipo, "
      Sql = Sql & "PlanoContas.plco_cd_ultnivel "
    Else
      Sql = Sql & "ItensPDiversos.itpd_cd_estruturado AS plco_cd_estruturado, " 'Codigo estruturado para agrupamento e relacionamento com subrel.
      Sql = Sql & "ItensPDiversos.itpd_tx_descricao AS plco_tx_desccontabil, "
      Sql = Sql & "ItensPDiversos.itpd_tx_tipo AS plco_tx_tipo, "
      Sql = Sql & "ItensPDiversos.itpd_cd_ultnivel AS plco_cd_ultnivel "
    End If
  End If
  
  funSelectQuadro = Sql
End Function

Function funGroupQuadro(Reldem As StructRelDem) As String
  Dim Sql As String
  
  Sql = "GROUP BY "
  Sql = Sql & Reldem.ConsultaBase & ".DATA, "       'DATA, necessário para calcular as cotações
  Sql = Sql & "CentroResultados.cere_cd_estruturado, "
  Sql = Sql & "CentroResultados.cere_tx_descricao, "
  Sql = Sql & "CentroResultados.cere_tx_tipo, "
  Sql = Sql & "CentroResultados.cere_cd_ultnivel, "
  If Reldem.Agrupamento = "PC" Then
    If Reldem.TipoPlano = "PC" Then
      Sql = Sql & "PlanoContas.plco_cd_estruturado, " 'Codigo estruturado para agrupamento e relacionamento com subrel.
      Sql = Sql & "PlanoContas.plco_tx_desccontabil, "
      Sql = Sql & "PlanoContas.plco_tx_tipo, "
      Sql = Sql & "PlanoContas.plco_cd_ultnivel "
    Else
      Sql = Sql & "ItensPDiversos.itpd_cd_estruturado, " 'Codigo estruturado para agrupamento e relacionamento com subrel.
      Sql = Sql & "ItensPDiversos.itpd_tx_descricao, "
      Sql = Sql & "ItensPDiversos.itpd_tx_tipo, "
      Sql = Sql & "ItensPDiversos.itpd_cd_ultnivel "
    End If
  End If
  
  funGroupQuadro = Sql
End Function

Function funFromQuadro(Reldem As StructRelDem) As String
  Dim Sql As String
  
  Sql = "FROM "
  If Reldem.Agrupamento = "CR" Then
    Sql = Sql & "CentroResultados "
  Else
    If Reldem.TipoPlano = "PC" Then
      Sql = Sql & "CentroResultados, PlanoContas "
    Else
      Sql = Sql & "CentroResultados, ItensPDiversos "
    End If
  End If
  
  funFromQuadro = Sql
End Function

Function funWhereQuadro(Reldem As StructRelDem) As String
  Dim Sql As String
  
  Sql = "WHERE "
'  If Reldem.Agrupamento = "CR" Then
'    sql = sql & Reldem.ConsultaBase & ".cere_cd_EstrutSM LIKE (CentroResultados.cere_cd_EstrutSM + '%') "
'  Else
'    If Reldem.TipoPlano = "PC" Then
'      sql = sql & Reldem.ConsultaBase & ".plco_cd_estrutSM LIKE (PlanoContas.plco_cd_estrutSM + '%') "
'    Else
'      sql = sql & Reldem.ConsultaBase & ".plco_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') "
'    End If
'    sql = sql & "AND " & Reldem.ConsultaBase & ".PCR = CentroResultados.cere_cd_pcr "
'  End If
  Sql = Sql & Reldem.Selecao & " "
  
  funWhereQuadro = Sql
End Function

Function funSubQuadro(Reldem As StructRelDem, Campo As String, FiltroAcum As Boolean) As String
  Dim Sql As String
  
  Sql = _
    "(SELECT Sum(" & Campo & ") " & _
    "FROM " & Reldem.ConsultaBase & " as sub " & _
    "WHERE "
  If Reldem.Agrupamento = "CR" Then
    Sql = Sql & "sub.cere_cd_EstrutSM LIKE (CentroResultados.cere_cd_EstrutSM + '%') "
    'Sql = Sql & "(sub.cere_cd_EstrutSM >= (CentroResultados.cere_cd_EstrutSM) AND "
    'Sql = Sql & "sub.cere_cd_EstrutSM < convert(varchar,(CentroResultados.cere_cd_EstrutSM+1))) "
  Else
    If Reldem.TipoPlano = "PC" Then
      Sql = Sql & "sub.plco_cd_estrutSM LIKE (PlanoContas.plco_cd_estrutSM + '%') "
      'Sql = Sql & "(sub.plco_cd_EstrutSM >= (PlanoContas.plco_cd_estrutSM) AND "
      'Sql = Sql & "sub.plco_cd_EstrutSM < convert(varchar,(PlanoContas.plco_cd_estrutSM+1))) "
    Else
      Sql = Sql & "sub.plco_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') "
      'Sql = Sql & "(sub.plco_cd_EstrutSM >= (ItensPDiversos.itpd_cd_estrutSM) AND "
      'Sql = Sql & "sub.plco_cd_EstrutSM < convert(varchar,(ItensPDiversos.itpd_cd_estrutSM+1))) "
    End If
    Sql = Sql & "AND sub.PCR = CentroResultados.cere_cd_pcr "
  End If
  If FiltroAcum Then
    Sql = Sql & " AND " & Reldem.SubAcum
  Else
    Sql = Sql & " AND " & Reldem.SubSelecao
  End If
  
  funSubQuadro = Sql
End Function
