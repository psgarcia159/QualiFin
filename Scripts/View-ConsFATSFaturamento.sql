-- USE [<nome_do_banco>]
-- GO

/****** Objeto:  View [dbo].[ConsFATSFaturamento]    Data do Script: 16/06/2026 16:31:03 ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO


CREATE OR ALTER VIEW [dbo].[ConsFATSFaturamento]        
 AS                    
 SELECT DISTINCT                         
         
   FornClientes.focl_tx_RazaoSocial,          
   FornClientes.focl_tx_CgcCpf,                 
   NotasFiscais.nofi_nr_documento,                     
   NotasFiscais.nofi_tx_historico,                     
   NotasFiscais.nofi_tx_status,                     
   NotasFiscais.nofi_vl_valor,                     
   NotasFiscais.focl_cd_FornCli,                     
   NotasFiscais.nofi_nr_fatura,                     
   TipoDocumentos.tido_tx_Sigla,                     
   NotasFiscais.nofi_dt_entrada,                     
   month(NotasFiscais.nofi_dt_entrada) AS Mes,                     
   ('01' + '/' + convert(varchar, month(NotasFiscais.nofi_dt_entrada)) + '/' + convert(varchar, year(NotasFiscais.nofi_dt_entrada)))AS MesAno,                     
   convert(varchar, year(NotasFiscais.nofi_dt_entrada)) as Ano,                    
   (SELECT SUM(deen_vl_valor) FROM DescontosNF WHERE NotasFiscais.nofi_nr_fatura = DescontosNF.deen_nr_fatura) AS deen_vl_valor,                     
   FornClientes.focl_tx_Classe,                     
   Empresas.empr_cd_Empresa,                     
   FornClientes.focl_tx_Estado,                     
   Distribuicao.iden_cd_Projeto,                    
   Duplicatas.dupl_dt_pagrec,        
   Duplicatas.dupl_dt_vencimento,                  
   NotasFiscais.nofi_cd_notafiscal,        
   NotasFiscais.nofi_dt_emissao,             
   ISNULL(Identificadores.iden_vl_valor,0) PercISSDevido,              
   Identificadores.iden_tx_descricao,              
   CASE                    
    WHEN iden_vl_valor > 0 THEN                  
  (iden_vl_valor/100) * NotasFiscais.nofi_vl_valor                 
    ELSE                
  0                 
   END ValorISSDevido,                  
   CASE                   
    WHEN DescontoISS.valor > 0 THEN                  
  CONVERT(DECIMAL(18,2),(DescontoISS.valor/NotasFiscais.nofi_vl_valor)* 100)                 
    ELSE                
  0                 
   END PercISSRetido,                  
   ISNULL(DescontoISS.valor,0) ValorISSRetido,                  
   CASE                   
    WHEN DescontoINSS.valor > 0 THEN                  
  CONVERT(DECIMAL(18,2),(DescontoINSS.valor/NotasFiscais.nofi_vl_valor)* 100)                 
    ELSE                
  0                 
   END PercINSSRetido,                  
   ISNULL(DescontoINSS.valor,0) ValorINSSRetido,                  
   CentroResultados.cere_cd_Pcr,                  
   CentroResultados.cere_cd_Estruturado,                  
   CentroResultados.cere_tx_Descricao,            
   Filiais.fili_cd_filial,            
   Filiais.fili_tx_descricao,            
   ContratosFATS.cofa_cd_Codigo,            
   ContratosFATS.cofa_tx_Contrato,            
   ContratosFATS.cofa_tx_Descricao,
   ContratosFATS.cofa_tx_tipoContrato,          
   LeiComplementar.leco_tx_item LeiISS,   
   ISNULL(ContratosFATS.cofa_vl_ISS, 0) PercentualISS,      
   ISNULL(ContratosFATS.cofa_vl_INSS, 0) PercentualINSS,      
   ISNULL(ContratosFATS.cofa_vl_PIS, 0) PercentualPIS,      
   ISNULL(DescontoPIS.valor, 0) ValorPIS,      
   ISNULL(ContratosFATS.cofa_vl_COFINS, 0) PercentualCOFINS,      
   ISNULL(DescontoCOFINS.valor, 0) ValorCOFINS,    
   ISNULL(ContratosFATS.cofa_vl_CSLL, 0) PercentualCSLL,        
   ISNULL(DescontoCSLL.valor, 0) ValorCSLL,    
   ISNULL(ContratosFATS.cofa_vl_IRPJ, 0) PercentualIRPJ,        
   ISNULL(DescontoIRRF.valor, 0) ValorIRRF,      
   cofa_dt_baseReajuste,      
   dupl_tx_status StatusDuplicata,      
   dupl_vl_valor ValorDuplicata          
                 
  FROM NotasFiscais                     
  INNER JOIN Empresas ON NotasFiscais.empr_cd_empresa = Empresas.empr_cd_Empresa                     
  INNER JOIN Duplicatas ON Duplicatas.dupl_nr_fatura = NotasFiscais.nofi_nr_fatura                     
  INNER JOIN TipoDocumentos ON NotasFiscais.tido_cd_TipoDoc = TipoDocumentos.tido_cd_TipoDoc                     
  LEFT OUTER JOIN FornClientes ON NotasFiscais.focl_cd_FornCli = FornClientes.focl_cd_FornCli                    
  INNER JOIN Distribuicao ON Distribuicao.nofi_cd_notafiscal = NotasFiscais.nofi_cd_notafiscal                  
  LEFT JOIN CentroResultados ON CentroResultados.cere_cd_Pcr = Distribuicao.cere_cd_Pcr                  
  LEFT JOIN Identificadores ON Identificadores.iden_cd_Projeto = Distribuicao.iden_cd_Projeto            
  LEFT JOIN Filiais ON Filiais.fili_cd_filial = CentroResultados.fili_cd_filial            
  LEFT JOIN ContratosFATS ON ContratosFATS.cofa_cd_Codigo = NotasFiscais.cofa_cd_codigo        
  LEFT JOIN LeiComplementar ON LeiComplementar.leco_cd_codigo = ContratosFATS.leco_cd_codigo        
  LEFT JOIN                   
  (            
   SELECT                  
    DescontosNF.deen_nr_fatura,                   
    SUM(deen_vl_valor) valor                  
   FROM DescontosNF                  
   INNER JOIN DescontosImpostos ON DescontosImpostos.desc_cd_desconto = DescontosNF.desc_cd_desconto                  
   WHERE DescontosImpostos.desc_tx_tipo = 'ISS'                  
   GROUP BY DescontosNF.deen_nr_fatura                  
  )DescontoISS ON DescontoISS.deen_nr_fatura = NotasFiscais.nofi_nr_fatura                    
  LEFT JOIN                   
  (            
 SELECT                  
  DescontosNF.deen_nr_fatura,                   
  SUM(deen_vl_valor) valor                  
 FROM DescontosNF                  
 INNER JOIN DescontosImpostos ON DescontosImpostos.desc_cd_desconto = DescontosNF.desc_cd_desconto                  
 WHERE (DescontosImpostos.desc_tx_tipo = 'INSS' OR DescontosImpostos.desc_tx_descricao LIKE '%INSS%')                  
 GROUP BY DescontosNF.deen_nr_fatura                  
 )DescontoINSS ON DescontoINSS.deen_nr_fatura = NotasFiscais.nofi_nr_fatura        
 LEFT JOIN                   
  (            
 SELECT                  
  DescontosNF.deen_nr_fatura,                   
  SUM(deen_vl_valor) valor                  
 FROM DescontosNF                  
 INNER JOIN DescontosImpostos ON DescontosImpostos.desc_cd_desconto = DescontosNF.desc_cd_desconto                  
 WHERE (DescontosImpostos.desc_tx_tipo = 'PIS' OR DescontosImpostos.desc_tx_descricao LIKE '%PIS%')                  
 GROUP BY DescontosNF.deen_nr_fatura                  
 )DescontoPIS ON DescontoPIS.deen_nr_fatura = NotasFiscais.nofi_nr_fatura       
 LEFT JOIN                   
  (            
 SELECT                  
  DescontosNF.deen_nr_fatura,                   
  SUM(deen_vl_valor) valor                  
 FROM DescontosNF                  
 INNER JOIN DescontosImpostos ON DescontosImpostos.desc_cd_desconto = DescontosNF.desc_cd_desconto                  
 WHERE (DescontosImpostos.desc_tx_tipo = 'COFI' OR DescontosImpostos.desc_tx_descricao LIKE '%COFINS%')                  
 GROUP BY DescontosNF.deen_nr_fatura                  
 )DescontoCOFINS ON DescontoCOFINS.deen_nr_fatura = NotasFiscais.nofi_nr_fatura       
 LEFT JOIN                   
  (            
 SELECT                  
  DescontosNF.deen_nr_fatura,                   
  SUM(deen_vl_valor) valor                  
 FROM DescontosNF                  
 INNER JOIN DescontosImpostos ON DescontosImpostos.desc_cd_desconto = DescontosNF.desc_cd_desconto                  
 WHERE (DescontosImpostos.desc_tx_tipo = 'CSLL' OR DescontosImpostos.desc_tx_descricao LIKE '%CONTRIBUIÇÃO SOCIAL%')                  
 GROUP BY DescontosNF.deen_nr_fatura                  
 )DescontoCSLL ON DescontoCSLL.deen_nr_fatura = NotasFiscais.nofi_nr_fatura       
  LEFT JOIN                   
  (            
 SELECT                  
  DescontosNF.deen_nr_fatura,                   
  SUM(deen_vl_valor) valor                  
 FROM DescontosNF                  
 INNER JOIN DescontosImpostos ON DescontosImpostos.desc_cd_desconto = DescontosNF.desc_cd_desconto                  
 WHERE (DescontosImpostos.desc_tx_tipo = 'IRRF' OR DescontosImpostos.desc_tx_descricao LIKE '%IRRF%')                  
 GROUP BY DescontosNF.deen_nr_fatura                  
 )DescontoIRRF ON DescontoIRRF.deen_nr_fatura = NotasFiscais.nofi_nr_fatura                     
 WHERE (NotasFiscais.nofi_tx_TipoMov = 'E') 

GO


