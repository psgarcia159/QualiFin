USE [admfin_qualidados]
GO

/****** Object:  View [dbo].[ConsFINExpFinDominio2]    Script Date: 08/03/2022 13:01:28 ******/
DROP VIEW [dbo].[ConsFINExpFinDominio2]
GO

/****** Object:  View [dbo].[ConsFINExpFinDominio2]    Script Date: 08/03/2022 13:01:28 ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO


-- ======================================================================================================    
-- Observação	: Alterado em 08/03/2022 por Paulo Garcia <paulo@interativabr.com>
--				  Correção da view, campos truncados devido ao uso de "CONVERT(VARCHAR, ..." s/ definição
--				  de tamanho; foi alterado para "CONVERT(VARCHAR(500), ..."
-- ======================================================================================================    

CREATE   VIEW [dbo].[ConsFINExpFinDominio2]  
AS  
 SELECT    
  NF,  
  COD_NF,  
  COD_EMPRESA,    
  DBO.OnlyNumbers(CGC_FORNECEDOR) CGC_FORNECEDOR,    
  TIP_FORNECEDOR,    
  COD_ESPECIE,    
  NUM_DOCUMENTO,    
  SERIE,    
  DAT_ENTRADA,    
  DAT_EMISSAO,    
  VAL_CONTABIL,    
  OBS,    
  HISTORICO,    
  EST_FORNECEDOR,    
  INS_ESTADUAL,    
  INS_MUNICIPAL,    
  COD_ACUMULADOR,    
  COD_CFOP,    
  COD_CFPS,    
  VAL_ALIQUOTA,    
  VAL_PIS,    
  VAL_COFINS,    
  VAL_CSOC,    
  VAL_IRRF,    
  VAL_CSRF,    
  VAL_ISS,    
  VAL_IRPJ,    
  VAL_INSS,  
  MUN_FORNECEDOR,    
  VAL_ITEM,  
  CONTA_DEBITO,  
 CONTA_CREDITO,
 CONTA_CREDITO_SAIDA,
 VAL_RATEIO
 FROM(    
  SELECT DISTINCT  
  --ENTRADAS(NOTAS)    
   'ENTRADA' [NF],  
   NotasFiscais.nofi_cd_notafiscal [COD_NF],  
   NotasFiscais.empr_cd_empresa [COD_EMPRESA],    
   FornClientes.focl_tx_CgcCpf [CGC_FORNECEDOR],    
   FornClientes.focl_tx_Tipo [TIP_FORNECEDOR],    
   NotasFiscais.tido_cd_TipoDoc [COD_ESPECIE],    
   CONVERT(BIGINT, dbo.OnlyNumbers(NotasFiscais.nofi_nr_documento)) [NUM_DOCUMENTO],    
   NotasFiscais.nofi_tx_serie [SERIE],    
   NotasFiscais.nofi_dt_entrada [DAT_ENTRADA],    
   NotasFiscais.nofi_dt_emissao [DAT_EMISSAO],    
   NotasFiscais.nofi_vl_valor [VAL_CONTABIL],    
   CASE WHEN RTRIM(LTRIM(CONVERT(VARCHAR(500), NotasFiscais.nofi_tx_Observacao))) = '' THEN NULL ELSE RTRIM(LTRIM(CONVERT(VARCHAR(500), NotasFiscais.nofi_tx_Observacao))) END [OBS],    
   CASE WHEN RTRIM(LTRIM(CONVERT(VARCHAR(500), NotasFiscais.nofi_tx_historico))) = '' THEN NULL ELSE SUBSTRING(RTRIM(LTRIM(CONVERT(VARCHAR(500), NotasFiscais.nofi_tx_historico))), 1, 200) END [HISTORICO],    
   FornClientes.focl_tx_Estado [EST_FORNECEDOR],    
   FornClientes.focl_tx_IEstadual [INS_ESTADUAL],    
   FornClientes.focl_tx_IMunicipal [INS_MUNICIPAL],    
   RTRIM(LTRIM(PlanoContas.plco_tx_codrelacionamento)) [COD_ACUMULADOR],    
   CASE WHEN nofi_tx_TipoMov = 'S' AND FornClientes.focl_tx_Estado = 'BA' THEN 1949 ELSE 2949 END [COD_CFOP],    
   CASE WHEN nofi_tx_TipoMov = 'S' AND Empresas.empr_tx_Estado = 'BA' THEN 9101 ELSE 9102 END [COD_CFPS],  
   CASE WHEN (DescontosNF.deen_vl_valor IS NOT NULL AND DescontosNF.deen_vl_valor > 0) AND NotasFiscais.nofi_vl_valor IS NOT NULL THEN CAST((DescontosNF.deen_vl_valor/NotasFiscais.nofi_vl_valor) AS DECIMAL(18,2)) END [VAL_ALIQUOTA],  
   CASE WHEN DescontosImpostos.desc_tx_tipo LIKE '%PIS%' THEN DescontosNF.deen_vl_valor END [VAL_PIS],    
   CASE WHEN DescontosImpostos.desc_tx_tipo LIKE '%COF%' THEN DescontosNF.deen_vl_valor END [VAL_COFINS],    
   CASE WHEN DescontosImpostos.desc_tx_tipo LIKE '%CSOC%' THEN DescontosNF.deen_vl_valor END [VAL_CSOC],    
   CASE WHEN DescontosImpostos.desc_tx_tipo LIKE '%IRRF%' THEN DescontosNF.deen_vl_valor END [VAL_IRRF],    
   CASE WHEN DescontosImpostos.desc_tx_tipo LIKE '%CSRF%' THEN DescontosNF.deen_vl_valor END [VAL_CSRF],    
   CASE WHEN DescontosImpostos.desc_tx_tipo LIKE '%ISS%' THEN DescontosNF.deen_vl_valor END [VAL_ISS],    
   CASE WHEN DescontosImpostos.desc_tx_tipo LIKE '%IRPJ%' THEN DescontosNF.deen_vl_valor END [VAL_IRPJ],    
   CASE WHEN DescontosImpostos.desc_tx_tipo LIKE '%INSS%' THEN DescontosNF.deen_vl_valor END [VAL_INSS],  
  --INFORMAÇÕES MUNICIPAIS    
   CASE WHEN RTRIM(LTRIM(FornClientes.focl_cd_MunicipioIbge)) = '' THEN NULL ELSE RTRIM(LTRIM(FornClientes.focl_cd_MunicipioIbge)) END [MUN_FORNECEDOR],    
   NotasFiscais.nofi_vl_valor [VAL_ITEM],  
   CASE WHEN nofi_tx_TipoMov = 'S'  THEN dbo.OnlyNumbers(PlanoContas.plco_cd_CodReduzido) ELSE NULL END [CONTA_DEBITO],  
   CASE WHEN nofi_tx_TipoMov = 'E'  THEN dbo.OnlyNumbers(PlanoContas.plco_cd_CodReduzido) ELSE NULL END [CONTA_CREDITO],
   pl_credito.plco_cd_CodReduzido As [CONTA_CREDITO_SAIDA],
   (SELECT sum(VALOR_RATEIO) FROM dbo.ConsFINExpFinDominioRateio Where ConsFINExpFinDominioRateio.COD_NF = dbo.NotasFiscais.nofi_cd_notafiscal and CONTA_DEBITO = dbo.OnlyNumbers(PlanoContas.plco_cd_CodReduzido)  Group By CONTA_DEBITO) AS [VAL_RATEIO]
  FROM NotasFiscais    
  INNER JOIN FornClientes ON FornClientes.focl_cd_FornCli = NotasFiscais.focl_cd_FornCli    
  LEFT JOIN DescontosNF ON DescontosNF.deen_nr_fatura = NotasFiscais.nofi_nr_fatura    
  LEFT JOIN DescontosImpostos ON DescontosImpostos.desc_cd_desconto = DescontosNF.desc_cd_desconto    
  INNER JOIN Distribuicao ON Distribuicao.nofi_cd_notafiscal = NotasFiscais.nofi_cd_notafiscal    
INNER JOIN PlanoContas ON PlanoContas.plco_cd_Conta = Distribuicao.plco_cd_Conta    
  INNER JOIN Duplicatas ON Duplicatas.dupl_nr_fatura = NotasFiscais.nofi_nr_fatura    
  LEFT JOIN DuplDescAcresc ON DuplDescAcresc.dupl_cd_duplicata = Duplicatas.dupl_cd_duplicata    
LEFT JOIN DescontosAcrescimos ON DescontosAcrescimos.deac_cd_descacresc = DuplDescAcresc.deac_cd_descacresc    
  INNER JOIN TipoDocumentos ON TipoDocumentos.tido_cd_TipoDoc = NotasFiscais.tido_cd_TipoDoc    
  INNER JOIN Empresas ON Empresas.empr_cd_Empresa = NotasFiscais.empr_cd_empresa    
  LEFT JOIN ContratosFATS ON ContratosFATS.focl_cd_forncli = FornClientes.focl_cd_FornCli  
 AND ContratosFATS.focl_cd_forncli = NotasFiscais.focl_cd_FornCli  
 AND ContratosFATS.empr_cd_Empresa = NotasFiscais.empr_cd_empresa  
 AND Distribuicao.cere_cd_Pcr = ContratosFATS.cere_cd_Pcr  
INNER JOIN CentroResultados ON CentroResultados.cere_cd_Pcr = Distribuicao.cere_cd_Pcr  
LEFT JOIN PlanoContas pl_credito ON (NotasFiscais.plco_cd_contacredito = pl_credito.plco_cd_Conta)
  WHERE tido_tx_Nec = '0'    
   AND nofi_tx_TipoMov = 'S'    
   AND nofi_tx_status <> 'P'  
   AND tido_bl_docExpDominioNFENtradaSaida = 0  
     
  UNION ALL    
      
  SELECT DISTINCT  
  --SAÍDAS(NOTAS)    
   'SERVICO' [NF],  
   NotasFiscais.nofi_cd_notafiscal [COD_NF],  
   NotasFiscais.empr_cd_empresa [COD_EMPRESA],    
   FornClientes.focl_tx_CgcCpf [CGC_FORNECEDOR],    
   FornClientes.focl_tx_Tipo [TIP_FORNECEDOR],    
   NotasFiscais.tido_cd_TipoDoc [COD_ESPECIE],    
   CONVERT(BIGINT, dbo.OnlyNumbers(NotasFiscais.nofi_nr_documento)) [NUM_DOCUMENTO],    
   NotasFiscais.nofi_tx_serie [SERIE],    
   NotasFiscais.nofi_dt_entrada [DAT_ENTRADA],    
   NotasFiscais.nofi_dt_emissao [DAT_EMISSAO],    
   NotasFiscais.nofi_vl_valor [VAL_CONTABIL],    
   CASE WHEN RTRIM(LTRIM(CONVERT(VARCHAR(500), NotasFiscais.nofi_tx_Observacao))) = '' THEN NULL ELSE RTRIM(LTRIM(CONVERT(VARCHAR(500), NotasFiscais.nofi_tx_Observacao))) END [OBS],    
   CASE WHEN RTRIM(LTRIM(CONVERT(VARCHAR(500), NotasFiscais.nofi_tx_historico))) = '' THEN NULL ELSE SUBSTRING(RTRIM(LTRIM(CONVERT(VARCHAR(500), NotasFiscais.nofi_tx_historico))), 1, 200) END [HISTORICO],    
   FornClientes.focl_tx_Estado [EST_FORNECEDOR],    
   FornClientes.focl_tx_IEstadual [INS_ESTADUAL],    
   FornClientes.focl_tx_IMunicipal [INS_MUNICIPAL],    
   RTRIM(LTRIM(ContratosFATS.cofa_cd_Acumulador)) [COD_ACUMULADOR],    
   CASE WHEN nofi_tx_TipoMov = 'E' AND FornClientes.focl_tx_Estado = 'BA' THEN 5949 ELSE 6949 END [COD_CFOP],    
   CASE WHEN nofi_tx_TipoMov = 'E' AND Empresas.empr_tx_Estado = 'BA' THEN 9101 ELSE 9102 END [COD_CFPS],  
   CASE WHEN (DescontosNF.deen_vl_valor IS NOT NULL AND DescontosNF.deen_vl_valor > 0) AND NotasFiscais.nofi_vl_valor IS NOT NULL THEN CAST((DescontosNF.deen_vl_valor/NotasFiscais.nofi_vl_valor) AS DECIMAL(18,2)) END [VAL_ALIQUOTA],  
   CASE WHEN DescontosImpostos.desc_tx_tipo LIKE '%PIS%' THEN DescontosNF.deen_vl_valor END [VAL_PIS],    
   CASE WHEN DescontosImpostos.desc_tx_tipo LIKE '%COF%' THEN DescontosNF.deen_vl_valor END [VAL_COFINS],    
   CASE WHEN DescontosImpostos.desc_tx_tipo LIKE '%CSOC%' THEN DescontosNF.deen_vl_valor END [VAL_CSOC],    
   CASE WHEN DescontosImpostos.desc_tx_tipo LIKE '%IRRF%' THEN DescontosNF.deen_vl_valor END [VAL_IRRF],    
   CASE WHEN DescontosImpostos.desc_tx_tipo LIKE '%CSRF%' THEN DescontosNF.deen_vl_valor END [VAL_CSRF],    
   CASE WHEN DescontosImpostos.desc_tx_tipo LIKE '%ISS%' THEN DescontosNF.deen_vl_valor END [VAL_ISS],    
   CASE WHEN DescontosImpostos.desc_tx_tipo LIKE '%IRPJ%' THEN DescontosNF.deen_vl_valor END [VAL_IRPJ],    
   CASE WHEN DescontosImpostos.desc_tx_tipo LIKE '%INSS%' THEN DescontosNF.deen_vl_valor END [VAL_INSS],  
  --INFORMAÇÕES MUNICIPAIS    
   CASE WHEN RTRIM(LTRIM(FornClientes.focl_cd_MunicipioIbge)) = '' THEN NULL ELSE RTRIM(LTRIM(FornClientes.focl_cd_MunicipioIbge)) END [MUN_FORNECEDOR],    
   NotasFiscais.nofi_vl_valor [VAL_ITEM],  
   CASE WHEN nofi_tx_TipoMov = 'S'  THEN dbo.OnlyNumbers(PlanoContas.plco_cd_CodReduzido) ELSE NULL END [CONTA_DEBITO],  
 CASE WHEN nofi_tx_TipoMov = 'E'  THEN dbo.OnlyNumbers(PlanoContas.plco_cd_CodReduzido) ELSE NULL END [CONTA_CREDITO],
  pl_credito.plco_cd_CodReduzido As [CONTA_CREDITO_SAIDA],
  (SELECT sum(VALOR_RATEIO) FROM dbo.ConsFINExpFinDominioRateio Where ConsFINExpFinDominioRateio.COD_NF = dbo.NotasFiscais.nofi_cd_notafiscal and CONTA_DEBITO = dbo.OnlyNumbers(PlanoContas.plco_cd_CodReduzido)  Group By CONTA_DEBITO) AS [VAL_RATEIO]
  FROM NotasFiscais    
  INNER JOIN FornClientes ON FornClientes.focl_cd_FornCli = NotasFiscais.focl_cd_FornCli    
  LEFT JOIN DescontosNF ON DescontosNF.deen_nr_fatura = NotasFiscais.nofi_nr_fatura    
  LEFT JOIN DescontosImpostos ON DescontosImpostos.desc_cd_desconto = DescontosNF.desc_cd_desconto    
  INNER JOIN Distribuicao ON Distribuicao.nofi_cd_notafiscal = NotasFiscais.nofi_cd_notafiscal    
  INNER JOIN PlanoContas ON PlanoContas.plco_cd_Conta = Distribuicao.plco_cd_Conta    
  INNER JOIN Duplicatas ON Duplicatas.dupl_nr_fatura = NotasFiscais.nofi_nr_fatura    
  LEFT JOIN DuplDescAcresc ON DuplDescAcresc.dupl_cd_duplicata = Duplicatas.dupl_cd_duplicata    
  LEFT JOIN DescontosAcrescimos ON DescontosAcrescimos.deac_cd_descacresc = DuplDescAcresc.deac_cd_descacresc    
  INNER JOIN TipoDocumentos ON TipoDocumentos.tido_cd_TipoDoc = NotasFiscais.tido_cd_TipoDoc    
  INNER JOIN Empresas ON Empresas.empr_cd_Empresa = NotasFiscais.empr_cd_empresa  
  INNER JOIN ContratosFATS ON ContratosFATS.focl_cd_forncli = FornClientes.focl_cd_FornCli  
 AND ContratosFATS.focl_cd_forncli = NotasFiscais.focl_cd_FornCli  
 AND ContratosFATS.empr_cd_Empresa = NotasFiscais.empr_cd_empresa  
 AND Distribuicao.cere_cd_Pcr = ContratosFATS.cere_cd_Pcr  
LEFT JOIN CentroResultados ON CentroResultados.cere_cd_Pcr = Distribuicao.cere_cd_Pcr
LEFT JOIN PlanoContas pl_credito ON (NotasFiscais.plco_cd_contacredito = pl_credito.plco_cd_Conta) 
  WHERE tido_tx_Nec = '0'    
   AND nofi_tx_TipoMov = 'E'    
   AND nofi_tx_status <> 'P'  
   AND tido_bl_docExpDominioNFENtradaSaida = 0  
)NOTAS  
  
/*  
VALIDAÇÃO  
  
SELECT  
 *  
FROM ConsFINExpFinDominio2  
WHERE DAT_EMISSAO >= '01/01/2020'  
 AND DAT_EMISSAO <= '01/31/2020'  
 AND COD_EMPRESA = 1  
ORDER BY NF, NUM_DOCUMENTO  
*/

GO


