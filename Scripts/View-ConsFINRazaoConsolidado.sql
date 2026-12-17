-- USE [<nome_do_banco>]
-- GO

/****** Objeto:  View [dbo].[ConsFINRazaoConsolidado]    Data do Script: 23/06/2026 11:23:15 ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

------------------------------------------------------------------------------------------------------
-- Atualização da View ConsFINRazaoConsolidado
------------------------------------------------------------------------------------------------------
CREATE OR ALTER VIEW [dbo].[ConsFINRazaoConsolidado]  
AS  
SELECT DISTINCT   
	 TOP 100 PERCENT
	 dbo.Duplicatas.dupl_nr_fatura,
	 dbo.Duplicatas.dupl_cd_duplicata,
	 dbo.Duplicatas.dupl_vl_valor,
	 dbo.Duplicatas.dupl_tx_status,   
	 dbo.Duplicatas.dupl_tx_DocPagRec,
	 dbo.Duplicatas.dupl_tx_TipoPagRec,
	 dbo.Duplicatas.dupl_dt_vencimento,
	 dbo.Duplicatas.dupl_dt_PagRec,   
	 dbo.Duplicatas.dupl_dt_concilia,
	 dbo.Duplicatas.dupl_dt_ProcPagamento,
	 dbo.Duplicatas.dupl_nr_duplicata,
	 dbo.Duplicatas.dupl_tx_debcred,   
	 dbo.Duplicatas.dupl_tx_Estorno,
	 dbo.Duplicatas.dupl_tx_NaoRelFinanceiro,
	 dbo.ContasCorrente.coco_nm_agencia,   
	 dbo.ContasCorrente.empr_cd_empresa,
	 dbo.ContasCorrente.coco_cd_codigo,
	 dbo.ContasCorrente.coco_tx_conta,
	 dbo.Bancos.banc_tx_descricao,   
	 dbo.Bancos.banc_cd_codigo,
	 dbo.TipoDocumentos.tido_tx_Bancario,
	 dbo.TipoDocumentos.tido_tx_Financeiro,   
	 CASE notasfiscais.nofi_tx_tipofatura 
	 	WHEN '1' THEN Notasfiscais.nofi_tx_historico 
	 	WHEN '2' THEN Notasfiscais.nofi_tx_historico  
	 	WHEN '3' THEN 'Fatura' 
	 END 											AS historico,
	 CASE notasfiscais.nofi_tx_tipofatura 
	 	WHEN '1' THEN Notasfiscais.nofi_nr_documento 
	 	WHEN '2' THEN Notasfiscais.nofi_nr_documento 
	 	WHEN '3' THEN STR(Notasfiscais.nofi_nr_fatura)   
	 END 											AS NumDocumento,   
	 CASE notasfiscais.nofi_tx_tipofatura 
	 	WHEN '1' THEN Notasfiscais.nofi_dt_emissao 
	 	WHEN '2' THEN Notasfiscais.nofi_dt_emissao 
	 	WHEN '3' THEN NULL   
	 END 											AS DtEmissao,   
	 CASE notasfiscais.nofi_tx_tipofatura 
	 	WHEN '1' THEN Notasfiscais.tido_cd_TipoDoc 
	 	WHEN '2' THEN Notasfiscais.tido_cd_TipoDoc 
	 	WHEN '3' THEN NULL   
	 END												AS tido_cd_TipoDoc,   
	 CASE notasfiscais.nofi_tx_tipofatura 
	 	WHEN '1' THEN dbo.TipoDocumentos.tido_tx_Sigla 
	 	WHEN '2' THEN dbo.TipoDocumentos.tido_tx_Sigla 
	 	WHEN '3' THEN NULL   
	 END												AS tido_tx_sigla,   
	 dbo.ConsFINRelFinanceiroDescAcresc.DESCONTO,
	 dbo.ConsFINRelFinanceiroDescAcresc.ACRESCIMO,
	 dbo.FornClientes.focl_tx_Fantasia,   
	 dbo.FornClientes.focl_tx_RazaoSocial,
	 dbo.FornClientes.focl_tx_CgcCpf,
	 dbo.VersoCheques.vech_tx_descricaoverso,   
	 dbo.Duplicatas.dupl_tx_Consolidado,
	 dbo.ContasCorrente.coco_tx_descricao,
	 dbo.ContasCorrente.coco_tx_provisao 
FROM dbo.Duplicatas 
	 LEFT OUTER JOIN dbo.VersoCheques                   ON dbo.Duplicatas.coco_cd_codigo     = dbo.VersoCheques.coco_cd_codigo 
	 								                   AND dbo.Duplicatas.dupl_tx_DocPagRec  = dbo.VersoCheques.vech_tx_numcheque 
	 LEFT OUTER JOIN dbo.NotasFiscais                   ON dbo.Duplicatas.dupl_nr_fatura     = dbo.NotasFiscais.nofi_nr_fatura
	 LEFT OUTER JOIN dbo.FornClientes                   ON dbo.NotasFiscais.focl_cd_FornCli  = dbo.FornClientes.focl_cd_FornCli 
	 LEFT OUTER JOIN dbo.TipoDocumentos                 ON dbo.NotasFiscais.tido_cd_TipoDoc  = dbo.TipoDocumentos.tido_cd_TipoDoc 
	 LEFT OUTER JOIN dbo.ContasCorrente                 ON dbo.Duplicatas.coco_cd_codigo     = dbo.ContasCorrente.coco_cd_codigo
	 LEFT OUTER JOIN dbo.Bancos                         ON dbo.ContasCorrente.banc_cd_codigo = dbo.Bancos.banc_cd_codigo 
	 LEFT OUTER JOIN dbo.ConsFINRelFinanceiroDescAcresc ON dbo.Duplicatas.dupl_cd_duplicata  = dbo.ConsFINRelFinanceiroDescAcresc.dupl_cd_duplicata  
ORDER BY dbo.Duplicatas.dupl_tx_debcred  

GO
