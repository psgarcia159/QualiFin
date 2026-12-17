-- USE [<nome_do_banco>]
-- GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

------------------------------------------------------------------------------------------------------
-- Atualização da View ConsFINChequesEmitidos
------------------------------------------------------------------------------------------------------
CREATE OR ALTER VIEW [dbo].[ConsFINChequesEmitidos]
AS
SELECT
	 dbo.Duplicatas.dupl_dt_PagRec, 
	 dbo.Duplicatas.dupl_tx_debcred,
	 dbo.Duplicatas.dupl_tx_status,
	 dbo.Duplicatas.dupl_tx_Estorno, 
	 dbo.Duplicatas.dupl_tx_DocPagRec, 
	 dbo.Duplicatas.dupl_vl_valor, 
	 dbo.Duplicatas.dupl_tx_TipoPagRec, 
	 dbo.Duplicatas.coco_cd_codigo, 
	 dbo.VersoCheques.vech_tx_numcheque,
	 dbo.ContasCorrente.coco_cd_agencia,
	 dbo.ContasCorrente.coco_nm_agencia,
	 CASE notasfiscais.nofi_tx_tipofatura 
	 	WHEN '1' THEN Notasfiscais.nofi_tx_historico 
	 	WHEN '2' THEN Notasfiscais.nofi_tx_historico
	 	WHEN '3' THEN 'Fatura' 
     END							AS historico,
	 dbo.ContasCorrente.empr_cd_empresa,
	 dbo.ContasCorrente.coco_tx_conta,
	 dbo.Bancos.banc_tx_descricao, 
     dbo.VersoCheques.vech_tx_descricaoverso, 
	 dbo.ConsFINRelFinanceiroDescAcresc.DESCONTO, 
     dbo.ConsFINRelFinanceiroDescAcresc.ACRESCIMO
FROM dbo.Duplicatas 
	LEFT OUTER JOIN dbo.ConsFINRelFinanceiroDescAcresc  ON dbo.Duplicatas.dupl_cd_duplicata  = dbo.ConsFINRelFinanceiroDescAcresc.dupl_cd_duplicata 
	LEFT OUTER JOIN dbo.VersoCheques                    ON dbo.Duplicatas.dupl_tx_DocPagRec  = dbo.VersoCheques.vech_tx_numcheque 
	                                                   AND dbo.Duplicatas.coco_cd_codigo     = dbo.VersoCheques.coco_cd_codigo 
	LEFT OUTER JOIN dbo.NotasFiscais                    ON dbo.Duplicatas.dupl_nr_fatura     = dbo.NotasFiscais.nofi_nr_fatura 
	LEFT OUTER JOIN dbo.ContasCorrente                  ON dbo.Duplicatas.coco_cd_codigo     = dbo.ContasCorrente.coco_cd_codigo 
	LEFT OUTER JOIN dbo.Bancos                          ON dbo.ContasCorrente.banc_cd_codigo = dbo.Bancos.banc_cd_codigo
WHERE dbo.Duplicatas.dupl_tx_debcred 	= 'D' 
  AND dbo.Duplicatas.dupl_tx_status 	= 'R' 
  AND dbo.Duplicatas.dupl_tx_TipoPagRec = '1'

GO
