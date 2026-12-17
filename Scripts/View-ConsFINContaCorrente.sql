-- USE [<nome_do_banco>]
-- GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

------------------------------------------------------------------------------------------------------
-- Atualização da View ConsFINContaCorrente
------------------------------------------------------------------------------------------------------
CREATE OR ALTER VIEW [dbo].[ConsFINContaCorrente]
AS
SELECT
	ContasCorrente.coco_cd_codigo,
	ContasCorrente.banc_cd_codigo,
	ContasCorrente.coco_cd_agencia,
	ContasCorrente.coco_nm_agencia,
	ContasCorrente.coco_tx_conta,
	ContasCorrente.plco_cd_Conta,
	ContasCorrente.plco_cd_ContaCusto,
	ContasCorrente.coco_tx_descricao,
	ContasCorrente.empr_cd_empresa,
	ContasCorrente.coco_nr_Dag,
	ContasCorrente.coco_nr_Dac,
	ContasCorrente.coco_nr_conveniofinanceiro,
	ContasCorrente.coco_nr_CarteiraCobranca,
	ContasCorrente.coco_tx_Instrucao1,
	ContasCorrente.coco_tx_Instrucao2,
	ContasCorrente.coco_tx_Mensagem1,
	ContasCorrente.coco_tx_Mensagem2,
	ContasCorrente.coco_tx_Mensagem3,
	ContasCorrente.coco_tx_Mensagem4,
	ContasCorrente.coco_tx_Mensagem5,
	ContasCorrente.coco_nr_arqCobranca,
	ContasCorrente.coco_nr_arqForn,
	ContasCorrente.coco_nr_conveniocobranca,
	ContasCorrente.coco_tx_gerente,
	CASE
		WHEN ContasCorrente.coco_tx_provisao = 'A' THEN	'Aplicação'
		WHEN ContasCorrente.coco_tx_provisao = 'B' THEN	'Banco'
		WHEN ContasCorrente.coco_tx_provisao = 'C' THEN	'Caixa'
		WHEN ContasCorrente.coco_tx_provisao = 'G' THEN	'Garantia'
		WHEN ContasCorrente.coco_tx_provisao = 'M' THEN	'Empréstimo'
		WHEN ContasCorrente.coco_tx_provisao = 'P' THEN	'Provisão'
	END										AS coco_tx_provisao,
	CASE
		WHEN ContasCorrente.coco_tx_status = 'A'   THEN 'Ativa'
		WHEN ContasCorrente.coco_tx_status = 'I'   THEN 'Inativa'
	END										AS coco_tx_status,
	ContasCorrente.coco_tx_CGCRaiz,
	dbo.Bancos.banc_tx_descricao,
	dbo.PlanoContas.plco_tx_DescContabil,
	dbo.PlanoContas.plco_cd_CodReduzido,
	PLCO_CUSTOS.plco_tx_DescContabil plco_tx_DescContabilCusto,
	PLCO_CUSTOS.plco_cd_CodReduzido plco_cd_CodReduzidoCusto
FROM dbo.ContasCorrente
  LEFT OUTER JOIN dbo.Bancos 				  ON dbo.ContasCorrente.banc_cd_codigo     = dbo.Bancos.banc_cd_codigo
  LEFT OUTER JOIN dbo.PlanoContas 			  ON dbo.ContasCorrente.plco_cd_Conta      = dbo.PlanoContas.plco_cd_Conta
  LEFT OUTER JOIN dbo.PlanoContas PLCO_CUSTOS ON dbo.ContasCorrente.plco_cd_ContaCusto = PLCO_CUSTOS.plco_cd_Conta

GO
