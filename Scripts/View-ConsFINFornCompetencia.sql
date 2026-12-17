-- USE [<nome_do_banco>]
-- GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

------------------------------------------------------------------------------------------------------
-- Atualização da View ConsFINFornCompetencia
------------------------------------------------------------------------------------------------------
CREATE OR ALTER VIEW [dbo].[ConsFINFornCompetencia]
AS
SELECT     
	FornClientes.focl_cd_forncli, 
	FornClientes.focl_tx_fantasia, 
	FornClientes.focl_tx_classe, 
	NotasFiscais.nofi_nr_fatura, 
	CASE notasfiscais.nofi_tx_tipofatura 
		WHEN '3' THEN NotasFiscais.nofi_dt_emissaofatura 
		ELSE Notasfiscais.nofi_dt_entrada 
	END																			AS DtEntrada, 
	CASE notasfiscais.nofi_tx_tipofatura 
		WHEN '3' THEN 'Fatura' 
		ELSE Notasfiscais.nofi_tx_historico 
	END 																		AS Historico, 
	CASE notasfiscais.nofi_tx_tipofatura 
		WHEN '3' THEN LTRIM(STR(Notasfiscais.nofi_nr_fatura)) 
		ELSE Notasfiscais.nofi_nr_documento 
	END																			AS NumDocumento, 
	NotasFiscais.empr_cd_empresa, 
	Duplicatas.dupl_nr_duplicata, 
	Duplicatas.dupl_dt_vencimento, 
	Duplicatas.dupl_dt_PagRec, 
	Duplicatas.dupl_tx_docpagrec, 
	Duplicatas.dupl_tx_status, 
	ConsFINVlFatura.valorfatura 												AS ValorBruto, 
	Duplicatas.dupl_vl_valor 													AS ValorParcela, 
	Bancos.banc_tx_descricao, 
	PlanoContas.plco_cd_codreduzido + ' - ' + PlanoContas.plco_tx_descContabil	AS Conta, 
	CentroResultados.cere_cd_pcr + ' - ' + CentroResultados.cere_tx_descricao	AS CentroCusto, 
	'P' 																		AS Tipo, 
	PlanoContas.plco_cd_conta, 
	CentroResultados.cere_cd_pcr
FROM
	ContasCorrente 
	INNER JOIN       Duplicatas 		ON ContasCorrente.coco_cd_codigo  	= Duplicatas.coco_cd_codigo 
	INNER JOIN       Bancos 			ON ContasCorrente.banc_cd_codigo  	= Bancos.banc_cd_codigo 
	RIGHT OUTER JOIN ConsFINVlFatura    ON Duplicatas.dupl_nr_fatura      	= ConsFINVlFatura.nofi_nr_fatura										
	 LEFT OUTER JOIN Distribuicao 
	INNER JOIN       NotasFiscais 		ON Distribuicao.nofi_cd_notafiscal 	= NotasFiscais.nofi_cd_notafiscal 
	INNER JOIN       PlanoContas 		ON Distribuicao.plco_cd_Conta 		= PlanoContas.plco_cd_Conta 
	INNER JOIN       CentroResultados 	ON Distribuicao.cere_cd_Pcr 		= CentroResultados.cere_cd_Pcr 
	 LEFT OUTER JOIN FornClientes 		ON NotasFiscais.focl_cd_FornCli 	= FornClientes.focl_cd_FornCli 
										ON Duplicatas.dupl_nr_fatura        = NotasFiscais.nofi_nr_fatura
WHERE FornClientes.focl_cd_forncli IS NOT NULL

UNION

SELECT     
	FornClientes.focl_cd_forncli, 
	FornClientes.focl_tx_fantasia, 
	FornClientes.focl_tx_classe,
	DescontosNF.deen_nr_fatura, 
	CASE notasfiscais.nofi_tx_tipofatura 
		WHEN '3' THEN NotasFiscais.nofi_dt_emissaofatura 
		ELSE Notasfiscais.nofi_dt_entrada 
	END 																		AS DtEntrada, 
	DescontosImpostos.desc_tx_descricao, 
	CASE notasfiscais.nofi_tx_tipofatura 
		WHEN '3' THEN LTRIM(STR(Notasfiscais.nofi_nr_fatura)) 
		ELSE Notasfiscais.nofi_nr_documento 
	END 																		AS NumDocumento, 
	NotasFiscais.empr_cd_empresa, 
	Duplicatas.dupl_nr_duplicata, 
	DescontosNF.deen_dt_PrevRecolhimento, 
	DescontosNF.deen_dt_recolhimento, 
	Duplicatas.dupl_tx_docpagrec, 
	Duplicatas.dupl_tx_status, 
	ConsFINVlFatura.valorfatura, 
	((ConsFINVlDistribuicao.Valor / ConsFINVlFatura.valorfatura) * DescontosNF.deen_vl_valor), 
	Bancos.banc_tx_descricao, 
	PlanoContas.plco_cd_codreduzido + ' - ' + PlanoContas.plco_tx_descContabil, 
	CentroResultados.cere_cd_pcr + ' - ' + CentroResultados.cere_tx_descricao, 
	'R', 
	PlanoContas.plco_cd_conta, 
	CentroResultados.cere_cd_pcr
FROM
	ContasCorrente 
	 LEFT OUTER JOIN Bancos 			ON ContasCorrente.banc_cd_codigo		 = Bancos.banc_cd_codigo 
	RIGHT OUTER JOIN Duplicatas 		ON ContasCorrente.coco_cd_codigo		 = Duplicatas.coco_cd_codigo 
	 LEFT OUTER JOIN NotasFiscais 		ON Duplicatas.dupl_nr_fatura 			 = NotasFiscais.nofi_nr_fatura

	RIGHT OUTER JOIN PlCDescontosImpostos 
	INNER JOIN		 DescontosNF 
	INNER JOIN		 DescontosImpostos 	ON DescontosNF.desc_cd_desconto			 = DescontosImpostos.desc_cd_desconto 
										ON PlCDescontosImpostos.desc_cd_desconto = DescontosImpostos.desc_cd_desconto 
	INNER JOIN		 PlanoContas 		ON PlCDescontosImpostos.plco_cd_Conta 	 = PlanoContas.plco_cd_Conta 
	INNER JOIN		 ConsFINVlFatura 	ON DescontosNF.deen_nr_fatura 			 = ConsFINVlFatura.nofi_nr_fatura 
	INNER JOIN		 ConsFINVlDistribuicao 
	INNER JOIN		 CentroResultados 	ON ConsFINVlDistribuicao.cere_cd_pcr 	 = CentroResultados.cere_cd_Pcr 
										ON DescontosNF.deen_nr_fatura 			 = ConsFINVlDistribuicao.nofi_nr_fatura 
										ON NotasFiscais.empr_cd_empresa 		 = PlCDescontosImpostos.empr_cd_empresa 
									   AND NotasFiscais.empr_cd_empresa 		 = PlCDescontosImpostos.empr_cd_empresa 
									   AND NotasFiscais.nofi_nr_fatura 			 = DescontosNF.deen_nr_fatura 
	LEFT OUTER JOIN FornClientes 		ON NotasFiscais.focl_cd_FornCli 		 = FornClientes.focl_cd_FornCli 
WHERE (Duplicatas.dupl_nr_duplicata = 'U' 
   OR  Duplicatas.dupl_nr_duplicata = 'A') 
  AND FornClientes.focl_cd_forncli IS NOT NULL 
  AND NotasFiscais.empr_cd_empresa = PlCDescontosImpostos.empr_cd_empresa

GO
