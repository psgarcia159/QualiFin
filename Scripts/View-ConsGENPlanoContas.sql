--
-- Alteração da View [dbo].[ConsGENPlanoContas] em função da alteração da tabela 
-- [dbo].[PlanoContas], com a inclusão da coluna plco_tx_GerencialOficial para 
-- tipificar contas contábeis como Gerenciais ou Oficiais
------------------------------------------------------------------------------------
-- USE [admfin_qualidados_prod]
-- GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO


CREATE OR ALTER VIEW [dbo].[ConsGENPlanoContas]    
AS    

	SELECT    
		PlanoContas.*,     
		PlanoContasReferencial.plcr_tx_codigoestruturado + ' - ' +
		PlanoContasReferencial.plcr_tx_descricao 					AS plcr_tx_descricao,    
		Natureza.natu_tx_Nome 										AS natu_tx_Nome,     
		(CASE PlanoContas.plco_tx_TaxaAdm   
			WHEN 'S' THEN   
				'Sim'   
			ELSE   
				'Não'   
		END) 														AS TAXA,  
		(CASE plco_tx_status  
			WHEN 'A' THEN  
				'Ativo'  
			WHEN 'I' THEN  
				'Inativo'  
		END) 														AS status,
		fcont.plcr_tx_codigoestruturado + ' - ' + 
		fcont.plcr_tx_descricao 									AS plcr_tx_descricaofcont,
		(CASE plco_nr_NaturezaECD
			WHEN 1 THEN
				'Ativo'
			WHEN 2 THEN 
				'Passivo'
			WHEN 3 THEN 
				'Patrimônio Líquido'
			WHEN 4 THEN 
				'Resultado'
			WHEN 5 THEN 
				'Compensação'
			WHEN 9 THEN 
				'Outras'
		END) 														AS NaturezaECD,
		(CASE plco_tx_GerencialOficial
			WHEN 'O' THEN
				'Oficial'
			WHEN 'G' THEN
				'Gerencial'
		END)														AS GerencialOficial
	FROM 
		PlanoContas     
		LEFT OUTER JOIN
		Natureza 					 ON PlanoContas.natu_cd_Natureza = Natureza.natu_cd_Natureza    
		LEFT JOIN 
		PlanoContasReferencial 		 ON PlanoContasReferencial.plcr_cd_planocontasreferencial = PlanoContas.plcr_cd_planocontasreferencial
		LEFT JOIN 
		PlanoContasReferencial fcont ON fcont.plcr_cd_planocontasreferencial = PlanoContas.plcr_cd_planocontasreferencialFCONT
 
GO


