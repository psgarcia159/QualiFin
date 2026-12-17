-- USE [<nome_do_banco>]
-- GO

/****** Objeto:  View [dbo].[ConsFINPlCDescImp]    Data do Script: 12/06/2026 10:01:59 ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

------------------------------------------------------------------------------------------------------
-- Atualização da View ConsFINPlCDescImp
------------------------------------------------------------------------------------------------------
CREATE OR ALTER VIEW [dbo].[ConsFINPlCDescImp]
AS
SELECT
	 dbo.DescontosImpostos.desc_cd_desconto,
	 dbo.DescontosImpostos.desc_tx_descricao,
	 dbo.DescontosImpostos.desc_tx_tipo,
	 dbo.DescontosImpostos.desc_tx_classe,
	 dbo.DescontosImpostos.desc_nr_atividade,
	 dbo.DescontosImpostos.desc_vl_taxa,
	 dbo.DescontosImpostos.desc_tx_DiaRecolhimento,
	 dbo.DescontosImpostos.desc_tx_tipobase,
	 dbo.DescontosImpostos.desc_tx_fonte,
	 dbo.DescontosImpostos.desc_cd_CodRM,
	 dbo.DescontosImpostos.desc_tx_status,
	 dbo.DescontosImpostos.desc_tx_codigoreceita,
	 dbo.DescontosImpostos.desc_tx_periodicidade,
	 dbo.PlanoContas.plco_cd_Conta,
	 dbo.PlanoContas.plco_tx_DescContabil,
	 dbo.PlanoContas.plco_cd_CodReduzido,
	 PlanoContas_Recolher.plco_cd_Conta         AS PC_RECOLHER,
	 PlanoContas_Recolher.plco_tx_DescContabil  AS CONTABIL_RECOLHER,
	 PlanoContas_Recolher.plco_cd_CodReduzido   AS REDUZIDO_RECOLHER,
	 PlanoContas_Recuperar.plco_cd_Conta        AS PC_RECUPERAR,
	 PlanoContas_Recuperar.plco_tx_DescContabil AS CONTABIL_RECUPERAR,
	 PlanoContas_Recuperar.plco_cd_CodReduzido  AS REDUZIDO_RECUPERAR,
	 dbo.PlCDescontosImpostos.empr_cd_empresa
FROM dbo.PlCDescontosImpostos
RIGHT OUTER JOIN dbo.PlanoContas                       ON dbo.PlanoContas.plco_cd_Conta          = dbo.PlCDescontosImpostos.plco_cd_Conta           --COLLATE DATABASE_DEFAULT
RIGHT OUTER JOIN dbo.DescontosImpostos                 ON dbo.DescontosImpostos.desc_cd_desconto = dbo.PlCDescontosImpostos.desc_cd_desconto
 LEFT OUTER JOIN dbo.PlanoContas PlanoContas_Recolher  ON PlanoContas_Recolher.plco_cd_Conta     = dbo.PlCDescontosImpostos.plco_cd_ContaRecolher   --COLLATE DATABASE_DEFAULT
 LEFT OUTER JOIN dbo.PlanoContas PlanoContas_Recuperar ON PlanoContas_Recuperar.plco_cd_Conta    = dbo.PlCDescontosImpostos.plco_cd_ContaRecuperar  --COLLATE DATABASE_DEFAULT

GO
