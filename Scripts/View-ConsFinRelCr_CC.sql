-- USE [<nome_do_banco>]
-- GO

/****** Objeto:  View [dbo].[ConsFinRelCr_CC]    Data do Script: 16/06/2026 16:15:14 ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

------------------------------------------------------------------------------------------------------
-- Atualização da View ConsFinRelCr_CC
------------------------------------------------------------------------------------------------------
CREATE OR ALTER VIEW [dbo].[ConsFinRelCr_CC]
AS
SELECT DISTINCT
     plco.plco_cd_Conta
    ,plco.plco_cd_Estruturado
    ,plco.plco_cd_CodReduzido
    ,plco.plco_tx_DescContabil
    ,1 AS plco_bl_Selecionado
    ,plco.empr_cd_Empresa
    ,cere.cere_cd_Pcr
FROM PlanoContas plco
INNER JOIN [dbo].[CR_CC] ON [dbo].[CR_CC].plco_cd_Conta   = plco.plco_cd_Conta        --COLLATE DATABASE_DEFAULT
                        AND [dbo].[CR_CC].empr_cd_Empresa = plco.empr_cd_Empresa
INNER JOIN CentroResultados cere ON cere.cere_cd_Pcr      = [dbo].[CR_CC].cere_cd_Pcr --COLLATE DATABASE_DEFAULT

GO
