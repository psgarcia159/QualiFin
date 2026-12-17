-- USE [<nome_do_banco>]
-- GO
  
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

------------------------------------------------------------------------------------------------------
-- Correção da tabela de PlCDescontosImpostos, adição de colunas
------------------------------------------------------------------------------------------------------
ALTER TABLE [dbo].[PlCDescontosImpostos] ADD
    [plco_cd_ContaRecolher]     [varchar](7) NULL,
    [plco_cd_ContaRecuperar]    [varchar](7) NULL;
GO

