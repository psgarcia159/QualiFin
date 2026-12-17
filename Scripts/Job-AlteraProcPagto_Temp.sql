-- USE [<nome_do_banco>]
-- GO
   
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

------------------------------------------------------------------------------------------------------
-- Correção da tabela ProcPagto_Temp, adição de coluna
------------------------------------------------------------------------------------------------------
ALTER TABLE [dbo].[ProcPagto_Temp] ADD
    [prte_nr_chamado]           [varchar](250)  NULL;
GO

