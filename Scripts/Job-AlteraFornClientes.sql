-- USE [<nome_do_banco>]
-- GO
   
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

------------------------------------------------------------------------------------------------------
-- Correção da tabela de FornClientes, adição de 5 colunas
------------------------------------------------------------------------------------------------------
ALTER TABLE [dbo].[FornClientes] ADD
    [CodVelho1]             [varchar](20)   NULL,
    [CodVelho2]             [varchar](20)   NULL,
    [focl_cd_CodDos]        [char](5)       NULL,
    [focl_tx_chavepix]      [varchar](100)  NULL,
    [focl_tx_tipochavepix]  [varchar](50)   NULL;
GO
