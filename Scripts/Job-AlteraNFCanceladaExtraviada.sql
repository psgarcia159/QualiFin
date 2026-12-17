-- USE [<nome_do_banco>]
-- GO
   
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO


------------------------------------------------------------------------------------------------------
-- Correção da tabela de Notas Fiscais Canceladas/Extraviadas, adição de coluna
------------------------------------------------------------------------------------------------------
ALTER TABLE [dbo].[NFCanceladaExtraviada] ADD
    [nfce_dt_cancelamento]      [datetime]      NULL;
GO
