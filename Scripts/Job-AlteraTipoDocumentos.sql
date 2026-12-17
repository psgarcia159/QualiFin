-- USE [<nome_do_banco>]
-- GO
  
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

------------------------------------------------------------------------------------------------------
-- Correção da tabela de Tipos de documentos, adição de colunas
------------------------------------------------------------------------------------------------------
ALTER TABLE [dbo].[TipoDocumentos] ADD
    [tido_bl_docExpDominio]                 [bit] NULL  DEFAULT 0,
    [tido_bl_docExpDominioNFENtradaSaida]   [bit] NULL  DEFAULT 0;
GO
