-- USE [<nome_do_banco>]
-- GO
   
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

------------------------------------------------------------------------------------------------------
-- Correção da tabela de Notas Fiscais, adição de colunas e Foreign Key
------------------------------------------------------------------------------------------------------
ALTER TABLE [dbo].[NotasFiscais] ADD
    [nofi_nr_chamado]           [varchar](50)   NULL,
    [plco_cd_contacredito]      [varchar](7)    NULL;
GO

ALTER TABLE [dbo].[NotasFiscais]
    WITH NOCHECK
    ADD  CONSTRAINT [FK_NotasFiscais_PlanoContasCredito] FOREIGN KEY([plco_cd_contacredito])
    REFERENCES [dbo].[PlanoContas] ([plco_cd_Conta]);   --  COLLATE DATABASE_DEFAULT;
GO

ALTER TABLE [dbo].[NotasFiscais] CHECK CONSTRAINT [FK_NotasFiscais_PlanoContasCredito];
GO
