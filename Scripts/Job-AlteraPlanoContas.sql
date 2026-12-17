-- USE [<nome_do_banco>]
-- GO
  
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

------------------------------------------------------------------------------------------------------
-- Correção da tabela de Plano de Contas, adição de colunas e Foreign Key's
------------------------------------------------------------------------------------------------------
ALTER TABLE [dbo].[PlanoContas] ADD
    [plco_cd_estruturado_antigo]        [varchar](20)       NULL,
    [plco_tx_Bloq_Alerta]               [varchar](30)       NULL,
    [plco_tx_DescricaoInvestimento]     [varchar](50)       NULL,
    [plco_tx_GerencialOficial]          [VARCHAR](1)    NOT NULL DEFAULT ('O'),
    [plco_vl_TaxaDepreciacao]           [decimal](18, 0)    NULL,
    [plco_vl_ValorDepreciacao]          [decimal](18, 0)    NULL,
    [plco_vl_ValorInvestimento]         [decimal](18, 0)    NULL;
GO

ALTER TABLE [dbo].[PlanoContas]
    WITH CHECK
    ADD  CONSTRAINT [FK_plcr_cd_planocontasreferencial_plcr_cd_planocontasreferencialFCONT] FOREIGN KEY([plcr_cd_planocontasreferencialFCONT])
    REFERENCES [dbo].[PlanoContasReferencial] ([plcr_cd_planocontasreferencial]);
GO

ALTER TABLE [dbo].[PlanoContas] CHECK CONSTRAINT [FK_plcr_cd_planocontasreferencial_plcr_cd_planocontasreferencialFCONT];
GO
