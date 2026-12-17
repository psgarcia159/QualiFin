-- USE [<nome_do_banco>]
-- GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

------------------------------------------------------------------------------------------------------
-- Criação da tabela RequisitosLegais
------------------------------------------------------------------------------------------------------
CREATE TABLE [dbo].[RequisitosLegais](
    [rele_cd_RequisitoLegal] [int] IDENTITY(1,1) NOT NULL,
    [rele_tx_Descricao]      [varchar](50) NOT NULL,
 CONSTRAINT [RELEPK_01] PRIMARY KEY CLUSTERED
(
    [rele_cd_RequisitoLegal] ASC
)WITH (PAD_INDEX = OFF, STATISTICS_NORECOMPUTE = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS = ON, ALLOW_PAGE_LOCKS = ON, FILLFACTOR = 80, OPTIMIZE_FOR_SEQUENTIAL_KEY = OFF) ON [PRIMARY]
) ON [PRIMARY];
GO


