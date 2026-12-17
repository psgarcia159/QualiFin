-- USE [<nome_do_banco>]
-- GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

------------------------------------------------------------------------------------------------------
-- Criação da tabela FornCli_Ramos_Requisitos
------------------------------------------------------------------------------------------------------
CREATE TABLE [dbo].[FornCli_Ramos_Requisitos](
    [focl_cd_FornCli]        [int] NULL,
    [raat_cd_ramoatividade]  [int] NULL,
    [rele_cd_requisitolegal] [int] NULL
) ON [PRIMARY];
GO

ALTER TABLE [dbo].[FornCli_Ramos_Requisitos]  WITH CHECK ADD  CONSTRAINT [FK_FornCli_Ramos_Requisitos_FornCliente] FOREIGN KEY([focl_cd_FornCli])
REFERENCES [dbo].[FornClientes] ([focl_cd_FornCli]);
GO

ALTER TABLE [dbo].[FornCli_Ramos_Requisitos] CHECK CONSTRAINT [FK_FornCli_Ramos_Requisitos_FornCliente];
GO

ALTER TABLE [dbo].[FornCli_Ramos_Requisitos]  WITH CHECK ADD  CONSTRAINT [FK_FornCli_Ramos_Requisitos_RamosAtividades] FOREIGN KEY([raat_cd_ramoatividade])
REFERENCES [dbo].[RamosAtividades] ([raat_cd_ramoatividade]);
GO

ALTER TABLE [dbo].[FornCli_Ramos_Requisitos] CHECK CONSTRAINT [FK_FornCli_Ramos_Requisitos_RamosAtividades];
GO

ALTER TABLE [dbo].[FornCli_Ramos_Requisitos]  WITH CHECK ADD  CONSTRAINT [FK_FornCli_Ramos_Requisitos_RequisitosLegais] FOREIGN KEY([rele_cd_requisitolegal])
REFERENCES [dbo].[RequisitosLegais] ([rele_cd_RequisitoLegal]);
GO

ALTER TABLE [dbo].[FornCli_Ramos_Requisitos] CHECK CONSTRAINT [FK_FornCli_Ramos_Requisitos_RequisitosLegais];
GO
