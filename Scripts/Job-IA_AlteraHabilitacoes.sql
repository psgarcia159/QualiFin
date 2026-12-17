-- USE [<nome_do_banco>]
-- GO
  
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

INSERT INTO [dbo].[Rotinas] (
	[roti_tx_Programa],
    [roti_tx_Ordem],
    [roti_tx_Classificacao],
    [roti_tx_Descricao],
    [roti_tx_Modulo]
	)
VALUES (
	'FrmAssociaCRxCC',
	'1',
	'Manutenção',
	'Associar CRs as Contas Contábeis',
	'QualiFin'
	)
GO

INSERT INTO [dbo].[Habilitacoes] (
	[func_cd_Operador],
    [roti_tx_Programa],
    [roti_tx_Ordem],
    [habi_bl_Habilitado]
	)
VALUES (
	11,
	'FrmAssociaCRxCC',
	'1',
	'S'
	)
GO
