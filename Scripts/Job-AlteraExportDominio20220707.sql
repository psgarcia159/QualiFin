--
-- Job-AlteraExportDominio20220601.sql
-----------------------------------------------------------------------------------------

USE [admfin_qualidados]
GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO


--
-- Popular a tabela RelacaoEmpresaDominio com os dados definidos no Financeiro
-----------------------------------------------------------------------------------------
INSERT INTO dbo.RelacaoEmpresaDominio (empr_cd_Empresa, domn_cd_Dominio, domn_tx_ExpNFE, domn_tx_ExpNFS, domn_tx_ExpLanctos) VALUES(002, 870, 'S', 'S', 'S');
INSERT INTO dbo.RelacaoEmpresaDominio (empr_cd_Empresa, domn_cd_Dominio, domn_tx_ExpNFE, domn_tx_ExpNFS, domn_tx_ExpLanctos) VALUES(010, 871, 'N', 'S', 'N');

GO

