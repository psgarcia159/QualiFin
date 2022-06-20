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
-- Criar tabela de relação (de/para) com os codigos de Empresas Qualidados X Dominio mais
-- indicadores (S/N) para exportação de NFS (Serviço/Saída), NFE (Entrada) e Lançamentos.
-- Por definição, as NFEs, assim como os Lançamentos, são exportadas só pela empresa 1
-- ou 800 no Dominio.
-----------------------------------------------------------------------------------------
CREATE TABLE dbo.RelacaoEmpresaDominio(
	empr_cd_Empresa 		INT 			NULL,
	domn_cd_Dominio			INT 			NULL,
	domn_tx_ExpNFE			CHAR(1)			NULL,
	domn_tx_ExpNFS			CHAR(1)			NULL,
	domn_tx_ExpLanctos		CHAR(1)			NULL
) ON [PRIMARY]
GO

ALTER TABLE dbo.RelacaoEmpresaDominio 
	ADD  CONSTRAINT FK_RelacaoEmpresaDominio
	FOREIGN KEY(empr_cd_Empresa)
	REFERENCES dbo.Empresas (empr_cd_Empresa)
GO

	
--
-- Alterar a tabela ExpFinDominio, inserindo a coluna de empresa no Dominio, para poder
-- identificar as exportações reallizadas.
-----------------------------------------------------------------------------------------
ALTER TABLE dbo.ExpFinDominio 
	ADD expf_cd_Dominio		INT 			NULL
GO


--
-- Criar View para montar combo com os dados da Empresa e parametros de exportação para o
-- Dominio
-----------------------------------------------------------------------------------------
CREATE OR ALTER VIEW dbo.ConsGENEmpresaDominioCombo
AS
	SELECT Empresas.empr_cd_Empresa,
		   Empresas.empr_tx_CGC,
		   Empresas.empr_tx_Fantasia,
		   Empresas.empr_tx_RazaoSocial,
		   RelacaoEmpresaDominio.domn_cd_Dominio,
		   RelacaoEmpresaDominio.domn_tx_ExpNFE,		
		   RelacaoEmpresaDominio.domn_tx_ExpNFS,		
		   RelacaoEmpresaDominio.domn_tx_ExpLanctos,	
		   FORMAT(Empresas.empr_cd_Empresa, '000') + '  (' + FORMAT(RelacaoEmpresaDominio.domn_cd_Dominio, '000') + ')  -  ' + Empresas.empr_tx_Fantasia + '  (' + Empresas.empr_tx_CGC + ')' AS DESCCOMBO
	  FROM Empresas
		   JOIN 
		   RelacaoEmpresaDominio ON Empresas.empr_cd_Empresa = RelacaoEmpresaDominio.empr_cd_Empresa
GO


--
-- Popular a tabela RelacaoEmpresaDominio com os dados definidos no Financeiro
-----------------------------------------------------------------------------------------
INSERT INTO dbo.RelacaoEmpresaDominio (empr_cd_Empresa, domn_cd_Dominio, domn_tx_ExpNFE, domn_tx_ExpNFS, domn_tx_ExpLanctos) VALUES(001, 800, 'S', 'S', 'S');
INSERT INTO dbo.RelacaoEmpresaDominio (empr_cd_Empresa, domn_cd_Dominio, domn_tx_ExpNFE, domn_tx_ExpNFS, domn_tx_ExpLanctos) VALUES(006, 801, 'N', 'S', 'N');
INSERT INTO dbo.RelacaoEmpresaDominio (empr_cd_Empresa, domn_cd_Dominio, domn_tx_ExpNFE, domn_tx_ExpNFS, domn_tx_ExpLanctos) VALUES(007, 802, 'N', 'S', 'N');
INSERT INTO dbo.RelacaoEmpresaDominio (empr_cd_Empresa, domn_cd_Dominio, domn_tx_ExpNFE, domn_tx_ExpNFS, domn_tx_ExpLanctos) VALUES(008, 803, 'N', 'S', 'N');
INSERT INTO dbo.RelacaoEmpresaDominio (empr_cd_Empresa, domn_cd_Dominio, domn_tx_ExpNFE, domn_tx_ExpNFS, domn_tx_ExpLanctos) VALUES(013, 804, 'N', 'S', 'N');
INSERT INTO dbo.RelacaoEmpresaDominio (empr_cd_Empresa, domn_cd_Dominio, domn_tx_ExpNFE, domn_tx_ExpNFS, domn_tx_ExpLanctos) VALUES(015, 807, 'N', 'S', 'N');
INSERT INTO dbo.RelacaoEmpresaDominio (empr_cd_Empresa, domn_cd_Dominio, domn_tx_ExpNFE, domn_tx_ExpNFS, domn_tx_ExpLanctos) VALUES(016, 806, 'N', 'S', 'N');
-- INSERT INTO dbo.RelacaoEmpresaDominio (empr_cd_Empresa, domn_cd_Dominio, domn_tx_ExpNFE, domn_tx_ExpNFS, domn_tx_ExpLanctos) VALUES(018, 808, 'N', 'S', 'N');
-- INSERT INTO dbo.RelacaoEmpresaDominio (empr_cd_Empresa, domn_cd_Dominio, domn_tx_ExpNFE, domn_tx_ExpNFS, domn_tx_ExpLanctos) VALUES(014, 814, 'N', 'S', 'N');
GO

