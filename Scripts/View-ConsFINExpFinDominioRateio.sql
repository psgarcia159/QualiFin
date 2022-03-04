-- USE [admfin_qualidados_prod]
-- GO

/****** Object:  View [dbo].[ConsFINExpFinDominioRateio]    Script Date: 12/01/2022 09:46:23 ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

CREATE OR ALTER VIEW [dbo].[ConsFINExpFinDominioRateio]
AS
	SELECT DISTINCT
		CASE WHEN nofi_tx_TipoMov = 'S' THEN 'ENTRADA' ELSE 'SERVICO' END [NF],
		NotasFiscais.empr_cd_empresa [COD_EMPRESA],
		NotasFiscais.nofi_cd_notafiscal [COD_NF],
		NotasFiscais.nofi_dt_entrada [DAT_ENTRADA],
		NotasFiscais.nofi_dt_emissao [DAT_EMISSAO],
		CASE WHEN nofi_tx_TipoMov = 'S'  THEN 
			CASE WHEN SUBSTRING(CentroResultados.cere_cd_Estruturado,1,1) = 0 THEN SUBSTRING(dbo.OnlyNumbers(CentroResultados.cere_cd_Estruturado),2,20) ELSE dbo.OnlyNumbers(CentroResultados.cere_cd_Estruturado) END
		ELSE NULL END [CR_DEBITO],
		CASE WHEN nofi_tx_TipoMov = 'E' THEN 
			CASE WHEN SUBSTRING(CentroResultados.cere_cd_Estruturado,1,1) = 0 THEN SUBSTRING(dbo.OnlyNumbers(CentroResultados.cere_cd_Estruturado),2,20) ELSE dbo.OnlyNumbers(CentroResultados.cere_cd_Estruturado) END
		ELSE NULL END [CR_CREDITO],
		CONVERT(DECIMAL(18,2), Distribuicao.dist_vl_valor) [VALOR_RATEIO],
		CASE WHEN nofi_tx_TipoMov = 'S'  THEN dbo.OnlyNumbers(PlanoContas.plco_cd_CodReduzido) ELSE NULL END [CONTA_DEBITO]
	FROM NotasFiscais
	INNER JOIN FornClientes ON FornClientes.focl_cd_FornCli = NotasFiscais.focl_cd_FornCli
	LEFT JOIN DescontosNF ON DescontosNF.deen_nr_fatura = NotasFiscais.nofi_nr_fatura
	LEFT JOIN DescontosImpostos ON DescontosImpostos.desc_cd_desconto = DescontosNF.desc_cd_desconto
	INNER JOIN Distribuicao ON Distribuicao.nofi_cd_notafiscal = NotasFiscais.nofi_cd_notafiscal
	INNER JOIN PlanoContas ON PlanoContas.plco_cd_Conta = Distribuicao.plco_cd_Conta
	INNER JOIN Duplicatas ON Duplicatas.dupl_nr_fatura = NotasFiscais.nofi_nr_fatura
	LEFT JOIN DuplDescAcresc ON DuplDescAcresc.dupl_cd_duplicata = Duplicatas.dupl_cd_duplicata
	LEFT JOIN DescontosAcrescimos ON DescontosAcrescimos.deac_cd_descacresc = DuplDescAcresc.deac_cd_descacresc
	INNER JOIN TipoDocumentos ON TipoDocumentos.tido_cd_TipoDoc = NotasFiscais.tido_cd_TipoDoc
	INNER JOIN Empresas ON Empresas.empr_cd_Empresa = NotasFiscais.empr_cd_empresa
	LEFT JOIN ContratosFATS ON ContratosFATS.focl_cd_forncli = FornClientes.focl_cd_FornCli
		AND ContratosFATS.focl_cd_forncli = NotasFiscais.focl_cd_FornCli
	INNER JOIN CentroResultados ON CentroResultados.cere_cd_Pcr = Distribuicao.cere_cd_Pcr
	WHERE tido_tx_Nec = '0'
		AND nofi_tx_status <> 'P'
		
/*
VALIDAÇÃO
SELECT
	*
FROM ConsFINExpFinDominioRateio
WHERE COD_NF = 333010
*/
GO


