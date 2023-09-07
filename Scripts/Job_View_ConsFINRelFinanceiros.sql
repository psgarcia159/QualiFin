USE [QualiAdmFin]
GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

--
-- View para extrair/selecionar informações sobre dados financeiros
--
-- Alterada em 04/09/2023 - Paulo Garcia <paulo@interativabr.com>
-- Inclusão do CASE para tratar descrição para retenção de impostos
-- não ligados a fornecedores em substituição à Razão Social
--
-- Solicitação para uso específico da Costa Andrade
--

CREATE OR ALTER VIEW [dbo].[ConsFINRelFinanceiros]    
AS    
SELECT  dbo.Duplicatas.dupl_dt_vencimento,
        dbo.NotasFiscais.focl_cd_FornCli,
        dbo.NotasFiscais.nofi_tx_historico,
        dbo.NotasFiscais.nofi_nr_documento,
        dbo.Duplicatas.dupl_cd_duplicata,
        dbo.FornClientes.focl_tx_Fantasia + STR(dbo.NotasFiscais.nofi_nr_fatura) AS ORDEM,     
        dbo.Duplicatas.dupl_nr_duplicata,
        dbo.NotasFiscais.nofi_dt_entrada,
        dbo.NotasFiscais.nofi_dt_emissao,
        dbo.Distribuicao.cere_cd_Pcr,     
        dbo.Distribuicao.plco_cd_Conta,
        dbo.Distribuicao.dist_vl_GlosaDevolucao,
        dbo.Distribuicao.dist_vl_valor,
        dbo.NotasFiscais.nofi_vl_valor,     
        dbo.Duplicatas.dupl_vl_valor,
        dbo.ConsFINRelFinanceiroDescAcresc.DESCONTO,
        dbo.ConsFINRelFinanceiroDescAcresc.ACRESCIMO,     
        dbo.Duplicatas.dupl_tx_status,
        dbo.Duplicatas.dupl_tx_debcred,
        dbo.CentroResultados.cere_tx_Descricao,
        dbo.PlanoContas.plco_tx_DescContabil,     
        dbo.NotasFiscais.nofi_tx_TipoFatura,
        dbo.NotasFiscais.nofi_tx_PendEstoque,
        dbo.FornClientes.focl_tx_Fantasia,
        dbo.NotasFiscais.nofi_nr_fatura,     
        dbo.TipoDocumentos.tido_tx_Financeiro,
        dbo.NotasFiscais.empr_cd_empresa,
        dbo.Duplicatas.dupl_dt_PagRec,
        dbo.Duplicatas.dupl_tx_Estorno,     
        dbo.Duplicatas.coco_cd_codigo,
		CASE 
			WHEN dbo.NotasFiscais.focl_cd_FornCli IS NULL THEN
				CASE dbo.TipoDocumentos.tido_tx_Sigla
					WHEN 'DAM'  THEN 'ARRECADAÇÃO MUNICIPAL (ISS)'
					WHEN 'DARF' THEN 'ARRECADAÇÃO FEDERAL (IR/PIS/COFINS/CSLL)'
					WHEN 'INSS' THEN 'ARRECADAÇÃO FEDERAL (INSS)'
					ELSE 'OUTRAS ARRECADAÇÕES'
				END
			ELSE dbo.FornClientes.focl_tx_RazaoSocial
        END AS focl_tx_RazaoSocial,
--		dbo.FornClientes.focl_tx_RazaoSocial,
        dbo.Duplicatas.dupl_tx_TipoPagRec,     
        dbo.Duplicatas.dupl_tx_NaoRelFinanceiro,  
        dbo.NotasFiscais.tido_cd_TipoDoc,
        dbo.CentroResultados.cere_cd_Estruturado
  FROM  dbo.TipoDocumentos RIGHT OUTER JOIN    
        dbo.PlanoContas RIGHT OUTER JOIN    
        dbo.FornClientes RIGHT OUTER JOIN    
        dbo.NotasFiscais LEFT OUTER JOIN    
        dbo.Duplicatas ON dbo.NotasFiscais.nofi_nr_fatura = dbo.Duplicatas.dupl_nr_fatura LEFT OUTER JOIN    
        dbo.ConsFINRelFinanceiroDescAcresc ON dbo.Duplicatas.dupl_cd_duplicata = dbo.ConsFINRelFinanceiroDescAcresc.dupl_cd_duplicata ON     
        dbo.FornClientes.focl_cd_FornCli = dbo.NotasFiscais.focl_cd_FornCli RIGHT OUTER JOIN    
        dbo.CentroResultados RIGHT OUTER JOIN    
        dbo.Distribuicao ON dbo.CentroResultados.cere_cd_Pcr = dbo.Distribuicao.cere_cd_Pcr ON     
        dbo.NotasFiscais.nofi_cd_notafiscal = dbo.Distribuicao.nofi_cd_notafiscal ON dbo.PlanoContas.plco_cd_Conta = dbo.Distribuicao.plco_cd_Conta ON     
        dbo.TipoDocumentos.tido_cd_TipoDoc = dbo.NotasFiscais.tido_cd_TipoDoc        
 WHERE  dbo.TipoDocumentos.tido_tx_Financeiro = '1'  
 
GO
