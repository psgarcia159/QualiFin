-- USE [<nome_do_banco>]
-- GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

------------------------------------------------------------------------------------------------------
-- Atualização da View ConsFINExpDescontosNF
------------------------------------------------------------------------------------------------------
CREATE OR ALTER VIEW [dbo].[ConsFINExpDescontosNF]
AS
SELECT DISTINCT
    TOP 100 PERCENT
    DescontosNF.deen_cd_desconto,
    (Distribuicao.dist_vl_valor +
     Distribuicao.dist_vl_GlosaDevolucao) /
     NotasFiscais.nofi_vl_valor *
     DescontosNF.deen_vl_valor                      AS deen_vl_valor,
    DescontosNF.deen_nr_DarfDam,
    DescontosImpostos.desc_tx_descricao,
    PlanoContas_2.plco_cd_CodReduzido               AS ContaDescImp,
    PlanoContas_1.plco_cd_CodReduzido               AS ContaForn,
    PlanoContas_2.plco_cd_Conta                     AS CodContaDescImp,
    PlanoContas_1.plco_cd_Conta                     AS CodContaForn,
    PlCDescontosImpostos.empr_cd_empresa,
    DescontosNF.deen_nr_fatura,
    DescontosImpostos.desc_tx_classe,
    DescontosImpostos.desc_tx_tipo,
    FornClientes.focl_cd_FornCli,
    DescontosImpostos.desc_tx_tipobase,
    PlCDescontosImpostos.plco_cd_Conta,
    PlanoContas_2.natu_cd_Natureza,
    Distribuicao.cere_cd_Pcr,
    DescontosNF.deen_vl_valor                       AS TOTALDESC,
    PlCDescontosImpostos.plco_cd_ContaRecolher      AS CodContaDescImpRecolher,
    PlCDescontosImpostos.plco_cd_ContaRecuperar     AS CodContaDescImpRecuperar,
    plco_recolher.natu_cd_Natureza NaturezaRecolher,
    plco_recuperar.natu_cd_Natureza NaturezaRecuperar
FROM
    NotasFiscais
    INNER JOIN       Distribuicao               ON Distribuicao.nofi_cd_notafiscal      = NotasFiscais.nofi_cd_notafiscal
    INNER JOIN       FornClientes               ON FornClientes.focl_cd_FornCli         = NotasFiscais.focl_cd_FornCli
    LEFT OUTER JOIN  PlCCustoFornCli            ON PlCCustoFornCli.focl_cd_FornCli      = FornClientes.focl_cd_FornCli
    LEFT OUTER JOIN  PlCDescontosImpostos       ON PlCDescontosImpostos.empr_cd_empresa = PlCCustoFornCli.empr_cd_Empresa
    LEFT OUTER JOIN  PlanoContas PlanoContas_2  ON PlanoContas_2.plco_cd_Conta          = PlCDescontosImpostos.plco_cd_Conta
    LEFT OUTER JOIN  PlanoContas PlanoContas_1  ON PlanoContas_1.plco_cd_Conta          = PlCCustoFornCli.plco_cd_ContaProvAdiant
    LEFT OUTER JOIN  DescontosImpostos          ON DescontosImpostos.desc_cd_desconto   = PlCDescontosImpostos.desc_cd_desconto
    RIGHT OUTER JOIN DescontosNF                ON DescontosNF.deen_nr_fatura           = NotasFiscais.nofi_nr_fatura
                                               AND DescontosNF.desc_cd_desconto         = DescontosImpostos.desc_cd_desconto
    LEFT JOIN        PLANOCONTAS plco_recolher  ON plco_recolher.plco_cd_conta          = PlCDescontosImpostos.plco_cd_ContaRecolher
    LEFT JOIN        PLANOCONTAS plco_recuperar ON plco_recuperar.plco_cd_conta         = PlCDescontosImpostos.plco_cd_ContaRecuperar
ORDER BY DescontosNF.deen_cd_desconto

GO
