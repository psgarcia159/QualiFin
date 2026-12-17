-- USE [<nome_do_banco>]
-- GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

------------------------------------------------------------------------------------------------------
-- AUTHOR: Filipe Roger
-- DATE  : 05/09/2017
------------------------------------------------------------------------------------------------------
CREATE OR ALTER VIEW [dbo].[ConsCOMFornCli_Ramos_Requisitos]
AS
    SELECT
        FornClientes.focl_cd_FornCli,
        FornClientes.focl_tx_RazaoSocial,
        RamosAtividades.raat_cd_ramoatividade,
        RamosAtividades.raat_tx_descricao,
        CASE COUNT(FornCli_Ramos_Requisitos.rele_cd_RequisitoLegal) 
            WHEN 0 THEN NULL 
            ELSE COUNT(FornCli_Ramos_Requisitos.rele_cd_RequisitoLegal) 
        END qtdRequisitos
    FROM FornCliente_RamosAtividades
    LEFT JOIN FornCli_Ramos_Requisitos ON FornCli_Ramos_Requisitos.raat_cd_ramoatividade = FornCliente_RamosAtividades.raat_cd_ramoatividade
                                      AND FornCli_Ramos_Requisitos.focl_cd_FornCli       = FornCliente_RamosAtividades.focl_cd_FornCli
    INNER JOIN FornClientes            ON FornClientes.focl_cd_FornCli                   = FornCliente_RamosAtividades.focl_cd_FornCli
    INNER JOIN RamosAtividades         ON RamosAtividades.raat_cd_ramoatividade          = FornCliente_RamosAtividades.raat_cd_ramoatividade
    GROUP BY
        FornClientes.focl_cd_FornCli,
        FornClientes.focl_tx_RazaoSocial,
        RamosAtividades.raat_cd_ramoatividade,
        RamosAtividades.raat_tx_descricao

GO
