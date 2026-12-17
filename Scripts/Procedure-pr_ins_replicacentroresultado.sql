-- USE [<nome_do_banco>]
--GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO


------------------------------------------------------------------------------------------------------
-- Author        : Jeferson Ferreira
-- Creation Date : 13/07/2021
-- Description   : replicação centro resultado
------------------------------------------------------------------------------------------------------
CREATE OR ALTER PROCEDURE [dbo].[pr_ins_replicacentroresultado]
(
    @codigoestruturado 		NVARCHAR(20),
    @listaempresas 			NVARCHAR(MAX),
    @empr_cd_Empresa_Origem INT
)
AS
BEGIN
    DECLARE @empresas 			as NVARCHAR(MAX)
    DECLARE @idempresa 			as NVARCHAR(MAX)
    DECLARE @posicaoseparador 	as integer
    DECLARE @codigoultimocr 	NVARCHAR(8)

    SET @empresas = REPLACE ( @listaempresas , ' ' , '' )

    WHILE @empresas <> ''
    BEGIN
        SET @posicaoseparador = CHARINDEX  ( ',', @empresas )

        IF @posicaoseparador = 0
        BEGIN
            SET @idempresa = @empresas
            SET @empresas = ''
        END
        ELSE
        BEGIN
            SET @idempresa = SUBSTRING(@empresas, 1, @posicaoseparador - 1)
            SET @empresas = SUBSTRING(@empresas, @posicaoseparador + 1, LEN(@empresas))
        END

            SET @codigoultimocr = (SELECT MAX(convert(BIGINT,[cere_cd_Pcr])) FROM CentroResultados)
            SET @codigoultimocr = (CONVERT (BIGINT  , @codigoultimocr) + 1)

            INSERT INTO [dbo].[CentroResultados]
               (
                [cere_cd_Pcr]
               ,[empr_cd_Empresa]
               ,[cere_tx_Descricao]
               ,[cere_tx_Responsavel]
               ,[cere_tx_Endereco]
               ,[cere_cd_Estruturado]
               ,[cere_cd_UltNivel]
               ,[cere_tx_Tipo]
               ,[cere_cd_ControleImp]
               ,[cere_bl_AlmoxCentral]
               ,[cere_bl_ContrAlmoxarifado]
               ,[cere_nr_TamNivel]
               ,[cere_cd_EstrutSM]
               ,[cere_tx_numobra]
               ,[cere_tx_classe]
               ,[cere_tx_codrelacionamento]
               ,[cere_tx_status]
               ,[cere_tx_EmpObr]
               ,[line_cd_linhanegocio]
               ,[cere_vl_percentualFeriasPagas]
               ,[func_cd_gestor]
               ,[cere_vl_pis]
               ,[cere_vl_cofins]
               ,[cere_dt_datacriacao]
               ,[func_cd_diretor]
               ,[cere_bl_desoneracaoInss]
               ,[cere_vl_percentualINSSFaturamento]
               ,[cere_vl_percentualINSSFolha]
               ,[fili_cd_filial]
               ,[coco_cd_codigo])
            SELECT
                CAST(@codigoultimocr AS VARCHAR)
                ,@idempresa
               ,[cere_tx_Descricao]
               ,[cere_tx_Responsavel]
               ,[cere_tx_Endereco]
               ,[cere_cd_Estruturado]
               ,[cere_cd_UltNivel]
               ,[cere_tx_Tipo]
               ,[cere_cd_ControleImp]
               ,[cere_bl_AlmoxCentral]
               ,[cere_bl_ContrAlmoxarifado]
               ,[cere_nr_TamNivel]
               ,[cere_cd_EstrutSM]
               ,[cere_tx_numobra]
               ,[cere_tx_classe]
               ,[cere_tx_codrelacionamento]
               ,[cere_tx_status]
               ,[cere_tx_EmpObr]
               ,[line_cd_linhanegocio]
               ,[cere_vl_percentualFeriasPagas]
               ,[func_cd_gestor]
               ,[cere_vl_pis]
               ,[cere_vl_cofins]
               ,[cere_dt_datacriacao]
               ,[func_cd_diretor]
               ,[cere_bl_desoneracaoInss]
               ,[cere_vl_percentualINSSFaturamento]
               ,[cere_vl_percentualINSSFolha]
               ,[fili_cd_filial]
               ,[coco_cd_codigo]
        FROM
             [dbo].[CentroResultados]
        WHERE
             (cere_cd_Estruturado = @codigoestruturado) AND
             (empr_cd_Empresa = @empr_cd_Empresa_Origem)

        UPDATE Ultimos SET Ulti_cd_pcr = CAST(@codigoultimocr AS VARCHAR)
    END
END

GO
