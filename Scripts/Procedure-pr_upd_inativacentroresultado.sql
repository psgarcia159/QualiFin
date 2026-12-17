-- USE [<nome_do_banco>]
--GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

------------------------------------------------------------------------------------------------------
-- Author        : Jessica Cardoso
-- Creation Date : 17/08/2021
-- Description   : inativação de centro de resultados
------------------------------------------------------------------------------------------------------
CREATE OR ALTER PROCEDURE [dbo].[pr_upd_inativacentroresultado]
(
 @codigoestruturado 		NVARCHAR(20),
 @listaempresas 			NVARCHAR(MAX),
 @empr_cd_Empresa_Origem 	INT
)
AS
BEGIN
 DECLARE @empresas 			as NVARCHAR(MAX)
 DECLARE @idempresa 		as NVARCHAR(MAX)
 DECLARE @posicaoseparador 	as integer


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
  UPDATE CentroResultados SET cere_tx_status = 'I'
  WHERE cere_cd_Estruturado = @codigoestruturado
  AND empr_cd_Empresa = @idempresa
 END
END

GO
