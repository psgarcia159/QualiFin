-- USE [<nome_do_banco>]
-- GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

------------------------------------------------------------------------------------------------------
-- Alteração do COLLATE default do banco de dados. Só executar se extremamente necessário.
-- Descomentar as linhas abaixo e substituir o [<nome_do_banco>] e o [<nome_da_collation>]
-- O [<nome_collation>] pode ser 'SQL_Latin1_General_CP1_CI_AS' ou 'Latin1_General_CI_AS' para versões
-- mais recentes de SQL Server (ou qualquer outra suportada pelo MS SQL Server)
------------------------------------------------------------------------------------------------------
--USE master;
--GO

--ALTER DATABASE [<nome_do_banco>] SET SINGLE_USER WITH ROLLBACK IMMEDIATE;
--ALTER DATABASE [<nome_do_banco>] COLLATE [<nome_da_collation>];
--ALTER DATABASE [<nome_do_banco>] SET MULTI_USER;
--GO
