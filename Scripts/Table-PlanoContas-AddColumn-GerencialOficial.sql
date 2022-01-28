--
-- Job para alteração da tabela [dbo].[PlanoContas], incluindo coluna para tipificar
-- as contas contábeis como Gerenciais ou Oficiais, inicializando as contas como 'O'
------------------------------------------------------------------------------------
-- USE [admfin_qualidados_prod]
-- GO

ALTER TABLE [dbo].[PlanoContas] 
	ADD [plco_tx_GerencialOficial] [VARCHAR](1) NOT NULL
	DEFAULT 'O'
GO

