-- USE [<nome_do_banco>]
-- GO
  
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

------------------------------------------------------------------------------------------------------
-- Correção da tabelas de Rotinas e Habilitações para a tela de CRs X CCs
------------------------------------------------------------------------------------------------------
INSERT INTO [dbo].[Rotinas] (
    [roti_tx_Programa],
    [roti_tx_Ordem],
    [roti_tx_Classificacao],
    [roti_tx_Descricao],
    [roti_tx_Modulo]
)
SELECT 'FrmAssociaCRxCC',
       '1',
       'Manutenção',
       'Associar CRs as Contas Contábeis',
       'QualiFin'
 WHERE NOT EXISTS (
    SELECT 1 
      FROM [dbo].[Rotinas] 
     WHERE [roti_tx_Programa]      = 'FrmAssociaCRxCC'
	   AND [roti_tx_Ordem]         = '1'
	   AND [roti_tx_Classificacao] = 'Manutenção'
	   AND [roti_tx_Modulo]        = 'QualiFin'
);
GO

WITH Operador (OperadorId) AS (
	SELECT TOP (1) [func_cd_Operador]
	  FROM [dbo].[Funcionarios]
	 WHERE [func_tx_Nome]   LIKE 'Suporte%'
	    OR [func_tx_Funcao] LIKE 'Adm. Sistemas%'
)
INSERT INTO [dbo].[Habilitacoes] (
    [func_cd_Operador],
    [roti_tx_Programa],
    [roti_tx_Ordem],
    [habi_bl_Habilitado]
)
SELECT OperadorId,
	   'FrmAssociaCRxCC',
	   '1',
	   'S'
  FROM Operador
 WHERE NOT EXISTS (
    SELECT 1
	  FROM [dbo].[Habilitacoes]
	 WHERE [func_cd_Operador] = OperadorId
	   AND [roti_tx_Programa] = 'FrmAssociaCRxCC'
	   AND [roti_tx_Ordem]    = '1'	
);	
GO
