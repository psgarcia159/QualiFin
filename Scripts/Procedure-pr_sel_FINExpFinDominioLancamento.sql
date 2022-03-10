-- USE [admfin_qualidados]
-- GO

/****** Object:  StoredProcedure [dbo].[pr_sel_FINExpFinDominioLancamento] ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
-- ======================================================================================================    
-- AUTHOR  		: Samuel Jesus    
-- CREATION DATE: 03/03/2020    
-- DESCRIPTION  : Exportação dos Lançamentos Contabéis para o Domínio    
-- TESTE  		: EXEC pr_sel_FINExpFinDominioLancamento '10/13/2019', '10/13/2019', 1   
-- Observação	: Alterado em 04/03/2022 por Paulo Garcia <paulo@interativabr.com>
--				  Correção da procedure, erro 8152, estouro da coluna Historico da tabela temporária #LANC
-- ======================================================================================================    
CREATE OR ALTER PROCEDURE [dbo].[pr_sel_FINExpFinDominioLancamento]
 (    
  @DAT_LANCAMENTO_INICIO  DATETIME,    
  @DAT_LANCAMENTO_FIM   DATETIME,    
  @COD_EMPRESA    INT    
 )    
AS    
BEGIN    
     
 SET NOCOUNT ON    
    
 CREATE TABLE #DUPLICA    
 (    
  CD_DUPLICA INT    
    
 )    
    
 INSERT INTO #DUPLICA VALUES (1)    
 INSERT INTO #DUPLICA VALUES (2)    
    
 CREATE TABLE #LANC(
 [ID]			INT IDENTITY(1,1),
  COD_NF   INT,
  COD_EMPRESA   INT,    
  NUM_LOTE   INT,    
  COD_LANCAMENTO  INT,    
  DAT_LANCAMENTO  DATETIME,    
  HISTORICO   VARCHAR(max),    
  CONTA_DEBITO  VARCHAR(7),    
  CONTA_CREDITO  VARCHAR(7),  
  CR_DEBITO   VARCHAR(20),
  CR_CREDITO   VARCHAR(20),
  VALOR_LANCAMENTO DECIMAL(18,2)    
 )    
  INSERT INTO #LANC( 
   [COD_NF],   
   [COD_EMPRESA],    
   [NUM_LOTE],    
   [COD_LANCAMENTO],    
   [DAT_LANCAMENTO],    
   [HISTORICO],    
   [CONTA_DEBITO],    
   [CONTA_CREDITO], 
   [CR_DEBITO],
   [CR_CREDITO], 
   [VALOR_LANCAMENTO])    
    SELECT    
     [COD_NF],
     [COD_EMPRESA],    
     [NUM_LOTE],    
     [COD_LANCAMENTO],    
     [DAT_LANCAMENTO],    
     [HISTORICO],    
     [CONTA_DEBITO],    
     [CONTA_CREDITO], 
     [CR_DEBITO],
     [CR_CREDITO],   
     [VALOR_LANCAMENTO]    
    FROM(    
     SELECT    
      nf.nofi_cd_notafiscal [COD_NF],
      Lancamentos.empr_cd_empresa [COD_EMPRESA],    
      Lancamentos.lanc_nr_Lote [NUM_LOTE],    
      Lancamentos.lanc_cd_Lanc [COD_LANCAMENTO],    
      Lancamentos.lanc_dt_data [DAT_LANCAMENTO],    
      Lancamentos.lanc_tx_Historico [HISTORICO],    
      debito.plco_cd_CodReduzido [CONTA_DEBITO],    
      credito.plco_cd_CodReduzido [CONTA_CREDITO],
      cr_debito.cere_cd_Estruturado [CR_DEBITO],
      cr_credito.cere_cd_Estruturado [CR_CREDITO],    
      Lancamentos.lanc_vl_valor [VALOR_LANCAMENTO]    
     FROM Lancamentos    
     LEFT JOIN PlanoContas credito ON credito.plco_cd_Conta = Lancamentos.plco_cd_Credito    
     LEFT JOIN PlanoContas debito ON debito.plco_cd_Conta = Lancamentos.plco_cd_Debito    
     INNER JOIN NotasFiscais nf ON nf.nofi_cd_notafiscal = Lancamentos.lanc_cd_OrigemFin and lanc_tx_Origem = 'FN'  
     LEFT JOIN CentroResultados AS cr_debito ON  cr_debito.cere_cd_Pcr = lancamentos.cere_cd_PcrDebitar
     LEFT JOIN CentroResultados AS cr_credito ON  cr_credito.cere_cd_Pcr = lancamentos.cere_cd_PcrCreditar
     WHERE nf.tido_cd_TipoDoc NOT IN (SELECT tido_cd_TipoDoc FROM TipoDocumentos WHERE tido_bl_docExpDominio = 1)    
     
     UNION     
    
     SELECT    
      nf.nofi_cd_notafiscal [COD_NF],
      Lancamentos.empr_cd_empresa [COD_EMPRESA],    
      Lancamentos.lanc_nr_Lote [NUM_LOTE],    
      Lancamentos.lanc_cd_Lanc [COD_LANCAMENTO],    
      Lancamentos.lanc_dt_data [DAT_LANCAMENTO],    
      Lancamentos.lanc_tx_Historico [HISTORICO],    
      debito.plco_cd_CodReduzido [CONTA_DEBITO],    
      credito.plco_cd_CodReduzido [CONTA_CREDITO],
      cr_debito.cere_cd_Estruturado [CR_DEBITO],
      cr_credito.cere_cd_Estruturado [CR_CREDITO],    
      Lancamentos.lanc_vl_valor [VALOR_LANCAMENTO]    
     FROM Lancamentos    
     LEFT JOIN PlanoContas credito ON credito.plco_cd_Conta = Lancamentos.plco_cd_Credito    
     LEFT JOIN PlanoContas debito ON debito.plco_cd_Conta = Lancamentos.plco_cd_Debito    
     INNER JOIN Duplicatas dupl ON dupl.dupl_cd_duplicata = Lancamentos.lanc_cd_OrigemFin    
      AND lanc_tx_Origem = 'FD'    
     LEFT JOIN NotasFiscais nf ON nf.nofi_nr_fatura = dupl.dupl_nr_fatura
	 LEFT JOIN TipoDocumentos td on td.tido_cd_TipoDoc = nf.tido_cd_TipoDoc
	 LEFT JOIN CentroResultados AS cr_debito ON  cr_debito.cere_cd_Pcr = lancamentos.cere_cd_PcrDebitar
     LEFT JOIN CentroResultados AS cr_credito ON  cr_credito.cere_cd_Pcr = lancamentos.cere_cd_PcrCreditar
	 WHERE td.tido_cd_TipoDoc NOT IN (101, 140)

     UNION    
    
     SELECT    
      nf.nofi_cd_notafiscal [COD_NF],
      Lancamentos.empr_cd_empresa [COD_EMPRESA],    
      Lancamentos.lanc_nr_Lote [NUM_LOTE],    
      Lancamentos.lanc_cd_Lanc [COD_LANCAMENTO],    
      Lancamentos.lanc_dt_data [DAT_LANCAMENTO],    
      Lancamentos.lanc_tx_Historico [HISTORICO],    
      debito.plco_cd_CodReduzido [CONTA_DEBITO],    
      credito.plco_cd_CodReduzido [CONTA_CREDITO], 
      cr_debito.cere_cd_Estruturado [CR_DEBITO],
      cr_credito.cere_cd_Estruturado [CR_CREDITO],   
      Lancamentos.lanc_vl_valor [VALOR_LANCAMENTO]    
     FROM Lancamentos    
     LEFT JOIN PlanoContas credito ON credito.plco_cd_Conta = Lancamentos.plco_cd_Credito    
     LEFT JOIN PlanoContas debito ON debito.plco_cd_Conta = Lancamentos.plco_cd_Debito    
		LEFT JOIN Duplicatas dupl ON dupl.dupl_cd_duplicata = Lancamentos.lanc_cd_OrigemFin    
		LEFT JOIN NotasFiscais nf ON nf.nofi_nr_fatura = dupl.dupl_nr_fatura  
		LEFT JOIN TipoDocumentos td on td.tido_cd_TipoDoc = nf.tido_cd_TipoDoc
		LEFT JOIN CentroResultados AS cr_debito ON  cr_debito.cere_cd_Pcr = lancamentos.cere_cd_PcrDebitar
     LEFT JOIN CentroResultados AS cr_credito ON  cr_credito.cere_cd_Pcr = lancamentos.cere_cd_PcrCreditar  
     WHERE NOT lanc_tx_Origem IN ('FN','FD') AND td.tido_cd_TipoDoc NOT IN (101, 140)  
    ) LANC_TEMP    
    WHERE (LANC_TEMP.DAT_LANCAMENTO >= @DAT_LANCAMENTO_INICIO AND LANC_TEMP.DAT_LANCAMENTO <= @DAT_LANCAMENTO_FIM)    
     AND LANC_TEMP.COD_EMPRESA = @COD_EMPRESA    
       
   INSERT INTO #LANC(
   	[COD_NF],
    [COD_EMPRESA],    
    [NUM_LOTE],    
    [COD_LANCAMENTO],    
    [DAT_LANCAMENTO],    
    [HISTORICO],    
    [CONTA_DEBITO],    
    [CONTA_CREDITO],    
    [VALOR_LANCAMENTO])    
     SELECT    
      [COD_NF],
      [COD_EMPRESA],    
      [NUM_LOTE],    
      [COD_LANCAMENTO],    
      [DAT_LANCAMENTO],    
      [HISTORICO],    
      CASE #DUPLICA.CD_DUPLICA    
       WHEN 1 THEN [CONTA_DEBITO]    
      END [CONTA_DEBITO],    
      CASE #DUPLICA.CD_DUPLICA    
       WHEN 2 THEN [CONTA_CREDITO]    
      END [CONTA_CREDITO],    
      [VALOR_LANCAMENTO]    
     FROM #LANC, #DUPLICA    
     WHERE #LANC.CONTA_CREDITO IS NOT NULL AND #LANC.CONTA_DEBITO IS NOT NULL    
    
    DELETE FROM #LANC WHERE #LANC.CONTA_CREDITO IS NOT NULL AND #LANC.CONTA_DEBITO IS NOT NULL      

	--SELECT
	--	*
	--FROM #LANC WHERE DAT_LANCAMENTO = '02/11/2020' ORDER BY 2, 3, 4


	--SELECT 
	--	COALESCE(D.COD_EMPRESA, C.COD_EMPRESA) COD_EMPRESA, 
	--	COALESCE(D.NUM_LOTE, C.NUM_LOTE) NUM_LOTE, 
	--	COALESCE(D.DAT_LANCAMENTO, C.DAT_LANCAMENTO) DAT_LANCAMENTO, 
	--	ISNULL(D.DEBITO, 0.00) DEBITO,
	--	ISNULL(C.CREDITO, 0.00) CREDITO,
	--	ISNULL(D.DEBITO, 0.00) - 		ISNULL(C.CREDITO, 0.00) DIF
	--FROM 
	--(
	--	SELECT COD_EMPRESA, NUM_LOTE, DAT_LANCAMENTO, SUM(VALOR_LANCAMENTO) DEBITO FROM #LANC WHERE NOT CONTA_DEBITO IS NULL GROUP BY COD_EMPRESA, NUM_LOTE, DAT_LANCAMENTO
	--) D
	--FULL OUTER JOIN 
	--(
	--	SELECT COD_EMPRESA, NUM_LOTE, DAT_LANCAMENTO, SUM(VALOR_LANCAMENTO) CREDITO FROM #LANC WHERE NOT CONTA_CREDITO IS NULL GROUP BY COD_EMPRESA, NUM_LOTE, DAT_LANCAMENTO
	--) C ON D.COD_EMPRESA = C.COD_EMPRESA AND D.NUM_LOTE = C.NUM_LOTE AND D.DAT_LANCAMENTO = C.DAT_LANCAMENTO
	
	--WHERE ISNULL(D.DEBITO, 0.00) <> ISNULL(C.CREDITO, 0.00) 


	UPDATE #LANC 
	SET #LANC.VALOR_LANCAMENTO = L.VALOR_LANCAMENTO + DIF.DIF
	FROM #LANC L
	INNER JOIN 
	(
		SELECT 
			COALESCE(D.COD_EMPRESA, C.COD_EMPRESA) COD_EMPRESA, 
			COALESCE(D.NUM_LOTE, C.NUM_LOTE) NUM_LOTE, 
			COALESCE(D.DAT_LANCAMENTO, C.DAT_LANCAMENTO) DAT_LANCAMENTO, 
			ISNULL(D.DEBITO, 0.00) DEBITO,
			ISNULL(C.CREDITO, 0.00) CREDITO,
			ISNULL(D.DEBITO, 0.00) - 		ISNULL(C.CREDITO, 0.00) DIF
		FROM 
		(
			SELECT COD_EMPRESA, NUM_LOTE, DAT_LANCAMENTO, SUM(VALOR_LANCAMENTO) DEBITO FROM #LANC WHERE NOT CONTA_DEBITO IS NULL GROUP BY COD_EMPRESA, NUM_LOTE, DAT_LANCAMENTO
		) D
		FULL OUTER JOIN 
		(
			SELECT COD_EMPRESA, NUM_LOTE, DAT_LANCAMENTO, SUM(VALOR_LANCAMENTO) CREDITO FROM #LANC WHERE NOT CONTA_CREDITO IS NULL GROUP BY COD_EMPRESA, NUM_LOTE, DAT_LANCAMENTO
		) C ON D.COD_EMPRESA = C.COD_EMPRESA AND D.NUM_LOTE = C.NUM_LOTE AND D.DAT_LANCAMENTO = C.DAT_LANCAMENTO
	
		WHERE ISNULL(D.DEBITO, 0.00) <> ISNULL(C.CREDITO, 0.00) 
	) DIF ON DIF.COD_EMPRESA = L.COD_EMPRESA AND DIF.NUM_LOTE = L.NUM_LOTE AND DIF.DAT_LANCAMENTO = L.DAT_LANCAMENTO
	WHERE
	 NOT L.CONTA_CREDITO IS NULL 
	 AND L.COD_LANCAMENTO = (SELECT  MIN(COD_LANCAMENTO) FROM #LANC WHERE  NOT CONTA_CREDITO IS NULL AND  #LANC.COD_EMPRESA = L.COD_EMPRESA  AND #LANC.NUM_LOTE = L.NUM_LOTE AND #LANC.DAT_LANCAMENTO = L.DAT_LANCAMENTO)


	
	
	
	--SELECT 
	--	COALESCE(D.COD_EMPRESA, C.COD_EMPRESA) COD_EMPRESA, 
	--	COALESCE(D.NUM_LOTE, C.NUM_LOTE) NUM_LOTE, 
	--	COALESCE(D.DAT_LANCAMENTO, C.DAT_LANCAMENTO) DAT_LANCAMENTO, 
	--	ISNULL(D.DEBITO, 0.00) DEBITO,
	--	ISNULL(C.CREDITO, 0.00) CREDITO,
	--	ISNULL(D.DEBITO, 0.00) - 		ISNULL(C.CREDITO, 0.00) DIF
	--FROM 
	--(
	--	SELECT COD_EMPRESA, NUM_LOTE, DAT_LANCAMENTO, SUM(VALOR_LANCAMENTO) DEBITO FROM #LANC WHERE NOT CONTA_DEBITO IS NULL GROUP BY COD_EMPRESA, NUM_LOTE, DAT_LANCAMENTO
	--) D
	--FULL OUTER JOIN 
	--(
	--	SELECT COD_EMPRESA, NUM_LOTE, DAT_LANCAMENTO, SUM(VALOR_LANCAMENTO) CREDITO FROM #LANC WHERE NOT CONTA_CREDITO IS NULL GROUP BY COD_EMPRESA, NUM_LOTE, DAT_LANCAMENTO
	--) C ON D.COD_EMPRESA = C.COD_EMPRESA AND D.NUM_LOTE = C.NUM_LOTE AND D.DAT_LANCAMENTO = C.DAT_LANCAMENTO
	
	--WHERE ISNULL(D.DEBITO, 0.00) <> ISNULL(C.CREDITO, 0.00) 

	SELECT * FROM #LANC

	DROP TABLE #LANC    
	DROP TABLE #DUPLICA    
END






GO


