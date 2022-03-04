-- USE [admfin_qualidados_prod]
-- GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

-- ======================================================================================================  
-- AUTHOR  		: Samuel Jesus  
-- CREATION DATE: 03/03/2020 
-- DESCRIPTION 	: Exportação dos Lançamentos Contabéis para o Domínio  
-- TEST   		: EXEC pr_sel_FINExpFinDominioRateio2 338089, '1234567'
-- OBS.			: Alterado em 23/02/2022 por Paulo Garcia <paulo@interativabr.com>
--				  Inclusão de parâmetro para seleção por contas contábeis além da NF, para rateio p/conta
-- ======================================================================================================  
CREATE OR ALTER PROCEDURE [dbo].[pr_sel_FINExpFinDominioRateio2]  
(  
 @COD_NF    INT,
 @CNT_CTB   VARCHAR(7)
)  
  
AS  
BEGIN  
  
 SET NOCOUNT ON  
   
 CREATE TABLE #RATEIO(  
  ID    INT IDENTITY(1,1),  
  NF    VARCHAR(7),  
  COD_EMPRESA  INT,  
  COD_NF   INT,  
  DAT_ENTRADA  DATETIME,  
  DAT_EMISSAO  DATETIME,  
  CR_DEBITO  VARCHAR(20),  
  CR_CREDITO  VARCHAR(20),
  CT_CONTABIL VARCHAR(20),
  VALOR_RATEIO DECIMAL(18,2),  
  VALOR_NF  DECIMAL(18,2)  
 )  
  
 INSERT INTO #RATEIO(  
  [NF],  
  [COD_EMPRESA],  
  [COD_NF],  
  [DAT_ENTRADA],  
  [DAT_EMISSAO],  
  [CR_DEBITO],  
  [CR_CREDITO],
  [CT_CONTABIL],
  [VALOR_RATEIO],  
  [VALOR_NF])  
 SELECT  
  [NF],  
  [COD_EMPRESA],  
  [COD_NF],  
  [DAT_ENTRADA],  
  [DAT_EMISSAO],  
  [CR_DEBITO],  
  [CR_CREDITO], 
  [CT_CONTABIL],
  [VALOR_RATEIO],  
  [VALOR_NF]  
 FROM(    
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
   PlanoContas.plco_cd_CodReduzido [CT_CONTABIL],
   CONVERT(DECIMAL(18,2), Distribuicao.dist_vl_valor) [VALOR_RATEIO],  
   CONVERT(DECIMAL(18,2), NotasFiscais.nofi_vl_valor) [VALOR_NF]  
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
    AND NotasFiscais.nofi_cd_notafiscal = @COD_NF
 )RATEIO  
  
 DECLARE @VALOR_RATEIO DECIMAL(18,2)  
 DECLARE @SUM_RATEIO  DECIMAL(18,2)  
 DECLARE @VALOR_NF  DECIMAL(18,2)  
  
 DECLARE RATEIO_CURSOR CURSOR FOR  
 SELECT  
  [VALOR_RATEIO],  
  SUM([VALOR_RATEIO]) OVER(PARTITION BY [COD_NF]) AS [SUM_RATEIO],  
  [VALOR_NF]  
 FROM #RATEIO  
  
 OPEN RATEIO_CURSOR    
    
 FETCH NEXT FROM RATEIO_CURSOR INTO @VALOR_RATEIO, @SUM_RATEIO, @VALOR_NF  
   
 DECLARE @DIF DECIMAL(18,2)  
  
 SET @DIF = @VALOR_NF - @SUM_RATEIO  
  UPDATE #RATEIO SET VALOR_RATEIO = VALOR_RATEIO + @DIF WHERE ID = 1  
  
 CLOSE RATEIO_CURSOR;    
 DEALLOCATE RATEIO_CURSOR;   
  
 SELECT * FROM #RATEIO Where CT_CONTABIL = @CNT_CTB
  
 DROP TABLE #RATEIO  
END
GO


