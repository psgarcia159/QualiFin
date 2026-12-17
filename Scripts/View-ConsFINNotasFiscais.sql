-- USE [<nome_do_banco>]
-- GO

/****** Objeto:  View [dbo].[ConsFINNotasFiscais]    Data do Script: 22/06/2026 10:12:54 ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

------------------------------------------------------------------------------------------------------
-- Atualização da View ConsFINNotasFiscais
------------------------------------------------------------------------------------------------------
CREATE OR ALTER VIEW [dbo].[ConsFINNotasFiscais]
AS
SELECT
      dbo.NotasFiscais.nofi_cd_notafiscal,
      dbo.NotasFiscais.focl_cd_FornCli,
      dbo.NotasFiscais.tido_cd_TipoDoc,
      dbo.NotasFiscais.nofi_nr_documento,
      dbo.NotasFiscais.nofi_tx_serie,
      dbo.NotasFiscais.nofi_dt_entrada,
      dbo.NotasFiscais.nofi_dt_emissao,
      dbo.NotasFiscais.nofi_tx_historico,
      dbo.NotasFiscais.nofi_vl_valor,
      dbo.NotasFiscais.nofi_tx_contabil,
      dbo.NotasFiscais.nofi_tx_estorno,
      dbo.NotasFiscais.nofi_tx_controle,
      dbo.NotasFiscais.nofi_tx_TipoMov,
      dbo.NotasFiscais.nofi_tx_distribuir,
      dbo.NotasFiscais.nofi_nr_fatura,
      dbo.NotasFiscais.nofi_tx_TipoFatura,
      dbo.NotasFiscais.empr_cd_empresa,
      dbo.NotasFiscais.nofi_tx_PendEstoque,
      dbo.NotasFiscais.nofi_cd_NotaGlosaDev,
      dbo.NotasFiscais.nofi_nr_TituloCapi,
      dbo.NotasFiscais.nofi_dt_emissaofatura,
      dbo.NotasFiscais.nofi_nr_DocSubstituido,
      dbo.NotasFiscais.nofi_tx_OrigemQualiFat,
      dbo.NotasFiscais.cofa_cd_Codigo,
      dbo.FornClientes.focl_tx_Fantasia,
      dbo.FornClientes.focl_tx_Tipo,
      dbo.FornClientes.focl_tx_RazaoSocial,
      dbo.TipoDocumentos.tido_tx_Descricao,
      dbo.TipoDocumentos.tido_tx_Sigla,
      dbo.TipoDocumentos.tido_tx_Nec,
      dbo.FornClientes.focl_tx_Endereco,
      dbo.FornClientes.focl_tx_Bairro,
      dbo.FornClientes.focl_tx_Cidade,
      dbo.FornClientes.focl_tx_Estado,
      dbo.FornClientes.focl_tx_Cep,
      dbo.FornClientes.focl_tx_Fone,
      dbo.FornClientes.focl_tx_Fax,
      dbo.FornClientes.focl_tx_CgcCpf,
      dbo.TipoDocumentos.tido_tx_PrestContas,
      CASE dbo.NotasFiscais.nofi_tx_Status
          WHEN 'P'    THEN 'Previsto'
          WHEN 'C'    THEN 'Compromissado'
          WHEN 'R'    THEN 'Realizado'
          WHEN 'E1'   THEN 'Extraviada - Roubo'
          WHEN 'E2'   THEN 'Extraviada - Perda'
          WHEN 'E3'   THEN 'Extraviada - Acidentes'
          WHEN 'E9'   THEN 'Extraviada - Outros'
          WHEN 'X4'   THEN 'Cancelada - Rasura'
          WHEN 'X5'   THEN 'Cancelada - Erro Preenchimento'
          WHEN 'X6'   THEN 'Cancelada - Findo Prazo Validade'
          WHEN 'X7'   THEN 'Cancelada - Fora da Sequência'
          WHEN 'X8'   THEN 'Cancelada - Outros'
          WHEN 'X'    THEN 'Cancelado'
      END                                                 AS nofi_tx_Status,
      CASE dbo.NotasFiscais.nofi_tx_tipomov
          WHEN 'E'    THEN dbo.NotasFiscais.nofi_vl_valor
      END                                                 AS Entrada,
      CASE dbo.NotasFiscais.nofi_tx_tipomov
          WHEN 'S'    THEN dbo.NotasFiscais.nofi_vl_valor
      END                                                 AS Saida,
      CASE dbo.NotasFiscais.nofi_tx_Contabil
          WHEN 'S'    THEN 'Sim'
          WHEN 'N'    THEN 'Nao'
      END                                                 AS Exporta,
      CASE dbo.NotasFiscais.nofi_tx_Estorno
          WHEN 'S'    THEN 'Sim'
          WHEN 'N'    THEN 'Nao'
      END                                                 AS Estorno,
      CASE dbo.NotasFiscais.nofi_tx_PendEstoque
          WHEN 'N'    THEN 'Normal'
          WHEN 'P'    THEN 'Pendente'
      END                                                 AS Estoque,
      dbo.NotasFiscais.nofi_nr_provisao                   AS Provisao,
      func_cd_operador GestorContrato,
      dbo.NotasFiscais.nofi_tx_Status                     AS Status,
      nfce_tx_OutrosMotivos Motivo,
      nofi_bl_Sigiloso,
      nfce_dt_cancelamento,
      dbo.NotasFiscais.nofi_nr_chamado
 FROM dbo.NotasFiscais
 LEFT OUTER JOIN dbo.TipoDocumentos     ON dbo.NotasFiscais.tido_cd_TipoDoc         = dbo.TipoDocumentos.tido_cd_TipoDoc
 LEFT OUTER JOIN dbo.FornClientes       ON dbo.NotasFiscais.focl_cd_FornCli         = dbo.FornClientes.focl_cd_FornCli
 LEFT JOIN       ContratosFATS          ON ContratosFATS.cofa_cd_Codigo             = NotasFiscais.cofa_cd_codigo
 LEFT JOIN       NFCanceladaExtraviada  ON NFCanceladaExtraviada.nofi_cd_notafiscal = NotasFiscais.nofi_cd_notafiscal

GO
