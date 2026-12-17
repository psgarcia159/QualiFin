-- USE [<nome_do_banco>]
-- GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

SELECT 
       t.name               AS NomeTabela,
       c.name               AS NomeColuna,
       c.collation_name     AS Collation,
       tp.name              AS NomeTipoDado,
       tp.system_type_id    AS IDTipoSistema,
       c.max_length         AS Tamanho,
       case
            when c.is_nullable = 1 then 'NULL'
            else 'NOT NULL'
       end                  AS Restricao
  FROM sys.tables t
       INNER JOIN sys.columns c ON t.object_id       = c.object_id
       INNER JOIN sys.types  tp ON c.system_type_id  = tp.system_type_id 
                               AND tp.system_type_id = tp.user_type_id
 WHERE c.collation_name IS NOT NULL
 ORDER BY 1, 2
GO
