-- USE [<nome_do_banco>]
-- GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

/*
------------------------------------------------------------------------------------------------------
	DATA:		21/06/2026
	AUTOR: 		Paulo Sérgio Garcia
	EXEMPLO: 	EXECUTE sp_fix_db_collation1
------------------------------------------------------------------------------------------------------
*/

CREATE OR ALTER PROCEDURE [dbo].[sp_fix_db_collation]
AS
BEGIN

	SET NOCOUNT ON

	--	1.: Declaração de variáveis
	---------------------------------------------------------------------------
	DECLARE @TargetCollation    NVARCHAR(128),
			@SQL                NVARCHAR(MAX),
			@SchemaName		    NVARCHAR(128),
			@TableName		    NVARCHAR(128),
			@Message			NVARCHAR(MAX),
			@ErrorMessage 		NVARCHAR(4000),
			@ErrorNumber		INT,
			@ErrorSeverity 		INT,
			@ErrorState			INT


	-- 	2.: Carrega a collation do banco (default)
	---------------------------------------------------------------------------
	SET @TargetCollation = (SELECT CONVERT(NVARCHAR(128), DATABASEPROPERTYEX(DB_NAME(), 'Collation')))
	
	SET @Message = N'Default Database Collation: ' + @TargetCollation + CHAR(13)
	RAISERROR(@Message, 0, 1) WITH NOWAIT


	--  3.: Definição do cursor de tabelas
	---------------------------------------------------------------------------
	DECLARE TableList CURSOR FOR
		SELECT 
			 s.name        AS SchemaName,
			 t.name        AS TableName
		FROM sys.columns c
		JOIN sys.tables  t ON c.object_id = t.object_id
		JOIN sys.schemas s ON t.schema_id = s.schema_id
		WHERE c.collation_name is not null
		  AND c.collation_name <> @TargetCollation
		  AND t.is_ms_shipped  =  0
		  AND t.name NOT IN ('dtproperties', 'sysdiagrams')
		ORDER BY s.name, t.name
		
		
	-- 	4.: Abre o cursor, move o resultado do Select (linha a linha) para as
	-- 		variáveis ​​e processa a alteração das tabelas
	---------------------------------------------------------------------------
	OPEN TableList

	FETCH NEXT FROM TableList INTO @SchemaName, @TableName

	WHILE @@FETCH_STATUS = 0
	BEGIN

		SET @Message = N'Processando a alteração da tabela ' + QUOTENAME(@SchemaName) + '.' + QUOTENAME(@TableName) + ' ...' + CHAR(13)
		RAISERROR(@Message, 0, 1) WITH NOWAIT

		BEGIN TRY 
			
			-- 	4.1: Desabilitar Constraints e Triggers
			SET @SQL = 'ALTER TABLE ' + QUOTENAME(@SchemaName) + '.' + QUOTENAME(@TableName) + ' NOCHECK CONSTRAINT ALL;' + CHAR(13) +
					   'ALTER TABLE ' + QUOTENAME(@SchemaName) + '.' + QUOTENAME(@TableName) + ' DISABLE TRIGGER ALL;' + CHAR(13)

			-- 	4.2: Realizar Alteração na Tabela
			SELECT @SQL += 'ALTER TABLE '   + QUOTENAME(SchemaName) + '.' + QUOTENAME(TableName) + 
						   ' ALTER COLUMN ' + QUOTENAME(ColumnName) + ' ' + DataType + 
						   CASE 
							   WHEN MaxLength = -1 THEN '(MAX)'
							   WHEN DataType IN ('NVARCHAR', 'NCHAR') THEN '(' + CAST(MaxLength / 2 AS VARCHAR(10)) + ')'
							   ELSE '(' + CAST(MaxLength AS VARCHAR(10)) + ')'
						   END + 
						   ' COLLATE ' + @TargetCollation + ' ' + 
						   CASE 
								WHEN IsNullable = 1 THEN 'NULL'
								ELSE 'NOT NULL' 
						   END + 
						   ';' + CHAR(13)
			FROM (
				SELECT 
					 s.name          AS SchemaName,
					 t.name          AS TableName,
					 c.name          AS ColumnName,
					 c.max_length    AS MaxLength,
					 c.is_nullable   AS IsNullable,
					 d.name          AS DataType
				FROM sys.columns  c
				JOIN sys.tables   t  ON c.object_id      = t.object_id
				JOIN sys.schemas  s  ON t.schema_id      = s.schema_id
				JOIN sys.types    d  ON c.system_type_id = d.system_type_id 
								    AND c.user_type_id   = d.user_type_id
				WHERE d.name IN ('varchar', 'nvarchar', 'char', 'nchar')
				  AND c.collation_name <> @TargetCollation
				  AND t.is_ms_shipped  =  0
				  AND s.name           =  @SchemaName
				  AND t.name           =  @TableName
			) AS ColumnList

			-- 	4.3: Habilitar Novamente as Constraints e Triggers
			SET @SQL += 'ALTER TABLE ' + QUOTENAME(@SchemaName) + '.' + QUOTENAME(@TableName) + ' WITH CHECK CHECK CONSTRAINT ALL;' + CHAR(13) +
						'ALTER TABLE ' + QUOTENAME(@SchemaName) + '.' + QUOTENAME(@TableName) + ' ENABLE TRIGGER ALL;' + CHAR(13)

			--  4.4: Revisar as declarações geradas
			PRINT @SQL;

			--  4.5: Remover o comentário da linha abaixo, quando estiver pronto para executar
			--EXEC sp_executesql @SQL;
 
		END TRY  

		BEGIN CATCH
		
			SELECT @ErrorNumber   = ERROR_NUMBER(),
				   @ErrorMessage  = ERROR_MESSAGE(),  
				   @ErrorSeverity = ERROR_SEVERITY(),  
				   @ErrorState    = ERROR_STATE()  
						
			SET @Message = N'A alteração da tabela ' + QUOTENAME(@SchemaName) + '.' + QUOTENAME(@TableName) + ' apresentou erro na execução do SQL (%d | %s)' + CHAR(13)
			RAISERROR(@Message, @ErrorSeverity, @ErrorState, @ErrorNumber, @ErrorMessage) WITH NOWAIT
				   
		END CATCH 

		FETCH NEXT FROM TableList INTO @SchemaName, @TableName

	END
	
	-- Step 5: Close and release the cursor
	---------------------------------------------------------------------------
	CLOSE TableList
	
	DEALLOCATE TableList

END

GO

--EXECUTE sp_fix_db_collation