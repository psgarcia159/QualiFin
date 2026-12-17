-- USE [<nome_do_banco>]
-- GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

------------------------------------------------------------------------------------------------------
--  DATA:       21/06/2026
--  AUTOR:      Paulo Sérgio Garcia
--  EXEMPLO:    EXECUTE sp_fix_db_collation
------------------------------------------------------------------------------------------------------
CREATE OR ALTER PROCEDURE [dbo].[sp_fix_db_collation]
AS
BEGIN

    SET NOCOUNT ON

    -- Step 1: Declare variables
    ---------------------------------------------------------------------------
    DECLARE @TargetCollation    NVARCHAR(128),
            @SQL                NVARCHAR(MAX),
            @SchemaName         NVARCHAR(128),
            @TableName          NVARCHAR(128),
            @ColumnName         NVARCHAR(128),
            @MaxLength          INT,
            @IsNullable         INT,
            @DataType           NVARCHAR(128),
            @Collation          NVARCHAR(128),
            @Message            NVARCHAR(MAX),
            @ErrorMessage       NVARCHAR(MAX),
            @ErrorNumber        INT,
            @ErrorSeverity      INT,
            @ErrorState         INT


    -- Step 2: Find Database collation
    ---------------------------------------------------------------------------
    SET @TargetCollation = (SELECT CONVERT(NVARCHAR(128), DATABASEPROPERTYEX(DB_NAME(), 'Collation')))

    SET @Message = N'Default Database Collation: ' + @TargetCollation
    RAISERROR(@Message, 0, 1) WITH NOWAIT


    -- Step 3: Define a Cursor
    ---------------------------------------------------------------------------
    DECLARE ColumnList CURSOR FOR
        SELECT
             s.name             AS SchemaName,
             t.name             AS TableName,
             c.name             AS ColumnName,
             c.max_length       AS MaxLength,
             c.is_nullable      AS IsNullable,
             d.name             AS DataType,
             c.collation_name   AS Collation
        FROM sys.columns c
        JOIN sys.tables  t ON c.object_id      = t.object_id
        JOIN sys.schemas s ON t.schema_id      = s.schema_id
        JOIN sys.types   d ON c.system_type_id = d.system_type_id
                          AND c.user_type_id   = d.user_type_id
        WHERE d.name IN ('varchar', 'nvarchar', 'char', 'nchar', 'text')
          AND c.collation_name is not null
          AND c.collation_name <> @TargetCollation
          AND t.is_ms_shipped  =  0
		  AND t.name NOT IN ('dtproperties', 'sysdiagrams')
        --AND t.name           =  @TableName
        ORDER BY s.name, t.name, c.name


    -- Step 4: Open the cursor, fetch records into variables and process them
    ---------------------------------------------------------------------------
    OPEN ColumnList

    FETCH NEXT FROM ColumnList INTO @SchemaName, @TableName, @ColumnName, @MaxLength, @IsNullable, @DataType, @Collation

    WHILE @@FETCH_STATUS = 0
    BEGIN

        SET @Message = N'Processando a alteração da coluna ' + QUOTENAME(@SchemaName) + '.' + QUOTENAME(@TableName) + '.' + QUOTENAME(@ColumnName) + ' ...'
        RAISERROR(@Message, 0, 1) WITH NOWAIT

        BEGIN TRY

            SELECT @SQL = 'ALTER TABLE ' + QUOTENAME(@SchemaName) + '.' + QUOTENAME(@TableName) +
               ' ALTER COLUMN ' + QUOTENAME(@ColumnName) + ' ' + @DataType +
               CASE
                   WHEN @MaxLength = -1 THEN '(MAX)'
                   WHEN @DataType IN ('NVARCHAR', 'NCHAR') THEN '(' + CAST(@MaxLength / 2 AS VARCHAR(10)) + ')'
				   WHEN @DataType = 'TEXT' THEN ''
                   ELSE '(' + CAST(@MaxLength AS VARCHAR(10)) + ')'
               END +
               ' COLLATE ' + @TargetCollation + ' ' +
               CASE WHEN @IsNullable = 1 THEN 'NULL'
                    ELSE 'NOT NULL'
               END +
               ';' + CHAR(13)

            -- Step 4.a: Review the statements generated
            PRINT @SQL;

            -- Step 4.b: Uncomment the line below only when you are ready to execute
            EXEC sp_executesql @SQL;

        END TRY

        BEGIN CATCH

            SELECT @ErrorNumber   = ERROR_NUMBER(),
                   @ErrorMessage  = ERROR_MESSAGE(),
                   @ErrorSeverity = ERROR_SEVERITY(),
                   @ErrorState    = ERROR_STATE()

            SET @Message = N'A alteração da coluna ' + QUOTENAME(@SchemaName) + '.' + QUOTENAME(@TableName) + '.' + QUOTENAME(@ColumnName) + ' apresentou erro na execução do SQL (%d | %s)' + CHAR(13)
            RAISERROR(@Message, @ErrorSeverity, @ErrorState, @ErrorNumber, @ErrorMessage) WITH NOWAIT

        END CATCH

        FETCH NEXT FROM ColumnList INTO @SchemaName, @TableName, @ColumnName, @MaxLength, @IsNullable, @DataType, @Collation

    END

    -- Step 5: Close and release the cursor
    ---------------------------------------------------------------------------
    CLOSE ColumnList

    DEALLOCATE ColumnList

END

GO
