USE [admfin_qualidados_prod]
GO

DROP PROCEDURE [dbo].[sp_get_formula]
GO

/****** Object:  StoredProcedure [dbo].[sp_get_formula]    Script Date: 30/10/2021 19:45:20 ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

/*
------------------------------------------------------------------------------------------------------
	DATA:		28/10/2021
	AUTOR: 		Paulo Sérgio Garcia
	EXEMPLO: 	EXEC sp_get_formula 24
				EXEC sp_get_formula @pldi_cd_codigo = 24					
------------------------------------------------------------------------------------------------------
*/

CREATE PROCEDURE [dbo].[sp_get_formula]
(
	@pldi_cd_codigo		INT
)     

AS
BEGIN

	--
	-- Seleciona e separa os argumentos das operações (um argumento por linha), gerando 
	-- uma tabela temporária que será devolvida com pivot
	---------------------------------------------------------------------------------------
	SELECT Id,
		   REPLACE(Items, ',', '.')									 AS Items,
		   ROW_NUMBER() OVER(PARTITION BY Id ORDER BY (SELECT NULL)) AS RN
	INTO #TAB_TMP_04
	FROM (
			SELECT itpd_cd_estruturado	AS Id,
				   itpf_formula_tx		AS Value
			FROM ItensPDiversos
				JOIN
				ItensPDiversos_Formula
				ON ItensPDiversos_Formula.itpd_cd_item = ItensPDiversos.itpd_cd_item
			WHERE ItensPDiversos.pldi_cd_codigo = @pldi_cd_codigo
			  AND ItensPDiversos.itpd_tx_tipo = 'S'
		  ) FF
	CROSS APPLY Split(Value, ';')
	
	--
	-- Identifica a quantidade máxima de argumentos cadastrados na tabela
	---------------------------------------------------------------------------------------
	DECLARE @argCount	INT

	SELECT  @argCount = MAX(T.Qtde)
	FROM (
			SELECT DISTINCT Id,
				 COUNT(Items) AS Qtde
			FROM #TAB_TMP_04
			GROUP BY Id
		  ) AS T

	--
	-- SQL dinâmico para extrair os dados, usando PIVOT
	---------------------------------------------------------------------------------------
	DECLARE @sql 		VARCHAR(8000),
			@col		VARCHAR(2048),
			@ali		VARCHAR(2048),
			@ind		INT = 1
			
	SET @col = N''
	SET @ali = N''
	
	WHILE @ind <= @argCount
	BEGIN
		-- Monta string com definição de colunas (utilizada na clausula IN do PIVOT)
		SET @col = @col + ' [' + RIGHT('00' + CAST(@ind AS VARCHAR(2)), 2) + '],'
		
		-- Monta string com definição de colunas e aliases (utilizada no SELECT do PIVOT)
		SET @ali = @ali + ' [' + RIGHT('00' + CAST(@ind AS VARCHAR(2)), 2) + '] AS Arg_' + RIGHT('00' + CAST(@ind AS VARCHAR(2)), 2) + ','

		SET @ind = @ind + 1
	END
	
	SET	@col = LEFT(@col,len(@col)-1)
	SET	@ali = LEFT(@ali,len(@ali)-1)

	-- Monta o SQL dinâmico 
	SET @sql = N';WITH T4 AS ( SELECT * FROM #TAB_TMP_04 ) '
	SET @sql = @sql + 'SELECT Id, ' + CAST(@argCount AS VARCHAR(2)) + ' AS QtArgs, ' + @ali + ' FROM  T4 PIVOT( MAX(items) FOR RN IN(' + @col + ')) AS PVT'

	EXECUTE (@sql)
	
	TRUNCATE TABLE #TAB_TMP_04
	
	DROP TABLE #TAB_TMP_04
	
END

GO