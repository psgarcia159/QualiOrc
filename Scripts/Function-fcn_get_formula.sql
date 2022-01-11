-- USE [admfin_qualidados_prod]
-- GO

/****** Object:  UserDefinedFunction [dbo].[fcn_get_formula]    Script Date: 30/10/2021 19:45:20 ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

/*
------------------------------------------------------------------------------------------------------
	DATA:		31/10/2021
	AUTOR: 		Paulo Sérgio Garcia
	EXEMPLO: 	SELECT * FROM fcn_get_formula(24) ORDER BY 1, 2
------------------------------------------------------------------------------------------------------
*/

CREATE OR ALTER FUNCTION [dbo].[fcn_get_formula]
(
	@pldi_cd_codigo		INT
)     
RETURNS TABLE
AS
RETURN
(
	--
	-- Seleciona e separa os argumentos das operações (um argumento por linha), devolvendo
	-- o resultado em formato de tabela, podendo ser utilizada em cursores
	-- Usando a função Split definida pelo usuário (parte do sistema Qualidados)
	---------------------------------------------------------------------------------------
	SELECT itpd_cd_estruturado												AS Resultado,
		   CAST(ROW_NUMBER() 
		   OVER(PARTITION BY itpd_cd_estruturado 
		        ORDER BY (SELECT NULL)) AS INT)								AS Ordem,
		   REPLACE(Items, ',', '.')											AS Argumento
	FROM (
			SELECT itpd_cd_estruturado,
				   itpf_formula_tx
			FROM ItensPDiversos
				JOIN
				ItensPDiversos_Formula
				ON ItensPDiversos_Formula.itpd_cd_item = ItensPDiversos.itpd_cd_item
			WHERE ItensPDiversos.pldi_cd_codigo = @pldi_cd_codigo
			  AND ItensPDiversos.itpd_tx_tipo = 'S'
		  ) FF
	CROSS APPLY Split(itpf_formula_tx, ';')			
	
)

GO