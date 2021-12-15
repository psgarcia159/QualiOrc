USE [admfin_qualidados_prod]
GO

/****** Object:  StoredProcedure [dbo].[sp_sel_orcadoXrealizadoXtendencia]    Script Date: 20/10/2021 18:29:50 ******/
DROP PROCEDURE [dbo].[sp_sel_orcadoXrealizadoXtendencia]
GO

/****** Object:  StoredProcedure [dbo].[sp_sel_orcadoXrealizadoXtendencia]    Script Date: 20/10/2021 18:29:50 ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

/*
------------------------------------------------------------------------------------------------------
	DATA:		06/11/2021
	VERSÃO:		0.04
	AUTOR: 		Paulo Sérgio Garcia
	EXEMPLOs: 	EXEC sp_sel_orcadoXrealizadoXtendencia  1, 21, '1000019', '2021-10-01'
				EXEC sp_sel_orcadoXrealizadoXtendencia
					 @empr_cd_empresa = 1,
					 @pldi_cd_codigo = 21,
					 @crestrutsm = '1000019',
					 @mesAnoCompetencia = '01/10/2021'

	Obs.: 
		Atenção ao formato de entrada da data, pode haver diferenças dependendo da configuração de
	    idioma do SQL Server (Ver também SET LANGUAGE, SET DATEFORMAT).

		Utilização da cláusula COLLATE DATABASE_DEFAULT nas comparações entre dados do banco 
		"admin_qualidados_prod" e do banco "tempdb" (tabelas temporárias), para evitar problemas 
		de conflito com a configuração de ORDENAÇÃO (Ver COLLATION).
	
	Versão 0.02	-	09/11/2021
		Alteração das colunas de orçamento e tendência, além da implementação das colunas de totais
		
	Versão 0.03	-	16/11/2021
		Implementação da carga do saldo anterior a partir da tabela de saldos dos planos alternativos
		
	Versão 0.04	-	20/11/2021
		Adequação do SQL dinâmico para atender à necessidade de informação do cliente; redução do 
		número de colunas extraídas
		
------------------------------------------------------------------------------------------------------
*/

CREATE PROCEDURE [dbo].[sp_sel_orcadoXrealizadoXtendencia]
(
	@empr_cd_empresa 	INT,			-- Código da Empresa
	@pldi_cd_codigo		INT,			-- Código do Plano Alternativo
	@crestrutsm 		VARCHAR(20),	-- Código estruturado sem máscara do Centro de Resultado/Custo
	@mesAnoCompetencia	DATE			-- Mês/Ano final do período a emitir (inicial sempre será 01/Ano)
)

AS
BEGIN

	SET NOCOUNT ON

	--
	-- Valida parâmetros de chamada da stored procedure, gerando mensagem de erro
	-----------------------------------------------------------------------------------------------
	IF  (
			(SELECT COUNT(Empresas.empr_cd_empresa)
			 FROM  Empresas
			 WHERE Empresas.empr_cd_empresa = @empr_cd_empresa) = 0 				OR
			(SELECT COUNT(PlanosDiversos.pldi_cd_codigo)
			 FROM  PlanosDiversos
			 WHERE PlanosDiversos.pldi_cd_codigo = @pldi_cd_codigo) = 0 			OR
			(SELECT COUNT(CentroResultados.cere_cd_EstrutSM)
			 FROM  CentroResultados
			 WHERE CentroResultados.cere_cd_EstrutSM LIKE (@crestrutsm + '%')) = 0
		)
	BEGIN
		RAISERROR('Parâmetro(s) inválido(s) ou inexistente(s), favor revisar.',1,1)
		RETURN 1
	END

	--
	-- Declaração e inicialização de variáveis, utilizadas na procedure
	-----------------------------------------------------------------------------------------------
	DECLARE	@mesCompetencia		INT,			-- Mês de competência do relatório
			@anoCompetencia		INT,			-- Ano de competência do relatório
			@dataInicialAno		DATE,			-- 1º de janeiro do ano de competência
			@dataFinal			DATE,			-- Data final do mês de competência
			@dataFinalAno		DATE,			-- 31 de dezembro do ano de competência
			@codEstrutSM		VARCHAR(21),	-- Parâmetro @crestrutsm editado pa LIKE's
			@colorc				VARCHAR(15),	-- Variável usada para montar nome de colunas de valores orçados
			@colreal 			VARCHAR(15),	-- Variável usada para montar nome de colunas de valores realizados
			@colperc 			VARCHAR(15),	-- Variável usada para montar nome de colunas de percentuais calculados
			@coldif 			VARCHAR(15),	-- Variável usada para montar nome de colunas de diferenças calculadas
			@coltnd 			VARCHAR(15),	-- Variável usada para montar nome de colunas de tendência calculadas
			@mes 				INT,			-- Contador de colunas/meses utilizados em WHILE
			@cod_estruturado	VARCHAR(20),	-- Variável usada na rotina de cálculo/fórmula das linhas com contas sintéticas
			@lastresult			VARCHAR(20),	-- 			"
			@operador			VARCHAR(10),	-- 			"
			@numero				FLOAT,			-- 			"
			@resultado			VARCHAR(20),	-- Conta que receberá o resultado do cálculo (cursor)
			@ordem				INT,			-- Sequencia no cálculo/fórmula (tratamento do argumento no cursor)
			@argumento			VARCHAR(20),	-- Parcelas (contas ou valores) ou operadores ( + | - | * | / )
			@sql 				VARCHAR(8000),	-- Script SQL dinâmico,
			@numeroRevisao		INT				-- Número da maior revisão do 1º mês do ano (será considerada para a coluna de orçamento)

	SET @mesCompetencia 	= DATEPART(MONTH, @mesAnoCompetencia)
	SET @anoCompetencia 	= DATEPART(YEAR, @mesAnoCompetencia)
	SET @dataInicialAno 	= DATEFROMPARTS(@anoCompetencia, 1, 1)
	SET @dataFinal			= EOMONTH(@mesAnoCompetencia)
	SET @dataFinalAno   	= DATEFROMPARTS(@anoCompetencia, 12, 31)
	SET @codEstrutSM    	= @crestrutsm + '%'
	SET @lastresult 	 	= ''
	SET @cod_estruturado 	= ''
	SET @operador   	 	= ''
	SET @numero			 	= 0.00
	SET @numeroRevisao		= (	SELECT MAX(orca_nr_Revisao)
								FROM  orcamento
								WHERE orca_nr_Ano = @anoCompetencia
								  AND orca_nr_Mes = 1 )

	--
	-- Criação de tabelas temporárias:
	--
	-- #TAB_TMP_01: para armazenar os dados de orçamento previsto e realizado lançados em contas
	-- analiticas do plano alternativa, será a origem dos dados para as outras operações
	-----------------------------------------------------------------------------------------------
	CREATE TABLE #TAB_TMP_01
	(
		Tipo 				VARCHAR(15) 	NULL,
		CodigoEstrutSM		VARCHAR(20) 	NULL,
		Ano					INT				NULL,
		Mes					INT				NULL,
		Valor 				FLOAT 			NULL
	)

	--
	-- #TAB_TMP_02: para armazenar os dados calculados e acumulados em contas de níveis superiores
	-----------------------------------------------------------------------------------------------
	CREATE TABLE #TAB_TMP_02
	(
		Tipo 					VARCHAR(15) 	NULL,
		empr_cd_empresa			INT				NULL,
		itpd_cd_estruturado 	VARCHAR(20) 	NULL,
		itpd_cd_ultnivel 		INT				NULL,
		itpd_tx_descricao 		VARCHAR(50) 	NULL,
		itpd_cd_estrutSM 		VARCHAR(20) 	NULL,
		itpd_tx_tipo 			VARCHAR(1) 		NULL,
		Valor 					FLOAT 			NULL
	)

	--
	-- #TAB_TMP_03: para processamento das formulas, usada como área de trabalho
	-----------------------------------------------------------------------------------------------
	CREATE TABLE #TAB_TMP_03
	(
		Tipo 					VARCHAR(15) 	NULL,
		empr_cd_empresa			INT				NULL,
		itpd_cd_estruturado 	VARCHAR(20) 	NULL,
		itpd_cd_ultnivel 		INT				NULL,
		itpd_tx_descricao 		VARCHAR(50) 	NULL,
		itpd_cd_estrutSM 		VARCHAR(20) 	NULL,
		itpd_tx_tipo 			VARCHAR(1) 		NULL,
		Valor 					FLOAT 			NULL
	)

	--
	-- Declaração de CURSOR para tratar os cálculos a partir das fórmulas para as contas
	-- sintéticas, utilizando a função fcn_get_formula()
	---------------------------------------------------------------------------------------
	DECLARE db_cursor CURSOR FOR
		SELECT Resultado, Ordem, Argumento
		FROM   fcn_get_formula(@pldi_cd_codigo)
		ORDER BY Resultado, Ordem

	--
	-- Inicia a coleta dos dados nas VIEWS
	-----------------------------------------------------------------------------------------------
	--
	-- Popula tabela temporária #1 a partir dos dados coletados nas views ConsORCOrcamentoPA
	-- (previsto) e ConsORCLancamentoPA (realizado), conforme parametros na chamada da procedure
	-----------------------------------------------------------------------------------------------
	INSERT INTO #TAB_TMP_01
		--
		-- VLR_SLD_ANT (origem da coluna de valor do saldo do ano anterior)
		-- ALTERADO PARA BUSCAR DADOS NA TABELA DE SALDOS (implementado em 16/11/2021)
		-- Armazena os valores realizados dos lançamentos contábeis (Crédito - Débito),
		-- acumulados no ano anterior ao periodo de competência, agrupados por conta do
		-- plano alternativo
		-----------------------------------------------------------------------------------
		-- SELECT 'VLR_SLD_ANT' 												AS Tipo,
		-- 	   itpd_cd_EstrutSM													AS CodigoEstrutSM,
		-- 	   NULL																AS Ano,
		-- 	   NULL																AS Mes,
		-- 	   ISNULL(SUM(Credito) - SUM(Debito), 0)							AS Valor
		-- FROM  ConsORCLancamentoPA
		-- WHERE pldi_cd_codigo 		= @pldi_cd_codigo
		--   AND empr_cd_empresa 		= @empr_cd_empresa
		--   AND (natu_cd_natureza 	= 3
		--    OR  natu_cd_natureza 	= 4)
		--   AND CodPCREstSMCredito LIKE @codEstrutSM
		--   AND lanc_dt_data < @dataInicialAno
		-- GROUP BY itpd_cd_EstrutSM
		--
		SELECT	'VLR_SLD_ANT' 													AS Tipo,
				ITPD.itpd_cd_EstrutSM											AS CodigoEstrutSM,
				NULL															AS Ano,
				NULL															AS Mes,
				ISNULL(IPDS.ipds_vl_ValorDepreciacao, 0)						AS Valor
		FROM	ItensPDiversosSaldo					IPDS
				INNER JOIN  ItensPDiversos			ITPD
				ON ITPD.itpd_cd_item = IPDS.itpd_cd_item
				INNER JOIN  PlanosDiversosSaldo		PLDS 
				ON PLDS.plds_cd_pldSaldo = IPDS.plds_cd_pldSaldo
				LEFT OUTER JOIN CentroResultados	CERE
				ON CERE.cere_cd_Pcr = PLDS.cere_cd_Pcr
		WHERE	PLDS.pldi_cd_codigo  = @pldi_cd_codigo
		 AND	PLDS.plds_nr_ano	 = @anoCompetencia - 1
		 AND	CERE.empr_cd_Empresa = @empr_cd_empresa
		 AND    CERE.cere_cd_EstrutSM LIKE @codEstrutSM
		--
		UNION ALL
		--
		-- VLR_ORC_MES_XX (origem das colunas mensais do valor orçado)
		-- Armazena valores de Orçamento, do ano inteiro, agrupados por conta do plano 
		-- alternativo, ano e mês
		-----------------------------------------------------------------------------------
		SELECT 'VLR_ORC_MES_' + 
			   RIGHT('00' + CAST(orca_nr_mes AS VARCHAR), 2)					AS Tipo,
			   itpd_cd_EstrutSM													AS CodigoEstrutSM,
			   orca_nr_ano														AS Ano,
			   orca_nr_mes														AS Mes,
			   ISNULL(SUM(VALOR), 0) 											AS Valor
		FROM  ConsORCOrcamentoPA
		WHERE pldi_cd_codigo		= @pldi_cd_codigo
		  AND empr_cd_empresa		= @empr_cd_empresa
		  AND orca_nr_Revisao 		= @numeroRevisao
		  AND cere_cd_EstrutSM LIKE @codEstrutSM
		  AND DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) BETWEEN @dataInicialAno AND @dataFinal
		--  AND DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) BETWEEN @dataInicialAno AND @dataFinalAno
		GROUP BY itpd_cd_EstrutSM, orca_nr_ano, orca_nr_mes
		--
		UNION ALL
		--
		-- VL_ORCADO_ACU (origem da coluna de valor orçado acumulado)
		-- Armazena valores de Orçamento, acumulados até o final do ano de competência,
		-- agrupados por conta do plano alternativo
		-----------------------------------------------------------------------------------
		SELECT 'VLR_ORC_ACU' 													AS Tipo,
			   itpd_cd_EstrutSM													AS CodigoEstrutSM,
			   NULL																AS Ano,
			   NULL																AS Mes,
			   ISNULL(SUM(VALOR), 0) 											AS Valor
		FROM  ConsORCOrcamentoPA
		WHERE pldi_cd_codigo 		= @pldi_cd_codigo
		  AND empr_cd_empresa 		= @empr_cd_empresa
		  AND orca_nr_Revisao 		= @numeroRevisao
		  AND cere_cd_EstrutSM LIKE @codEstrutSM
		  AND DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) BETWEEN @dataInicialAno AND @dataFinal
		--  AND DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) BETWEEN @dataInicialAno AND @dataFinalAno
		GROUP BY itpd_cd_EstrutSM
		--
		UNION ALL
		--
		-- VLR_REAL_MES_XX (origem das colunas mensais do valor realizado)
		-- Armazena os valores realizados dos lançamentos contábeis (Crédito - Débito),
		-- até mês/ano de competência, agrupados por conta do plano alternativo, ano e mês
		-----------------------------------------------------------------------------------
		SELECT 'VLR_REAL_MES_' + 
			   RIGHT('00' + CAST(DATEPART(MONTH, lanc_dt_data) AS VARCHAR), 2)	AS Tipo,
			   itpd_cd_EstrutSM													AS CodigoEstrutSM,
			   DATEPART(YEAR, lanc_dt_data)										AS Ano,
			   DATEPART(MONTH, lanc_dt_data)									AS Mes,
			   ISNULL(SUM(Credito) - SUM(Debito), 0)							AS Valor
		FROM  ConsORCLancamentoPA
		WHERE pldi_cd_codigo 		= @pldi_cd_codigo
		  AND empr_cd_empresa 		= @empr_cd_empresa
		  AND (natu_cd_natureza 	= 3
		   OR  natu_cd_natureza 	= 4)
		  AND CodPCREstSMCredito LIKE @codEstrutSM
		  AND lanc_dt_data BETWEEN @dataInicialAno AND @dataFinal
		GROUP BY itpd_cd_EstrutSM, DATEPART(YEAR, lanc_dt_data), DATEPART(MONTH, lanc_dt_data)
		--
		UNION ALL
		--
		-- VLR_REAL_ACU (origem da coluna de valor realizado acumulado)
		-- Armazena os valores realizados dos lançamentos contábeis (Crédito - Débito),
		-- acumulados até o mês/ano de competência (inclusive), agrupados por conta do
		-- plano alternativo
		-----------------------------------------------------------------------------------
		SELECT 'VLR_REAL_ACU' 													AS Tipo,
			   itpd_cd_EstrutSM													AS CodigoEstrutSM,
			   NULL																AS Ano,
			   NULL																AS Mes,
			   ISNULL(SUM(Credito) - SUM(Debito), 0)							AS Valor
		FROM  ConsORCLancamentoPA
		WHERE pldi_cd_codigo 		= @pldi_cd_codigo
		  AND empr_cd_empresa 		= @empr_cd_empresa
		  AND (natu_cd_natureza 	= 3
		   OR  natu_cd_natureza 	= 4)
		  AND CodPCREstSMCredito LIKE @codEstrutSM
		  AND lanc_dt_data BETWEEN @dataInicialAno AND @dataFinal
		GROUP BY itpd_cd_EstrutSM
		--
		UNION ALL
/*		--
		-- VLR_TND_MES_XX (origem das colunas mensais de tendência)
		-- Armazena os valores realizados dos lançamentos contábeis (Crédito - Débito), até
		-- mês/ano de competência, agrupados por conta do plano alternativo, ano e mês
		-----------------------------------------------------------------------------------
		SELECT 'VLR_TND_MES_' + 
			   RIGHT('00' + CAST(DATEPART(MONTH, lanc_dt_data) AS VARCHAR), 2)	AS Tipo,
			   itpd_cd_EstrutSM													AS CodigoEstrutSM,
			   DATEPART(YEAR, lanc_dt_data)										AS Ano,
			   DATEPART(MONTH, lanc_dt_data)									AS Mes,
			   ISNULL(SUM(Credito) - SUM(Debito), 0)							AS Valor
		FROM  ConsORCLancamentoPA
		WHERE pldi_cd_codigo 		= @pldi_cd_codigo
		  AND empr_cd_empresa 		= @empr_cd_empresa
		  AND (natu_cd_natureza 	= 3
		   OR  natu_cd_natureza 	= 4)
		  AND CodPCREstSMCredito LIKE @codEstrutSM
		  AND lanc_dt_data BETWEEN @dataInicialAno AND @dataFinal
		GROUP BY itpd_cd_EstrutSM, DATEPART(YEAR, lanc_dt_data), DATEPART(MONTH, lanc_dt_data)
		--
		UNION ALL
*/		--
		-- VLR_TND_MES_XX (origem das colunas mensais de tendência)
		-- Armazena valores de Orçamento, no periodo de competência, agrupados por conta do
		-- plano alternativo, ano e mês
		-----------------------------------------------------------------------------------
		SELECT 'VLR_TND_MES_' + 
			   RIGHT('00' + CAST(orca_nr_mes AS VARCHAR), 2) 					AS Tipo,
			   itpd_cd_EstrutSM													AS CodigoEstrutSM,
			   orca_nr_ano														AS Ano,
			   orca_nr_mes														AS Mes,
			   ISNULL(SUM(VALOR), 0) 											AS Valor
		FROM  ConsORCOrcamentoPA
		WHERE pldi_cd_codigo		= @pldi_cd_codigo
		  AND empr_cd_empresa		= @empr_cd_empresa
		  AND orca_tx_UltRevisao 	= 'S'
		  AND cere_cd_EstrutSM LIKE @codEstrutSM
		  AND DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) BETWEEN @dataInicialAno AND @dataFinal
		--  AND DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) >  @dataFinal
		--  AND DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) <= @dataFinalAno
		GROUP BY itpd_cd_EstrutSM, orca_nr_ano, orca_nr_mes
		--
		UNION ALL
		--
		-- VLR_TND_ACU (origem das colunas acumulado de tendência)
		-- Armazena valores de Orçamento, no periodo de competência, agrupados por conta do
		-- plano alternativo
		-----------------------------------------------------------------------------------
			SELECT 'VLR_TND_ACU'												AS Tipo,
			   itpd_cd_EstrutSM													AS CodigoEstrutSM,
			   NULL																AS Ano,
			   NULL																AS Mes,
			   ISNULL(SUM(VALOR), 0) 											AS Valor
		FROM  ConsORCOrcamentoPA
		WHERE pldi_cd_codigo		= @pldi_cd_codigo
		  AND empr_cd_empresa		= @empr_cd_empresa
		  AND orca_tx_UltRevisao 	= 'S'
		  AND cere_cd_EstrutSM LIKE @codEstrutSM
		  AND DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) BETWEEN @dataInicialAno AND @dataFinal
		--  AND DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) >  @dataFinal
		--  AND DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) <= @dataFinalAno
		GROUP BY itpd_cd_EstrutSM
		--
		UNION ALL
		--
		-- VLR_TND_FUT (origem da coluna de valor tendência acumulado próximos anos)
		-- Armazena valores de Orçamento, previstos para os próximos anos,
		-- agrupados por conta do plano alternativo
		-----------------------------------------------------------------------------------
		SELECT 'VLR_TND_FUT' 													AS Tipo,
			   itpd_cd_EstrutSM													AS CodigoEstrutSM,
			   NULL																AS Ano,
			   NULL																AS Mes,
			   ISNULL(SUM(VALOR), 0) 											AS Valor
		FROM  ConsORCOrcamentoPA
		WHERE pldi_cd_codigo 		= @pldi_cd_codigo
		  AND empr_cd_empresa 		= @empr_cd_empresa
		  AND orca_tx_UltRevisao 	= 'S'
		  AND cere_cd_EstrutSM LIKE @codEstrutSM
		  AND DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) > @dataFinalAno
		GROUP BY itpd_cd_EstrutSM
		--


	--
	-- Inicia o acumulo dos dados coletados (#TAB_TMP_01) em #TAB_TMP_02
	-----------------------------------------------------------------------------------------------
	--
	-- Popula a segunda tabela temporária, com o somatório dos dados da primeira tabela, criando
	-- as futuras colunas (defindas por Tipo), com os valores sumarizados para extração posterior
	-- (acumula em níveis superiores). Percentuais serão calculados posteriormente.
	-----------------------------------------------------------------------------------------------
	INSERT INTO #TAB_TMP_02
		--
		-- VLR_SLD_ANT (coluna de valor realizado acumulado no ano anterior)
		-- (A)
		-----------------------------------------------------------------------------------
		SELECT	'VLR_SLD_ANT',
				empr_cd_empresa,
				itpd_cd_estruturado,
				itpd_cd_ultnivel,
				itpd_tx_descricao,
				itpd_cd_estrutSM,
				itpd_tx_tipo,
				(SELECT ISNULL(SUM(Valor), 0)
				 FROM  #TAB_TMP_01
				 WHERE TIPO = 'VLR_SLD_ANT'
				   AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')  COLLATE DATABASE_DEFAULT
				) 											AS Valor
		FROM  ItensPDiversos
			  LEFT OUTER JOIN PlanosDiversos 
			  ON ItensPDiversos.pldi_cd_codigo 	= PlanosDiversos.pldi_cd_codigo
		WHERE PlanosDiversos.empr_cd_empresa 	= @empr_cd_empresa
		  AND PlanosDiversos.pldi_cd_codigo 	= @pldi_cd_codigo
		--
		UNION ALL
		--
		-- VL_ORCADO_ACU (coluna de valor orçado acumulado no período)
		-- (B')
		-----------------------------------------------------------------------------------
		SELECT	'VLR_ORC_ACU',
				empr_cd_empresa,
				itpd_cd_estruturado,
				itpd_cd_ultnivel,
				itpd_tx_descricao,
				itpd_cd_estrutSM,
				itpd_tx_tipo,
				(SELECT ISNULL(SUM(Valor), 0)
				 FROM  #TAB_TMP_01
				 WHERE TIPO = 'VLR_ORC_ACU'
				   AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
				) 											AS Valor
		FROM  ItensPDiversos
			  LEFT OUTER JOIN PlanosDiversos 
			  ON ItensPDiversos.pldi_cd_codigo 	= PlanosDiversos.pldi_cd_codigo
		WHERE PlanosDiversos.empr_cd_empresa	= @empr_cd_empresa
		  AND PlanosDiversos.pldi_cd_codigo 	= @pldi_cd_codigo
		--
		UNION ALL
		--
		-- VLR_REAL_ACU (coluna de valor realizado acumulado no periodo)
		-- (B'')
		-----------------------------------------------------------------------------------
		SELECT	'VLR_REAL_ACU',
				empr_cd_empresa,
				itpd_cd_estruturado,
				itpd_cd_ultnivel,
				itpd_tx_descricao,
				itpd_cd_estrutSM,
				itpd_tx_tipo,
				(SELECT ISNULL(SUM(Valor), 0)
				 FROM  #TAB_TMP_01
				 WHERE TIPO = 'VLR_REAL_ACU'
				   AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')  COLLATE DATABASE_DEFAULT
				) 											AS Valor
		FROM  ItensPDiversos
			  LEFT OUTER JOIN PlanosDiversos 
			  ON ItensPDiversos.pldi_cd_codigo 	= PlanosDiversos.pldi_cd_codigo
		WHERE PlanosDiversos.empr_cd_empresa 	= @empr_cd_empresa
		  AND PlanosDiversos.pldi_cd_codigo 	= @pldi_cd_codigo
		--
		UNION ALL
		--
		-- VLR_TND_ACU (coluna de valor de Tendência acumulado no período
		-- (B''')
		-----------------------------------------------------------------------------------
		SELECT	'VLR_TND_ACU',
				empr_cd_empresa,
				itpd_cd_estruturado,
				itpd_cd_ultnivel,
				itpd_tx_descricao,
				itpd_cd_estrutSM,
				itpd_tx_tipo,
				(SELECT ISNULL(SUM(Valor), 0)
				 FROM  #TAB_TMP_01
				 WHERE TIPO = 'VLR_TND_ACU'
				   AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')  COLLATE DATABASE_DEFAULT
				) 											AS Valor
		FROM  ItensPDiversos
			  LEFT OUTER JOIN PlanosDiversos 
			  ON ItensPDiversos.pldi_cd_codigo	= PlanosDiversos.pldi_cd_codigo
		WHERE PlanosDiversos.empr_cd_empresa 	= @empr_cd_empresa
		  AND PlanosDiversos.pldi_cd_codigo 	= @pldi_cd_codigo
		--
		UNION ALL
		--
		-- VLR_TND_FUT (coluna de valor orçado para o próximo ano (Tendência))
		-- (C)
		-----------------------------------------------------------------------------------
		SELECT	'VLR_TND_FUT',
				empr_cd_empresa,
				itpd_cd_estruturado,
				itpd_cd_ultnivel,
				itpd_tx_descricao,
				itpd_cd_estrutSM,
				itpd_tx_tipo,
				(SELECT ISNULL(SUM(Valor), 0)
				 FROM  #TAB_TMP_01
				 WHERE TIPO = 'VLR_TND_FUT'
				   AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')  COLLATE DATABASE_DEFAULT
				) 											AS Valor
		FROM  ItensPDiversos
			  LEFT OUTER JOIN PlanosDiversos 
			  ON ItensPDiversos.pldi_cd_codigo	= PlanosDiversos.pldi_cd_codigo
		WHERE PlanosDiversos.empr_cd_empresa 	= @empr_cd_empresa
		  AND PlanosDiversos.pldi_cd_codigo 	= @pldi_cd_codigo
		--
		UNION ALL
		--
		-- VLR_TOT_ORC (coluna de TOTAL A + B' + C)
		-----------------------------------------------------------------------------------
		SELECT	'VLR_TOT_ORC',
				empr_cd_empresa,
				itpd_cd_estruturado,
				itpd_cd_ultnivel,
				itpd_tx_descricao,
				itpd_cd_estrutSM,
				itpd_tx_tipo,
				ISNULL((
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM  #TAB_TMP_01
						WHERE TIPO = 'VLR_SLD_ANT'
						  AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM  #TAB_TMP_01
						WHERE TIPO = 'VLR_ORC_ACU'
						  AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM  #TAB_TMP_01
						WHERE TIPO = 'VLR_TND_FUT'
						  AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
						)), 0)						AS Valor
		FROM  ItensPDiversos
			  LEFT OUTER JOIN PlanosDiversos 
			  ON ItensPDiversos.pldi_cd_codigo 	= PlanosDiversos.pldi_cd_codigo
		WHERE PlanosDiversos.empr_cd_empresa 	= @empr_cd_empresa
		  AND PlanosDiversos.pldi_cd_codigo 	= @pldi_cd_codigo
		--
		UNION ALL
		--
		-- VLR_TOT_REAL (coluna de TOTAL A + B'' + C)
		-----------------------------------------------------------------------------------
		SELECT	'VLR_TOT_REAL',
				empr_cd_empresa,
				itpd_cd_estruturado,
				itpd_cd_ultnivel,
				itpd_tx_descricao,
				itpd_cd_estrutSM,
				itpd_tx_tipo,
				ISNULL((
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM  #TAB_TMP_01
						WHERE TIPO = 'VLR_SLD_ANT'
						  AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM  #TAB_TMP_01
						WHERE TIPO = 'VLR_REAL_ACU'
						  AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM  #TAB_TMP_01
						WHERE TIPO = 'VLR_TND_FUT'
						  AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
						)), 0)						AS Valor
		FROM  ItensPDiversos
			  LEFT OUTER JOIN PlanosDiversos 
			  ON ItensPDiversos.pldi_cd_codigo 	= PlanosDiversos.pldi_cd_codigo
		WHERE PlanosDiversos.empr_cd_empresa 	= @empr_cd_empresa
		  AND PlanosDiversos.pldi_cd_codigo 	= @pldi_cd_codigo
		--
		UNION ALL
		--
		-- VLR_TOT_TND (coluna de TOTAL A + B''' + C)
		-----------------------------------------------------------------------------------
		SELECT	'VLR_TOT_TND',
				empr_cd_empresa,
				itpd_cd_estruturado,
				itpd_cd_ultnivel,
				itpd_tx_descricao,
				itpd_cd_estrutSM,
				itpd_tx_tipo,
				ISNULL((
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM  #TAB_TMP_01
						WHERE TIPO = 'VLR_SLD_ANT'
						  AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM  #TAB_TMP_01
						WHERE TIPO = 'VLR_TND_ACU'
						  AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM  #TAB_TMP_01
						WHERE TIPO = 'VLR_TND_FUT'
						  AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
						)), 0)						AS Valor
		FROM  ItensPDiversos
			  LEFT OUTER JOIN PlanosDiversos 
			  ON ItensPDiversos.pldi_cd_codigo 	= PlanosDiversos.pldi_cd_codigo
		WHERE PlanosDiversos.empr_cd_empresa 	= @empr_cd_empresa
		  AND PlanosDiversos.pldi_cd_codigo 	= @pldi_cd_codigo
		--
		UNION ALL
		--
		-- DIF_REAL_ACU (coluna de diferença entre realizado e orçado acumulados no período)
		-----------------------------------------------------------------------------------
		SELECT	'DIF_REAL_ACU',
				empr_cd_empresa,
				itpd_cd_estruturado,
				itpd_cd_ultnivel,
				itpd_tx_descricao,
				itpd_cd_estrutSM,
				itpd_tx_tipo,
				ISNULL((
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM  #TAB_TMP_01
						WHERE TIPO = 'VLR_REAL_ACU'
						  AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) -
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM  #TAB_TMP_01
						WHERE TIPO = 'VLR_ORC_ACU'
						  AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
						)), 0)						AS Valor
		FROM  ItensPDiversos
			  LEFT OUTER JOIN PlanosDiversos 
			  ON ItensPDiversos.pldi_cd_codigo 	= PlanosDiversos.pldi_cd_codigo
		WHERE PlanosDiversos.empr_cd_empresa 	= @empr_cd_empresa
		  AND PlanosDiversos.pldi_cd_codigo 	= @pldi_cd_codigo
		--

	--
	-- Loop para carregar colunas mensais de valores orçados, realizados e diferenças
	---------------------------------------------------------------------------------------
	SET @mes = 1

	WHILE @mes <= @mesCompetencia
	BEGIN

		SET @colorc  = N'VLR_ORC_MES_'  + RIGHT('00' + CAST(@mes AS VARCHAR), 2)
		SET @colreal = N'VLR_REAL_MES_' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)
		SET @coltnd  = N'VLR_TND_MES_'  + RIGHT('00' + CAST(@mes AS VARCHAR), 2)
		SET @coldif  = N'DIF_REAL_MES_' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)

		INSERT INTO #TAB_TMP_02
			--
			-- VLR_ORC_MES_XX (colunas mensais de valores orçados)
			-----------------------------------------------------------------------------------
			SELECT	@colorc,
					empr_cd_empresa,
					itpd_cd_estruturado,
					itpd_cd_ultnivel,
					itpd_tx_descricao,
					itpd_cd_estrutSM,
					itpd_tx_tipo,
					(SELECT ISNULL(SUM(Valor), 0)
					 FROM  #TAB_TMP_01
					 WHERE TIPO = @colorc
					   AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					) 											AS Valor
			FROM  ItensPDiversos
			      LEFT OUTER JOIN PlanosDiversos 
				  ON ItensPDiversos.pldi_cd_codigo 	= PlanosDiversos.pldi_cd_codigo
			WHERE PlanosDiversos.empr_cd_empresa 	= @empr_cd_empresa
			  AND PlanosDiversos.pldi_cd_codigo 	= @pldi_cd_codigo
			--
			UNION ALL
			--
			-- VLR_REAL_MES_XX (colunas mensais de valores orçados)
			-----------------------------------------------------------------------------------
			SELECT	@colreal,
					empr_cd_empresa,
					itpd_cd_estruturado,
					itpd_cd_ultnivel,
					itpd_tx_descricao,
					itpd_cd_estrutSM,
					itpd_tx_tipo,
					(SELECT ISNULL(SUM(Valor), 0)
					 FROM  #TAB_TMP_01
					 WHERE TIPO = @colreal
					   AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					 --  AND @mes <= @mesCompetencia
					) 											AS Valor
			FROM  ItensPDiversos
				  LEFT OUTER JOIN PlanosDiversos 
				  ON ItensPDiversos.pldi_cd_codigo 	=  PlanosDiversos.pldi_cd_codigo
			WHERE PlanosDiversos.empr_cd_empresa 	=  @empr_cd_empresa
			  AND PlanosDiversos.pldi_cd_codigo 	=  @pldi_cd_codigo
			--
			UNION ALL
			--
			-- VLR_TND_MES_XX (colunas mensais de Tendência)
			-----------------------------------------------------------------------------------
			SELECT	@coltnd,
					empr_cd_empresa,
					itpd_cd_estruturado,
					itpd_cd_ultnivel,
					itpd_tx_descricao,
					itpd_cd_estrutSM,
					itpd_tx_tipo,
					(SELECT ISNULL(SUM(Valor), 0)
					 FROM  #TAB_TMP_01
					 WHERE TIPO = @coltnd
					   AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					) 											AS Valor
			FROM  ItensPDiversos
				  LEFT OUTER JOIN PlanosDiversos 
				  ON ItensPDiversos.pldi_cd_codigo 	= PlanosDiversos.pldi_cd_codigo
			WHERE PlanosDiversos.empr_cd_empresa 	= @empr_cd_empresa
			  AND PlanosDiversos.pldi_cd_codigo 	= @pldi_cd_codigo
			--
			UNION ALL
			--
			-- DIF_REAL_MES_XX (coluna de diferença entre realizado e orçado mensal no período)
			-----------------------------------------------------------------------------------
			SELECT	@coldif,
					empr_cd_empresa,
					itpd_cd_estruturado,
					itpd_cd_ultnivel,
					itpd_tx_descricao,
					itpd_cd_estrutSM,
					itpd_tx_tipo,
					ISNULL((
							(SELECT ISNULL(SUM(Valor), 0)
							 FROM  #TAB_TMP_01
							 WHERE TIPO = @colreal
							   AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')  COLLATE DATABASE_DEFAULT
							) -
							(SELECT ISNULL(SUM(Valor), 0)
							 FROM #TAB_TMP_01
							 WHERE TIPO = @colorc
							   AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
							)), 0)						AS Valor
			FROM  ItensPDiversos
				  LEFT OUTER JOIN PlanosDiversos 
				  ON ItensPDiversos.pldi_cd_codigo 	= PlanosDiversos.pldi_cd_codigo
			WHERE PlanosDiversos.empr_cd_empresa 	= @empr_cd_empresa
			  AND PlanosDiversos.pldi_cd_codigo 	= @pldi_cd_codigo
			--

		SET @mes = @mes + 1

	END

	--
	-- Abre o CURSOR para tratar os cálculos a partir das fórmulas inserida nas contas
	-- sintéticas do plano alternativo
	---------------------------------------------------------------------------------------
	OPEN db_cursor

	FETCH NEXT FROM db_cursor INTO @resultado, @ordem, @argumento			-- Le o 1º registro da tabela

	WHILE @@FETCH_STATUS = 0
	BEGIN

		-- Identifica o conteúdo do argumento
		IF (SUBSTRING(@argumento, 1, 1) = '[')					-- Trata o argumento como uma conta
			SET @cod_estruturado = SUBSTRING(@argumento, 2, LEN(@argumento) - 2)
		ELSE IF (SUBSTRING(@argumento, 1, 1) = '@')				-- Trata o argumento como número ou valor
			SET @numero = CAST(SUBSTRING(@argumento, 2, LEN(@argumento) - 1) AS FLOAT)
		ELSE													-- Trata o argumento como um operador
			SET @operador = SUBSTRING(@argumento, 1, 1)

		IF (@resultado <> @lastresult)
		BEGIN

			IF (@lastresult <> '')
			BEGIN

				-- Grava a atualização dos valores na tabela temporária #TAB_TMP_02
				UPDATE TT2
				SET TT2.Valor = TT3.Valor
				FROM  #TAB_TMP_02				TT2
					  INNER JOIN #TAB_TMP_03	TT3
					  ON TT2.Tipo 			  	 = TT3.Tipo 			   	COLLATE DATABASE_DEFAULT
					 AND TT2.itpd_cd_estruturado = TT3.itpd_cd_estruturado 	COLLATE DATABASE_DEFAULT
					 AND TT2.itpd_cd_estruturado = @lastresult			    COLLATE DATABASE_DEFAULT

				TRUNCATE TABLE #TAB_TMP_03

			END

			-- Lê os dados da tabela #TAB_TMP_02 referente ao novo @resultado, inserindo na tabela #TAB_TMP_03 (trabalho)
			INSERT INTO #TAB_TMP_03
				SELECT *
				FROM  #TAB_TMP_02
				WHERE itpd_cd_estruturado = @resultado COLLATE DATABASE_DEFAULT

			SET @lastresult = @resultado

		END

		-- Processa o cálculo dos valores
		IF (@ordem = 1)							-- 1º Argumento, DEVE ser uma conta (linha)
		BEGIN

			-- Inicializa os valores na tabela temporária #TAB_TMP_03, a partir dos valores em #TAB_TMP_02 para a 1ª conta na fórmula
			UPDATE TT3
			SET TT3.Valor = TT2.Valor
			FROM  #TAB_TMP_03				TT3
				  INNER JOIN #TAB_TMP_02	TT2
				  ON TT3.Tipo 			     = TT2.Tipo			 COLLATE DATABASE_DEFAULT
				 AND TT3.itpd_cd_estruturado = @resultado		 COLLATE DATABASE_DEFAULT
				 AND TT2.itpd_cd_estruturado = @cod_estruturado	 COLLATE DATABASE_DEFAULT

		END
		ELSE IF (@ordem % 2 <> 0)			-- Demais argumentos podem ser contas (linha), operadores ou valor
		BEGIN								-- Argumentos impares são contas ou valores, enquanto que os pares são operadores (são armazenados para o próximo fetch do cursor)

			IF (@operador = '+')			-- SOMA
			BEGIN

				IF (@cod_estruturado <> '')
				BEGIN

					-- Soma o conteúdo da linha em @cod_estruturado com o conteúdo da linha em @resultado
					UPDATE TT3
					SET TT3.Valor = TT3.Valor + TT2.Valor
					FROM  #TAB_TMP_03				TT3
						  INNER JOIN #TAB_TMP_02	TT2
					      ON TT3.Tipo 				 = TT2.Tipo			 COLLATE DATABASE_DEFAULT
						 AND TT3.itpd_cd_estruturado = @resultado		 COLLATE DATABASE_DEFAULT
						 AND TT2.itpd_cd_estruturado = @cod_estruturado	 COLLATE DATABASE_DEFAULT

				END
				ELSE
				BEGIN

					-- Soma o conteúdo da linha em @cod_estruturado com o valor em @numero (todas colunas)
					UPDATE TT3
					SET TT3.Valor = TT3.Valor + @numero
					FROM  #TAB_TMP_03				TT3
						  INNER JOIN #TAB_TMP_02	TT2
					      ON TT3.Tipo 				 = TT2.Tipo		COLLATE DATABASE_DEFAULT
						 AND TT3.itpd_cd_estruturado = @resultado	COLLATE DATABASE_DEFAULT

				END

			END
			ELSE  IF (@operador = '-')		-- SUBTRAÇÃO
			BEGIN

				IF (@cod_estruturado <> '')
				BEGIN

					-- Subtrai o conteúdo da linha em @cod_estruturado, da linha em @resultado
					UPDATE TT3
					SET TT3.Valor = TT3.Valor - TT2.Valor
					FROM  #TAB_TMP_03				TT3
						  INNER JOIN #TAB_TMP_02	TT2
						  ON TT3.Tipo 				 = TT2.Tipo			COLLATE DATABASE_DEFAULT
						 AND TT3.itpd_cd_estruturado = @resultado		COLLATE DATABASE_DEFAULT
						 AND TT2.itpd_cd_estruturado = @cod_estruturado	COLLATE DATABASE_DEFAULT

				END
				ELSE
				BEGIN

					-- Subtrai o valor em @numero do conteúdo da linha em @resultado (todas colunas)
					UPDATE TT3
					SET TT3.Valor = TT3.Valor - @numero
					FROM  #TAB_TMP_03				TT3
						  INNER JOIN #TAB_TMP_02	TT2
						  ON TT3.Tipo 				 = TT2.Tipo		 COLLATE DATABASE_DEFAULT
						 AND TT3.itpd_cd_estruturado = @resultado	 COLLATE DATABASE_DEFAULT

				END

			END
			ELSE  IF (@operador = '*')		-- MULTIPLICAÇÃO
			BEGIN

				IF (@cod_estruturado <> '')
				BEGIN

					-- Multiplica o conteúdo da linha em @resultado, pelo conteúdo da linha em @cod_estruturado
					UPDATE TT3
					SET TT3.Valor = TT3.Valor * TT2.Valor
					FROM  #TAB_TMP_03				TT3
						  INNER JOIN #TAB_TMP_02	TT2
						  ON TT3.Tipo 				 = TT2.Tipo			 COLLATE DATABASE_DEFAULT
						 AND TT3.itpd_cd_estruturado = @resultado		 COLLATE DATABASE_DEFAULT
						 AND TT2.itpd_cd_estruturado = @cod_estruturado	 COLLATE DATABASE_DEFAULT

				END
				ELSE
				BEGIN

					-- Multiplica o conteúdo da linha em @resultado, pelo valor em @numero (todas colunas)
					UPDATE TT3
					SET TT3.Valor = TT3.Valor * @numero
					FROM  #TAB_TMP_03				TT3
						  INNER JOIN #TAB_TMP_02	TT2
						  ON TT3.Tipo 				  = TT2.Tipo		COLLATE DATABASE_DEFAULT
						 AND TT3.itpd_cd_estruturado = @resultado		COLLATE DATABASE_DEFAULT

				END

			END
			ELSE  IF (@operador = '/')		-- DIVISÃO
			BEGIN

				IF (@cod_estruturado <> '')
				BEGIN

					-- Divide o conteúdo da linha em @resultado, pelo conteúdo da linha em @cod_estruturado
					UPDATE TT3
					SET TT3.Valor = TT3.Valor / TT2.Valor
					FROM  #TAB_TMP_03				TT3
						  INNER JOIN #TAB_TMP_02	TT2
						  ON TT3.Tipo 				  = TT2.Tipo
						 AND TT3.itpd_cd_estruturado = @resultado		COLLATE DATABASE_DEFAULT
						 AND TT2.itpd_cd_estruturado = @cod_estruturado	COLLATE DATABASE_DEFAULT

				END
				ELSE
				BEGIN

					-- Divide o conteúdo da linha em @resultado, pelo valor em @numero (todas colunas)
					UPDATE TT3
					SET TT3.Valor = TT3.Valor / @numero
					FROM  #TAB_TMP_03				TT3
						  INNER JOIN #TAB_TMP_02	TT2
						  ON TT3.Tipo 				 = TT2.Tipo		COLLATE DATABASE_DEFAULT
						 AND TT3.itpd_cd_estruturado = @resultado	COLLATE DATABASE_DEFAULT

				END

			END

		END

		-- Limpa variáveis utilizadas no cálculo
		SET @cod_estruturado = ''
		SET @numero			 = 0.00

		FETCH NEXT FROM db_cursor INTO @resultado, @ordem, @argumento		-- Le o próximo registro do cursor

	END

	---- testa se houve atualização e grava #TAB_TMP_02
	IF (@lastresult <> '')
	BEGIN

		-- Grava a atualização dos valores na tabela temporária #TAB_TMP_02
		UPDATE TT2
		SET TT2.Valor = TT3.Valor
		FROM  #TAB_TMP_02				TT2
			  INNER JOIN #TAB_TMP_03	TT3
			  ON TT2.Tipo 				 = TT3.Tipo					COLLATE DATABASE_DEFAULT
			 AND TT2.itpd_cd_estruturado = TT3.itpd_cd_estruturado	COLLATE DATABASE_DEFAULT
			 AND TT2.itpd_cd_estruturado = @lastresult				COLLATE DATABASE_DEFAULT

	END

	CLOSE db_cursor

	DEALLOCATE db_cursor

	--
	-- Inicia o cálculo das colunas de percentuais
	-----------------------------------------------------------------------------------------------
	--
	-- Insere dados na segunda tabela temporária#TAB_TMP_02
	-----------------------------------------------------------------------------------------------
	INSERT INTO #TAB_TMP_02
		--
		-- PRC_REAL_ACU (coluna de percentual do realizado acumulado no período)
		-----------------------------------------------------------------------------------
		SELECT	'PRC_REAL_ACU',
				empr_cd_empresa,
				itpd_cd_estruturado,
				itpd_cd_ultnivel,
				itpd_tx_descricao,
				itpd_cd_estrutSM,
				itpd_tx_tipo,
				CASE
					WHEN
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM  #TAB_TMP_02	TT2
						WHERE TIPO = 'VLR_ORC_ACU'
						  AND TT2.itpd_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
						) 	<> 0.00
					THEN
						(1 - (
						   (SELECT ISNULL(SUM(Valor), 0)
							FROM  #TAB_TMP_02	TT2
							WHERE TIPO = 'VLR_REAL_ACU'
							  AND TT2.itpd_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
						   ) /
						   (SELECT ISNULL(SUM(Valor), 0)
							FROM  #TAB_TMP_02	TT2
							WHERE TIPO = 'VLR_ORC_ACU'
							  AND TT2.itpd_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
						))) * 100.00
					ELSE
						0.00
				END 										AS Valor
		FROM  ItensPDiversos
			  LEFT OUTER JOIN PlanosDiversos 
			  ON ItensPDiversos.pldi_cd_codigo	= PlanosDiversos.pldi_cd_codigo
		WHERE PlanosDiversos.empr_cd_empresa	= @empr_cd_empresa
		  AND PlanosDiversos.pldi_cd_codigo		= @pldi_cd_codigo


	--
	-- Loop para calcular as colunas mensais de percentuais
	---------------------------------------------------------------------------------------
	SET @mes = 1

	WHILE @mes <= @mesCompetencia
	BEGIN

		SET @colorc  = N'VLR_ORC_MES_'  + RIGHT('00' + CAST(@mes AS VARCHAR), 2)
		SET @colreal = N'VLR_REAL_MES_' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)
		SET @colperc = N'PRC_REAL_MES_' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)


		INSERT INTO #TAB_TMP_02
			--
			-- PRC_REAL_MES_XX (coluna de percentual do realizado mensal no período)
			-----------------------------------------------------------------------------------
			SELECT	@colperc,
					empr_cd_empresa,
					itpd_cd_estruturado,
					itpd_cd_ultnivel,
					itpd_tx_descricao,
					itpd_cd_estrutSM,
					itpd_tx_tipo,
					CASE
						WHEN
						   (SELECT ISNULL(SUM(Valor), 0)
							FROM  #TAB_TMP_02	TT2
							WHERE TIPO = @colorc
							--AND TT2.itpd_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
							  AND TT2.itpd_cd_EstrutSM = ItensPDiversos.itpd_cd_EstrutSM COLLATE DATABASE_DEFAULT
							) 	<> 0.00
						THEN
							(1 - (
							   (SELECT ISNULL(SUM(Valor), 0)
								FROM  #TAB_TMP_02	TT2
								WHERE TIPO = @colreal
								-- AND TT2.itpd_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
								  AND TT2.itpd_cd_EstrutSM = ItensPDiversos.itpd_cd_EstrutSM COLLATE DATABASE_DEFAULT
								-- AND @mes <= @mesCompetencia
							   ) /
							   (SELECT ISNULL(SUM(Valor), 0)
								FROM  #TAB_TMP_02	TT2
								WHERE TIPO = @colorc
								--AND TT2.itpd_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
								  AND TT2.itpd_cd_EstrutSM = ItensPDiversos.itpd_cd_EstrutSM COLLATE DATABASE_DEFAULT
							))) * 100.00
						ELSE
							0.00
					END 									AS Valor
			FROM  ItensPDiversos
				  LEFT OUTER JOIN PlanosDiversos 
				  ON ItensPDiversos.pldi_cd_codigo	= PlanosDiversos.pldi_cd_codigo
			WHERE PlanosDiversos.empr_cd_empresa	= @empr_cd_empresa
			  AND PlanosDiversos.pldi_cd_codigo		= @pldi_cd_codigo

		SET @mes = @mes + 1

	END

	--
	-- Extração da GRID, utilizando um Sum/Case dinâmico
	---------------------------------------------------------------------------------------
	--
	-- Loop para carregar colunas mensais (min 21 col p/1 mês, max 76 col p/12 meses)
	---------------------------------------------------------------------------------------
	SET @mes = 1

	SET @sql = N'SELECT'
--			  + ' empr_cd_empresa     AS EMPRESA,'
			  + ' itpd_cd_estruturado AS CONTA,'
--			  + ' itpd_cd_ultnivel    AS NIVEL,'
			  + ' itpd_tx_descricao   AS DESCRICAO,'
--			  + ' itpd_cd_estrutSM    AS CONTASM,'
--			  + ' itpd_tx_tipo        AS Tipo,'
			  + ' SUM(CASE Tipo WHEN ''VLR_SLD_ANT'' THEN Valor END) AS VLR_SLD_ANT'

	-- Obs. A letra N, no inicio do comando é para identificar que o texto é Unicode, que
	-- permite até 8000 caracteres em uma varchar, caso contrário o limite é de 4000, o que
	-- pode dar erro na execução se o comando SQL for muito extenso
	---------------------------------------------------------------------------------------

	WHILE @mes <= @mesCompetencia
	BEGIN

		SET @colorc  = 'VLR_ORC_MES_'  + RIGHT('00' + CAST(@mes AS VARCHAR(2)), 2)
		SET @colreal = 'VLR_REAL_MES_' + RIGHT('00' + CAST(@mes AS VARCHAR(2)), 2)
		SET @coltnd  = 'VLR_TND_MES_'  + RIGHT('00' + CAST(@mes AS VARCHAR(2)), 2)
		SET @colperc = 'PRC_REAL_MES_' + RIGHT('00' + CAST(@mes AS VARCHAR(2)), 2)
		SET @coldif  = 'DIF_REAL_MES_' + RIGHT('00' + CAST(@mes AS VARCHAR(2)), 2)

		SET @sql = @sql + ', SUM(CASE Tipo WHEN ''' + @colorc  + ''' THEN Valor END) AS ' + @colorc
						+ ', SUM(CASE Tipo WHEN ''' + @colreal + ''' THEN Valor END) AS ' + @colreal
						+ ', SUM(CASE Tipo WHEN ''' + @coltnd  + ''' THEN Valor END) AS ' + @coltnd
						+ ', SUM(CASE Tipo WHEN ''' + @colperc + ''' THEN Valor END) AS ' + @colperc
						+ ', SUM(CASE Tipo WHEN ''' + @coldif  + ''' THEN Valor END) AS ' + @coldif

		SET @mes = @mes + 1

	END

	SET @sql = @sql + ', SUM(CASE Tipo WHEN ''VLR_ORC_ACU''  THEN Valor END) AS VLR_ORC_ACU'
					+ ', SUM(CASE Tipo WHEN ''VLR_REAL_ACU'' THEN Valor END) AS VLR_REAL_ACU'
					+ ', SUM(CASE Tipo WHEN ''VLR_TND_ACU''  THEN Valor END) AS VLR_TND_ACU'
					+ ', SUM(CASE Tipo WHEN ''PRC_REAL_ACU'' THEN Valor END) AS PRC_REAL_ACU'
					+ ', SUM(CASE Tipo WHEN ''DIF_REAL_ACU'' THEN Valor END) AS DIF_REAL_ACU'
					+ ', SUM(CASE Tipo WHEN ''VLR_TND_FUT''  THEN Valor END) AS VLR_ORC_FUT'
					+ ', SUM(CASE Tipo WHEN ''VLR_TOT_ORC''  THEN Valor END) AS VLR_TOT_ORC'
					+ ', SUM(CASE Tipo WHEN ''VLR_TOT_REAL'' THEN Valor END) AS VLR_TOT_REAL'
					+ ', SUM(CASE Tipo WHEN ''VLR_TOT_TND''  THEN Valor END) AS VLR_TOT_TND'
					+ ' FROM #TAB_TMP_02'
					+ ' GROUP BY empr_cd_empresa, itpd_cd_estruturado, itpd_cd_ultnivel, itpd_tx_descricao, itpd_cd_estrutSM, itpd_tx_tipo'
					+ ' ORDER BY empr_cd_empresa, itpd_cd_estruturado'

	EXECUTE (@sql)

	TRUNCATE TABLE #TAB_TMP_03

	DROP TABLE #TAB_TMP_03

	TRUNCATE TABLE #TAB_TMP_02

	DROP TABLE #TAB_TMP_02

	TRUNCATE TABLE #TAB_TMP_01

	DROP TABLE #TAB_TMP_01

END

GO
